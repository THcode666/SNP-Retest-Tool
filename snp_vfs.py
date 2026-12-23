# -*- coding: utf-8 -*-
"""
虚拟数据接入层：把「本地文件夹 / 单文件」「各种压缩包」统一成同一组 SNP 文件流，
并按「直接包含 SNP 文件的文件夹」自动分组。

设计动机：
1. 用户要求无需先解压即可读取 zip/tar/tar.gz/tgz/7z/rar，且多压缩包与文件夹可混合加载；
2. 给一个根目录后，要能自动发现任意层级（如 SNP/LOT/WAFER/01）中所有含 SNP 的文件夹，
   每个文件夹作为一个独立分析组，单独重刷、单独输出 Excel 到该文件夹内；
3. 因此把数据来源抽象成 SourceSet —— 它产出一组 SnpSourceFile 以及按容器划分的 SnpGroup，
   每个文件保存「如何读到文本」的惰性句柄，真正的 I/O 留到分析阶段；
4. zip/tar 系用标准库内存读取；7z/rar 用一次 7-Zip 解压到临时目录，
   避免「每读一个文件起一个进程」导致的性能塌陷；
5. 目录遍历改用 os.scandir（比 Path.rglob 少大量 stat），并跳过符号链接/重解析点，
   避免大目录树扫描慢、以及 junction 造成的死循环。

7-Zip 二进制随 EXE 内置，目标机器无需安装任何解压软件。
"""

from __future__ import annotations

import os
import shutil
import stat
import subprocess
import sys
import tarfile
import tempfile
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Iterable

# .s2p ~ .s8p 全部支持，按 N 端口完整矩阵解析。
SNP_SUFFIXES = {f".s{n}p" for n in range(2, 9)}

ARCHIVE_SUFFIXES = {".zip", ".tar", ".gz", ".tgz", ".7z", ".rar"}

# Windows 重解析点（junction / mount point）属性位，避免递归时绕回上级目录。
_FILE_ATTRIBUTE_REPARSE_POINT = 0x400


def is_archive(path: Path) -> bool:
    """按扩展名判断是否为支持的压缩包。"""
    name = path.name.lower()
    if name.endswith(".tar.gz"):
        return True
    return path.suffix.lower() in ARCHIVE_SUFFIXES


def is_snp_file(path: Path) -> bool:
    return path.suffix.lower() in SNP_SUFFIXES


def find_7z() -> Path | None:
    """
    定位 7z.exe：打包后的内置目录优先，其次项目 tools/，最后系统安装与 PATH。

    顺序很重要：EXE 自带版本永远优先，避免目标机器上的旧版本 7-Zip 行为不一致。
    """
    candidates: list[Path] = []

    if getattr(sys, "frozen", False):
        meipass = Path(getattr(sys, "_MEIPASS", ""))
        if str(meipass):
            candidates.append(meipass / "tools" / "7z.exe")

    candidates.extend([
        Path(__file__).resolve().parent / "tools" / "7z.exe",
        Path("C:/Program Files/7-Zip/7z.exe"),
        Path("C:/Program Files (x86)/7-Zip/7z.exe"),
    ])

    for candidate in candidates:
        if candidate.is_file():
            return candidate

    found = shutil.which("7z")
    return Path(found) if found else None


def _decode_zip_name(name: str) -> str:
    """
    修复国产压缩软件写入的非 UTF-8 中文文件名。

    zipfile 在 UTF-8 flag 未置位时按 cp437 解码，中文会变成乱码。
    检测到 cp437 特有字符时尝试按 GBK 还原；失败则保持原样。
    """
    if all(ord(ch) < 128 for ch in name):
        return name
    try:
        return name.encode("cp437").decode("gbk")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return name


def _path_key(path: Path | str) -> str:
    """用于分组/去重的规范路径键：绝对路径 + 统一大小写（Windows 不区分大小写）。"""
    return os.path.normcase(os.path.abspath(str(path)))


def _entry_parts(name: str) -> list[str]:
    """把压缩包内路径拆成各级名称（统一 / 分隔，去掉空段与 .）。"""
    return [part for part in name.replace("\\", "/").split("/")
            if part not in ("", ".")]


def _record_entry_dirs(dirs: set[str], parts: list[str], is_dir: bool) -> None:
    """把条目的所有祖先目录（含自身目录）加入目录索引。"""
    count = len(parts) if is_dir else len(parts) - 1
    for index in range(1, count + 1):
        dirs.add("/".join(parts[:index]))


@dataclass
class SnpSourceFile:
    """一个待分析的 SNP 文件，以及它来自哪个包/文件夹的哪条路径。"""

    source_label: str
    relative_path: str
    filename: str
    read_text: Callable[[], str]
    origin: str  # folder / file / zip / tar / 7z / rar
    # 以下字段用于自动分组、去重与默认输出位置
    uid: str = ""
    group_key: str = ""
    group_label: str = ""
    output_dir: Path | None = None
    # 识别 Wafer ID 时使用的路径（通常比 relative_path 多带一级父目录名）
    wafer_hint: str = ""
    # 指定批号/片号重刷时，直接以用户输入的片号作为 Wafer ID，不再从路径猜测
    wafer_override: str = ""

    @property
    def display_path(self) -> str:
        return f"{self.source_label}/{self.relative_path}"

    @property
    def wafer_path(self) -> str:
        """用于识别片号的路径：优先带父目录信息的 wafer_hint。"""
        return self.wafer_hint or self.relative_path


@dataclass
class ArchiveScan:
    """一个压缩包的目录索引，用于「指定批号/片号」在包内按文件夹名搜索。

    即使压缩包里没有 SNP 文件也会保留目录索引，这样能区分
    「没找到批号/片号文件夹」与「找到文件夹但里面没有 SNP 文件」。
    """

    key: str
    archive: Path
    label: str
    output_dir: Path
    dirs: set[str] = field(default_factory=set)


@dataclass
class SnpGroup:
    """一个独立分析单元：直接包含 SNP 文件的文件夹，或一个压缩包。"""

    key: str
    label: str          # 展示用名称，例如 SNP/LOT/WAFER/01
    output_dir: Path    # 默认输出目录（该文件夹本身；压缩包则为其所在目录）
    kind: str           # folder / archive
    slug: str = ""      # 输出文件名中使用的短标识（文件夹名 / 压缩包主名）
    files: list[SnpSourceFile] = field(default_factory=list)

    def __post_init__(self) -> None:
        if not self.slug:
            self.slug = self.output_dir.name or "SNP"


class SourceSet:
    """
    混合数据源集合：同时持有文件夹、单文件与压缩包，按文件夹自动分组。

    用 with 语句管理，退出时自动清理 7z/rar 的临时解压目录。
    """

    def __init__(self, paths: Iterable[str | Path], recursive: bool = True):
        self.files: list[SnpSourceFile] = []
        self.groups: list[SnpGroup] = []
        self.errors: list[str] = []
        self._temp_dirs: list[str] = []
        self._handles: list[object] = []
        self._seen: set[str] = set()
        self._group_map: dict[str, SnpGroup] = {}
        # 压缩包 key → 目录索引（含没有 SNP 文件的压缩包），供指定批号/片号搜索。
        self.archive_scans: dict[str, ArchiveScan] = {}

        for raw in paths:
            text = str(raw).strip().strip("\"'")
            if not text:
                continue
            path = Path(os.path.abspath(str(Path(text).expanduser())))
            try:
                exists = path.exists()
            except OSError as exc:
                self.errors.append(f"路径无法访问：{path}（{exc}）")
                continue
            if not exists:
                self.errors.append(f"路径不存在：{path}")
                continue
            try:
                if is_archive(path):
                    self._load_archive(path)
                elif path.is_dir():
                    self._load_folder(path, recursive)
                elif path.is_file() and is_snp_file(path):
                    # 用户最自然的操作就是直接选中若干 .s2p~.s8p 文件，
                    # 这里必须支持单文件，否则会被判成「不支持的输入类型」而整体无数据。
                    self._load_single_file(path)
                else:
                    self.errors.append(
                        f"不支持的输入类型：{path}（请选择文件夹、压缩包或 .s2p~.s8p 文件）"
                    )
            except OSError as exc:
                self.errors.append(f"读取数据源失败 {path}：{exc}")

        self._finalize_groups()

    # ------------------------------------------------------------------
    # 分组管理
    # ------------------------------------------------------------------
    def _get_group(self, key: str, label: str, output_dir: Path,
                   kind: str, slug: str = "") -> SnpGroup:
        group = self._group_map.get(key)
        if group is None:
            group = SnpGroup(
                key=key, label=label, output_dir=output_dir,
                kind=kind, slug=slug,
            )
            self._group_map[key] = group
        return group

    def _add(self, entry: SnpSourceFile) -> None:
        """按真实路径去重，避免重叠的根目录/单文件/压缩包被重复统计。"""
        if entry.uid in self._seen:
            return
        self._seen.add(entry.uid)
        self.files.append(entry)
        group = self._group_map.get(entry.group_key)
        if group is None:
            # 正常情况下文件总是先由具体 loader 建好组再添加；这里仅作兜底。
            group = self._get_group(
                entry.group_key,
                entry.group_label or entry.source_label,
                entry.output_dir or Path.cwd(),
                "folder" if entry.origin in {"folder", "file"} else "archive",
            )
        group.files.append(entry)

    def _finalize_groups(self) -> None:
        # 只保留真正包含 SNP 文件的组：打不开的压缩包、空目录不会产生空组。
        groups = sorted(
            (g for g in self._group_map.values() if g.files),
            key=lambda g: (
                g.output_dir.as_posix().casefold(),
                g.kind,
                g.label.casefold(),
            ),
        )
        for group in groups:
            group.files.sort(key=lambda f: f.relative_path.casefold())
            # 组内只保留文件引用，避免和 self.files 重复占内存。
        self.groups = groups
        self.files = [entry for group in groups for entry in group.files]

    def __enter__(self) -> "SourceSet":
        return self

    def __exit__(self, *_exc) -> None:
        self.close()

    def close(self) -> None:
        """释放压缩包句柄与临时目录。"""
        for handle in self._handles:
            try:
                handle.close()
            except Exception:
                pass
        self._handles.clear()
        for temp_dir in self._temp_dirs:
            shutil.rmtree(temp_dir, ignore_errors=True)
        self._temp_dirs.clear()

    # ------------------------------------------------------------------
    # 文件夹：os.scandir 递归，按「直接包含 SNP 的目录」分组
    # ------------------------------------------------------------------
    @staticmethod
    def _is_reparse_dir(entry: os.DirEntry) -> bool:
        """判断目录项是否为符号链接 / junction / 挂载点，避免遍历环路。"""
        try:
            if entry.is_symlink():
                return True
        except OSError:
            return True
        if os.name == "nt":
            try:
                attrs = entry.stat(follow_symlinks=False).st_file_attributes
                return bool(attrs & _FILE_ATTRIBUTE_REPARSE_POINT)
            except (OSError, AttributeError):
                return False
        return False

    def _load_folder(self, folder: Path, recursive: bool) -> None:
        root = Path(os.path.abspath(str(folder)))
        # 目录 → 直接位于其中的 SNP 文件；顺序在 finalize 阶段统一排序。
        files_by_dir: dict[Path, list[Path]] = {}
        archives: list[Path] = []
        visited: set[str] = set()
        stack: list[Path] = [root]

        while stack:
            current = stack.pop()
            key = _path_key(current)
            if key in visited:
                continue
            visited.add(key)
            subdirs: list[Path] = []
            try:
                with os.scandir(current) as scanner:
                    for entry in scanner:
                        try:
                            if entry.is_dir(follow_symlinks=False):
                                if recursive and not self._is_reparse_dir(entry):
                                    subdirs.append(Path(entry.path))
                                continue
                            if not entry.is_file():
                                continue
                            candidate = Path(entry.path)
                            if is_snp_file(candidate):
                                files_by_dir.setdefault(current, []).append(candidate)
                            elif is_archive(candidate):
                                archives.append(candidate)
                        except OSError:
                            continue
            except OSError as exc:
                self.errors.append(f"扫描文件夹失败 {current}：{exc}")
                continue

            # 排序后入栈，保证扫描顺序稳定；真正的分组顺序在 finalize 里统一排序。
            subdirs.sort(key=lambda p: p.name.casefold())
            stack.extend(subdirs)

        for directory in sorted(files_by_dir, key=lambda p: p.as_posix().casefold()):
            label = self._folder_group_label(root, directory)
            group_key = "folder:" + _path_key(directory)
            group = self._get_group(
                group_key, label, directory, "folder",
                slug=directory.name or root.name or "SNP",
            )
            for file in sorted(files_by_dir[directory],
                                key=lambda p: p.name.casefold()):
                try:
                    relative = file.relative_to(root).as_posix()
                except ValueError:
                    relative = file.name
                self._add(SnpSourceFile(
                    source_label=root.name or str(root),
                    relative_path=relative,
                    filename=file.name,
                    read_text=lambda p=file: _read_text_file(p),
                    origin="folder",
                    uid="file:" + _path_key(file),
                    group_key=group_key,
                    group_label=label,
                    output_dir=directory,
                    # 片号可能在文件名，也可能在任意一级父目录名里。
                    wafer_hint=f"{root.name}/{relative}" if root.name else relative,
                ))
            _ = group  # group 已通过 _add 关联

        # 根目录下发现的压缩包与文件夹同等对待：每个压缩包独立成组，
        # 输出到压缩包所在目录（压缩包内部无法直接写入）。
        for archive in sorted(archives, key=lambda p: p.as_posix().casefold()):
            try:
                relative_archive = archive.relative_to(root).as_posix()
                label = f"{root.name}/{relative_archive}" if root.name else relative_archive
            except ValueError:
                label = archive.name
            self._load_archive(archive, group_label=label)

    @staticmethod
    def _folder_group_label(root: Path, directory: Path) -> str:
        """展示名：相对根目录的父目录，例如 SNP/LOT/WAFER/01。"""
        if directory == root:
            return root.name or str(directory)
        try:
            return directory.relative_to(root.parent).as_posix()
        except ValueError:
            return directory.name or str(directory)

    def _load_single_file(self, path: Path) -> None:
        """单个 SNP 文件：与同目录其他文件同组，输出到该文件所在目录。"""
        directory = path.parent
        label = directory.name or str(directory)
        group_key = "folder:" + _path_key(directory)
        self._get_group(
            group_key, label, directory, "folder",
            slug=directory.name or path.stem,
        )
        self._add(SnpSourceFile(
            source_label=label,
            relative_path=path.name,
            filename=path.name,
            read_text=lambda p=path: _read_text_file(p),
            origin="file",
            uid="file:" + _path_key(path),
            group_key=group_key,
            group_label=label,
            output_dir=directory,
            wafer_hint=f"{directory.name}/{path.name}" if directory.name else path.name,
        ))

    # ------------------------------------------------------------------
    # zip / tar 系：标准库内存读取；整个压缩包作为一个独立组
    # ------------------------------------------------------------------
    def _archive_group(self, archive: Path, group_label: str | None = None) -> tuple[SnpGroup, str, str]:
        archive = Path(os.path.abspath(str(archive)))
        parent = archive.parent
        # 直接添加多个 lot 下的同名压缩包时，把父目录带上便于在扫描结果/日志中区分。
        label = group_label or (
            f"{parent.name}/{archive.name}" if parent.name else archive.name
        )
        key = "archive:" + _path_key(archive)
        group = self._get_group(
            key, label, parent, "archive", slug=archive.stem or archive.name,
        )
        if key not in self.archive_scans:
            self.archive_scans[key] = ArchiveScan(
                key=key, archive=archive, label=label, output_dir=parent,
            )
        return group, key, label

    def _load_archive(self, archive: Path, group_label: str | None = None) -> None:
        archive = Path(os.path.abspath(str(archive)))
        _group, _key, label = self._archive_group(archive, group_label)
        suffix = archive.name.lower()

        if suffix.endswith(".tar.gz") or archive.suffix.lower() in {".tar", ".gz", ".tgz"}:
            self._load_tar(archive, label)
        elif archive.suffix.lower() == ".zip":
            self._load_zip(archive, label)
        elif archive.suffix.lower() in {".7z", ".rar"}:
            self._load_7z_family(archive, label)
        else:
            self.errors.append(f"不支持的压缩格式：{archive}")

    def _load_zip(self, archive: Path, group_label: str | None = None) -> None:
        group, key, label = self._archive_group(archive, group_label)
        try:
            handle = zipfile.ZipFile(archive, "r")
        except (OSError, zipfile.BadZipFile) as exc:
            self.errors.append(f"打开 zip 失败 {archive.name}：{exc}")
            return

        self._handles.append(handle)

        scan = self.archive_scans.get(key)
        try:
            infos = handle.infolist()
        except Exception as exc:
            self.errors.append(f"读取 zip 目录失败 {archive.name}：{exc}")
            return

        for info in infos:
            decoded = _decode_zip_name(info.filename)
            is_dir = info.is_dir() or decoded.endswith(("/", "\\"))
            parts = _entry_parts(decoded)
            if not parts:
                continue
            if scan is not None:
                _record_entry_dirs(scan.dirs, parts, is_dir)
            if is_dir:
                continue
            filename = parts[-1]
            if not is_snp_file(Path(filename)):
                continue

            relative = decoded.replace("\\", "/")
            self._add(SnpSourceFile(
                source_label=archive.name,
                relative_path=relative,
                filename=filename,
                read_text=lambda z=handle, i=info: _decode_snp_bytes(z.read(i)),
                origin="zip",
                uid=f"{key}|{relative.casefold()}",
                group_key=key,
                group_label=label,
                output_dir=archive.parent,
            ))

    def _load_tar(self, archive: Path, group_label: str | None = None) -> None:
        group, key, label = self._archive_group(archive, group_label)
        try:
            handle = tarfile.open(archive, mode="r:*")
        except (OSError, tarfile.TarError) as exc:
            self.errors.append(f"打开 tar 失败 {archive.name}：{exc}")
            return

        self._handles.append(handle)

        scan = self.archive_scans.get(key)
        try:
            members = handle.getmembers()
        except Exception as exc:
            self.errors.append(f"读取 tar 目录失败 {archive.name}：{exc}")
            return

        for member in members:
            is_dir = member.isdir()
            if not is_dir and not member.isfile():
                continue
            parts = _entry_parts(member.name)
            if not parts:
                continue
            if scan is not None:
                _record_entry_dirs(scan.dirs, parts, is_dir)
            if is_dir:
                continue
            filename = parts[-1]
            if not is_snp_file(Path(filename)):
                continue

            relative = member.name.replace("\\", "/")
            self._add(SnpSourceFile(
                source_label=archive.name,
                relative_path=relative,
                filename=filename,
                read_text=lambda t=handle, m=member: _decode_snp_bytes(
                    (t.extractfile(m) or _empty_bytes()).read()
                ),
                origin="tar",
                uid=f"{key}|{relative.casefold()}",
                group_key=key,
                group_label=label,
                output_dir=archive.parent,
            ))

    # ------------------------------------------------------------------
    # 7z / rar：一次解压到临时目录，之后按文件夹读取
    # ------------------------------------------------------------------
    def _load_7z_family(self, archive: Path, group_label: str | None = None) -> None:
        group, key, label = self._archive_group(archive, group_label)
        sevenzip = find_7z()
        if sevenzip is None:
            self.errors.append(
                f"无法读取 {archive.name}：未找到 7z.exe。"
                "请确保 EXE 自带 tools 目录完整，或系统已安装 7-Zip。"
            )
            return

        temp_dir = tempfile.mkdtemp(prefix="snp_vfs_")
        self._temp_dirs.append(temp_dir)

        cmd = [
            str(sevenzip), "x", str(archive),
            f"-o{temp_dir}", "-y", "-bso0", "-bsp0",
        ]

        try:
            proc = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=300,
            )
        except (OSError, subprocess.SubprocessError) as exc:
            self.errors.append(f"解压 {archive.name} 失败：{exc}")
            return

        if proc.returncode != 0:
            detail = (proc.stderr or proc.stdout or "").strip()[:400]
            self.errors.append(f"解压 {archive.name} 失败（7-Zip 返回 {proc.returncode}）：{detail}")
            return

        origin = archive.suffix.lower().lstrip(".")
        root = Path(temp_dir)
        scan = self.archive_scans.get(key)
        entries: list[Path] = []
        for dirpath, _dirnames, filenames in os.walk(root):
            current = Path(dirpath)
            if current != root and scan is not None:
                scan.dirs.add(current.relative_to(root).as_posix())
            for filename in filenames:
                candidate = current / filename
                if is_snp_file(candidate):
                    entries.append(candidate)
        entries.sort(key=lambda p: p.relative_to(root).as_posix().casefold())

        for entry in entries:
            relative = str(entry.relative_to(root)).replace("\\", "/")
            self._add(SnpSourceFile(
                source_label=archive.name,
                relative_path=relative,
                filename=entry.name,
                read_text=lambda p=entry: _read_text_file(p),
                origin=origin,
                uid=f"{key}|{relative.casefold()}",
                group_key=key,
                group_label=label,
                output_dir=archive.parent,
            ))


def _empty_bytes():
    """tarfile.extractfile 返回 None 时的安全占位。"""
    from io import BytesIO
    return BytesIO()


def _decode_snp_bytes(data: bytes) -> str:
    """SNP 文本按 UTF-8 / GB18030 依次尝试解码。"""
    for encoding in ("utf-8-sig", "utf-8", "gb18030"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


def _read_text_file(path: Path) -> str:
    data = path.read_bytes()
    return _decode_snp_bytes(data)
