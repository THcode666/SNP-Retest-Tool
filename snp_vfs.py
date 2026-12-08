# -*- coding: utf-8 -*-
"""
虚拟数据接入层：把「本地文件夹」和「各种压缩包」统一成同一组 SNP 文件流。

设计动机：
1. 用户要求无需先解压即可读取 zip/tar/tar.gz/tgz/7z/rar，且多压缩包与文件夹可混合加载；
2. 因此把「数据来源」抽象成 SourceSet —— 它只产出一组 SnpSourceFile，
   每个文件保存「如何读到文本」的惰性句柄，真正的 I/O 留到分析阶段；
3. zip/tar 系用标准库内存读取；7z/rar 用一次 7-Zip 解压到临时目录，
   避免「每读一个文件起一个进程」导致的性能塌陷；
4. 7-Zip 二进制随 EXE 内置，目标机器无需安装任何解压软件。
"""

from __future__ import annotations

import shutil
import subprocess
import sys
import tarfile
import tempfile
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Iterable

# .s2p ~ .s8p 全部支持，按 N 端口完整矩阵解析。
SNP_SUFFIXES = {f".s{n}p" for n in range(2, 9)}

ARCHIVE_SUFFIXES = {".zip", ".tar", ".gz", ".tgz", ".7z", ".rar"}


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


@dataclass
class SnpSourceFile:
    """一个待分析的 SNP 文件，以及它来自哪个包/文件夹的哪条路径。"""

    source_label: str
    relative_path: str
    filename: str
    read_text: Callable[[], str]
    origin: str  # folder / zip / tar / 7z / rar

    @property
    def display_path(self) -> str:
        return f"{self.source_label}/{self.relative_path}"


class SourceSet:
    """
    混合数据源集合：同时持有文件夹与压缩包，统一暴露 SNP 文件列表。

    用 with 语句管理，退出时自动清理 7z/rar 的临时解压目录。
    """

    def __init__(self, paths: Iterable[str | Path], recursive: bool = True):
        self.files: list[SnpSourceFile] = []
        self.errors: list[str] = []
        self._temp_dirs: list[str] = []
        self._handles: list[object] = []
        self._seen: set[str] = set()

        for raw in paths:
            path = Path(str(raw).strip().strip("\"'")).expanduser()
            if not path.exists():
                self.errors.append(f"路径不存在：{path}")
                continue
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

    def _add(self, entry: SnpSourceFile) -> None:
        """按 (来源标签, 包内路径) 去重，避免文件夹与其内单文件被重复统计。"""
        key = f"{entry.source_label}|{entry.relative_path}"
        if key in self._seen:
            return
        self._seen.add(key)
        self.files.append(entry)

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
    # 文件夹
    # ------------------------------------------------------------------
    def _load_folder(self, folder: Path, recursive: bool) -> None:
        try:
            candidates = folder.rglob("*") if recursive else folder.glob("*")
            entries = sorted(
                p for p in candidates if p.is_file() and is_snp_file(p)
            )
        except OSError as exc:
            self.errors.append(f"扫描文件夹失败 {folder}：{exc}")
            return

        for entry in entries:
            try:
                relative = str(entry.relative_to(folder)).replace("\\", "/")
            except ValueError:
                relative = entry.name

            self._add(SnpSourceFile(
                source_label=folder.name,
                relative_path=relative,
                filename=entry.name,
                read_text=lambda p=entry: _read_text_file(p),
                origin="folder",
            ))

    def _load_single_file(self, path: Path) -> None:
        """单个 SNP 文件：片号从文件名/父目录名识别。"""
        self._add(SnpSourceFile(
            source_label=path.parent.name or path.drive or "单文件",
            relative_path=path.name,
            filename=path.name,
            read_text=lambda p=path: _read_text_file(p),
            origin="file",
        ))

    # ------------------------------------------------------------------
    # zip / tar 系：标准库内存读取
    # ------------------------------------------------------------------
    def _load_archive(self, archive: Path) -> None:
        suffix = archive.name.lower()

        if suffix.endswith(".tar.gz") or archive.suffix.lower() in {".tar", ".gz", ".tgz"}:
            self._load_tar(archive)
        elif archive.suffix.lower() == ".zip":
            self._load_zip(archive)
        elif archive.suffix.lower() in {".7z", ".rar"}:
            self._load_7z_family(archive)
        else:
            self.errors.append(f"不支持的压缩格式：{archive}")

    def _load_zip(self, archive: Path) -> None:
        try:
            handle = zipfile.ZipFile(archive, "r")
        except (OSError, zipfile.BadZipFile) as exc:
            self.errors.append(f"打开 zip 失败 {archive.name}：{exc}")
            return

        self._handles.append(handle)

        try:
            infos = [i for i in handle.infolist() if not i.is_dir()]
        except Exception as exc:
            self.errors.append(f"读取 zip 目录失败 {archive.name}：{exc}")
            return

        for info in infos:
            decoded = _decode_zip_name(info.filename)
            filename = Path(decoded).name
            if not is_snp_file(Path(filename)):
                continue

            self._add(SnpSourceFile(
                source_label=archive.name,
                relative_path=decoded.replace("\\", "/"),
                filename=filename,
                read_text=lambda z=handle, i=info: _decode_snp_bytes(z.read(i)),
                origin="zip",
            ))

    def _load_tar(self, archive: Path) -> None:
        try:
            handle = tarfile.open(archive, mode="r:*")
        except (OSError, tarfile.TarError) as exc:
            self.errors.append(f"打开 tar 失败 {archive.name}：{exc}")
            return

        self._handles.append(handle)

        try:
            members = [m for m in handle.getmembers() if m.isfile()]
        except Exception as exc:
            self.errors.append(f"读取 tar 目录失败 {archive.name}：{exc}")
            return

        for member in members:
            filename = Path(member.name).name
            if not is_snp_file(Path(filename)):
                continue

            self._add(SnpSourceFile(
                source_label=archive.name,
                relative_path=member.name.replace("\\", "/"),
                filename=filename,
                read_text=lambda t=handle, m=member: _decode_snp_bytes(
                    (t.extractfile(m) or _empty_bytes()).read()
                ),
                origin="tar",
            ))

    # ------------------------------------------------------------------
    # 7z / rar：一次解压到临时目录，之后按文件夹处理
    # ------------------------------------------------------------------
    def _load_7z_family(self, archive: Path) -> None:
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
        entries = sorted(p for p in root.rglob("*") if p.is_file() and is_snp_file(p))

        for entry in entries:
            relative = str(entry.relative_to(root)).replace("\\", "/")
            self._add(SnpSourceFile(
                source_label=archive.name,
                relative_path=relative,
                filename=entry.name,
                read_text=lambda p=entry: _read_text_file(p),
                origin=origin,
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
