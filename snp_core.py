# -*- coding: utf-8 -*-
"""
不使用 scikit-rf，自行解析三端口和五端口 SNP，并按指定离散频点统计可配置 dB 极值，默认取最小值。

核心规则：
1. 自行读取 Touchstone s3p 文本，支持 RI、MA、DB 数据格式；
2. RI 使用 20 × log10(sqrt(实部² + 虚部²)) 计算 dB；
3. 可明确配置 S11、S21、S31 等具体 S 参数；
4. 按“起始频率 + N × 采样步进”生成目标频率，包含起始频率和结束频率；
5. 只统计这些目标频点，不做插值，也不统计其他原始频点；
6. 任一目标频点不存在时，该文件记录为失败，并继续处理其他文件。

例如：1000～2000 MHz，步进 10 MHz，将严格读取：
    1000、1010、1020、……、1990、2000 MHz
缺少其中任何一个点都会报错，不会使用相邻频率代替。

三端口和五端口完整矩阵均按 Touchstone 行序解析。
三端口每个频率点包含 9 个复数 S 参数，五端口包含 25 个。

安装依赖：
    python -m pip install pandas openpyxl

运行方式：
    1. 优先修改下方最醒目的 S_PARAMETERS；
    2. 本代码以 TXT 文档交付，可重命名为 script.py 后运行：
           python script.py
       也可直接执行：
           python snp_无skrf离散频点极值统计脚本.txt

输出：
    默认在输入文件夹下生成：
    snp_manual_extrema_YYYYmmdd_HHMMSS.xlsx

工作表：
    Summary：每颗 die、每个频段的最小／最大 dB 值及其采样频率；
    Detail_Sampled：每个实际采样频率及对应的 dB 值；
    Failed_Files：文件读取失败、格式错误或缺少采样点等原因。
"""

from bisect import bisect_left
from datetime import datetime
from pathlib import Path
import logging
import math

import pandas as pd


# ============================================================================
# 用户配置区：需要填写或修改的内容统一放在这里
# ============================================================================

# ****************************************************************************
# 【最重要：请首先配置 S_PARAMETERS，可同时统计多个独立 S 参数】
# ****************************************************************************
# 推荐格式：由多个“（输出端口，输入端口）”组成的列表。
# 每个参数独立计算、独立输出，不会先混在一起取极值。
#
# 当前默认同时统计 S31 和 S32，并可在下方分别配置频段：
#     S_PARAMETERS = [(3, 1), (3, 2)]
# 同时统计 S13 和 S23 的示例：
#     S_PARAMETERS = [(1, 3), (2, 3)]
# 只统计 S21：
#     S_PARAMETERS = [(2, 1)]
# 也兼容原来的单参数写法：
#     S_PARAMETERS = (2, 1)
#
# None：特殊混合模式，每个频点先对全部 S 参数取最大 dB 值，再统计频段极值；
#       此模式不会分别输出每个 S 参数，Summary 中使用 ALL 标识。
#
# 五端口产品端口定义（.s5p）：
#     PORT 1 = Band1 TX；PORT 2 = Band1 RX；
#     PORT 3 = Band3 TX；PORT 4 = Band3 RX；PORT 5 = 天线端 ANT。
# 同时统计四条五端口路径的示例：
#     S_PARAMETERS = [
#         (5, 1),    # S51：Band1 TX（1）→ ANT（5）
#         (2, 5),    # S25：ANT（5）→ Band1 RX（2）
#         (5, 3),    # S53：Band3 TX（3）→ ANT（5）
#         (4, 5),    # S45：ANT（5）→ Band3 RX（4）
#     ]
#
# ↓↓↓ 请根据实际测试项目优先修改这一项 ↓↓↓
S_PARAMETERS = [(3, 1), (3, 2)]

# 频段内的极值统计方式：
#     "min"：取所有 1 MHz 采样点中的最小 dB 值（当前需求）；
#     "max"：取所有采样点中的最大 dB 值。
# 注意：这里控制的是“不同频率点之间”取最小值还是最大值，
#       不改变上方 S_PARAMETERS 所选择的 S 参数。
EXTREME_MODE = "min"

# 输入文件夹路径。
# None：运行后在终端输入路径；
# 也可以直接填写，例如：INPUT_DIR = r"D:\s3p_data"。
INPUT_DIR = None

# 频段配置，每项格式为：
#     （频段名称，起始频率 MHz，结束频率 MHz，采样步进 MHz）
#
# 例如只统计 1000～2000 MHz、每 10 MHz 取一个点：
#     BANDS = (
#         ("1000_2000", 1000.0, 2000.0, 10.0),
#     )
BANDS = (
    ("3760_3840", 3760.0, 3840.0, 1.0),
    ("4020_4050", 4020.0, 4050.0, 1.0),
)

# 按 S 参数分别指定统计频段；键为 S 参数标签，值为该参数的频段列表。
# 每个频段仍由（频段名称，起始频率 MHz，结束频率 MHz，采样步进 MHz）组成。
# 当前示例：S31 刷 4000～4400 MHz，S32 刷 3700～3900 MHz，均为 1 MHz 步进。
# 未在此字典中配置的参数，自动使用上方全局 BANDS。
# 如果所有参数都使用全局 BANDS，将 S_PARAMETER_BANDS 改为 None。
S_PARAMETER_BANDS = {
    "S31": [("4000_4400", 4000.0, 4400.0, 1.0)],
    "S32": [("3700_3900", 3700.0, 3900.0, 1.0)],
}

# 零幅值对应理论上的负无穷 dB。为了便于比较和写入 Excel，
# 将零幅值替换为该有限数值，可按测试系统下限调整。
ZERO_MAGNITUDE_DB = -300.0

# 是否递归遍历子目录。
RECURSIVE = True

# 是否按一级子文件夹自动批量处理。
# True：输入一个总路径，每个一级子文件夹分别统计，并在各自文件夹内生成 Excel；
#       子文件夹内部是否继续递归，由 RECURSIVE 控制；
#       根目录直接存放的 SNP 会单独作为一批，不与子文件夹混合。
# False：保留原方式，把输入路径作为一个整体处理，只在输入路径下生成一份 Excel。
BATCH_BY_SUBFOLDER = True

# ============================================================================
# 用户配置区结束：以下通常无需修改
# ============================================================================


# 根据文件扩展名自动识别端口数。
PORT_COUNT_BY_SUFFIX = {
    ".s3p": 3,
    ".s5p": 5,
}
SUPPORTED_SNP_SUFFIXES = set(PORT_COUNT_BY_SUFFIX)
MAX_PORT_COUNT = max(PORT_COUNT_BY_SUFFIX.values())

# 频率匹配容差：1e-6 MHz = 1 Hz。
FREQ_TOLERANCE_MHZ = 1e-6

DETAIL_COLUMNS = [
    "源文件名",
    "die_x",
    "die_y",
    "频段",
    "S参数",
    "sample_freq_MHz",
    "sample_value_dB",
]

FAILED_COLUMNS = [
    "文件路径",
    "失败原因",
]


def parse_die_coordinates(filename):
    """从文件名第 3、第 4 个下划线字段中解析 die 的 x、y 坐标。"""
    fields = Path(filename).stem.split("_")

    if len(fields) < 4:
        raise ValueError("文件名字段不足，按 '_' 分割后至少需要 4 个字段")

    coordinates = []

    for name, text in zip(("x", "y"), (fields[2], fields[3])):
        text = text.strip()

        if not text:
            raise ValueError(f"文件名中的 {name} 坐标为空")

        try:
            value = float(text)
        except ValueError as exc:
            raise ValueError(
                f"文件名中的 {name} 坐标 '{text}' 无法转换为数字"
            ) from exc

        if not math.isfinite(value):
            raise ValueError(f"文件名中的 {name} 坐标不是有限数字")

        coordinates.append(int(value) if value.is_integer() else value)

    return coordinates[0], coordinates[1]


def build_sample_frequencies(start_mhz, end_mhz, step_mhz):
    """生成目标采样频率，包含起始点和结束点，不插值。"""
    start_mhz = float(start_mhz)
    end_mhz = float(end_mhz)
    step_mhz = float(step_mhz)

    if not all(math.isfinite(v) for v in (start_mhz, end_mhz, step_mhz)):
        raise ValueError("频段起始、结束和步进频率都必须是有限数字")

    if start_mhz >= end_mhz:
        raise ValueError("起始频率必须小于结束频率")

    if step_mhz <= 0:
        raise ValueError("采样步进必须大于 0")

    interval_count_float = (end_mhz - start_mhz) / step_mhz
    interval_count = int(round(interval_count_float))

    if not math.isclose(
        interval_count_float,
        interval_count,
        rel_tol=0.0,
        abs_tol=1e-9,
    ):
        raise ValueError(
            f"频段 {start_mhz:g}～{end_mhz:g} MHz 不能按 "
            f"{step_mhz:g} MHz 整除，请调整起止频率或采样步进"
        )

    frequencies = [
        start_mhz + index * step_mhz
        for index in range(interval_count + 1)
    ]
    frequencies[-1] = end_mhz
    return frequencies


def get_port_count(filepath):
    """根据 .s3p/.s5p 扩展名取得端口数。"""
    suffix = Path(filepath).suffix.lower()

    if suffix not in PORT_COUNT_BY_SUFFIX:
        raise ValueError(f"不支持的 SNP 文件类型：{suffix}")

    return PORT_COUNT_BY_SUFFIX[suffix]


def _is_port_pair(value):
    """判断是否为（输出端口，输入端口）形式的单个端口对。"""
    return (
        isinstance(value, (tuple, list))
        and len(value) == 2
        and all(
            isinstance(port, int) and not isinstance(port, bool)
            for port in value
        )
    )


def format_s_parameter(selection):
    """生成 Summary 和 Detail 使用的参数标签。"""
    if selection is None:
        return "ALL"

    output_port, input_port = selection
    return f"S{output_port}{input_port}"


def get_s_parameter_selections():
    """
    读取并校验顶部 S_PARAMETERS。

    返回：[（参数标签，端口对），……]。None 混合模式的标签为 ALL。
    同时兼容单个 (2, 1) 和多个 [(1, 3), (2, 3)] 配置。
    """
    configured = S_PARAMETERS

    if configured is None:
        items = [None]
    elif _is_port_pair(configured):
        items = [configured]
    elif isinstance(configured, (tuple, list)):
        items = list(configured)
    else:
        raise ValueError(
            "S_PARAMETERS 必须为 None、单个端口对，或由多个端口对组成的列表"
        )

    if not items:
        raise ValueError("S_PARAMETERS 列表不能为空")

    selections = []
    labels = set()

    for selection in items:
        if selection is None:
            if len(items) != 1:
                raise ValueError("None 混合模式不能与其他 S 参数同时配置")
        else:
            if not _is_port_pair(selection):
                raise ValueError(
                    f"S_PARAMETERS 中的项目 '{selection}' 不是有效的端口对"
                )

            output_port, input_port = selection
            if output_port < 1 or input_port < 1:
                raise ValueError("S 参数端口编号必须从 1 开始")

        label = format_s_parameter(selection)
        if label in labels:
            raise ValueError(f"S_PARAMETERS 中重复配置了 {label}")

        labels.add(label)
        selections.append((label, selection))

    return selections


def describe_s_parameters():
    """返回全部待统计参数的日志说明。"""
    return ", ".join(label for label, _ in get_s_parameter_selections())


def validate_s_parameter(selection, port_count):
    """校验端口对在当前文件中的有效性，并返回行序矩阵数据对索引。"""
    if selection is None:
        return None

    output_port, input_port = selection

    if not (1 <= output_port <= port_count):
        raise ValueError(
            f"S 参数输出端口 {output_port} 超出当前文件范围：端口数为 {port_count}"
        )

    if not (1 <= input_port <= port_count):
        raise ValueError(
            f"S 参数输入端口 {input_port} 超出当前文件范围：端口数为 {port_count}"
        )

    # 三端口及五端口完整矩阵均按行排列。
    return (output_port - 1) * port_count + (input_port - 1)


def get_bands_for_parameter(parameter_label):
    """
    取得某个 S 参数专用的频段配置。

    S_PARAMETER_BANDS 中配置了该参数时使用专用频段；
    未配置的参数自动回退到全局 BANDS。
    """
    if S_PARAMETER_BANDS is None:
        return BANDS

    if not isinstance(S_PARAMETER_BANDS, dict):
        raise ValueError("S_PARAMETER_BANDS 必须为 None 或字典")

    return S_PARAMETER_BANDS.get(parameter_label, BANDS)


def validate_configuration():
    """分别校验每个 S 参数及其专用频段。"""
    selections = get_s_parameter_selections()

    if EXTREME_MODE not in {"min", "max"}:
        raise ValueError("EXTREME_MODE 只能设置为 \"min\" 或 \"max\"")

    if S_PARAMETER_BANDS is not None and not isinstance(S_PARAMETER_BANDS, dict):
        raise ValueError("S_PARAMETER_BANDS 必须为 None 或字典")

    selected_labels = {label for label, _ in selections}

    if isinstance(S_PARAMETER_BANDS, dict):
        for configured_label in S_PARAMETER_BANDS:
            if configured_label not in selected_labels:
                logging.warning(
                    "S_PARAMETER_BANDS 中的 %s 未出现在 S_PARAMETERS 里，该配置不会生效",
                    configured_label,
                )

    for parameter_label, _ in selections:
        bands = get_bands_for_parameter(parameter_label)

        if not bands:
            raise ValueError(f"{parameter_label} 没有配置任何统计频段")

        band_names = []

        for band in bands:
            if len(band) != 4:
                raise ValueError(
                    f"{parameter_label} 的频段配置必须包含："
                    "频段名称、起始频率、结束频率、采样步进"
                )

            band_name, start_mhz, end_mhz, step_mhz = band
            band_names.append(str(band_name))
            build_sample_frequencies(start_mhz, end_mhz, step_mhz)

        if len(set(band_names)) != len(band_names):
            raise ValueError(f"{parameter_label} 内存在重复的频段名称")

    if (
        not isinstance(ZERO_MAGNITUDE_DB, (int, float))
        or isinstance(ZERO_MAGNITUDE_DB, bool)
        or not math.isfinite(ZERO_MAGNITUDE_DB)
    ):
        raise ValueError("ZERO_MAGNITUDE_DB 必须是有限数值")


def _read_s3p_text(filepath):
    """以只读方式读取 s3p 文本，依次尝试 UTF-8 和 GB18030 编码。"""
    try:
        raw_data = Path(filepath).read_bytes()
    except OSError as exc:
        raise ValueError(f"读取文件失败：{exc}") from exc

    if not raw_data:
        raise ValueError("文件为空")

    if b"\x00" in raw_data:
        raise ValueError("文件包含二进制 NUL 字节，不是文本 SNP 文件")

    for encoding in ("utf-8-sig", "gb18030"):
        try:
            return raw_data.decode(encoding)
        except UnicodeDecodeError:
            continue

    raise ValueError("文件无法按 UTF-8 或 GB18030 解码")


def _parse_numeric_token(token, line_number):
    """解析普通科学计数法和 Fortran 风格的 D/d 科学计数法。"""
    normalized = token.replace("D", "E").replace("d", "e")

    try:
        value = float(normalized)
    except ValueError as exc:
        raise ValueError(
            f"第 {line_number} 行包含无法解析的数值：'{token}'"
        ) from exc

    if not math.isfinite(value):
        raise ValueError(f"第 {line_number} 行包含 NaN 或无穷大")

    return value


def _looks_like_single_line_records(numeric_lines):
    """判断是否大概率为每行一个完整频率记录。"""
    if not numeric_lines:
        return False

    if any(len(numbers) < 2 for _, numbers in numeric_lines):
        return False

    widths = {len(numbers) for _, numbers in numeric_lines}
    if len(widths) == 1:
        return True

    first_values = [numbers[0] for _, numbers in numeric_lines]
    return all(
        current > previous
        for previous, current in zip(first_values, first_values[1:])
    )


def _convert_s_pair_to_db(first, second, data_format, line_number, pair_index):
    """
    将一个 S 参数数据对转换为 dB。

    RI：first=实部，second=虚部，幅值为 hypot(实部, 虚部)；
    MA：first=线性幅值，second=相位，相位不参与幅值计算；
    DB：first=已经是 dB，second=相位。
    """
    if data_format == "DB":
        return float(first)

    if data_format == "RI":
        magnitude = math.hypot(first, second)
    elif data_format == "MA":
        magnitude = first
        if magnitude < 0:
            raise ValueError(
                f"第 {line_number} 行附近的第 {pair_index + 1} 个 S 参数"
                f"具有负线性幅值 {magnitude}"
            )
    else:
        raise ValueError(f"不支持的 Touchstone 数据格式：{data_format}")

    if magnitude == 0:
        return float(ZERO_MAGNITUDE_DB)

    return 20.0 * math.log10(magnitude)


def parse_s3p_file(filepath):
    """
    自行解析三端口或五端口 Touchstone 文件。

    返回：
        freqs_mhz：按升序排列的频率 MHz；
        values_by_parameter：每个目标 S 参数各自对应的一组频点 dB 数据。
    """
    filepath = Path(filepath)
    port_count = get_port_count(filepath)
    s_parameter_pair_count = port_count * port_count
    numbers_per_frequency = 1 + s_parameter_pair_count * 2
    selections = get_s_parameter_selections()
    text = _read_s3p_text(filepath)

    frequency_factors_to_mhz = {
        "HZ": 1e-6,
        "KHZ": 1e-3,
        "MHZ": 1.0,
        "GHZ": 1e3,
    }

    frequency_unit = "GHZ"
    data_format = "MA"
    option_line_found = False
    numeric_lines = []

    for line_number, raw_line in enumerate(text.splitlines(), start=1):
        content = raw_line.split("!", 1)[0].strip()

        if not content:
            continue

        if content.startswith("#"):
            option_tokens = content[1:].strip().split()

            if not option_tokens:
                continue

            unit = option_tokens[0].upper()

            if unit not in frequency_factors_to_mhz:
                raise ValueError(
                    f"第 {line_number} 行频率单位无法识别：'{option_tokens[0]}'"
                )

            detected_formats = [
                token.upper()
                for token in option_tokens[1:]
                if token.upper() in {"MA", "DB", "RI"}
            ]

            if not detected_formats:
                raise ValueError(
                    f"第 {line_number} 行未找到 MA、DB 或 RI 数据格式"
                )

            frequency_unit = unit
            data_format = detected_formats[0]
            option_line_found = True
            continue

        # 跳过 Touchstone 2.0 的关键字行。
        if content.startswith("[") and "]" in content:
            continue

        tokens = content.replace(",", " ").split()
        numbers = [_parse_numeric_token(token, line_number) for token in tokens]

        if numbers:
            numeric_lines.append((line_number, numbers))

    if not option_line_found:
        logging.warning(
            "%s：未找到 '#' 选项行，按 Touchstone 默认 GHz、MA 格式处理",
            filepath.name,
        )

    if not numeric_lines:
        raise ValueError("文件中没有找到可解析的频率数据")

    if all(
        len(numbers) == numbers_per_frequency
        for _, numbers in numeric_lines
    ):
        records = numeric_lines
    else:
        all_numbers = []
        first_line_number = numeric_lines[0][0]

        for _, numbers in numeric_lines:
            all_numbers.extend(numbers)

        if len(all_numbers) % numbers_per_frequency != 0:
            raise ValueError(
                f"多行数据的总数值数量不完整：{port_count} 端口每个频率点应包含"
                f"频率加 {s_parameter_pair_count * 2} 个 S 参数数值，"
                f"共 {numbers_per_frequency} 个数值"
            )

        records = []

        for offset in range(0, len(all_numbers), numbers_per_frequency):
            records.append((
                first_line_number,
                all_numbers[offset:offset + numbers_per_frequency],
            ))

    selected_pair_indexes = {
        label: validate_s_parameter(selection, port_count)
        for label, selection in selections
    }
    values_by_parameter = {label: [] for label, _ in selections}

    frequency_factor = frequency_factors_to_mhz[frequency_unit]
    frequency_points = []

    for line_number, numbers in records:
        if len(numbers) != numbers_per_frequency:
            raise ValueError(
                f"第 {line_number} 行附近的数据记录包含 {len(numbers)} 个数值，"
                f"标准 {port_count} 端口完整矩阵应为 {numbers_per_frequency} 个数值"
            )

        frequency_mhz = numbers[0] * frequency_factor

        if not math.isfinite(frequency_mhz):
            raise ValueError(f"第 {line_number} 行附近的频率换算结果无效")

        data_values = numbers[1:]
        db_values = []

        # 每个复数数据对只转换一次，所有目标 S 参数共享转换结果。
        for pair_index in range(s_parameter_pair_count):
            first = data_values[pair_index * 2]
            second = data_values[pair_index * 2 + 1]
            value_db = _convert_s_pair_to_db(
                first,
                second,
                data_format,
                line_number,
                pair_index,
            )
            db_values.append(value_db)

        frequency_points.append(frequency_mhz)

        for label, pair_index in selected_pair_indexes.items():
            if pair_index is None:
                selected_value_db = max(db_values)
            else:
                selected_value_db = db_values[pair_index]

            values_by_parameter[label].append(selected_value_db)

    if not frequency_points:
        raise ValueError("文件中没有生成有效的频率点")

    # 所有参数使用同一个频率排序索引，确保频率与各参数数值一一对应。
    sorted_indexes = sorted(
        range(len(frequency_points)),
        key=lambda index: frequency_points[index],
    )
    sorted_frequencies = [frequency_points[index] for index in sorted_indexes]

    for label in values_by_parameter:
        values = values_by_parameter[label]
        values_by_parameter[label] = [values[index] for index in sorted_indexes]

    logging.info(
        "%s：端口数=%d，成功读取 %d 个频率点，数据格式为 %s，统计参数为 %s",
        filepath.name,
        port_count,
        len(frequency_points),
        data_format,
        describe_s_parameters(),
    )

    return sorted_frequencies, values_by_parameter


def _find_nearest_frequency(sorted_frequencies, target_frequency):
    """在已排序频率中用二分法找最近点，返回距离和索引。"""
    right_index = bisect_left(sorted_frequencies, target_frequency)
    candidate_indexes = []

    if right_index < len(sorted_frequencies):
        candidate_indexes.append(right_index)

    if right_index > 0:
        candidate_indexes.append(right_index - 1)

    nearest_index = min(
        candidate_indexes,
        key=lambda index: abs(sorted_frequencies[index] - target_frequency),
    )

    distance = abs(sorted_frequencies[nearest_index] - target_frequency)
    return distance, nearest_index


def sample_frequency_band(
    freqs_mhz,
    values_db,
    band_name,
    start_mhz,
    end_mhz,
    step_mhz,
):
    """严格读取目标离散频点；缺少任一目标频点时抛出异常。"""
    if len(freqs_mhz) != len(values_db):
        raise ValueError("频率数量与 dB 数据数量不一致")

    if not freqs_mhz:
        raise ValueError("SNP 中没有频率点")

    points = sorted(zip(freqs_mhz, values_db), key=lambda item: item[0])
    sorted_frequencies = [point[0] for point in points]
    sorted_values_db = [point[1] for point in points]

    if not all(math.isfinite(frequency) for frequency in sorted_frequencies):
        raise ValueError("频率数组中包含 NaN 或无穷大")

    target_frequencies = build_sample_frequencies(
        start_mhz,
        end_mhz,
        step_mhz,
    )

    samples = []
    missing_frequencies = []

    for target_mhz in target_frequencies:
        distance_mhz, matched_index = _find_nearest_frequency(
            sorted_frequencies,
            target_mhz,
        )

        if distance_mhz > FREQ_TOLERANCE_MHZ:
            missing_frequencies.append(target_mhz)
            continue

        value_db = sorted_values_db[matched_index]

        if not math.isfinite(value_db):
            raise ValueError(
                f"频段 {band_name} 的 {target_mhz:g} MHz 频点 dB 值无效"
            )

        samples.append({
            "sample_freq_MHz": sorted_frequencies[matched_index],
            "sample_value_dB": value_db,
        })

    if missing_frequencies:
        displayed = ", ".join(
            f"{frequency:g}" for frequency in missing_frequencies[:20]
        )

        if len(missing_frequencies) > 20:
            displayed += "……"

        raise ValueError(
            f"频段 {band_name} 缺少 {len(missing_frequencies)} 个必需采样点："
            f"{displayed} MHz。程序未进行插值，也未用其他频率替代"
        )

    return samples


def describe_extreme_mode():
    """返回极值方式的中文说明。"""
    return "最小值" if EXTREME_MODE == "min" else "最大值"


def get_extreme_sample(samples):
    """按顶部配置取最小或最大采样点；相同极值时保留较低频率。"""
    if EXTREME_MODE == "min":
        return min(samples, key=lambda sample: sample["sample_value_dB"])

    if EXTREME_MODE == "max":
        return max(samples, key=lambda sample: sample["sample_value_dB"])

    raise ValueError("EXTREME_MODE 只能设置为 \"min\" 或 \"max\"")


def make_empty_summary_row(source_name):
    """创建包含所有频段、所有 S 参数动态列的 Summary 行。"""
    row = {
        "源文件名": source_name,
        "die_x": None,
        "die_y": None,
        "解析状态": "解析失败",
        "备注": "",
    }

    for label, _ in get_s_parameter_selections():
        for band_name, _, _, _ in get_bands_for_parameter(label):
            column_prefix = f"{band_name}_{label}_{EXTREME_MODE}"
            row[column_prefix] = None
            row[f"{column_prefix}_freq_MHz"] = None

    return row


def process_folder(input_dir, recursive=None):
    """处理 SNP 文件，每个目标 S 参数独立采样并独立输出。"""
    input_dir = Path(input_dir)
    results = []
    details = []
    failures = []

    try:
        if recursive is None:
            recursive = RECURSIVE

        candidates = input_dir.rglob("*") if recursive else input_dir.glob("*")
        snp_files = sorted(
            path
            for path in candidates
            if path.is_file() and path.suffix.lower() in SUPPORTED_SNP_SUFFIXES
        )
    except OSError as exc:
        logging.error("遍历文件夹失败：%s", exc)
        return results, details, failures

    if not snp_files:
        logging.warning("指定文件夹中没有找到 .s3p 或 .s5p 文件：%s", input_dir)
        return results, details, failures

    total_files = len(snp_files)
    logging.info("共发现 %d 个 s3p/s5p 文件，开始处理", total_files)

    for index, filepath in enumerate(snp_files, start=1):
        try:
            source_name = str(filepath.relative_to(input_dir))
        except ValueError:
            source_name = filepath.name

        logging.info("[%d/%d] 正在处理：%s", index, total_files, source_name)
        summary_row = make_empty_summary_row(source_name)

        try:
            die_x, die_y = parse_die_coordinates(filepath.name)
            summary_row["die_x"] = die_x
            summary_row["die_y"] = die_y
        except Exception as exc:
            reason = f"文件名坐标解析失败：{exc}"
            summary_row["备注"] = reason
            results.append(summary_row)
            failures.append({"文件路径": str(filepath), "失败原因": reason})
            logging.error("%s：%s", source_name, reason)
            continue

        try:
            freqs_mhz, values_by_parameter = parse_s3p_file(filepath)
            selections = get_s_parameter_selections()
            band_sample_results = []

            # 同一文件、同一频段内，逐参数独立采样，绝不混合取极值。
            for label, _ in selections:
                for band_name, start_mhz, end_mhz, step_mhz in get_bands_for_parameter(label):
                    samples = sample_frequency_band(
                        freqs_mhz=freqs_mhz,
                        values_db=values_by_parameter[label],
                        band_name=f"{band_name}/{label}",
                        start_mhz=start_mhz,
                        end_mhz=end_mhz,
                        step_mhz=step_mhz,
                    )
                    band_sample_results.append((band_name, label, samples))

        except Exception as exc:
            reason = f"SNP 读取或离散频点统计失败：{exc}"
            summary_row["备注"] = reason
            results.append(summary_row)
            failures.append({"文件路径": str(filepath), "失败原因": reason})
            logging.error("%s：%s", source_name, reason)
            continue

        for band_name, parameter_label, samples in band_sample_results:
            extreme_sample = get_extreme_sample(samples)
            column_prefix = (
                f"{band_name}_{parameter_label}_{EXTREME_MODE}"
            )

            summary_row[column_prefix] = extreme_sample["sample_value_dB"]
            summary_row[f"{column_prefix}_freq_MHz"] = extreme_sample[
                "sample_freq_MHz"
            ]

            for sample in samples:
                details.append({
                    "源文件名": source_name,
                    "die_x": die_x,
                    "die_y": die_y,
                    "频段": band_name,
                    "S参数": parameter_label,
                    "sample_freq_MHz": sample["sample_freq_MHz"],
                    "sample_value_dB": sample["sample_value_dB"],
                })

        summary_row["解析状态"] = "成功"
        summary_row["备注"] = (
            f"{describe_s_parameters()}；{describe_extreme_mode()}；"
            "dB；各 S 参数独立统计；严格离散采样，未插值"
        )
        results.append(summary_row)

        extreme_descriptions = []

        for band_name, parameter_label, samples in band_sample_results:
            extreme_sample = get_extreme_sample(samples)
            extreme_descriptions.append(
                f"{band_name}/{parameter_label}: "
                f"{extreme_sample['sample_value_dB']:.6g} dB "
                f"@ {extreme_sample['sample_freq_MHz']:g} MHz"
            )

        logging.info(
            "[%d/%d] 处理完成：%s；%s",
            index,
            total_files,
            source_name,
            "；".join(extreme_descriptions),
        )

    return results, details, failures


def get_summary_columns():
    """按频段和 S 参数的配置顺序动态生成 Summary 列。"""
    columns = ["源文件名", "die_x", "die_y"]

    for label, _ in get_s_parameter_selections():
        for band_name, _, _, _ in get_bands_for_parameter(label):
            column_prefix = f"{band_name}_{label}_{EXTREME_MODE}"
            columns.extend([
                column_prefix,
                f"{column_prefix}_freq_MHz",
            ])

    columns.extend(["解析状态", "备注"])
    return columns


def export_excel(results, details, failures, output_path):
    """使用 pandas 和 openpyxl 将统计结果写入 Excel。"""
    summary_df = pd.DataFrame(results, columns=get_summary_columns())
    detail_df = pd.DataFrame(details, columns=DETAIL_COLUMNS)
    failed_df = pd.DataFrame(failures, columns=FAILED_COLUMNS)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Summary", index=False)
        detail_df.to_excel(writer, sheet_name="Detail_Sampled", index=False)
        failed_df.to_excel(writer, sheet_name="Failed_Files", index=False)

        for worksheet in writer.book.worksheets:
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            for column_cells in worksheet.columns:
                column_letter = column_cells[0].column_letter
                lengths = [
                    len(str(cell.value))
                    for cell in column_cells
                    if cell.value is not None
                ]
                max_length = max(lengths, default=0)
                worksheet.column_dimensions[column_letter].width = min(
                    max(max_length * 1.2 + 2, 12),
                    60,
                )

    logging.info("Excel 文件写入成功：%s", output_path)


def build_batch_tasks(input_dir):
    """
    构造批处理任务：（待处理文件夹，是否递归）。

    BATCH_BY_SUBFOLDER=True 时，每个一级子文件夹独立为一批。
    根目录直接存放的 SNP 单独作为非递归批次，避免与子文件夹重复统计。
    """
    input_dir = Path(input_dir)

    if not BATCH_BY_SUBFOLDER:
        return [(input_dir, RECURSIVE)]

    try:
        entries = list(input_dir.iterdir())
    except OSError as exc:
        logging.error("读取批量根目录失败：%s", exc)
        return []

    subfolders = sorted(entry for entry in entries if entry.is_dir())

    # 没有一级子文件夹时，保持原单文件夹处理方式。
    if not subfolders:
        return [(input_dir, RECURSIVE)]

    tasks = []
    root_has_snp = any(
        entry.is_file() and entry.suffix.lower() in SUPPORTED_SNP_SUFFIXES
        for entry in entries
    )

    if root_has_snp:
        tasks.append((input_dir, False))

    tasks.extend((folder, RECURSIVE) for folder in subfolders)

    logging.info(
        "批量模式：根目录直接文件批次=%s，一级子文件夹数量=%d",
        "是" if root_has_snp else "否",
        len(subfolders),
    )
    return tasks


def process_and_export_folder(folder, recursive, output_prefix, timestamp):
    """处理一个文件夹并独立导出 Excel，返回本批次报告。"""
    folder = Path(folder)
    results, details, failures = process_folder(folder, recursive=recursive)

    report = {
        "folder": str(folder),
        "status": "no_data",
        "output_path": None,
        "total": 0,
        "success": 0,
        "failed": 0,
    }

    if not results:
        logging.warning("%s：没有可输出的 SNP 处理结果，跳过 Excel 导出", folder)
        return report

    output_path = folder / f"{output_prefix}_{timestamp}.xlsx"

    try:
        export_excel(results, details, failures, output_path)
    except Exception as exc:
        logging.error(
            "%s：Excel 写入失败：%s。继续处理其他文件夹。",
            folder,
            exc,
        )
        report["status"] = "export_failed"
        return report

    report.update({
        "status": "success",
        "output_path": str(output_path),
        "total": len(results),
        "success": sum(row["解析状态"] == "成功" for row in results),
        "failed": len(failures),
    })
    return report


def run_batch(input_dir, output_prefix):
    """按文件夹逐批处理，并在最后打印批处理汇总。"""
    input_dir = Path(input_dir)
    tasks = build_batch_tasks(input_dir)

    if not tasks:
        logging.error("没有可执行的文件夹处理任务")
        return []

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    reports = []

    for index, (folder, recursive) in enumerate(tasks, start=1):
        logging.info(
            "========== 文件夹批次 %d/%d：%s ==========",
            index,
            len(tasks),
            folder,
        )
        report = process_and_export_folder(
            folder=folder,
            recursive=recursive,
            output_prefix=output_prefix,
            timestamp=timestamp,
        )
        reports.append(report)

    generated = [report for report in reports if report["status"] == "success"]
    no_data = [report for report in reports if report["status"] == "no_data"]
    export_failed = [
        report for report in reports if report["status"] == "export_failed"
    ]

    print("\n批量处理完成！")
    print(f"计划处理文件夹数：{len(tasks)}")
    print(f"成功生成 Excel：{len(generated)}")
    print(f"无 SNP 数据文件夹：{len(no_data)}")
    print(f"Excel 写入失败文件夹：{len(export_failed)}")

    for report in reports:
        if report["status"] == "success":
            print(
                f"[已生成] {report['output_path']}；"
                f"文件总数={report['total']}，"
                f"成功={report['success']}，失败={report['failed']}"
            )
        elif report["status"] == "no_data":
            print(f"[无数据] {report['folder']}")
        else:
            print(f"[导出失败] {report['folder']}")

    return reports


def get_input_path():
    """优先使用顶部 INPUT_DIR，未配置时提示终端输入。"""
    if INPUT_DIR is not None:
        return str(INPUT_DIR).strip()

    try:
        return input("请输入s3p/s5p文件夹路径：").strip()
    except EOFError:
        return ""


def main():
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    if S_PARAMETERS is None:
        logging.warning(
            "当前 S_PARAMETERS=None：每个频点会先对全部 S 参数取最大 dB 值，"
            "再统计频段极值；不会分别输出各 S 参数"
        )
    else:
        logging.info("当前独立统计的 S 参数：%s", describe_s_parameters())

    logging.info("当前频段极值统计方式：%s", describe_extreme_mode())

    try:
        validate_configuration()
    except Exception as exc:
        logging.error("用户配置错误：%s", exc)
        return

    raw_path = get_input_path().strip("\"'").strip()

    if not raw_path:
        logging.error("输入路径为空，程序退出")
        return

    input_dir = Path(raw_path).expanduser()

    if not input_dir.exists():
        logging.error("输入路径不存在：%s", input_dir)
        return

    if not input_dir.is_dir():
        logging.error("输入路径不是文件夹：%s", input_dir)
        return

    input_dir = input_dir.resolve()
    logging.info("输入文件夹：%s", input_dir)

    run_batch(input_dir, output_prefix="snp_manual_extrema")


if __name__ == "__main__":
    main()
