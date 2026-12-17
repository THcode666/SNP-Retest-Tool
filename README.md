# SNP 重测数据统计工具

面向射频/滤波器产线的 SNP（Touchstone）重测数据统计工具。

自研 Touchstone 解析器，**不依赖 scikit-rf**；支持 .s2p ~ .s8p 全端口；
可免解压直接读取 zip / tar / tar.gz / tgz / 7z / rar 压缩包；
提供「频段重刷」「指定频点重刷」两种并列分析模式，以及「Spec 变更良率对比」what-if 分析，
输出带 Pass/Fail 判定与良率统计的 Excel。

---

## 功能

### 数据接入

- 直接选中零散的 `.s2p` ~ `.s8p` 文件（可多选）
- 本地文件夹，支持递归扫描子目录
- 压缩包免解压直读：`.zip` / `.tar` / `.tar.gz` / `.tgz` / `.7z` / `.rar`
- 压缩包内递归扫描，多级目录同样可识别
- 文件、文件夹、压缩包可任意混合加载，重复项自动去重
- 7-Zip 已内置进 EXE，目标机器无需安装任何解压软件

### 端口支持

- `.s2p` ~ `.s8p` 全支持，按 N×N 完整矩阵解析（N 端口每频点 N² 个 S 参数）
- 支持 Touchstone `RI` / `MA` / `DB` 三种数据格式，频率单位 HZ ~ GHZ 自动换算

### 片号（Wafer ID）识别

- 从路径或文件名自动识别：`WAFER01` / `waf-3` / `W03` 等写法
- 加载后弹出选择框勾选要重刷的片号，只处理选中片号
- 未识别出片号的文件归入「未分组」

### 两种分析模式（并列，可同时执行）

**频段重刷**

- 每个频段、每个 S 参数、每个极值模式（min / max），按「起始频率 + N × 步进」严格读取离散频点
- 缺少目标频点则整文件失败，记录到 `Failed_Files`，不插值、不用邻近频率替代

**指定频点重刷（Point Probe）**

- 每个频点可配置独立 S 参数与独立 Spec 上下限
- 取值预设对频段与频点同时生效：
  - `exact` —— 精确匹配，容差 1 Hz
  - `nearest` —— 最近邻，偏差上限可配，超限仍判失败
  - `interpolate` —— 线性插值，记录两端点与权重
- 每个频点独立输出：实测值、来源标记（exact / nearest / interpolated）、实际频率、频率偏差、插值来源
- 频点失败只影响该频点，不中断其他频点与其他文件

### Pass/Fail 与良率

- 频段极值与频点实测值都按各自 Spec 上下限判定
- 文件总体判定：任一判定项 FAIL 即为 FAIL
- 良率 = 判定 PASS 数 ÷ 参与判定数，按片号统计

### Spec 变更良率对比（what-if，v2.2 新增）

用于评估「卡控收紧/放宽后良率会怎么变」，在界面第 3 个页签「Spec 变更良率对比」中启用：

- 可配置参与对比的 S 参数、频段范围与步进（默认 `S31`、`3800–4200 MHz`、步进 `10 MHz`）
- 极值方式：`max` 取频段内最大值 / `min` 取最小值
- 卡控方向：`upper` 上限（值 ≤ Spec 才 PASS）/ `lower` 下限（值 ≥ Spec 才 PASS）
- 原 Spec 与新 Spec 卡控值（默认 `-32 dB → -30 dB`），单位 dB
- 对同一批 die 的频段极值分别按原/新 Spec 判定，输出：
  - 原 Spec 良率、新 Spec 良率、良率变化（百分点）
  - 总体及分片号汇总、逐文件明细（极值、极值频率、原/新判定、变化类型）
- 变化类型：`保持PASS` / `保持FAIL` / `转FAIL`（PASS→FAIL）/ `转PASS`（FAIL→PASS）
- 取值方式沿用上方「取值预设 / 最近邻容差」，启用后 Excel 追加 `Spec_Compare` 与 `Spec_Compare_Detail` 两张表
- 未勾选启用时不执行、不改变原有输出结构

### Excel 输出

| 工作表 | 内容 |
|--------|------|
| `Wafer_Summary` | 片号维度统计：文件数、成功/失败、判定 PASS/FAIL、参与判定数、良率_% |
| `Summary` | 每个源文件一行，含频段与频点结果、总体判定 |
| `Detail_Sampled` | 频段重刷逐点明细 |
| `Point_Probe` | 指定频点重刷逐点明细（可切换为并入 `Summary`） |
| `Failed_Files` | 失败文件与失败频点原因（含 Spec 对比失败原因） |
| `Spec_Compare` | Spec 变更良率对比汇总：总体 + 分片号的原/新良率、变化百分点、PASS↔FAIL 翻转数（仅启用对比时输出） |
| `Spec_Compare_Detail` | Spec 变更对比逐文件明细：极值、极值频率、原/新 Spec、原/新判定、变化（仅启用对比时输出） |

---

## 快速开始

### 运行源码

```bat
:: 1. 创建虚拟环境并安装依赖
py -3 -m venv .venv
.venv\Scripts\pip install -r requirements.txt

:: 2. 启动图形界面
.venv\Scripts\python snp_gui_pro.py
```

### 打包成 EXE

```bat
build_pro.bat
```

产物为 `dist\SNP重测工具_增强版.exe`：单文件、无控制台窗口、带图标，可直接拷贝到其他 Windows 电脑使用。

> 重新打包前请先删除 `__pycache__` 目录，否则 PyInstaller 可能复用旧字节码导致改动未生效。

图标说明：`app_icon.ico` 内含 16~256 共 9 个尺寸的**原生渲染**图，并在 spec 的 `datas` 中随 EXE 打包。
因此窗口图标（`iconbitmap`）与 EXE 文件图标同源，桌面 / 标题栏 / 任务栏在任何 DPI 下取到的都是对应尺寸，不会放大发虚。
改图标只需改 `make_icon.py` 后重新执行 `python make_icon.py` 再打包；若资源管理器仍显示旧图标，那是系统图标缓存，执行 `ie4uinit.exe -show` 或重启资源管理器即可。

### 现场自检 / 排障

EXE 无控制台窗口，出问题时默认看不到任何报错。为此内置了两条排查通道：

```bat
:: 1) 自检：不开界面，直接跑一次完整分析并写日志（验证内置 7z 与 Excel 依赖，
::    同时按默认对比配置跑一遍 Spec 变更良率对比并核对两张 Spec 工作表）
SNP重测工具_增强版.exe --selftest "D:\数据\某片"

:: 2) 崩溃日志：任何未捕获异常都会追加写入 EXE 同目录的 snp_crash.log
```

### 示例数据与回归自检

```bat
python make_mock_snp.py       :: 生成模拟 SNP（示例数据 / 示例数据_异常）
python 验证_功能回归.py        :: 28 项回归：单文件、压缩包、判定、取值方式、GUI 全链路
python 验证_Spec变更对比.py    :: 34 项验证：Spec 对比核心统计、Excel、校验、失败路径、GUI 全链路
```

> 示例数据全部由程序合成，不含任何真实测试信息。

---

## 项目结构

```
snp_gui_pro.py      图形界面：配置面板、频点清单、片号选择、启动动画、崩溃日志、--selftest
snp_core_pro.py     核心：Touchstone 解析、频点探测、Pass/Fail、Spec 变更对比、Excel 导出
snp_vfs.py          数据接入：单文件 / 文件夹 / 各格式压缩包的统一读取
make_icon.py        图标生成：SNP 波形 + 扳手，逐尺寸渲染多尺寸 ICO
make_mock_snp.py    生成模拟 SNP 样例数据
验证_功能回归.py     28 项功能回归自检
验证_Spec变更对比.py 34 项 Spec 变更良率对比验证（自动生成专用模拟数据）
build_pro.bat       Windows 一键打包脚本
tools/              内置的 7-Zip（LGPL，仅用于读取 7z / rar）
示例数据/           合格片、混良率片、GB18030 文件
示例数据_异常/      损坏文件、缺 die 坐标、双端口文件
```

---

## 使用要点

- **S 参数命名**：`S(输出端口)(输入端口)`，例如 `S31` 表示信号 PORT 1 → PORT 3，支持 `S11` ~ `S88`
- **五端口产品端口定义**：PORT 1 = Band1 TX、PORT 2 = Band1 RX、PORT 3 = Band3 TX、PORT 4 = Band3 RX、PORT 5 = ANT
- **die 坐标**：从源文件名按 `_` 分割的第 3、4 个字段读取，例如 `product_A_12_-3_test.s5p` → die_x=12, die_y=-3
- **频点清单批量维护**：支持从剪贴板批量粘贴（列顺序：名称, 频点MHz, S参数, Spec下限, Spec上限）、CSV 导入导出
- **Spec 变更良率对比**：在「Spec 变更良率对比」页签勾选启用，填写 S 参数、频段起止/步进、极值方式、卡控方向及原/新 Spec；结果写入 Excel 的 `Spec_Compare`（总体+分片号）与 `Spec_Compare_Detail`（逐文件）
- **界面署名**：右下角显示 `Auther：Morris Hou`，改 `snp_gui_pro.py` 的 `AUTHOR` 常量或用环境变量 `SNP_AUTHOR` 覆盖

更详细的说明见 `使用说明_增强版.txt`。

---

## 依赖

| 依赖 | 用途 |
|------|------|
| pandas / openpyxl | Excel 读写 |
| Pillow | 图标生成 |
| py7zr / rarfile | 压缩包读取（7z / rar 兜底方案） |
| pyinstaller | 打包 EXE |
| Tkinter | 图形界面（随官方 Windows Python 附带，无需 pip 安装） |

---

## 许可证与第三方组件

本项目源码以 MIT 许可证发布，详见 `LICENSE`。

`tools/` 目录下包含 [7-Zip](https://www.7-zip.org/) 的 `7z.exe` 与 `7z.dll`（版本 24.08 x64），
用于读取 `.7z` 与 `.rar` 压缩包。7-Zip 采用 GNU LGPL 许可证并附带 unRAR 许可限制，
其许可文件随附于 `tools/7-Zip-LICENSE.txt`。二进制再分发需保留该许可信息。

---

## 免责声明

本工具仅用于生产测试数据统计分析，不修改任何原始 SNP 文件。
使用者需自行确保数据处理符合所在组织的规范与合规要求。
