# ZeroOneAnalysisTool — 气缸锁止响应时间分析工具

读取文件夹内的 CSV 时序数据，检测气缸锁止指令信号的 0→1 上升沿，并索引该时刻之后最近的传感器信号 0→1 上升沿，计算两者时间差（单位：ms），最终导出 Excel 报告。

时间戳单位：纳秒（ns）；响应间隔单位：毫秒（ms）。

## 功能

- 支持 1~3 组“指令列 → 传感器列”对应关系，可只勾选并分析其中任意 1 组或 2 组；
- 未勾选的组自动跳过，勾选但只填了一半的组会给出明确提示；
- 支持纯数字和科学计数法两种时间戳格式，使用 `Decimal` 避免精度丢失；
- 输出 Excel 包含三张表：配置、响应间隔明细、统计汇总（次数/平均/最大/最小）；
- 异常记录（缺少列、无跳变、无后续传感器上升沿等）标红显示；
- 附带可复现的测试数据与自动验证脚本。

## 环境要求

- Python 3.9+（需包含 tkinter）
- 依赖见 `requirements.txt`

```bash
pip install -r requirements.txt
```

## 使用方法

```bash
python main.py
```

1. 选择包含 CSV 文件的文件夹并点击“扫描CSV”；
2. 在“配置指令-传感器对应关系”中勾选需要分析的气缸（默认只勾选气缸1），并选择指令列和传感器列；
3. 点击“开始计算并导出Excel”，结果保存在数据文件夹下。

## CSV 数据格式

第一列为时间戳，其余列至少包含所选指令列与传感器列，例如：

```csv
timestamp,LIR RS_LS_VAL_LOK_SWAP1_STATUS,LIR RS_LS_RH_LOK_SWAP1_REACH
5000000000,0,0
5100000000,1,0
5108500000,1,1
```

## 测试

```bash
# 生成 test_data/ 下的测试 CSV，并验证 1/2/3 组关系对的分析结果
python tests/verify_optional_mappings.py
```

测试覆盖：仅分析单组、任选两组、三组全选、缺列、科学计数法时间戳、统计汇总及 Excel 配置页内容。

## 项目结构

```
main.py                             主程序（核心计算 + tkinter 界面）
tests/verify_optional_mappings.py   测试数据生成与结果验证脚本
test_data/                          自动生成的测试 CSV 及说明
requirements.txt
```