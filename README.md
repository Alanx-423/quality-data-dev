# quality-data-dev

Python + pandas 处理 Excel/WPS 质检数据，自动统计良品数、不良数和合格率，并导出统计结果。

## 项目背景

在品质检验工作中，质检数据通常保存在 Excel 或 WPS 表格中。人工逐行统计良品、不良品和合格率容易出错，也不便于重复处理。

本项目使用 Python 和 pandas 读取质检表格，根据结果列自动完成统计，并将结果导出为 Excel 文件，适合用于日常质检数据汇总和品质分析。

## 功能说明

- 读取 Excel/WPS 格式的质检数据文件
- 自动识别结果列中的 OK / NG 数据
- 统计总数量、良品数、不良数和合格率
- 将统计结果导出为新的 Excel 文件
- 支持重复运行，适合批量处理同类质检表格

## 环境要求

- Python 3.8 及以上版本
- pandas
- openpyxl

安装依赖：

```bash
pip install pandas openpyxl
