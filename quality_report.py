import pandas as pd
from pathlib import Path

# 输入文件：请将质检 Excel 与本脚本放在同一文件夹
INPUT_FILE = "质检数据.xlsx"
OUTPUT_FILE = "品质统计结果.xlsx"
RESULT_COLUMN = "结果"


def main():
    input_path = Path(INPUT_FILE)

    # 检查输入文件是否存在
    if not input_path.exists():
        print(f"未找到输入文件：{INPUT_FILE}")
        print("请将质检 Excel 文件与本脚本放在同一文件夹，并命名为 质检数据.xlsx")
        return

    # 读取 Excel 文件
    try:
        df = pd.read_excel(input_path, engine="openpyxl")
    except Exception as e:
        print(f"读取 Excel 文件失败：{e}")
        return

    # 检查是否存在结果列
    if RESULT_COLUMN not in df.columns:
        print(f"未找到结果列：{RESULT_COLUMN}")
        print(f"当前表格列名：{list(df.columns)}")
        return

    # 统一去除空格并转换为字符串，避免 OK / ok / " OK " 无法匹配
    result_series = df[RESULT_COLUMN].astype(str).str.strip().str.upper()

    total_count = len(df)
    good_count = int((result_series == "OK").sum())
    bad_count = int((result_series == "NG").sum())

    # 避免总数量为 0 时出现除零错误
    pass_rate = good_count / total_count if total_count > 0 else 0

    print(f"总数量：{total_count}")
    print(f"良品：{good_count}")
    print(f"不良品：{bad_count}")
    print(f"合格率：{pass_rate:.2%}")

    # 输出统计报表
    result_df = pd.DataFrame(
        {
            "总数量": [total_count],
            "良品": [good_count],
            "不良品": [bad_count],
            "合格率": [pass_rate],
        }
    )

    try:
        result_df.to_excel(OUTPUT_FILE, index=False, engine="openpyxl")
        print(f"报表生成成功：{OUTPUT_FILE}")
    except Exception as e:
        print(f"导出 Excel 失败：{e}")


if __name__ == "__main__":
    main()
