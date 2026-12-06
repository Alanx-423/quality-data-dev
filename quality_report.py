import pandas as pd

# 读取WPS/Excel质检表格，表格里要有一列叫【结果】，内容是OK/NG
df = pd.read_excel("质检数据.xlsx")

total = len(df)
good = len(df[df["结果"] == "OK"])
bad = len(df[df["结果"] == "NG"])
pass_rate = good / total

print("总数量：", total)
print("良品：", good)
print("不良品：", bad)
print(f"合格率：{pass_rate:.2%}")

# 输出统计报表
result = pd.DataFrame({
    "总数量":[total],
    "良品":[good],
    "不良品":[bad],
    "合格率":[pass_rate]
})
result.to_excel("品质统计结果.xlsx", index=False)
print("✅ 报表生成成功：品质统计结果.xlsx")