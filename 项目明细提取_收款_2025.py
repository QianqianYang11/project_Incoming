import pandas as pd

file_path = r"D:\ZPMC\运营管理工作\财务数据\Project Details 2025 Updated-.xlsx"

xls = pd.ExcelFile(file_path, engine="openpyxl")
all_sheets = xls.sheet_names

# ===== 新增过滤规则 =====
exclude_keywords = ["sheet", "old", "(old", "（old", "sum", "汇总", "dlt"]

valid_sheets = [
    s for s in all_sheets
    if not any(k in s.lower() for k in exclude_keywords)
]

print(f"发现 {len(valid_sheets)} 个有效分表（已过滤掉无效分表）")

all_data = []

for sheet in valid_sheets:
    try:
        # === 从第14行开始取 H:J 列 ===
        df = pd.read_excel(file_path, sheet_name=sheet, engine="openpyxl",
                           header=None, skiprows=13, usecols="H:J")

        if df.empty:
            print(f"跳过 {sheet}, 原因: H:J 区域为空")
            continue

        if df.shape[1] < 2:
            print(f"跳过 {sheet}, 原因: H 或 J 列不存在")
            continue

        # H → 日期, J → 金额
        df = df.iloc[:, [0, 2]]  # 第1列=H，第3列=J
        df.columns = ["日期", "金额"]

        df = df.dropna(how="all")
        df["日期"] = pd.to_datetime(df["日期"], errors="coerce")
        df = df.dropna(subset=["日期"])
        df["工号"] = sheet

        df = df[["工号", "日期", "金额"]]
        all_data.append(df)

    except Exception as e:
        print(f"跳过 {sheet}, 错误: {e}")

if all_data:
    final_df = pd.concat(all_data, ignore_index=True)

    # ===== 检查重复工号 =====
    dup_counts = final_df["工号"].value_counts()
    dup_list = dup_counts[dup_counts > 1]
    if not dup_list.empty:
        print("⚠️ 存在重复工号：")
        print(dup_list)
    else:
        print("✅ 无重复工号")

    # ===== 输出结果 =====
    output_file = r"D:\ZPMC\运营管理工作\财务数据\项目明细提取_收款_2025.xlsx"
    with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
        final_df.to_excel(writer, sheet_name="All Data", index=False)

        # 仅保留2025年数据
        df_2025 = final_df[final_df["日期"].dt.year == 2025]
        df_2025.to_excel(writer, sheet_name="2025 Data", index=False)

        # 生成透视表
        if not df_2025.empty:
            df_2025["月份"] = df_2025["日期"].dt.month
            pivot = pd.pivot_table(
                df_2025,
                index="工号",
                columns="月份",
                values="金额",
                aggfunc="sum",
                fill_value=0
            )
            pivot.columns = [f"{m}月" for m in pivot.columns]
            pivot.reset_index(inplace=True)
            pivot.to_excel(writer, sheet_name="2025 月度汇总", index=False)

    print("✅ 提取完成，结果已保存到：", output_file)
else:
    print("⚠️ 没有可用数据，请检查分表格式。")
