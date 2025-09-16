import pandas as pd
import numpy as np

# ---------------------------
# 1. 读取数据
# ---------------------------
input_file = "class_timepoint_changes.xlsx"
df = pd.read_excel(input_file)

# 分组标识变量
group_by_columns = ["school_ListR2.x", "stage_ListR2.x", "grade", "class"]

# ---------------------------
# 2. 定义维度及其对应变量
# ---------------------------
dimensions = {
    "青少年情绪问题": ["PHQ1_S", "ABO_S"],
    "青少年行为问题": ["AGR_S", "DB_S"],
    "青少年积极发展结果": ["LS_S", "EA_S", "BA_S"],
    "积极亲子互动": ["MCR_S", "PP_S", "AS_M"],
    "消极亲子互动": ["IDS_S", "PS_S"]
}

# ---------------------------
# 3. 计算各班级在各维度下的整体趋势结论
# ---------------------------
def compute_overall_trend(row, var_list, reverse_vars=None):
    trends = []
    for var in var_list:
        col = var + "_trend"
        val = row.get(col, None)
        if pd.isna(val):
            continue
        if reverse_vars and var in reverse_vars:
            val = "↓" if val == "↑" else ("↑" if val == "↓" else val)
        trends.append(val)
    if not trends:
        return np.nan
    if len(trends) == 2:
        if trends[0] == trends[1]:
            return "整体" + trends[0]
        else:
            return "趋势不一致"
    counts = {"↑": trends.count("↑"), "↓": trends.count("↓")}
    if counts["↑"] > counts["↓"]:
        return "整体↑"
    elif counts["↓"] > counts["↑"]:
        return "整体↓"
    else:
        return "趋势不一致"

for dimension, vars_list in dimensions.items():
    reverse_list = ["EA_S"] if dimension == "青少年积极发展结果" else None
    overall_col = dimension + "_overall"
    df[overall_col] = df.apply(lambda row: compute_overall_trend(row, vars_list, reverse_list), axis=1)

# ---------------------------
# 4. 分sheet版本输出（各维度单独一个sheet）
# ---------------------------
output_file_sheet = "各维度趋势结论_分sheet.xlsx"
with pd.ExcelWriter(output_file_sheet) as writer:
    for dimension, vars_list in dimensions.items():
        overall_col = dimension + "_overall"
        sheet_records = []
        for var in vars_list:
            col = var + "_trend"
            if col in df.columns:
                dist = df[col].value_counts().rename_axis('趋势').reset_index(name='频数')
                title = pd.DataFrame([[f"{var}趋势分布", None]], columns=['趋势', '频数'])
                dist = pd.concat([title, dist], ignore_index=True)
                dist.insert(0, "变量", var)
                sheet_records.append(dist)
        if sheet_records:
            vars_dist_df = pd.concat(sheet_records, ignore_index=True)
        else:
            vars_dist_df = pd.DataFrame()
        
        overall_dist = df[overall_col].value_counts().rename_axis('整体趋势').reset_index(name='频数')
        overall_title = pd.DataFrame([[f"{dimension}整体趋势分布", None]], columns=['整体趋势', '频数'])
        overall_dist = pd.concat([overall_title, overall_dist], ignore_index=True)
        
        # 修正空行的空值数，保证与vars_dist_df列数一致（此处假设vars_dist_df有3列）
        blank = pd.DataFrame([["", "", ""]], columns=vars_dist_df.columns) if not vars_dist_df.empty else pd.DataFrame()
        
        # 写入sheet内容：先写入各变量趋势统计，再空一行后写入整体趋势统计
        startrow = 0
        if not vars_dist_df.empty:
            vars_dist_df.to_excel(writer, sheet_name=dimension, index=False, startrow=startrow)
            startrow += len(vars_dist_df) + 2
            overall_dist.to_excel(writer, sheet_name=dimension, index=False, startrow=startrow)
        else:
            overall_dist.to_excel(writer, sheet_name=dimension, index=False)
            
print(f"分sheet版本已保存到 '{output_file_sheet}'")


# ---------------------------
# 5. 统一汇总版本输出（所有维度合并到一张表）
# ---------------------------
# 对每个维度，统计各变量和整体趋势分布，并添加维度、指标类别信息
records = []
for dimension, vars_list in dimensions.items():
    overall_col = dimension + "_overall"
    # 统计各变量趋势分布
    for var in vars_list:
        col = var + "_trend"
        if col in df.columns:
            dist = df[col].value_counts().rename_axis('趋势').reset_index(name='频数')
            dist['变量'] = var
            dist['指标'] = "变量趋势"
            dist['维度'] = dimension
            records.append(dist)
    # 统计整体趋势结论分布
    overall_dist = df[overall_col].value_counts().rename_axis('趋势').reset_index(name='频数')
    overall_dist['变量'] = "整体"
    overall_dist['指标'] = "整体趋势"
    overall_dist['维度'] = dimension
    records.append(overall_dist)

if records:
    all_records = pd.concat(records, ignore_index=True)
    # 调整列顺序：维度、指标、变量、趋势、频数
    all_records = all_records[['维度', '指标', '变量', '趋势', '频数']]
    output_file_unified = "各维度趋势结论_统一.xlsx"
    all_records.to_excel(output_file_unified, index=False)
    print(f"统一汇总版本已保存到 '{output_file_unified}'")
else:
    print("没有生成任何统计记录。")


# ---------------------------
# 1. 定义班级标识和维度
# ---------------------------
group_by_columns = ["school_ListR2.x", "stage_ListR2.x", "grade", "class"]

# 定义各维度以及对应的变量列表（变量的趋势列名为变量名+"_trend"）
dimensions = {
    "青少年情绪问题": ["PHQ1_S", "ABO_S"],
    "青少年行为问题": ["AGR_S", "DB_S"],
    "青少年积极发展结果": ["LS_S", "EA_S", "BA_S"],
    "积极亲子互动": ["MCR_S", "PP_S", "AS_M"],
    "消极亲子互动": ["IDS_S", "PS_S"]
}

# ---------------------------
# 2. 构造详细结果表的列顺序
# ---------------------------
# 基础列：班级标识
detailed_cols = group_by_columns.copy()

# 对于每个维度，先加入该维度的总体趋势结论列，再加入各变量的 _trend 列
for dimension, var_list in dimensions.items():
    overall_col = dimension + "_overall"  # 例如 "青少年消极发展结果_overall"
    detailed_cols.append(overall_col)
    # 对于“青少年积极发展结果”，EA_S需要反向计分，但这里显示的趋势就是原始计算后的 _trend（反转前或反转后均应一致），因此直接加入即可
    for var in var_list:
        trend_col = var + "_trend"
        detailed_cols.append(trend_col)

# ---------------------------
# 3. 提取详细结果并保存
# ---------------------------
detailed_result = df[detailed_cols].copy()
output_detailed_file = "各班级维度趋势详细结果_含变量趋势.xlsx"
detailed_result.to_excel(output_detailed_file, index=False)
print(f"详细结果（含各变量趋势）已保存到 '{output_detailed_file}'")