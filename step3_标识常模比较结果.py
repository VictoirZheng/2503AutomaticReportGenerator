import pandas as pd

# === 1. 读取数据 ===
detailed_data_path = "class_msd.xlsx"  # 详细数据文件路径
norm_data_path = "norms.xlsx"           # 常模数据文件路径

detailed_data = pd.read_excel(detailed_data_path)
norm_data = pd.read_excel(norm_data_path)

# === 2. 数据预处理 ===
# 以指定标识符作为每一行的唯一识别符
identifier_cols = ["school_ListR2.x", "stage_ListR2.x", "grade", "class"]
detailed_data = detailed_data.dropna(subset=identifier_cols)

# === 3. 常模数据列重命名 ===
# 为了避免合并时产生 _x/_y 后缀，将常模数据中除关键字外的所有列重命名，加上 "_norm" 后缀
key = "stage_ListR2.x"
norm_data_renamed = norm_data.copy()
for col in norm_data_renamed.columns:
    if col != key:
        norm_data_renamed.rename(columns={col: col + "_norm"}, inplace=True)

# === 4. 合并数据 ===
# 按照 "stage_ListR2.x" 进行合并，常模数据中的列已经重命名，不会与详细数据冲突
merged_data = pd.merge(detailed_data, norm_data_renamed, on=key, how="left")

# === 5. 比较并生成标记和结论 ===
# 待分析变量列表（详细数据中对应的列命名为：变量名 + 时点数字 + "_mean"）
variables_to_analyze = [
    "PHQ1_S", "DEP_S", "ANX_S", "ABO_S", "EXH_S", "CYN_S", "INAD_S", "AGR_S",
    "BehPhy_S", "BehVerb_S", "EmoAnger_S", "CogHos_S", "DB_S", "BA_S", "EA_S",
    "LS_S", "MCR_S", "PP_S", "IDS_S", "PS_S", "EE_S", "EFR_S", "PFR_S", "MIN_S",
    "DT_S", "DR_S", "PR_S", "LS_M", "PHQ_M", "DEP_M", "ANX_M", "PBO_M", "EX_M",
    "CO_M", "FU_M", "ED_M", "MCR_M", "AS_M", "IMP_M", "IFA_M", "CA_M", "SRP_M", "EAC_M"
]

# 对于每个变量及其 3 个时点，比较详细数据和常模数据的均值
for var in variables_to_analyze:
    for tp in [1, 2, 3]:
        # 构造详细数据中的列名和常模数据中的列名
        detailed_col = f"{var}{tp}_mean"
        norm_col = f"{var}{tp}_mean_norm"  # 注意常模数据重命名后多了 _norm 后缀
        mark_col = f"{var}{tp}_标记"
        
        # 检查合并后的数据中是否存在所需的列
        if detailed_col not in merged_data.columns:
            print(f"警告: 合并数据中未找到详细数据列 {detailed_col} ，跳过该时点。")
            continue
        if norm_col not in merged_data.columns:
            print(f"警告: 合并数据中未找到常模数据列 {norm_col} ，跳过该时点。")
            continue
        
        # 比较详细数据的均值和常模数据的均值，生成标记列
        merged_data[mark_col] = merged_data.apply(
            lambda row: '+' if row[detailed_col] >= row[norm_col] else '-', axis=1
        )
    
    # 将三个时点的标记拼接成该变量的最终结论
    mark_cols = [f"{var}{tp}_标记" for tp in [1, 2, 3] if f"{var}{tp}_标记" in merged_data.columns]
    if mark_cols:
        merged_data[f"{var}_结论"] = merged_data[mark_cols].apply(''.join, axis=1)

# === 6. 汇总结果并保存 ===
# 选取标识符和所有标记、结论列构成最终结果
result_cols = identifier_cols + [col for col in merged_data.columns if col.endswith('_标记') or col.endswith('_结论')]
result = merged_data[result_cols].drop_duplicates(subset=identifier_cols)

output_file = "常模比较分析结果.xlsx"
result.to_excel(output_file, index=False)
print(f"分析完成，结果已保存到 '{output_file}'")

# === 7. 各变量“_结论”分布统计 ===
# 找出所有以 '_结论' 结尾的列名
conclusion_cols = [col for col in merged_data.columns if col.endswith('_结论')]

# 用来保存分布统计结果的字典，键为变量名，值为对应的频数 DataFrame
distribution_dict = {}

for col in conclusion_cols:
    # 统计每个结论值的频数
    distribution = merged_data[col].value_counts().reset_index()
    distribution.columns = [col, '频数']
    distribution_dict[col] = distribution

# 如果需要，将所有统计结果保存到一个 Excel 文件中的不同 sheet 中
output_distribution_file = "结论分布统计.xlsx"
with pd.ExcelWriter(output_distribution_file) as writer:
    for col, dist_df in distribution_dict.items():
        dist_df.to_excel(writer, sheet_name=col, index=False)

print(f"各变量结论分布统计完成，结果已保存到 '{output_distribution_file}'")



# 用一个列表存储每个变量的分布统计结果
conclusion_list = []

for col in conclusion_cols:
    # 利用 rename_axis 将索引命名为 "结论值"，并重置索引，将频数列命名为 "频数"
    distribution = merged_data[col].value_counts().rename_axis('结论值').reset_index(name='频数')
    # 增加一列标识变量名称，去掉后缀 '_结论'
    distribution['变量'] = col.replace('_结论', '')
    # 调整列顺序
    distribution = distribution[['变量', '结论值', '频数']]
    conclusion_list.append(distribution)

# 合并所有变量的分布统计结果到一个 DataFrame 中
all_conclusions = pd.concat(conclusion_list, ignore_index=True)

# 保存到一个 Excel 文件的单一表单中
output_distribution_file = "结论分布统计_统一.xlsx"
all_conclusions.to_excel(output_distribution_file, index=False)
print(f"统一的结论分布统计已保存到 '{output_distribution_file}'")
