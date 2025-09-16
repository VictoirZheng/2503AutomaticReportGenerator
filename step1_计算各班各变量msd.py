import pandas as pd
import numpy as np

# -------------------------------
# 第一步：读取原始文件，替换缺失值，并只保留后续分析需要的列
# -------------------------------
file_path = "MS_paired.xlsx"  # 修改为你的文件路径
df = pd.read_excel(file_path)

# 将 -999 替换为 NaN（Excel 中的空值）
df.replace(-999, np.nan, inplace=True)

# 定义后续分析中使用的分组变量和分析变量
# 这里涉及两种分组方案，但分组变量的并集为：
group_by_columns_class = ["school_ListR2.x", "stage_ListR2.x", "grade", "class"]
group_by_columns_norms = ["stage_ListR2.x"]
# 取两者并集（保持顺序）
group_union = []
for col in group_by_columns_class + group_by_columns_norms:
    if col not in group_union:
        group_union.append(col)

# 定义所有分析变量（注意此处列表与后续代码中使用的一致）
variables_to_analyze = [
    "PHQ1_S1", "PHQ1_S2", "PHQ1_S3",
    "DEP_S1", "DEP_S2", "DEP_S3",
    "ANX_S1", "ANX_S2", "ANX_S3",
    "ABO_S1", "ABO_S2", "ABO_S3",
    "EXH_S1", "EXH_S2", "EXH_S3",
    "CYN_S1", "CYN_S2", "CYN_S3",
    "INAD_S1", "INAD_S2", "INAD_S3",
    "AGR_S1", "AGR_S2", "AGR_S3",
    "BehPhy_S1", "BehPhy_S2", "BehPhy_S3",
    "BehVerb_S1", "BehVerb_S2", "BehVerb_S3",
    "EmoAnger_S1", "EmoAnger_S2", "EmoAnger_S3",
    "CogHos_S1", "CogHos_S2", "CogHos_S3",
    "DB_S1", "DB_S2", "DB_S3",
    "BA_S1", "BA_S2", "BA_S3",
    "EA_S1", "EA_S2", "EA_S3",
    "LS_S1", "LS_S2", "LS_S3",
    "MCR_S1", "MCR_S2", "MCR_S3",
    "PP_S1", "PP_S2", "PP_S3",
    "IDS_S1", "IDS_S2", "IDS_S3",
    "PS_S1", "PS_S2", "PS_S3",
    "EE_S1", "EE_S2", "EE_S3",
    "EFR_S1", "EFR_S2", "EFR_S3",
    "PFR_S1", "PFR_S2", "PFR_S3",
    "MIN_S1", "MIN_S2", "MIN_S3",
    "DT_S1", "DT_S2", "DT_S3",
    "DR_S1", "DR_S2", "DR_S3",
    "PR_S1", "PR_S2", "PR_S3",
    "LS_M1", "LS_M2", "LS_M3",
    "PHQ_M1", "PHQ_M2", "PHQ_M3",
    "DEP_M1", "DEP_M2", "DEP_M3",
    "ANX_M1", "ANX_M2", "ANX_M3",
    "PBO_M1", "PBO_M2", "PBO_M3",
    "EX_M1", "EX_M2", "EX_M3",
    "CO_M1", "CO_M2", "CO_M3",
    "FU_M1", "FU_M2", "FU_M3",
    "ED_M1", "ED_M2", "ED_M3",
    "MCR_M1", "MCR_M2", "MCR_M3",
    "AS_M1", "AS_M2", "AS_M3",
    "IMP_M1", "IMP_M2", "IMP_M3",
    "IFA_M1", "IFA_M2", "IFA_M3",
    "CA_M1", "CA_M2", "CA_M3",
    "SRP_M1", "SRP_M2", "SRP_M3",
    "EAC_M1", "EAC_M2", "EAC_M3",
]

# 构造需要保留的列：额外加上 "name" 变量
cols_to_keep = ["name"] + group_union + variables_to_analyze
# 如果原数据中不存在某些列，则取交集
cols_to_keep = [col for col in cols_to_keep if col in df.columns]

# 只保留这些列
df_filtered = df[cols_to_keep]

# 保存为新的 Excel 文件
df_filtered.to_excel("MS_paired_NA.xlsx", index=False)
print("文件处理完成，已保存为 MS_paired_NA.xlsx")

# -------------------------------
# 第二步：按不同分组计算统计量（均值、标准差、有效数，即 count），并保存结果
# -------------------------------

# 方案一：按照班级分组（group_by_columns_class）
group_by_columns = group_by_columns_class.copy()  # ["school_ListR2.x", "stage_ListR2.x", "grade", "class"]
# 删除分组变量中为空的行
df_group = df_filtered.dropna(subset=group_by_columns)
result = df_group.groupby(group_by_columns)[variables_to_analyze].agg(['mean', 'std', 'count']).reset_index()

# 调整列名格式：将多级列索引展平成单层
result.columns = ['_'.join(col).strip('_') if isinstance(col, tuple) else col for col in result.columns]

output_file_path = "class_msd.xlsx"  # 保存路径
result.to_excel(output_file_path, index=False)
print(f"处理完成，分组统计结果已保存到 {output_file_path}")

# 方案二：按照阶段分组（group_by_columns_norms）
group_by_columns = group_by_columns_norms.copy()  # ["stage_ListR2.x"]
df_group = df_filtered.dropna(subset=group_by_columns)
result = df_group.groupby(group_by_columns)[variables_to_analyze].agg(['mean', 'std', 'count']).reset_index()
result.columns = ['_'.join(col).strip('_') if isinstance(col, tuple) else col for col in result.columns]

output_file_path = "norms.xlsx"  # 保存路径
result.to_excel(output_file_path, index=False)
print(f"处理完成，常模结果已保存到 {output_file_path}")
