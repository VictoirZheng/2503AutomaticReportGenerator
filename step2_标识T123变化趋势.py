import pandas as pd
import numpy as np

# ---------------------------
# 1. 读取数据
# ---------------------------
# 假设 MS_paired_NA.xlsx 已经由预处理代码生成，
# 且文件中包含分组变量以及每个变量的三个时间点数据（列名规则：<变量前缀> + "1"/"2"/"3"）
df = pd.read_excel("MS_paired_NA.xlsx")

# 按班级分组的分组变量
group_by_columns = ["school_ListR2.x", "stage_ListR2.x", "grade", "class"]

# 指定参与数据分析的变量（每个变量有三个时间点，列名规则为 <前缀> + '1'/'2'/'3'）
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

# ---------------------------
# 2. 分组计算各时间点的均值和有效样本数
# ---------------------------
# 计算每个班级内各时间点的均值
group_means = df.groupby(group_by_columns)[variables_to_analyze].mean().reset_index()
# 同时计算各时间点的非空样本数
group_counts = df.groupby(group_by_columns)[variables_to_analyze].count().reset_index()

# ---------------------------
# 3. 针对每个变量（公共前缀）计算趋势、d_curve及有效样本数
# ---------------------------
# 提取所有变量的公共前缀（假设每个变量末尾为 '1', '2', '3'）
prefixes = sorted({var[:-1] for var in variables_to_analyze if var[-1] in ['1', '2', '3']})

# 设置容忍因子（例如0.5，表示只认为偏离超过总体标准差一半的才算显著）
tolerance_factor = 1

for prefix in prefixes:
    t1 = prefix + "1"
    t2 = prefix + "2"
    t3 = prefix + "3"
    
    if all(col in group_means.columns for col in [t1, t2, t3]):
        # 计算 T2 与 (T1+T3)/2 的偏离值：d_curve
        group_means[f"{prefix}_d_curve"] = group_means[t2] - (group_means[t1] + group_means[t3]) / 2
        
        # 计算趋势：比较 T3 与 T1 的均值，T3 > T1 为 "↑"，T3 < T1 为 "↓"，否则为 "="
        group_means[f"{prefix}_trend"] = group_means.apply(
            lambda row: "↑" if row[t3] > row[t1] else ("↓" if row[t3] < row[t1] else "="),
            axis=1
        )
        
        # 计算有效样本数：取 T1、T2、T3 三个时间点中非空样本数的最小值
        group_counts[f"{prefix}_n_eff"] = group_counts[[t1, t2, t3]].min(axis=1)
        
        # 计算该变量所有班级 d_curve 的总体标准差
        overall_dcurve_std = group_means[f"{prefix}_d_curve"].std()
        tolerance = tolerance_factor * overall_dcurve_std
        
        # 根据 d_curve 判断 T2 的形态：允许一定波动
        # 如果 d_curve > tolerance 则为“凸出”，如果 d_curve < -tolerance 则为“凹陷”，否则为“平滑”
        def label_deviation(val):
            if val > tolerance:
                return "凸出"
            elif val < -tolerance:
                return "凹陷"
            else:
                return "平滑"
        
        group_means[f"{prefix}_deviation"] = group_means[f"{prefix}_d_curve"].apply(label_deviation)
    else:
        print(f"警告：变量 {prefix} 对应的三个时间点数据缺失，跳过该变量。")

# ---------------------------
# 4. 合并有效样本数信息
# ---------------------------
n_eff_cols = [f"{prefix}_n_eff" for prefix in prefixes if f"{prefix}_n_eff" in group_counts.columns]
group_counts_subset = group_counts[group_by_columns + n_eff_cols]
result = pd.merge(group_means, group_counts_subset, on=group_by_columns, how="left")

# ---------------------------
# 5. 保存结果到 Excel 文件
# ---------------------------
output_file = "class_timepoint_changes.xlsx"
result.to_excel(output_file, index=False)
print(f"班级内时间点变化计算完成，结果已保存到 {output_file}")



# 假设 group_means 和 prefixes 已经根据之前的步骤计算完成
# group_means 包含各个班级的趋势和形态数据，prefixes 为各个变量的公共前缀列表

# ---------------------------
# 方案1：分sheet版本
# ---------------------------
output_file_sheet = "趋势与形态分布_分sheet.xlsx"
with pd.ExcelWriter(output_file_sheet) as writer:
    for prefix in prefixes:
        sheet_name = prefix  # 每个变量对应一个 sheet
        trend_col = f"{prefix}_trend"
        deviation_col = f"{prefix}_deviation"
        # 检查这两个列是否存在
        if trend_col in group_means.columns and deviation_col in group_means.columns:
            # 计算趋势分布
            trend_dist = group_means[trend_col].value_counts().rename_axis('取值').reset_index(name='频数')
            # 加入标题行
            trend_title = pd.DataFrame([[f"{prefix} Trend 分布", None]], columns=['取值', '频数'])
            
            # 计算形态分布
            deviation_dist = group_means[deviation_col].value_counts().rename_axis('取值').reset_index(name='频数')
            deviation_title = pd.DataFrame([[f"{prefix} Deviation 分布", None]], columns=['取值', '频数'])
            
            # 将趋势和形态两部分合并（中间留空一行）
            combined_df = pd.concat(
                [trend_title, trend_dist, pd.DataFrame([["", ""]], columns=['取值', '频数']),
                 deviation_title, deviation_dist],
                ignore_index=True
            )
            # 写入当前 sheet
            combined_df.to_excel(writer, sheet_name=sheet_name, index=False)
        else:
            print(f"警告：变量 {prefix} 缺少 _trend 或 _deviation 列，跳过。")
print(f"分sheet版本的趋势与形态分布统计已保存到 '{output_file_sheet}'")

# ---------------------------
# 方案2：统一汇总版本
# ---------------------------
# 用于保存所有变量统计信息的列表，每条记录包含变量、指标类型、取值及频数
records = []

for prefix in prefixes:
    trend_col = f"{prefix}_trend"
    deviation_col = f"{prefix}_deviation"
    if trend_col in group_means.columns:
        trend_dist = group_means[trend_col].value_counts().rename_axis('取值').reset_index(name='频数')
        # 为每一行增加变量和指标类型信息
        trend_dist['变量'] = prefix
        trend_dist['指标'] = 'Trend'
        records.append(trend_dist)
    else:
        print(f"警告：变量 {prefix} 缺少 {trend_col} 列，Trend统计跳过。")
        
    if deviation_col in group_means.columns:
        deviation_dist = group_means[deviation_col].value_counts().rename_axis('取值').reset_index(name='频数')
        deviation_dist['变量'] = prefix
        deviation_dist['指标'] = 'Deviation'
        records.append(deviation_dist)
    else:
        print(f"警告：变量 {prefix} 缺少 {deviation_col} 列，Deviation统计跳过。")

# 合并所有记录到一个 DataFrame 中，并调整列顺序
if records:
    all_stats = pd.concat(records, ignore_index=True)
    all_stats = all_stats[['变量', '指标', '取值', '频数']]
    output_file_combined = "趋势与形态分布_统一.xlsx"
    all_stats.to_excel(output_file_combined, index=False)
    print(f"统一汇总版本的趋势与形态分布统计已保存到 '{output_file_combined}'")
else:
    print("没有可用的统计数据进行统一汇总。")