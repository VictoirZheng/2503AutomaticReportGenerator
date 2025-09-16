import os
import math
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import seaborn as sns

# ---------------------------
# 基本设置：采用简洁、学术风格
# ---------------------------
sns.set_style("whitegrid")
sns.set_context("talk")  # 可尝试 "paper", "notebook", "poster" 等
sns.set_palette("Set2")
plt.rcParams['font.sans-serif'] = ['Microsoft YaHei']  # 中文字体
plt.rcParams['axes.unicode_minus'] = False            # 负号显示
dpi = 300

# 辅助函数
def format_val(val):
    """将数字近似为整数形式的字符串，否则直接转为字符串"""
    try:
        if isinstance(val, (int, float)):
            return str(int(round(val)))
        else:
            return str(val)
    except:
        return str(val)

def get_class_folder_name(school, stage, grade, class_val):
    """根据分组变量生成班级文件夹名称，均以整数形式显示"""
    return f"School_{format_val(school)}_Stage_{format_val(stage)}_Grade_{format_val(grade)}_Class_{format_val(class_val)}"


# ---------------------------
# 1. 读取数据
# ---------------------------
df_raw = pd.read_excel("MS_paired_NA.xlsx")  # 包含原始数据
df_norm = pd.read_excel("norms.xlsx")        # 包含常模均值

group_by_columns = ["school_ListR2.x", "stage_ListR2.x", "grade", "class"]

# 指定参与绘图的变量（每个变量有三个时间点的数据）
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

# 自动提取公共前缀，如 "PHQ1_S"
base_vars = sorted({var[:-1] for var in variables_to_analyze if var[-1] in ['1','2','3']})

# 创建输出文件夹
output_folder = "results"
if not os.path.exists(output_folder):
    os.makedirs(output_folder)

# 分组
df_grouped = df_raw.dropna(subset=group_by_columns).groupby(group_by_columns)

# 时间点标签与在 x 轴上的位置
time_points = ["T1","T2","T3"]  
x_positions = [0, 1, 2]

# ---------------------------
# 2. 绘制“综合图”：每个班级一张图，包含所有变量的子图
# ---------------------------
total_classes = len(df_grouped)
class_index = 0

for group_keys, group_df in df_grouped:
    class_index += 1
    print(f"[综合图] 正在处理第 {class_index}/{total_classes} 个班级...")
    school, stage, grade, class_val = group_keys
    
    # 查找常模行
    norm_rows = df_norm[df_norm["stage_ListR2.x"] == stage]
    if norm_rows.empty:
        print(f"警告：在常模数据中未找到 stage {stage} 对应记录，跳过该班级。")
        continue
    norm_row = norm_rows.iloc[0]
    
    n_vars = len(base_vars)
    ncols = 3
    nrows = math.ceil(n_vars / ncols)
    fig, axes = plt.subplots(nrows, ncols, figsize=(ncols*5, nrows*4), dpi=dpi)
    axes = axes.flatten() if n_vars > 1 else [axes]
    
    for i, base in enumerate(base_vars):
        ax = axes[i]
        
        # 1) 将 T1/T2/T3 数据整合成长格式 data_plot
        data_list = []
        for idx_tp, tp in enumerate(time_points):
            col_name = base + str(idx_tp+1)  # e.g. "PHQ1_S1"
            if col_name in group_df.columns:
                vals = group_df[col_name].dropna().values
                if len(vals) > 0:
                    data_list.append(pd.DataFrame({
                        "Time": [tp]*len(vals),
                        "Value": vals
                    }))
        if len(data_list) == 0:
            # 该变量在当前班级没有任何数据
            continue
        data_plot = pd.concat(data_list, ignore_index=True)
        
        # 2) 提琴图 + 散点（不显示内部四分位数）
        sns.violinplot(
            x="Time", y="Value", data=data_plot, ax=ax,
            order=time_points, color="skyblue",
            cut=0, inner=None
        )
        sns.stripplot(
            x="Time", y="Value", data=data_plot, ax=ax,
            order=time_points, color="gray", alpha=0.6, jitter=True, size=2
        )
        
        # 3) 计算本班级该变量每个时间点的均值和标准差，并用误差条绘制
        group_stats = data_plot.groupby("Time")["Value"].agg(["mean","std"])
        # 按 T1/T2/T3 顺序取值
        means = []
        stds = []
        for tp in time_points:
            if tp in group_stats.index:
                means.append(group_stats.loc[tp, "mean"])
                stds.append(group_stats.loc[tp, "std"])
            else:
                means.append(np.nan)
                stds.append(np.nan)
        ax.errorbar(
            x_positions, means, yerr=stds,
            fmt='o', color="black", capsize=4, elinewidth=2, capthick=2,
            label="班级均值 ±1SD"
        )
        
        # 4) 绘制常模均值折线
        norm_vals = []
        for idx_tp, tp in enumerate(time_points):
            norm_col = f"{base}{idx_tp+1}_mean"  # e.g. "PHQ1_S1_mean"
            if norm_col in norm_row.index:
                norm_vals.append(norm_row[norm_col])
            else:
                norm_vals.append(np.nan)
        ax.plot(x_positions, norm_vals, marker='o', color="tomato", linewidth=2, label="常模均值")
        
        ax.set_title(base, fontsize=12)
        ax.set_xticks(x_positions)
        ax.set_xticklabels(time_points, fontsize=10)
        ax.legend(fontsize=9)
        
        # 5) 自适应 y 轴范围
        y_min_auto, y_max_auto = ax.get_ylim()
        line_min = np.nanmin(norm_vals)
        line_max = np.nanmax(norm_vals)
        data_min = data_plot["Value"].min()
        data_max = data_plot["Value"].max()
        
        y_min = min(y_min_auto, data_min, line_min)
        y_max = max(y_max_auto, data_max, line_max)
        margin = (y_max - y_min) * 0.1 if (y_max - y_min) > 0 else 1
        ax.set_ylim(y_min - margin, y_max + margin)
    
    # 如果子图比变量多，删除空白
    for j in range(i+1, len(axes)):
        fig.delaxes(axes[j])
    
    title_str = f"学校: {format_val(school)}  阶段: {format_val(stage)}  年级: {format_val(grade)}  班级: {format_val(class_val)}"
    fig.suptitle(title_str, fontsize=16)
    fig.tight_layout(rect=[0, 0, 1, 0.93])
    
    file_name = f"{get_class_folder_name(school, stage, grade, class_val)}_综合图.png"
    save_path = os.path.join(output_folder, file_name)
    print("保存综合图路径：", save_path)
    fig.savefig(save_path)
    plt.close(fig)

# ---------------------------
# 3. 绘制“单变量图”：每个班级建立子文件夹，每个变量一张图
# ---------------------------
class_index = 0
for group_keys, group_df in df_grouped:
    class_index += 1
    print(f"[单变量图] 正在处理第 {class_index}/{total_classes} 个班级...")
    school, stage, grade, class_val = group_keys
    
    class_folder = os.path.join(output_folder, get_class_folder_name(school, stage, grade, class_val))
    if not os.path.exists(class_folder):
        os.makedirs(class_folder)
    
    norm_rows = df_norm[df_norm["stage_ListR2.x"] == stage]
    if norm_rows.empty:
        print(f"警告：在常模数据中未找到 stage {stage} 对应记录，跳过该班级。")
        continue
    norm_row = norm_rows.iloc[0]
    
    for base in base_vars:
        # 1) 构造长格式
        data_list = []
        for idx_tp, tp in enumerate(time_points):
            col_name = base + str(idx_tp+1)
            if col_name in group_df.columns:
                vals = group_df[col_name].dropna().values
                if len(vals) > 0:
                    data_list.append(pd.DataFrame({"Time": [tp]*len(vals), "Value": vals}))
        if len(data_list) == 0:
            continue
        data_plot = pd.concat(data_list, ignore_index=True)
        
        fig, ax = plt.subplots(figsize=(5,4), dpi=dpi)
        
        # 提琴图 + 散点
        sns.violinplot(
            x="Time", y="Value", data=data_plot, ax=ax,
            order=time_points, color="skyblue", cut=0, inner=None
        )
        sns.stripplot(
            x="Time", y="Value", data=data_plot, ax=ax,
            order=time_points, color="gray", alpha=0.6, jitter=True, size=2
        )
        
        # 计算均值和标准差并绘制误差条
        group_stats = data_plot.groupby("Time")["Value"].agg(["mean","std"])
        means = []
        stds = []
        for tp in time_points:
            if tp in group_stats.index:
                means.append(group_stats.loc[tp, "mean"])
                stds.append(group_stats.loc[tp, "std"])
            else:
                means.append(np.nan)
                stds.append(np.nan)
        ax.errorbar(
            x_positions, means, yerr=stds,
            fmt='o', color="black", capsize=4, elinewidth=2, capthick=2,
            label="班级均值 ±1SD"
        )
        
        # 常模均值
        norm_vals = []
        for idx_tp, tp in enumerate(time_points):
            norm_col = f"{base}{idx_tp+1}_mean"
            if norm_col in norm_row.index:
                norm_vals.append(norm_row[norm_col])
            else:
                norm_vals.append(np.nan)
        ax.plot(x_positions, norm_vals, marker='o', color="tomato", linewidth=2, label="常模均值")
        
        ax.set_title(base, fontsize=12)
        ax.set_xticks(x_positions)
        ax.set_xticklabels(time_points, fontsize=10)
        ax.legend(fontsize=9)
        
        # 自适应 y 轴范围
        y_min_auto, y_max_auto = ax.get_ylim()
        line_min = np.nanmin(norm_vals)
        line_max = np.nanmax(norm_vals)
        data_min = data_plot["Value"].min()
        data_max = data_plot["Value"].max()
        
        y_min = min(y_min_auto, data_min, line_min)
        y_max = max(y_max_auto, data_max, line_max)
        margin = (y_max - y_min) * 0.1 if (y_max - y_min) > 0 else 1
        ax.set_ylim(y_min - margin, y_max + margin)
        
        title_str = f"学校: {format_val(school)}  阶段: {format_val(stage)}  年级: {format_val(grade)}  班级: {format_val(class_val)}"
        fig.suptitle(title_str, fontsize=14)
        fig.tight_layout(rect=[0, 0, 1, 0.92])
        
        file_name = f"{base}.png"
        save_path = os.path.join(class_folder, file_name)
        print("保存单变量图路径：", save_path)
        fig.savefig(save_path)
        plt.close(fig)

print("所有图表已保存到文件夹：", output_folder)
