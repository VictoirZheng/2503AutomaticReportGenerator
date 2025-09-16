setwd("C:\\Users\\17002\\Desktop\\2503_keman_reports")
setwd("D:\\BaiduSyncdisk\\2503_keman_reports")

# 加载必要的包
library(readxl)      # 读取 Excel 文件
library(dplyr)       # 数据处理
library(tidyr)       # 数据整形
library(ggplot2)     # 绘图
library(gridExtra)   # 多图排列
library(stringr)     # 字符串处理
library(purrr)       # 用于迭代操作
library(grid)        # textGrob 等函数所在包

# ---------------------------
# 基本设置：采用简洁、学术风格
# ---------------------------
# 注意：如果 "Microsoft YaHei" 字体在你的系统中不存在，建议改为其它存在的字体，如 "Arial"
theme_set(
  theme_minimal(base_size = 14) +
    theme(
      panel.grid.major = element_line(color = "grey90"),
      panel.grid.minor = element_blank(),
      plot.title = element_text(hjust = 0.5, face = "bold"),
      text = element_text(family = "Microsoft YaHei")  # 请确保此字体已安装，或改为系统已有字体
    )
)

# 辅助函数：将数字近似为整数形式的字符串，否则直接转为字符串
format_val <- function(val) {
  if (is.numeric(val)) {
    return(as.character(round(val)))
  } else {
    return(as.character(val))
  }
}

# 根据分组变量生成班级文件夹名称（所有变量均以整数形式显示）
get_class_folder_name <- function(school, stage, grade, class_val) {
  sprintf("School_%s_Stage_%s_Grade_%s_Class_%s",
          format_val(school), format_val(stage),
          format_val(grade), format_val(class_val))
}

# ---------------------------
# 1. 读取数据
# ---------------------------
df_raw <- read_excel("MS_paired_NA.xlsx")  # 原始数据
df_norm <- read_excel("norms.xlsx")          # 常模均值数据

# 指定分组的变量
group_by_columns <- c("school_ListR2.x", "stage_ListR2.x", "grade", "class")

# 指定需要绘图的变量（每个变量有三个时间点的数据）
variables_to_analyze <- c(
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
  "EAC_M1", "EAC_M2", "EAC_M3"
)

# 自动提取公共前缀，例如 "PHQ1_S"
base_vars <- sort(unique(str_sub(variables_to_analyze, 1, -2)))

# 创建输出文件夹
output_folder <- "results"
if (!dir.exists(output_folder)) {
  dir.create(output_folder)
}

# 分组（确保去除分组变量中缺失值）
df_grouped <- df_raw %>%
  filter(!if_any(all_of(group_by_columns), is.na)) %>%
  group_by(across(all_of(group_by_columns))) %>%
  group_split()

# 时间点标签及对应在 x 轴上的位置
time_points <- c("T1", "T2", "T3")
x_positions <- c(0, 1, 2)

# ---------------------------
# 2. 绘制“综合图”：每个班级一张图，包含所有变量的子图
# ---------------------------
total_classes <- length(df_grouped)
class_index <- 0

for (group_df in df_grouped) {
  class_index <- class_index + 1
  # 提取分组变量值
  school <- unique(group_df$school_ListR2.x)
  stage  <- unique(group_df$stage_ListR2.x)
  grade  <- unique(group_df$grade)
  class_val <- unique(group_df$class)
  
  message(sprintf("[综合图] 正在处理第 %d/%d 个班级...", class_index, total_classes))
  
  # 查找常模行（按 stage 匹配）
  norm_rows <- df_norm %>% filter(`stage_ListR2.x` == stage)
  if (nrow(norm_rows) == 0) {
    message(sprintf("警告：在常模数据中未找到 stage %s 对应记录，跳过该班级。", stage))
    next
  }
  norm_row <- norm_rows[1, ]
  
  # 为每个 base 变量生成图形列表
  plot_list <- list()
  for (base in base_vars) {
    # 构造长格式数据：遍历每个时间点
    data_list <- lapply(1:3, function(idx) {
      col_name <- paste0(base, idx)
      if (col_name %in% names(group_df)) {
        vals <- group_df[[col_name]]
        vals <- vals[!is.na(vals)]
        if (length(vals) > 0) {
          data.frame(Time = time_points[idx], Value = vals)
        } else {
          NULL
        }
      } else {
        NULL
      }
    })
    data_list <- do.call(rbind, data_list)
    if (is.null(data_list) || nrow(data_list) == 0) {
      next
    }
    # 将 Time 设为因子，保证顺序
    data_list$Time <- factor(data_list$Time, levels = time_points)
    
    # 计算班级每个时间点的均值和标准差
    stats <- data_list %>%
      group_by(Time) %>%
      summarise(mean_val = mean(Value, na.rm = TRUE),
                sd_val = sd(Value, na.rm = TRUE),
                .groups = "drop")
    # 提取 norm 均值（列名形如 "PHQ1_S1_mean"）
    norm_vals <- sapply(1:3, function(idx) {
      norm_col <- paste0(base, idx, "_mean")
      if (norm_col %in% names(norm_row)) {
        as.numeric(norm_row[[norm_col]])
      } else {
        NA
      }
    })
    norm_df <- data.frame(Time = factor(time_points, levels = time_points),
                          Norm = norm_vals)
    
    # 制作图形：先绘制提琴图和散点，再添加误差条和常模均值折线
    p <- ggplot(data_list, aes(x = Time, y = Value)) +
      geom_violin(fill = "#7da4da", color = NA, trim = TRUE, adjust = 1, width = 0.8) +
      geom_jitter(width = 0.15, size = 1.5, color = "gray50", alpha = 0.6) +
      geom_errorbar(
        data = stats,
        inherit.aes = FALSE,
        aes(x = Time, ymin = mean_val - sd_val, ymax = mean_val + sd_val),
        width = 0.1, color = "black", size = 1
      ) +
      geom_point(
        data = stats,
        inherit.aes = FALSE,
        aes(x = Time, y = mean_val),
        color = "black", size = 3
      ) +
      geom_line(
        data = norm_df,
        inherit.aes = FALSE,
        aes(x = Time, y = Norm, group = 1),
        color = "tomato", size = 1.2
      ) +
      geom_point(
        data = norm_df,
        inherit.aes = FALSE,
        aes(x = Time, y = Norm),
        color = "tomato", size = 3
      ) +
      labs(title = base, y = "量表分数", x = "测量次数") +
      theme(plot.title = element_text(size = 12))
    
    # 自适应 y 轴范围
    all_y <- c(data_list$Value, norm_vals, stats$mean_val)
    margin <- (max(all_y, na.rm = TRUE) - min(all_y, na.rm = TRUE)) * 0.1
    p <- p + ylim(min(all_y, na.rm = TRUE) - margin, max(all_y, na.rm = TRUE) + margin)
    
    plot_list[[base]] <- p
  }
  
  # 根据变量个数计算排列的行列数（每行 3 列）
  n_vars <- length(plot_list)
  if (n_vars == 0) next
  ncols <- 3
  nrows <- ceiling(n_vars / ncols)
  
  # 使用 gridExtra 将多个图排列成一张图，注意将其他参数放入 list 中
  comp_plot <- do.call(grid.arrange, c(plot_list, list(
    ncol = ncols,
    top = grid::textGrob(
      sprintf("学校: %s  阶段: %s  年级: %s  班级: %s",
              format_val(school),
              format_val(stage),
              format_val(grade),
              format_val(class_val)),
      gp = grid::gpar(fontsize = 16)
    )
  )))
  
  # 保存综合图
  file_name <- sprintf("%s_综合图.png",
                       get_class_folder_name(school, stage, grade, class_val))
  save_path <- file.path(output_folder, file_name)
  ggsave(save_path, comp_plot, width = ncols * 5, height = nrows * 4, dpi = 300, limitsize = FALSE)
  message("保存综合图路径：", save_path)
}

# ---------------------------
# 3. 绘制“单变量图”：每个班级建立子文件夹，每个变量一张图
# ---------------------------
class_index <- 0
for (group_df in df_grouped) {
  class_index <- class_index + 1
  school <- unique(group_df$school_ListR2.x)
  stage  <- unique(group_df$stage_ListR2.x)
  grade  <- unique(group_df$grade)
  class_val <- unique(group_df$class)
  
  message(sprintf("[单变量图] 正在处理第 %d/%d 个班级...", class_index, total_classes))
  
  class_folder <- file.path(output_folder, get_class_folder_name(school, stage, grade, class_val))
  if (!dir.exists(class_folder)) {
    dir.create(class_folder, recursive = TRUE)
  }
  
  norm_rows <- df_norm %>% filter(`stage_ListR2.x` == stage)
  if (nrow(norm_rows) == 0) {
    message(sprintf("警告：在常模数据中未找到 stage %s 对应记录，跳过该班级。", stage))
    next
  }
  norm_row <- norm_rows[1, ]
  
  # 针对每个 base 变量单独绘图
  for (base in base_vars) {
    data_list <- lapply(1:3, function(idx) {
      col_name <- paste0(base, idx)
      if (col_name %in% names(group_df)) {
        vals <- group_df[[col_name]]
        vals <- vals[!is.na(vals)]
        if (length(vals) > 0) {
          data.frame(Time = time_points[idx], Value = vals)
        } else {
          NULL
        }
      } else {
        NULL
      }
    })
    data_list <- do.call(rbind, data_list)
    if (is.null(data_list) || nrow(data_list) == 0) next
    data_list$Time <- factor(data_list$Time, levels = time_points)
    
    stats <- data_list %>%
      group_by(Time) %>%
      summarise(mean_val = mean(Value, na.rm = TRUE),
                sd_val = sd(Value, na.rm = TRUE),
                .groups = "drop")
    
    norm_vals <- sapply(1:3, function(idx) {
      norm_col <- paste0(base, idx, "_mean")
      if (norm_col %in% names(norm_row)) {
        as.numeric(norm_row[[norm_col]])
      } else {
        NA
      }
    })
    norm_df <- data.frame(Time = factor(time_points, levels = time_points),
                          Norm = norm_vals)
    
    p <- ggplot(data_list, aes(x = Time, y = Value)) +
      geom_violin(fill = "#7da4da", color = NA, trim = TRUE, adjust = 1, width = 0.8) +
      geom_jitter(width = 0.15, size = 1.5, color = "gray50", alpha = 0.6) +
      geom_errorbar(
        data = stats,
        inherit.aes = FALSE,
        aes(x = Time, ymin = mean_val - sd_val, ymax = mean_val + sd_val),
        width = 0.1, color = "black", size = 1
      ) +
      geom_point(
        data = stats,
        inherit.aes = FALSE,
        aes(x = Time, y = mean_val),
        color = "black", size = 3
      ) +
      geom_line(
        data = norm_df,
        inherit.aes = FALSE,
        aes(x = Time, y = Norm, group = 1),
        color = "tomato", size = 1.2
      ) +
      geom_point(
        data = norm_df,
        inherit.aes = FALSE,
        aes(x = Time, y = Norm),
        color = "tomato", size = 3
      ) +
      labs(title = base, y = "量表分数", x = "测量次数") +
      theme(plot.title = element_text(size = 12))
    
    all_y <- c(data_list$Value, norm_vals, stats$mean_val)
    margin <- (max(all_y, na.rm = TRUE) - min(all_y, na.rm = TRUE)) * 0.1
    p <- p + ylim(min(all_y, na.rm = TRUE) - margin, max(all_y, na.rm = TRUE) + margin)
    
    title_str <- sprintf("学校: %s  阶段: %s  年级: %s  班级: %s",
                         format_val(school),
                         format_val(stage),
                         format_val(grade),
                         format_val(class_val))
    # p <- p + ggtitle(title_str)
    
    file_name <- paste0(base, ".png")
    save_path <- file.path(class_folder, file_name)
    ggsave(save_path, p, width = 5, height = 4, dpi = 300)
    message("保存单变量图路径：", save_path)
  }
}

message("所有图表已保存到文件夹：", output_folder)
