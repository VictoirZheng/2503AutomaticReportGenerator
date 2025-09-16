# -*- coding: utf-8 -*-
import pandas as pd
import numpy as np
from jinja2 import Template
import json
from datetime import datetime
import os
import locale
import shutil
from PIL import Image
import base64
from io import BytesIO
from collections import defaultdict
# import pdfkit

# 设置本地化语言环境
locale.setlocale(locale.LC_ALL, 'zh_CN.UTF-8' if os.name != 'nt' else 'C')

class ReportGenerator:
    def __init__(self, template_path='template.html'):
        with open(template_path, 'r', encoding='utf-8') as f:
            self.template = Template(f.read())
        
        # 读取各种数据源
        self.changes_df = pd.read_excel('class_timepoint_changes.xlsx')
        self.norm_comparison_df = pd.read_excel('常模比较分析结果.xlsx')
        self.dimension_trend_df = pd.read_excel('维度趋势详细结果.xlsx')
        
        # 定义维度及其包含的变量
        self.dimensions = {
            "青少年情绪问题": ["PHQ1_S", "ABO_S"],
            "青少年行为问题": ["AGR_S", "DB_S"],
            "青少年积极发展结果": ["LS_S", "EA_S", "BA_S"],
            "积极亲子互动": ["MCR_S", "PP_S", "AS_M"],
            "消极亲子互动": ["IDS_S", "PS_S"]
        }
        
        # 变量描述和详细说明
        self.variable_descriptions = {
            "PHQ1_S": {
                "name": "总体心理健康",
                "description": "抑郁和焦虑是两种常见的心理健康问题，它们影响着个人的情绪状态、思维方式、行为习惯以及日常功能。尽管它们在临床上被视为不同的情绪障碍，但抑郁和焦虑在很多情况下是相互关联的。抑郁或抑郁症是一种情绪障碍，主要特点是持续的悲伤、绝望或兴趣丧失；抑郁水平指的是抑郁症状的严重程度。焦虑是一种以过度担忧、紧张和恐惧为特征的情感状态；焦虑水平通常指的是焦虑症状的严重程度和对个体日常生活的影响。<br><br><strong>例题1：</strong>[感到紧张、焦虑或不安]<br><br><strong>例题2：</strong>[感到沮丧、难过或绝望]"
            },
            "ABO_S": {
                "name": "学业倦怠",
                "description": "学业倦怠是指个体在学习过程中长时间经历过度的压力、疲劳和挫败感，最终对学习失去兴趣和动力，感到精疲力尽的一种心理状态。学业倦怠不仅会影响学业成绩和学习效率，还可能对学生的社会关系、身心健康以及未来的职业发展造成不利影响。<br><br><strong>例题1：</strong>[功课让我不堪重负]<br><br><strong>例题2：</strong>[我经常因为功课的事睡不好]"
            },
            "AGR_S": {
                "name": "攻击问题",
                "description": "攻击问题是指个体表现出对他人或环境的敌对性、伤害性行为，包括身体攻击、言语攻击或关系攻击等。这类行为往往是个体应对压力、挫折或社交冲突的一种适应不良方式，可能与情绪调节困难、冲动控制缺陷或早期创伤经历有关。<br><br><strong>例题1：</strong>[当别人和我意见不同时，我会忍不住跟他们争辩]<br><br><strong>例题2：</strong>[我很难控制自己的脾气]"
            },
            "DB_S": {
                "name": "违纪问题",
                "description": "违纪问题通常表现为个体反复违反社会规范或规则的行为，尤其是在儿童和青少年中较为常见。这类行为可能包括逃学、离家出走、撒谎、偷窃、破坏公物等。从发展精神病理学的角度来看，违纪行为可能与家庭环境、同伴关系、社会文化背景以及个体的情绪调节能力密切相关。<br><br><strong>例题1：</strong>[我会撒谎或者骗人]<br><br><strong>例题2：</strong>[我沉迷手机或电脑]"
            },
            "LS_S": {
                "name": "生活满意度",
                "description": "生活满意度是衡量个人对自己生活整体状况满意程度的一个心理指标，是主观幸福感的一个重要组成部分，通常与情绪健康、心理健康和整体幸福感密切相关。<br><br><strong>例题1：</strong>[生活有乐趣]<br><br><strong>例题2：</strong>[满意]"
            },
            "EA_S": {
                "name": "情绪自主性",
                "description": "情绪自主性是指个体能够独立识别、理解和管理自己的情绪，而不过度依赖外部支持或受他人情绪影响的能力。这种能力与心理健康、社交适应以及应对压力的能力密切相关。情绪自主性较高的个体通常能够更好地调节负面情绪，如焦虑、愤怒或悲伤，并表现出更高的情绪稳定性和适应性。<br><br><strong>例题1：</strong>[当我感到焦虑或者为某些事情感到恐惧时，我会求助父母]<br><br><strong>例题2：</strong>[当我感到高兴或者收到好消息时，我会告诉父母]"
            },
            "BA_S": {
                "name": "行为自主性",
                "description": "行为自主性是指个体能够独立做出决策并执行行动，同时对自己的行为负责的能力。这种行为自主性在青少年时期尤为关键，因为这是个体从依赖父母转向独立生活的过渡阶段。行为自主性包括设定目标、制定计划、解决问题以及应对挑战的能力。<br><br><strong>例题1：</strong>[我和谁交朋友]<br><br><strong>例题2：</strong>[我要不要参加课外辅导班或请家教]"
            },
            "MCR_S": {
                "name": "母子关系",
                "description": "母子关系是指母亲与其子女之间的情感、心理和行为互动模式。这种关系是人类发展中最早形成的社会关系之一，对个体的情感发展、社会化过程以及后续的人际关系建立具有深远的影响。母子关系的质量被认为是影响儿童青少年心理健康和行为适应的关键因素。<br><br><strong>例题1：</strong>[当我有问题或麻烦时，我会告诉母亲]<br><br><strong>例题2：</strong>[我对母亲感到气愤]"
            },
            "PP_S": {
                "name": "养育行为-积极",
                "description": "积极教养行为是一种以支持、理解和鼓励为基础，旨在促进孩子健康心理发展和行为调整的教养方式。这种方法强调父母与孩子之间的正面互动、良好的沟通技巧、以及使用非惩罚性的纪律方法。本次测评所使用的研究工具对母亲的情感支持和鼓励行为进行了测量。<br><br><strong>例题1：</strong>[当我在某件事情上做的很好时，母亲会让我知道]<br><br><strong>例题2：</strong>[当我某件事完成得好时(如，取得好成绩)，母亲会夸奖我]"
            },
            "AS_M": {
                "name": "学业社会化",
                "description": "学业参与指的是父母在孩子的教育和学习过程中所扮演的角色和他们所采取的支持和促进孩子的学术成就和个人发展的行动（如，与孩子讨论学习策略和未来发展蓝图、与孩子探讨学业进展等）。（父母的）学业参与被认为是影响孩子教育成果的关键因素之一。积极的父母参与可以提高孩子的学业成绩、增强学习动机、改善行为表现，并促进孩子在情感和社交技能上的发展。<br><br><strong>例题1：</strong>[我和孩子谈论获得良好教育(如上大学)的重要性]<br><br><strong>例题2：</strong>[我和孩子讨论孩子可以采用的各种学习方法]"
            },
            "IDS_S": {
                "name": "养育行为-不一致",
                "description": "不一致的教养行为是指父母在对待孩子的行为、规则设置、奖惩措施等方面的不连贯或变化无常。这种教养方式可能导致孩子感到混乱，因为他们难以理解父母的期望，不确定什么行为是被接受的，什么行为会导致惩罚。<br><br><strong>例题1：</strong>[母亲威胁要惩罚我，但实际上却没有]<br><br><strong>例题2：</strong>[母亲让我提前摆脱惩罚（比如，比最初说的更早地解除限制）]"
            },
            "PS_S": {
                "name": "养育行为-缺乏监管",
                "description": "缺乏监管的教养行为是指父母在孩子的成长过程中很少或根本不设置界限，对孩子的行为缺乏必要的指导、监督和纪律。<br><br><strong>例题1：</strong>[我不告诉母亲自己要去哪里]<br><br><strong>例题2：</strong>[我和我母亲不认识的朋友出去玩]"
            }
        }
        
        # 注意事项文本
        self.notice_text = {
            "title": "注意事项",
            "content": """为了保证测评的准确性与科学性，尤其是为了确保测评最终能够有益于学校与学生的发展，请学校相关工作者务必认真阅读本注意事项，在使用本调查报告时遵守以下原则。
            一、保密原则
            保密原则是此次测评的一项基本原则，所有受测者的个人信息受到国家法律和专业伦理规范的保护和约束。信息遵循会谈保密和个人产生消极后果、因科研需要使用时，应隐去那些可能揭露个人身份的信息。因此，本调查仅提供在不违反上述原则和学校和/或学生的整体情况。
            二、结果解释
            心理测试只是一定程度上反映受测者在所测内容上的现状特点，不排除被试因素、突发事件等因素的干扰。因此不能以本测试作为唯一一个绝对的评定依据，更不可以根据测试结果给家长或学生加标签。结果解释需谨慎，尽量由具备相关专业背景的人员来解读，以发展的眼光来看待每个学生的心理问题，通过教育引导等方式帮助有需要的家长和/或学生。"""
        }
        
        # 学校名称映射
        self.school_names = {
            1: "XXXX高级中学",
            2: "XXXX附属小学"
        }
        
        # 学段名称映射
        self.stage_names = {
            1: "小学",
            2: "中学",
            3: "高中"
        }
        
        # 初始化PDF配置
        self.pdf_options = {
            'encoding': 'UTF-8',
            'page-size': 'A4',
            'margin-top': '20mm',
            'margin-right': '20mm',
            'margin-bottom': '20mm',
            'margin-left': '20mm',
            'enable-local-file-access': None,
            'quiet': ''
        }
        
        # 初始化文案使用统计
        self.usage_stats = defaultdict(int)
        
        # 加载文案模板
        self.load_text_template()
    
    def get_variable_timepoints(self, base_var):
        """获取变量的三个时间点完整名称"""
        suffix = base_var[-2:]  # 获取_S或_M后缀
        base = base_var[:-2]    # 获取基础变量名
        return [f"{base}{suffix}{i}" for i in range(1, 4)]
    
    def get_image_path(self, class_data, var):
        """获取变量对应的图片路径"""
        folder_name = f"School_{int(class_data['school_ListR2.x'])}_Stage_{int(class_data['stage_ListR2.x'])}_Grade_{int(class_data['grade'])}_Class_{int(class_data['class'])}"
        image_name = f"{var}.png"
        src_path = os.path.join('results', folder_name, image_name)
        
        # 为报告创建images目录
        report_name = f"{class_data['school_ListR2.x']}_{class_data['grade']}年级{class_data['class']}班"
        images_dir = os.path.join('reports', report_name + '_files', 'images')
        if not os.path.exists(images_dir):
            os.makedirs(images_dir)
        
        # 复制图片到报告目录
        dest_path = os.path.join(images_dir, image_name)
        if os.path.exists(src_path):
            shutil.copy2(src_path, dest_path)
        
        # 返回相对路径（相对于HTML文件）
        return f"{report_name}_files/images/{image_name}"
    
    def get_trend_info(self, class_data, var):
        """获取变量的趋势和偏差信息"""
        mask = (
            (self.changes_df['school_ListR2.x'] == class_data['school_ListR2.x']) &
            (self.changes_df['stage_ListR2.x'] == class_data['stage_ListR2.x']) &
            (self.changes_df['grade'] == class_data['grade']) &
            (self.changes_df['class'] == class_data['class'])
        )
        if mask.any():
            row = self.changes_df[mask].iloc[0]
            trend_col = f"{var}_trend"
            dev_col = f"{var}_deviation"
            if trend_col in row and dev_col in row:
                trend = row[trend_col]
                deviation = row[dev_col]
                print(f"Found trend info for {var}: trend={trend}, deviation={deviation}")
                return trend, deviation
        print(f"No trend info found for {var}")
        return "无趋势信息", "无偏差信息"
    
    def get_norm_comparison(self, class_data, var):
        """获取变量的常模比较结论"""
        mask = (
            (self.norm_comparison_df['school_ListR2.x'] == class_data['school_ListR2.x']) &
            (self.norm_comparison_df['stage_ListR2.x'] == class_data['stage_ListR2.x']) &
            (self.norm_comparison_df['grade'] == class_data['grade']) &
            (self.norm_comparison_df['class'] == class_data['class'])
        )
        if mask.any():
            row = self.norm_comparison_df[mask].iloc[0]
            conclusion_col = f"{var}_结论"  # 修改列名格式
            print(f"\nDebug - Norm comparison for {var}:")
            print(f"Looking for column: {conclusion_col}")
            print(f"Available columns: {list(row.index)}")
            if conclusion_col in row:
                result = row[conclusion_col]
                print(f"Found conclusion: {result}")
                return result
            else:
                print(f"Column {conclusion_col} not found in row")
        else:
            print(f"\nDebug - No matching row found for norm comparison of {var}")
        return "无常模比较信息"
    
    def get_dimension_conclusion(self, class_data, dimension):
        """获取维度的趋势结论"""
        mask = (
            (self.dimension_trend_df['school_ListR2.x'] == class_data['school_ListR2.x']) &
            (self.dimension_trend_df['stage_ListR2.x'] == class_data['stage_ListR2.x']) &
            (self.dimension_trend_df['grade'] == class_data['grade']) &
            (self.dimension_trend_df['class'] == class_data['class'])
        )
        if mask.any():
            row = self.dimension_trend_df[mask].iloc[0]
            conclusion_col = f"{dimension}_overall"
            if conclusion_col in row:
                return row[conclusion_col]
        return "无维度趋势信息"
    
    def image_to_base64(self, image):
        """将PIL Image对象转换为Base64字符串"""
        buffered = BytesIO()
        image.save(buffered, format="PNG")
        img_str = base64.b64encode(buffered.getvalue()).decode()
        return f"data:image/png;base64,{img_str}"
    
    def combine_images(self, class_data, vars, use_base64=False):
        """合并多个变量的统计图"""
        if not vars:
            return None
            
        # 获取所有图片路径
        image_paths = []
        for var in vars:
            path = self.get_image_path(class_data, var)
            if os.path.exists(os.path.join('reports', path)):
                image_paths.append(path)
        
        if not image_paths:
            return None
            
        # 打开所有图片
        images = []
        for path in image_paths:
            try:
                img = Image.open(os.path.join('reports', path))
                # 如果图片是RGBA模式（包含透明通道），转换为RGB模式并设置白色背景
                if img.mode == 'RGBA':
                    background = Image.new('RGB', img.size, (255, 255, 255))
                    background.paste(img, mask=img.split()[3])
                    img = background
                images.append(img)
            except Exception as e:
                print(f"警告：无法打开图片 {path}: {e}")
        
        if not images:
            return None
            
        # 计算合并后的图片尺寸
        max_width = max(img.width for img in images)
        max_height = max(img.height for img in images)
        total_width = max_width * len(images)
        
        # 创建新图片（使用白色背景）
        combined = Image.new('RGB', (total_width, max_height), (255, 255, 255))
        
        # 粘贴所有图片
        for i, img in enumerate(images):
            combined.paste(img, (i * max_width, 0))
        
        if use_base64:
            # 直接返回Base64编码的图片数据
            return self.image_to_base64(combined)
        else:
            # 保存图片并返回路径
            report_name = f"{class_data['school_ListR2.x']}_{class_data['grade']}年级{class_data['class']}班"
            combined_path = os.path.join('reports', report_name + '_files', 'images', f"{'_'.join(vars)}_combined.png")
            combined.save(combined_path)
            return f"{report_name}_files/images/{'_'.join(vars)}_combined.png"
    
    def format_class_name(self, class_data):
        """格式化班级名称"""
        school = self.school_names.get(int(class_data['school_ListR2.x']), f"学校{int(class_data['school_ListR2.x'])}")
        stage = self.stage_names.get(int(class_data['stage_ListR2.x']), f"学段{int(class_data['stage_ListR2.x'])}")
        grade = int(class_data['grade'])
        class_num = int(class_data['class'])
        return f"{school}_{stage}{grade}年级{class_num}班"
    
    def generate_variable_section(self, class_data, var):
        """为单个变量生成完整的HTML部分"""
        var_names = self.get_variable_timepoints(var)
        try:
            means = [class_data[f"{name}_mean"] for name in var_names]
            sds = [class_data[f"{name}_std"] for name in var_names]
        except KeyError as e:
            print(f"Warning: Variable not found: {e.args[0]}")
            return ""
            
        # 获取趋势和偏差信息
        trend, deviation = self.get_trend_info(class_data, var)
        trend_curve_pattern = self.determine_trend_curve_pattern(trend, deviation)
        
        # 获取常模比较信息
        norm_conclusion = self.get_norm_comparison(class_data, var)
        norm_pattern = self.determine_norm_pattern(norm_conclusion)
        
        # 打印调试信息
        print(f"\nVariable: {var}")
        print(f"Trend and deviation: {trend}, {deviation}")
        print(f"Trend-curve pattern: {trend_curve_pattern}")
        print(f"Norm conclusion: {norm_conclusion}")
        print(f"Norm pattern: {norm_pattern}")
        
        # 获取解释文案
        trend_text = self.get_template_text(var, trend_curve_pattern, "变量趋势和曲线特征") if trend_curve_pattern else ""
        norm_text = self.get_template_text(var, norm_pattern, "常模比较") if norm_pattern else ""
        
        html = f'''
        <div class="variable-section">
            <h3>{self.variable_descriptions[var]["name"]}</h3>
            <div class="variable-description">
                <p>{self.variable_descriptions[var]["description"]}</p>
            </div>
            
            <table class="data-table">
                <thead>
                    <tr>
                        <th></th>
                        <th>第一次测查</th>
                        <th>第二次测查</th>
                        <th>第三次测查</th>
                    </tr>
                </thead>
                <tbody>
                    <tr>
                        <td>均值</td>
                        <td>{means[0]:.2f}</td>
                        <td>{means[1]:.2f}</td>
                        <td>{means[2]:.2f}</td>
                    </tr>
                    <tr>
                        <td>标准差</td>
                        <td>{sds[0]:.2f}</td>
                        <td>{sds[1]:.2f}</td>
                        <td>{sds[2]:.2f}</td>
                    </tr>
                </tbody>
            </table>
            
            <div class="trend-info">
                {f'<p class="template-text"><strong>趋势和曲线特征解释：</strong>{trend_text}</p>' if trend_text else ''}
                {f'<p class="template-text"><strong>常模比较解释：</strong>{norm_text}</p>' if norm_text else ''}
            </div>
        </div>
        '''
        return html
    
    def generate_dimension_section(self, class_data, dimension, vars, use_base64=False):
        """为维度生成完整的HTML部分"""
        # 生成维度下所有变量的HTML
        variables_html = ""
        for var in vars:
            variables_html += self.generate_variable_section(class_data, var)
        
        # 获取维度结论
        dimension_conclusion = self.get_dimension_conclusion(class_data, dimension)
        dimension_pattern = self.determine_dimension_pattern(dimension_conclusion)
        
        # 获取维度解释文案
        dimension_text = self.get_template_text(dimension, dimension_pattern, "维度趋势结论") if dimension_pattern else ""
        
        # 打印调试信息
        print(f"\nDimension: {dimension}")
        print(f"Dimension conclusion: {dimension_conclusion}")
        print(f"Dimension pattern: {dimension_pattern}")
        print(f"Dimension text: {dimension_text}")
        
        # 合并该维度下所有变量的统计图
        combined_image = self.combine_images(class_data, vars, use_base64)
        
        # 构建图片HTML部分，使用flex布局实现横向排列的图注
        if use_base64 and combined_image:
            image_html = f'''
            <div class="chart-container">
                <div class="chart-image">
                    <img src="{combined_image}" alt="{dimension}的统计图">
                </div>
                <div class="image-captions" style="display: flex; justify-content: space-around; width: 100%; margin-top: 10px;">
                    {''.join([f'<div class="image-caption" style="flex: 1; text-align: center;">{self.variable_descriptions[var]["name"]}</div>' for var in vars])}
                </div>
            </div>
            '''
        elif combined_image:
            image_html = f'''
            <div class="chart-container">
                <div class="chart-image">
                    <img src="{combined_image}" alt="{dimension}的统计图">
                </div>
                <div class="image-captions" style="display: flex; justify-content: space-around; width: 100%; margin-top: 10px;">
                    {''.join([f'<div class="image-caption" style="flex: 1; text-align: center;">{self.variable_descriptions[var]["name"]}</div>' for var in vars])}
                </div>
            </div>
            '''
        else:
            image_html = ''
        
        html = f'''
        <div class="dimension-section">
            <h2>{dimension}</h2>
            <div class="dimension-conclusion">
                {f'<p class="template-text"><strong>维度趋势结论：</strong>{dimension_text}</p>' if dimension_text else ''}
            </div>
            {variables_html}
            {image_html}
        </div>
        '''
        return html
    
    def process_class_data(self, class_data, use_base64=False):
        """处理单个班级的数据，返回报告所需的所有变量"""
        # 生成所有维度的HTML
        all_dimensions_html = ""
        for dimension, vars in self.dimensions.items():
            all_dimensions_html += self.generate_dimension_section(class_data, dimension, vars, use_base64)
        
        # 使用格式化字符串而不是直接的中文字符
        current_date = datetime.now()
        date_str = f"{current_date.year}年{current_date.month}月{current_date.day}日"
        
        processed_data = {
            '班级名称': self.format_class_name(class_data),
            '生成日期': date_str,
            '维度组数据': all_dimensions_html
        }
        return processed_data
    
    def generate_report(self, class_data, output_path, generate_pdf=False):
        """生成单个班级的报告"""
        # 创建报告目录
        report_dir = os.path.dirname(output_path)
        if not os.path.exists(report_dir):
            os.makedirs(report_dir)
        
        # 生成HTML版本（使用Base64编码的图片）
        data = self.process_class_data(class_data, use_base64=True)
        html_content = self.template.render(**data)
        
        # 保存HTML文件
        with open(output_path, 'w', encoding='utf-8', errors='ignore') as f:
            f.write(html_content)
        
        # 如果需要生成PDF版本
        if generate_pdf:
            pdf_path = output_path.replace('.html', '.pdf')
            try:
                pdfkit.from_file(output_path, pdf_path, options=self.pdf_options)
                print(f"已生成PDF: {pdf_path}")
            except Exception as e:
                print(f"警告：PDF生成失败: {e}")
    
    def generate_template_excel(self):
        """生成文案模板Excel文件，如果文件已存在则跳过"""
        if os.path.exists('report_text_template.xlsx'):
            print("文案模板文件已存在，跳过生成步骤")
            return
            
        print("正在生成新的文案模板文件...")
        # 创建三个sheet的数据
        dimension_sheet = []
        trend_sheet = []
        norm_sheet = []
        
        # 1. 维度趋势结论模板
        dimension_patterns = ['整体↑', '整体↓', '趋势不一致']
        for dimension in self.dimensions.keys():
            for pattern in dimension_patterns:
                dimension_sheet.append({
                    '变量名': dimension,  # 使用维度名作为变量名
                    '类别': pattern,
                    '解释文案': f'请在此处填写{dimension}维度{pattern}趋势的详细解释文案'
                })
        
        # 2. 变量趋势和曲线特征组合模板
        trend_patterns = ['上升', '下降']
        curve_patterns = ['凸出', '凹陷', '平滑']
        for var in self.variable_descriptions.keys():
            for trend in trend_patterns:
                for curve in curve_patterns:
                    trend_sheet.append({
                        '变量名': var,  # 使用英文变量名
                        '类别': f'{trend}_{curve}',  # 组合趋势和曲线特征
                        '解释文案': f'请在此处填写{self.variable_descriptions[var]["name"]}变量{trend}趋势且{curve}的详细解释文案'
                    })
        
        # 3. 常模比较模板
        norm_patterns = ['+++', '++-', '+-+', '+--', '-++', '-+-', '--+', '---']
        for var in self.variable_descriptions.keys():
            for pattern in norm_patterns:
                norm_sheet.append({
                    '变量名': var,  # 使用英文变量名
                    '类别': pattern,
                    '解释文案': f'请在此处填写{self.variable_descriptions[var]["name"]}变量常模比较{pattern}的详细解释文案'
                })
        
        # 创建Excel文件
        with pd.ExcelWriter('report_text_template.xlsx', engine='openpyxl') as writer:
            pd.DataFrame(dimension_sheet).to_excel(writer, sheet_name='维度趋势结论', index=False)
            pd.DataFrame(trend_sheet).to_excel(writer, sheet_name='变量趋势和曲线特征', index=False)
            pd.DataFrame(norm_sheet).to_excel(writer, sheet_name='常模比较', index=False)
        print("新的文案模板文件已生成")
    
    def load_text_template(self):
        """加载文案模板"""
        self.text_templates = {}
        try:
            with pd.ExcelFile('report_text_template.xlsx') as xls:
                for sheet_name in xls.sheet_names:
                    df = pd.read_excel(xls, sheet_name)
                    for _, row in df.iterrows():
                        # 使用变量名和类别组合作为键
                        key = (row['变量名'], row['类别'])
                        self.text_templates[key] = row['解释文案']
                print(f"Successfully loaded {len(self.text_templates)} text templates")
        except Exception as e:
            print(f"Warning: Failed to load text template file: {e}")
            self.text_templates = {}
    
    def get_template_text(self, var_name, category, sheet_name):
        """获取模板文案"""
        if var_name is None or category is None:
            return ""
        key = (var_name, category)
        text = self.text_templates.get(key)
        if text is None:
            print(f"\nDebug - Template lookup failed:")
            print(f"Variable: {var_name}")
            print(f"Category: {category}")
            print(f"Sheet: {sheet_name}")
            print(f"Available templates: {list(self.text_templates.keys())}")
            return f"未找到文案模板: {var_name} - {category}"
        print(f"\nDebug - Found template text for {var_name} - {category}: {text[:50]}...")
        return text
    
    def update_usage_stats(self, class_data):
        """更新文案使用统计"""
        # 统计维度趋势结论使用情况
        for dimension in self.dimensions.keys():
            conclusion = self.get_dimension_conclusion(class_data, dimension)
            if conclusion != "无维度趋势信息":
                pattern = self.determine_dimension_pattern(conclusion)
                if pattern:
                    self.usage_stats[(dimension, pattern)] += 1
        
        # 统计变量趋势和曲线特征使用情况
        for var in self.variable_descriptions.keys():
            trend, deviation = self.get_trend_info(class_data, var)
            if trend != "无趋势信息" and deviation != "无偏差信息":
                trend_curve_pattern = self.determine_trend_curve_pattern(trend, deviation)
                if trend_curve_pattern:
                    self.usage_stats[(var, trend_curve_pattern)] += 1
        
        # 统计常模比较使用情况
        for var in self.variable_descriptions.keys():
            norm_conclusion = self.get_norm_comparison(class_data, var)
            if norm_conclusion != "无常模比较信息":
                pattern = self.determine_norm_pattern(norm_conclusion)
                if pattern:
                    print(f"\nDebug - Updating usage stats for norm comparison:")
                    print(f"Variable: {var}")
                    print(f"Pattern: {pattern}")
                    self.usage_stats[(var, pattern)] += 1
                    print(f"Current count: {self.usage_stats[(var, pattern)]}")
    
    def save_usage_stats(self):
        """保存使用统计到Excel文件"""
        # 读取现有的模板文件
        with pd.ExcelFile('report_text_template.xlsx') as xls:
            # 创建新的Excel文件
            with pd.ExcelWriter('report_text_template.xlsx', engine='openpyxl') as writer:
                # 更新每个sheet的使用频率
                for sheet_name in xls.sheet_names:
                    df = pd.read_excel(xls, sheet_name)
                    # 使用变量名和类别组合作为键来更新引用次数
                    df['引用次数'] = df.apply(lambda row: self.usage_stats.get((row['变量名'], row['类别']), 0), axis=1)
                    df.to_excel(writer, sheet_name=sheet_name, index=False)
    
    def determine_trend_curve_pattern(self, trend, deviation):
        """根据趋势和偏差信息确定组合模式"""
        if trend == "无趋势信息" or deviation == "无偏差信息":
            return None
        
        # 确定趋势模式
        if '↑' in trend or '上升' in trend or '增加' in trend:
            trend_pattern = '上升'
        elif '↓' in trend or '下降' in trend or '减少' in trend:
            trend_pattern = '下降'
        else:
            return None
        
        # 确定曲线特征
        if '凸' in deviation:
            curve_pattern = '凸出'
        elif '凹' in deviation:
            curve_pattern = '凹陷'
        elif '平滑' in deviation:
            curve_pattern = '平滑'
        else:
            return None
        
        # 返回组合模式
        pattern = f'{trend_pattern}_{curve_pattern}'
        print(f"Determined trend-curve pattern for {trend} and {deviation}: {pattern}")
        return pattern
    
    def determine_norm_pattern(self, norm_conclusion):
        """根据常模比较结论确定模式"""
        if norm_conclusion == "无常模比较信息":
            return None
        print(f"\nDebug - Determining norm pattern for: {norm_conclusion}")
        
        # 直接返回结论中的模式（假设结论本身就是模式，如"+++"）
        if norm_conclusion in ['+++', '++-', '+-+', '+--', '-++', '-+-', '--+', '---']:
            print(f"Using direct norm pattern: {norm_conclusion}")
            return norm_conclusion
            
        print(f"Invalid norm pattern: {norm_conclusion}")
        return None
    
    def determine_dimension_pattern(self, conclusion):
        """根据维度趋势结论确定模式"""
        if conclusion == "无维度趋势信息":
            return None
        print(f"Dimension conclusion: {conclusion}")
        if '↑' in conclusion or '整体上升' in conclusion or '整体增加' in conclusion:
            pattern = '整体↑'
        elif '↓' in conclusion or '整体下降' in conclusion or '整体减少' in conclusion:
            pattern = '整体↓'
        else:
            pattern = '趋势不一致'
        print(f"Determined dimension pattern: {pattern}")
        return pattern

def main():
    # 创建输出目录
    if not os.path.exists('reports'):
        os.makedirs('reports')
    
    # 读取Excel数据
    df = pd.read_excel('class_msd.xlsx')
    
    # 为每个班级生成报告
    generator = ReportGenerator()
    
    # 生成模板文件（如果不存在）
    generator.generate_template_excel()
    
    # 按班级分组并更新使用统计
    for _, class_data in df.iterrows():
        generator.update_usage_stats(class_data)
    
    # 保存使用统计
    generator.save_usage_stats()
    
    # 生成报告
    for _, class_data in df.iterrows():
        class_name = generator.format_class_name(class_data)
        output_path = os.path.join('reports', f"{class_name}_心理报告.html")
        generator.generate_report(class_data, output_path, generate_pdf=False)
        print(f"已生成报告: {output_path}")
    
    if not os.path.exists('report_text_template.xlsx'):
        print("已生成文案模板文件：report_text_template.xlsx")

if __name__ == '__main__':
    main() 