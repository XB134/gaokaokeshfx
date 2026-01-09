"""
河北省高考志愿推荐系统

该系统用于根据用户输入的高考成绩、科目类型（物理/历史）和目标专业，
计算成绩浮动趋势并推荐冲稳兜三个档的院校。系统会生成详细的推荐报告和可视化图表，
帮助用户更直观地了解院校录取可能性。

核心功能：
1. 数据加载与清洗：读取2024-2025年高考投档数据，清洗并处理缺失值
2. 成绩浮动计算：根据2024-2025年数据计算成绩浮动，若2024年数据缺失则使用同类型院校平均值
3. 院校筛选：根据用户成绩、科目类型和专业进行院校筛选
4. 等效成绩计算：根据成绩浮动趋势调整用户等效成绩
5. 院校分类：将筛选结果分为冲、稳、兜三个档次
6. 报告生成：生成Excel推荐报告和HTML可视化图表
7. 可视化：生成包含冲稳兜三档的组合图表，支持标签切换和双Y轴显示

技术实现：
- 使用pandas进行数据处理和分析
- 使用pyecharts进行数据可视化
- 支持按专业筛选和无限制筛选
- 自动处理数据缺失情况
- 生成详细的推荐报告和可视化图表

使用方法：
1. 运行脚本后输入高考成绩
2. 输入科目类型（物理/历史）
3. 输入目标专业（留空表示不限制）
4. 系统会自动计算成绩浮动、筛选院校并生成推荐报告
5. 查看生成的Excel推荐报告和HTML可视化图表
"""

import pandas as pd
import numpy as np
import os
import warnings
from pyecharts.charts import Bar, Tab
from pyecharts import options as opts

warnings.filterwarnings('ignore')

os.makedirs('recommendations', exist_ok=True)

def load_data():
    """
    加载高考投档数据
    
    该函数负责读取2024-2025年高考投档数据文件，进行数据清洗和预处理，
    并将处理后的数据存储在字典中返回。
    
    Returns:
        dict: 包含各年份、各科类数据的字典，格式为 {年份+科目: 数据框}
            示例：{'2024物理': DataFrame, '2024历史': DataFrame, ...}
    """
    data_dict = {}
    投档_files = {
        '2024物理': '2024物理_投档_添加院校类型.xlsx',
        '2024历史': '2024历史_投档_添加院校类型.xlsx',
        '2025物理': '2025物理_投档_添加院校类型.xlsx',
        '2025历史': '2025历史_投档_添加院校类型.xlsx'
    }
    
    for key, file in 投档_files.items():
        try:
            print(f'正在读取 {key} 数据...')
            df = pd.read_excel(file)
            # 清洗投档最低分数据，转换为数值类型并删除缺失值
            if '投档最低分' in df.columns:
                df['投档最低分'] = pd.to_numeric(df['投档最低分'], errors='coerce')
                df = df.dropna(subset=['投档最低分'])
            # 确保专业名称列不为空
            if '专业名称' in df.columns:
                df = df.dropna(subset=['专业名称'])
            data_dict[key] = df
            print(f'{key} 数据读取完成，共 {len(df)} 条记录')
        except Exception as e:
            print(f'加载 {key} 数据失败: {e}')
    
    return data_dict

def calculate_score_float(data_dict, subject):
    """
    计算成绩浮动值
    
    该函数负责计算指定科目类型的成绩浮动值，根据2024-2025年数据计算平均分数差异。
    若2024年数据缺失，则尝试使用其他科目同类型院校的平均浮动值。
    
    Args:
        data_dict (dict): 包含各年份、各科类数据的字典
        subject (str): 科目类型，'物理'或'历史'
    
    Returns:
        float: 成绩浮动值，正数表示2025年分数上涨，负数表示下降
            若数据缺失则返回0或默认值10.0
    """
    key_2024 = f'2024{subject}'
    key_2025 = f'2025{subject}'
    
    if key_2025 not in data_dict:
        print(f'缺少2025年{subject}类数据，无法计算成绩浮动')
        return 0
    
    df_2025 = data_dict[key_2025]
    
    if key_2024 in data_dict:
        # 使用2024-2025年数据直接计算成绩浮动
        df_2024 = data_dict[key_2024]
        avg_score_2024 = df_2024['投档最低分'].mean()
        avg_score_2025 = df_2025['投档最低分'].mean()
        score_float = avg_score_2025 - avg_score_2024
        print(f'{subject}类整体成绩浮动: {score_float:.2f}分')
    else:
        # 2024年数据缺失，尝试使用其他科目同类型院校数据
        if '院校类型' not in df_2025.columns:
            print(f'缺少院校类型数据，无法按院校类型计算成绩浮动')
            return 0
        
        other_subject = '历史' if subject == '物理' else '物理'
        key_2024_other = f'2024{other_subject}'
        
        if key_2024_other in data_dict:
            print(f'缺少2024年{subject}类数据，使用{other_subject}类同类型院校数据计算成绩浮动')
            
            df_2024_other = data_dict[key_2024_other]
            
            type_float_dict = {}
            # 按院校类型计算成绩浮动
            for type_name in df_2025['院校类型'].unique():
                type_df_2025 = df_2025[df_2025['院校类型'] == type_name]
                if len(type_df_2025) > 0:
                    avg_2025 = type_df_2025['投档最低分'].mean()
                    
                    type_df_2024 = df_2024_other[df_2024_other['院校类型'] == type_name]
                    if len(type_df_2024) > 0:
                        avg_2024 = type_df_2024['投档最低分'].mean()
                        type_float = avg_2025 - avg_2024
                        type_float_dict[type_name] = type_float
                        print(f'{type_name}类型院校成绩浮动: {type_float:.2f}分')
            
            if type_float_dict:
                # 计算所有院校类型的平均浮动值
                score_float = sum(type_float_dict.values()) / len(type_float_dict)
                print(f'按院校类型计算{subject}类平均成绩浮动: {score_float:.2f}分')
            else:
                # 无法按院校类型计算，使用默认值
                score_float = 10.0
                print(f'无法按院校类型计算成绩浮动，使用默认值: {score_float:.2f}分')
        else:
            # 完全缺少2024年数据，使用默认值
            score_float = 10.0
            print(f'缺少2024年数据，使用默认成绩浮动: {score_float:.2f}分')
    
    return score_float

def filter_schools(data_dict, user_score, subject, major, score_float):
    """
    筛选院校并计算等效成绩
    
    该函数负责根据用户的成绩、科目类型和专业筛选2025年院校数据，
    并根据成绩浮动趋势计算用户的等效成绩，最后计算每所院校的分差。
    
    Args:
        data_dict (dict): 包含各年份、各科类数据的字典
        user_score (float): 用户的高考成绩
        subject (str): 科目类型，'物理'或'历史'
        major (str): 目标专业，留空表示不限制
        score_float (float): 成绩浮动值
    
    Returns:
        DataFrame: 筛选后的院校数据，包含分差列
            若数据缺失则返回空DataFrame
    """
    key_2025 = f'2025{subject}'
    
    if key_2025 not in data_dict:
        print(f'缺少2025年{subject}类数据，无法筛选院校')
        return pd.DataFrame()
    
    df_2025 = data_dict[key_2025]
    
    # 根据专业筛选院校
    if major:
        df_filtered = df_2025[df_2025['专业名称'].str.contains(major, case=False, na=False)]
    else:
        df_filtered = df_2025.copy()
    
    # 根据成绩浮动计算等效成绩
    if score_float > 0:
        user_equivalent_score = user_score - score_float
        print(f'用户等效成绩: {user_equivalent_score:.2f}分')
        print(f'注: 由于2025年分数普遍上涨（浮动+{score_float:.2f}分），成绩贬值，等效成绩低于原始成绩')
    elif score_float < 0:
        user_equivalent_score = user_score + abs(score_float)
        print(f'用户等效成绩: {user_equivalent_score:.2f}分')
        print(f'注: 由于2025年分数普遍下降（浮动{score_float:.2f}分），成绩升值，等效成绩高于原始成绩')
    else:
        user_equivalent_score = user_score
        print(f'用户等效成绩: {user_equivalent_score:.2f}分')
        print('注: 2025年分数与2024年基本持平，等效成绩与原始成绩相同')
    
    # 计算每所院校的分差
    df_filtered['分差'] = df_filtered['投档最低分'] - user_equivalent_score
    
    return df_filtered

def categorize_schools(filtered_schools):
    """
    分类院校为冲稳兜三档
    
    该函数负责根据院校的分差将筛选结果分为冲、稳、兜三个档次，
    并对每个档次的院校按分差降序排序。
    
    Args:
        filtered_schools (DataFrame): 筛选后的院校数据，包含分差列
    
    Returns:
        dict: 包含冲、稳、兜三个档次院校的字典
            格式: {'冲': DataFrame, '稳': DataFrame, '兜': DataFrame}
            若输入为空则返回空DataFrame字典
    """
    if filtered_schools.empty:
        print('没有符合条件的院校')
        return {'冲': pd.DataFrame(), '稳': pd.DataFrame(), '兜': pd.DataFrame()}
    
    # 根据分差分类院校：冲(0 < 分差 ≤ 20)、稳(-20 < 分差 ≤ 0)、兜(分差 ≤ -20)
    冲_schools = filtered_schools[(filtered_schools['分差'] > 0) & (filtered_schools['分差'] <= 20)]
    稳_schools = filtered_schools[(filtered_schools['分差'] > -20) & (filtered_schools['分差'] <= 0)]
    兜_schools = filtered_schools[filtered_schools['分差'] <= -20]
    
    # 按分差降序排序，便于查看
    冲_schools = 冲_schools.sort_values('分差', ascending=False)
    稳_schools = 稳_schools.sort_values('分差', ascending=False)
    兜_schools = 兜_schools.sort_values('分差', ascending=False)
    
    print(f'冲档院校数量: {len(冲_schools)}')
    print(f'稳档院校数量: {len(稳_schools)}')
    print(f'兜档院校数量: {len(兜_schools)}')
    
    return {'冲': 冲_schools, '稳': 稳_schools, '兜': 兜_schools}

def generate_recommendation():
    """
    生成院校推荐报告和可视化图表
    
    该函数是系统的主函数，负责协调整个推荐流程：
    1. 加载数据
    2. 获取用户输入
    3. 计算成绩浮动
    4. 筛选院校
    5. 分类院校为冲稳兜三档
    6. 生成Excel推荐报告
    7. 生成HTML可视化图表
    
    Returns:
        None: 无返回值，直接输出结果和生成文件
    """
    data_dict = load_data()
    
    print('\n=== 高考志愿推荐系统 ===')
    user_score = float(input('请输入您的高考成绩: '))
    subject = input('请输入科目类型(物理/历史): ')
    major = input('请输入您想选择的专业(留空表示不限制): ')
    
    if subject not in ['物理', '历史']:
        print('科目类型输入错误，请输入"物理"或"历史"')
        return
    
    score_float = calculate_score_float(data_dict, subject)
    
    filtered_schools = filter_schools(data_dict, user_score, subject, major, score_float)
    if filtered_schools.empty:
        print('没有符合条件的院校')
        return
    
    categorized_schools = categorize_schools(filtered_schools)
    
    # 生成Excel推荐报告
    report_path = f'{subject}类_{user_score}分_{major or "无限制"}_推荐.xlsx'
    with pd.ExcelWriter(report_path) as writer:
        for category, schools in categorized_schools.items():
            if not schools.empty:
                # 选择需要写入Excel的列
                columns = ['院校名称', '专业名称', '投档最低分', '分差', '院校类型']
                schools_to_write = schools[columns].copy()
                # 按档次写入不同工作表
                schools_to_write.to_excel(writer, sheet_name=category, index=False)

    # 生成HTML可视化图表
    chart_path = f'{subject}类_{user_score}分_{major or "无限制"}_推荐_可视化.html'

    tab = Tab()

    for category, schools in categorized_schools.items():
        if not schools.empty:
            # 取投档最低分最高的前20所院校进行可视化
            top_schools = schools.sort_values('投档最低分', ascending=False).head(20)
            
            x_data = []
            score_data = []
            diff_data = []
            
            # 准备图表数据
            for _, row in top_schools.iterrows():
                label = f"{row['院校名称']}\n{row['专业名称']}"
                x_data.append(label)
                score_data.append(row['投档最低分'])
                diff_data.append(row['分差'])
            
            # 创建柱状图
            bar = Bar()
            bar.width = "100%"
            bar.height = "800px"
            
            # 添加X轴和两个Y轴数据
            bar.add_xaxis(x_data)
            bar.add_yaxis('投档最低分', score_data)
            bar.add_yaxis('分差', diff_data, yaxis_index=1)
            
            # 配置第二个Y轴（分差）
            bar.extend_axis(
                yaxis=opts.AxisOpts(
                    name="分差",
                    type_="value",
                    position="right",
                    offset=0
                )
            )
            
            # 配置图表全局选项
            bar.set_global_opts(
                title_opts={"text": f'{subject}类_{user_score}分_{major or "无限制"}_{category}档院校', "left": "center", "top": "bottom"},
                xaxis_opts={"name": "院校-专业", "axisLabel": {"rotate": 45}},
                yaxis_opts=opts.AxisOpts(name="投档最低分", position="left"),
                tooltip_opts={"trigger": "axis"},
                legend_opts={"show": True, "pos_left": "center", "pos_top": "5%", "orient": "horizontal"},
                toolbox_opts=opts.ToolboxOpts(),
                datazoom_opts=[
                    opts.DataZoomOpts(type_="slider", range_start=0, range_end=50),
                    opts.DataZoomOpts(type_="inside", range_start=0, range_end=50)
                ]
            )
            
            # 配置系列选项
            bar.set_series_opts(
                label_opts=opts.LabelOpts(position='top')
            )
            
            # 将图表添加到标签页
            tab.add(bar, category)
    
    tab.render(chart_path)
    print(f'\n推荐报告已生成: {report_path}')
    print(f'组合可视化图表已生成: {chart_path}')
    print('图表包含冲稳兜三个档的院校推荐，可通过按钮切换查看')

if __name__ == '__main__':
    generate_recommendation()