"""
河北省高考数据分析脚本
该脚本用于分析2024-2025年河北省高考投档数据，包括：
- 数据加载和清洗
- 静态图表生成（matplotlib/seaborn）
- 交互式图表生成（pyecharts）
- 专业分析功能
"""
# 数据处理库
import pandas as pd
import numpy as np
# 静态图表库
import matplotlib.pyplot as plt
import seaborn as sns
# 交互式图表库
from pyecharts.charts import Line, Scatter, Bar, HeatMap, Tab, Pie
from pyecharts import options as opts
# 词云生成库
from wordcloud import WordCloud
# 系统库
import os
import warnings
import re
# 忽略警告信息，避免输出过多提示
warnings.filterwarnings('ignore')
# 设置matplotlib中文字体，解决中文显示问题
plt.rcParams['font.sans-serif'] = ['SimHei', 'WenQuanYi Micro Hei', 'Heiti TC']
plt.rcParams['axes.unicode_minus'] = False  # 解决负号显示问题
# 创建输出目录：静态图表和交互式图表分别存储
os.makedirs('static_charts', exist_ok=True)
os.makedirs('interactive_charts', exist_ok=True)
def get_title_opts(title_text):
    """
    生成标题配置选项
    Args:
        title_text (str): 标题文本内容
    Returns:
        dict: 包含标题配置的字典，包括文本、位置等信息
    """
    return {"text": title_text, "left": "center", "top": "bottom"}
def load_and_clean_data():
    """
    加载并清洗高考数据
    该函数从Excel文件中读取高考投档数据和一分一档表数据，
    进行数据类型转换、缺失值处理等清洗操作，最终返回
    处理后的数据集。
    Returns:
        dict: 包含各年份、各科类数据的字典，键为数据标识，值为DataFrame
    """
    data_dict = {}  # 存储所有加载的数据
    # 定义需要加载的投档数据文件映射
    投档_files = {
        '2024物理': '2024物理_投档_添加院校类型.xlsx',
        '2024历史': '2024历史_投档_添加院校类型.xlsx',
        '2025物理': '2025物理_投档_添加院校类型.xlsx',
        '2025历史': '2025历史_投档_添加院校类型.xlsx',
        '2025一分一档': '2025一分一档表.xlsx'
    }
    # 循环加载投档数据文件
    for key, file in 投档_files.items():
        try:
            print(f'正在读取 {key} 数据...')
            df = pd.read_excel(file)
            # 清洗投档最低分：转换为数值类型，删除缺失值
            if '投档最低分' in df.columns:
                df['投档最低分'] = pd.to_numeric(df['投档最低分'], errors='coerce')
                df = df.dropna(subset=['投档最低分'])
            # 将院校类型转换为分类类型，节省内存
            if '院校类型' in df.columns:
                df['院校类型'] = df['院校类型'].astype('category')
            # 删除专业名称为空的记录
            if '专业名称' in df.columns:
                df = df.dropna(subset=['专业名称'])
            data_dict[key] = df
            print(f'{key} 数据读取完成，共 {len(df)} 条记录')
        except Exception as e:
            print(f'加载 {key} 数据失败: {e}')
    # 单独处理一分一档表数据
    try:
        print('正在读取 2025一分一档表 数据...')
        # 注意：这里使用了硬编码路径，可能需要根据实际情况调整
        df_2025 = pd.read_excel(r'C:\Users\Administrator\Desktop\aaa\2025一分一档表.xlsx', header=2)
        # 提取分数列并转换为数值类型
        df_2025['分数'] = pd.to_numeric(df_2025.iloc[:, 0], errors='coerce')
        # 提取物理类人数
        df_2025['物理人数'] = pd.to_numeric(df_2025.iloc[:, 1], errors='coerce')
        # 如果存在历史类数据，则提取
        if len(df_2025.columns) >= 4:
            df_2025['历史人数'] = pd.to_numeric(df_2025.iloc[:, 3], errors='coerce')
        # 处理物理类数据：清洗并排序
        df_physics = df_2025[['分数', '物理人数']].copy()
        df_physics = df_physics.dropna(subset=['分数', '物理人数'])
        df_physics = df_physics[df_physics['分数'] > 0]  # 过滤无效分数
        df_physics = df_physics[df_physics['物理人数'] > 0]  # 过滤无效人数
        df_physics = df_physics.sort_values('分数', ascending=False)  # 按分数降序排列
        # 处理历史类数据：从第24行开始（跳过物理类数据），清洗并排序
        df_history = df_2025.iloc[24:][['分数', '历史人数']].copy()
        df_history = df_history.dropna(subset=['分数', '历史人数'])
        df_history = df_history[df_history['分数'] > 0]
        df_history = df_history[df_history['历史人数'] > 0]
        df_history = df_history.sort_values('分数', ascending=False)
        # 将处理后的数据存入字典
        data_dict['2025一分一档_物理'] = df_physics
        data_dict['2025一分一档_历史'] = df_history
        print(f'2025一分一档表物理数据读取完成，共 {len(df_physics)} 条记录')
        print(f'2025一分一档表历史数据读取完成，共 {len(df_history)} 条记录')
    except Exception as e:
        print(f'加载 2025一分一档表 数据失败: {e}')
    return data_dict
def plot_score_distribution(data_dict):
    """
    绘制分数分布核密度图
    使用核密度估计（KDE）方法绘制2024-2025年物理类和历史类
    投档最低分的概率密度分布，用于对比不同年份和科类的分数分布特征。
    Args:
        data_dict (dict): 包含各年份、各科类数据的字典
    """
    plt.figure(figsize=(12, 8))
    # 绘制物理类数据：2024年实线，2025年虚线
    if '2024物理' in data_dict:
        sns.kdeplot(data_dict['2024物理']['投档最低分'], label='2024物理类', linewidth=2)
    if '2025物理' in data_dict:
        sns.kdeplot(data_dict['2025物理']['投档最低分'], label='2025物理类', linewidth=2, linestyle='--')
    # 绘制历史类数据：使用绿色，2024年实线，2025年虚线
    if '2024历史' in data_dict:
        sns.kdeplot(data_dict['2024历史']['投档最低分'], label='2024历史类', linewidth=2, color='green')
    if '2025历史' in data_dict:
        sns.kdeplot(data_dict['2025历史']['投档最低分'], label='2025历史类', linewidth=2, linestyle='--', color='green')
    # 设置图表标题和标签
    plt.title('2024-2025年河北省高考投档分数分布对比', fontsize=16)
    plt.xlabel('投档最低分', fontsize=12)
    plt.ylabel('密度', fontsize=12)
    plt.legend(fontsize=10)
    plt.grid(alpha=0.3)  # 添加网格线，透明度0.3
    plt.tight_layout()
    plt.savefig('static_charts/分数分布核密度图.png', dpi=300)
    print('分数分布核密度图已保存')
def plot_score_segment_bar(data_dict):
    """
    绘制分数段人数分布柱状图
    将分数按区间分段，统计各分数段的人数分布，并计算高分段（600分以上）占比。
    Args:
        data_dict (dict): 包含各年份、各科类数据的字典
    """
    if '2025一分一档' not in data_dict:
        print('一分一档表数据不存在')
        return
    
    df = data_dict['2025一分一档']
    # 定义分数段区间和标签
    bins = [0, 400, 450, 500, 550, 600, 650, 750]
    labels = ['0-400', '400-450', '450-500', '500-550', '550-600', '600-650', '650-750']
    if '人数' in df.columns:
        # 将分数分段，right=False表示左闭右开区间
        df['分数段'] = pd.cut(df['分数'], bins=bins, labels=labels, right=False)
        # 按分数段分组，统计各段人数总和
        segment_counts = df.groupby('分数段')['人数'].sum()
        plt.figure(figsize=(12, 8))
        ax = segment_counts.plot(kind='bar', color='skyblue')
        # 计算600分以上人数占比
        high_score_total = segment_counts['600-650'] + segment_counts['650-750']
        total = segment_counts.sum()
        high_score_ratio = (high_score_total / total) * 100
        plt.title(f'2025年河北省高考分数段人数分布 (600分以上占比: {high_score_ratio:.2f}%)', fontsize=16)
        plt.xlabel('分数段', fontsize=12)
        plt.ylabel('人数', fontsize=12)
        plt.grid(axis='y', alpha=0.3)
        # 在柱状图上标注数值
        for i, v in enumerate(segment_counts):
            ax.text(i, v + 100, str(v), ha='center', fontsize=10)
        plt.tight_layout()
        plt.savefig('static_charts/分数段人数柱状图.png', dpi=300)
        print('分数段人数柱状图已保存')
def plot_institution_type_bar(data_dict):
    """
    绘制院校类型分布柱状图
    统计不同院校类型（985、211、普通等）在各年份、各科类中的投档数量分布。
    Args:
        data_dict (dict): 包含各年份、各科类数据的字典
    """
    all_data = []
    # 遍历所有年份和科类，统计院校类型分布
    for subject in ['物理', '历史']:
        for year in ['2024', '2025']:
            key = f'{year}{subject}'
            if key in data_dict:
                df = data_dict[key]
                if '院校类型' in df.columns:
                    # 统计各院校类型的数量
                    type_counts = df['院校类型'].value_counts()
                    for type_name, count in type_counts.items():
                        all_data.append({'年份科目': f'{year}{subject}', '院校类型': type_name, '投档数量': count})
    if all_data:
        df_combined = pd.DataFrame(all_data)
        
        plt.figure(figsize=(16, 10))
        # 使用seaborn绘制分组柱状图，按年份科目分组
        sns.barplot(x='院校类型', y='投档数量', hue='年份科目', data=df_combined)
        plt.title('2024-2025年河北省高考院校类型分布', fontsize=16)
        plt.xlabel('院校类型', fontsize=12)
        plt.ylabel('投档数量', fontsize=12)
        plt.xticks(rotation=45, fontsize=10)  # x轴标签旋转45度，避免重叠
        plt.legend(title='年份-科目', loc='upper right')
        plt.grid(axis='y', alpha=0.3)
        plt.tight_layout()
        plt.savefig('static_charts/院校类型柱状图组合.png', dpi=300)
        print('院校类型柱状图组合已保存')
def plot_score_boxplot(data_dict):
    """
    绘制院校分数箱线图
    
    对比985/211院校与非985/211院校在不同年份、不同科类中的投档最低分分布情况。
    箱线图可以显示中位数、四分位数、异常值等统计信息。
    
    Args:
        data_dict (dict): 包含各年份、各科类数据的字典
    """
    all_data = []
    # 遍历所有年份和科类，准备数据
    for subject in ['物理', '历史']:
        for year in ['2024', '2025']:
            key = f'{year}{subject}'
            if key in data_dict:
                df = data_dict[key]
                if '院校类型' in df.columns and '投档最低分' in df.columns:
                    # 将院校类型简化为985/211和非985/211两类
                    df['是否985211'] = df['院校类型'].apply(lambda x: '985/211' if any(t in str(x) for t in ['985', '211']) else '非985/211')
                    df['年份科目'] = f'{year}{subject}'
                    all_data.append(df)
    if all_data:
        combined_df = pd.concat(all_data)
        
        plt.figure(figsize=(16, 10))
        # 绘制分组箱线图，按年份科目分组，按是否985/211着色
        sns.boxplot(x='年份科目', y='投档最低分', hue='是否985211', data=combined_df)
        plt.title('2024-2025年河北省高考985/211与非985/211院校分数对比', fontsize=16)
        plt.xlabel('年份-科目', fontsize=12)
        plt.ylabel('投档最低分', fontsize=12)
        plt.legend(title='院校类型', loc='upper right')
        plt.grid(alpha=0.3)
        plt.tight_layout()
        plt.savefig('static_charts/院校分数箱线图组合.png', dpi=300)
        print('院校分数箱线图组合已保存')
def plot_wordcloud(data_dict):
    """
    生成院校名称词云图
    根据各院校的投档计划数（出现频次）生成词云图，字体大小反映投档数量。
    Args:
        data_dict (dict): 包含各年份、各科类数据的字典
    """
    for subject in ['物理', '历史']:
        for year in ['2024', '2025']:
            key = f'{year}{subject}'
            if key in data_dict:
                df = data_dict[key]
                if '院校名称' in df.columns:
                    try:
                        # 统计各院校名称的出现次数（投档计划数），取前100名
                        uni_counts = df['院校名称'].value_counts().head(100)
                        
                        # 创建词云对象，设置参数
                        wc = WordCloud(
                            width=1200,
                            height=800,
                            background_color='white',
                            font_path='C:/Windows/Fonts/simhei.ttf',  # 使用中文字体
                            max_words=100,
                            max_font_size=100,
                            random_state=42  # 设置随机种子，保证结果可复现
                        )
                        # 根据频次生成词云
                        wc.generate_from_frequencies(uni_counts)
                        plt.figure(figsize=(12, 8))
                        plt.imshow(wc, interpolation='bilinear')
                        plt.axis('off')  # 隐藏坐标轴
                        plt.title(f'{year}年河北省{subject}类院校名称投档计划数词云', fontsize=16)
                        plt.tight_layout()
                        plt.savefig(f'static_charts/{year}{subject}类院校名称词云.png', dpi=300)
                        print(f'{year}{subject}类院校名称词云已保存')
                    except Exception as e:
                        print(f'生成 {year}{subject} 类院校名称词云失败: {e}')
def create_score_comparison_chart(data_dict):
    """
    创建分数对比折线图（交互式）
    使用pyecharts生成交互式折线图，对比2024-2025年各科类的平均投档最低分变化趋势。
    Args:
        data_dict (dict): 包含各年份、各科类数据的字典
    """
    for subject in ['物理', '历史']:
        try:
            print(f'正在生成 {subject} 类分数对比折线图...')
            
            years = ['2024', '2025']
            avg_scores = []
            
            # 计算各年份的平均投档最低分
            for year in years:
                key = f'{year}{subject}'
                if key in data_dict:
                    avg_score = data_dict[key]['投档最低分'].mean()
                    avg_scores.append(avg_score)
                else:
                    avg_scores.append(0)  # 如果数据不存在，填充0
            
            # 创建pyecharts折线图对象
            line = Line()
            line.width = "100%"
            line.height = "600px"
            
            # 添加x轴（年份）和y轴（平均分数）数据
            line.add_xaxis(years)
            line.add_yaxis(f'{subject}类平均分数', avg_scores, 
                          label_opts={"show": True}, 
                          tooltip_opts={"trigger": "axis"})
            
            # 设置全局选项：标题、坐标轴、提示框、图例
            line.set_global_opts(
                title_opts=get_title_opts(f'2024-2025年河北省{subject}类投档分数对比'),
                xaxis_opts={"name": "年份"},
                yaxis_opts={"name": "平均投档最低分"},
                tooltip_opts={"trigger": "axis"},
                legend_opts=opts.LegendOpts(pos_right="10%")
            )
            
            # 渲染并保存为HTML文件
            output_path = f'interactive_charts/{subject}类分数对比折线图.html'
            line.render(output_path)
            print(f'{subject}类分数对比折线图已保存为 {output_path}')
        except Exception as e:
            print(f'生成 {subject} 类分数对比折线图失败: {e}')

def create_score_segment_rose(data_dict):
    """
    创建分数段分布南丁格尔玫瑰图（交互式）
    
    使用pyecharts生成南丁格尔玫瑰图，展示各分数段的人数分布。
    玫瑰图是饼图的变种，扇形的半径反映数值大小。
    
    Args:
        data_dict (dict): 包含各年份、各科类数据的字典
    """
    for subject in ['物理', '历史']:
        key = f'2025一分一档_{subject}'
        if key in data_dict:
            try:
                print(f'正在生成{subject}类一分一档表南丁格尔玫瑰图...')
                df = data_dict[key]
                
                if '分数' in df.columns:
                    # 根据科目类型选择对应的人数列
                    count_col = '物理人数' if subject == '物理' else '历史人数'
                    if count_col in df.columns:
                        # 定义分数段区间
                        bins = [0, 400, 450, 500, 550, 600, 650, 700, 750]
                        labels = ['0-400', '400-450', '450-500', '500-550', '550-600', '600-650', '650-700', '700-750']
                        
                        # 将分数分段并统计各段人数总和
                        df['分数段'] = pd.cut(df['分数'], bins=bins, labels=labels, right=False)
                        segment_data = df.groupby('分数段').agg({count_col: 'sum'}).reset_index()
                        
                        # 准备饼图数据：格式为[标签, 数值]
                        pie_data = []
                        for _, row in segment_data.iterrows():
                            pie_data.append([row['分数段'], row[count_col]])
                        
                        # 创建pyecharts饼图对象
                        pie = Pie()
                        pie.width = "100%"
                        pie.height = "800px"
                        
                        # 添加数据，设置为玫瑰图类型（rosetype="radius"）
                        pie.add(
                            f"{subject}类分数段人数",
                            pie_data,
                            radius=["30%", "70%"],  # 内半径30%，外半径70%
                            rosetype="radius"  # 半径型玫瑰图，半径反映数值
                        )
                        
                        # 设置全局选项
                        pie.set_global_opts(
                            title_opts=get_title_opts(f'2025年河北省高考{subject}类一分一档表分数段分布'),
                            legend_opts={"show": True, "orient": "vertical", "left": "left"}
                        )
                        
                        # 设置系列选项：标签格式
                        pie.set_series_opts(
                            label_opts={"formatter": "{b}: {c}人\n占比: {d}%"}
                        )
                        
                        # 渲染并保存
                        output_path = f'interactive_charts/{subject}类一分一档表玫瑰图.html'
                        pie.render(output_path)
                        print(f'{subject}类一分一档表南丁格尔玫瑰图已保存为 {output_path}')
            except Exception as e:
                print(f'生成{subject}类一分一档表南丁格尔玫瑰图失败: {e}')

def create_heatmap(data_dict):
    """
    创建分数段人数分布热力图（交互式）
    
    使用pyecharts生成热力图，通过颜色深浅直观展示各分数段的人数分布情况。
    
    Args:
        data_dict (dict): 包含各年份、各科类数据的字典
    """
    for subject in ['物理', '历史']:
        key = f'2025一分一档_{subject}'
        if key in data_dict:
            try:
                print(f'正在生成{subject}类一分一档表热力图...')
                df = data_dict[key]
                
                if '分数' in df.columns:
                    # 根据科目类型选择对应的人数列
                    count_col = '物理人数' if subject == '物理' else '历史人数'
                    if count_col in df.columns:
                        # 将分数分成20个区间
                        score_bins = pd.cut(df['分数'], bins=20, precision=0)
                        # 生成分数段标签，格式为"下限-上限"
                        score_labels = score_bins.apply(lambda x: f"{int(x.left)}-{int(x.right)}")
                        
                        df['分数段'] = score_labels
                        # 按分数段分组，统计人数总和
                        segment_data = df.groupby('分数段').agg({count_col: 'sum', '分数': 'mean'}).reset_index()
                        
                        # 准备热力图数据：格式为[x轴索引, y轴索引, 数值]
                        heatmap_data = []
                        for i, row in segment_data.iterrows():
                            heatmap_data.append([i, 0, row[count_col]])
                        
                        # 创建pyecharts热力图对象
                        heatmap = HeatMap()
                        heatmap.width = "100%"
                        heatmap.height = "600px"
                        
                        # 添加x轴和y轴数据
                        heatmap.add_xaxis(segment_data['分数段'].tolist())
                        heatmap.add_yaxis("人数", [""], heatmap_data)
                        
                        # 设置全局选项
                        heatmap.set_global_opts(
                            title_opts=get_title_opts(f'2025年河北省高考{subject}类一分一档表热力图'),
                            xaxis_opts={"name": "分数段", "type": "category", "splitArea": {"show": True}},
                            yaxis_opts={"name": "人数", "type": "category", "splitArea": {"show": True}},
                            # 设置视觉映射：颜色映射范围，可交互调整
                            visualmap_opts={"min": 0, "max": max(segment_data[count_col]), "calculable": True},
                            # 设置提示框格式
                            tooltip_opts={"trigger": "item", "formatter": lambda params: f"分数段: {params.value[0]}<br/>" +
                                                                                              f"人数: {params.value[2]}"}
                        )
                        
                        # 渲染并保存
                        output_path = f'interactive_charts/{subject}类一分一档表热力图.html'
                        heatmap.render(output_path)
                        print(f'{subject}类一分一档表热力图已保存为 {output_path}')
            except Exception as e:
                print(f'生成{subject}类一分一档表热力图失败: {e}')

def plot_score_distribution_area(data_dict):
    """
    绘制考生成绩分布面积图
    
    使用面积图展示不同年份、不同科类的分数分布密度，通过填充区域
    直观对比分布差异。
    
    Args:
        data_dict (dict): 包含各年份、各科类数据的字典
    """
    print('正在生成高考科考生成绩分布面积图...')
    
    subjects = ['物理', '历史']
    years = ['2024', '2025']
    
    plt.figure(figsize=(14, 8))
    
    # 为每个科类创建一个子图
    for i, subject in enumerate(subjects):
        plt.subplot(1, 2, i+1)
        
        # 在同一子图中绘制不同年份的数据
        for year in years:
            key = f'{year}{subject}'
            if key in data_dict:
                df = data_dict[key]
                if not df.empty and '投档最低分' in df.columns:
                    # 清洗数据：删除缺失值和无效值
                    valid_scores = df['投档最低分'].dropna()
                    valid_scores = valid_scores[valid_scores > 0]
                    
                    if not valid_scores.empty:
                        # 创建10分一档的分数区间
                        bins = range(int(valid_scores.min()), int(valid_scores.max()) + 10, 10)
                        # 计算直方图，使用密度模式（density=True）
                        counts, bin_edges = np.histogram(valid_scores, bins=bins, density=True)
                        
                        # 准备绘图数据：x为区间中点，y为密度值
                        x = bin_edges[:-1]
                        y = counts
                        
                        # 绘制填充区域（面积图）
                        plt.fill_between(x, y, alpha=0.5, label=f'{year}年')
        
        plt.title(f'{subject}类考生成绩分布面积图', fontsize=14)
        plt.xlabel('分数', fontsize=12)
        plt.ylabel('分布密度', fontsize=12)
        plt.legend(fontsize=10)
        plt.grid(alpha=0.3)
    
    plt.tight_layout()
    output_path = 'static_charts/高考科考生成绩分布面积图.png'
    plt.savefig(output_path, dpi=300)
    print(f'高考科考生成绩分布面积图已保存为 {output_path}')
    plt.close()

def plot_score_distribution_by_count(data_dict):
    """
    绘制按人数分析的分数分布图表
    
    基于一分一档表数据，绘制两个子图：
    1. 分数-人数折线图：展示每个分数对应的人数
    2. 分数段人数柱状图：将分数分段（20分一段），统计各段人数
    
    Args:
        data_dict (dict): 包含各年份、各科类数据的字典
    """
    print('正在生成高考科考生成绩分布按人数分析图表...')
    
    # 处理物理类数据
    if '2025一分一档_物理' in data_dict:
        df_physics = data_dict['2025一分一档_物理']
        if not df_physics.empty:
            plt.figure(figsize=(14, 10))
            
            # 子图1：分数-人数折线图
            plt.subplot(2, 1, 1)
            plt.plot(df_physics['分数'], df_physics['物理人数'], 'b-', linewidth=2)
            plt.fill_between(df_physics['分数'], df_physics['物理人数'], alpha=0.3, color='blue')
            plt.title('2025年河北省高考物理类一分一档分数-人数分布', fontsize=16)
            plt.xlabel('分数', fontsize=12)
            plt.ylabel('人数', fontsize=12)
            plt.grid(alpha=0.3)
            
            # 子图2：分数段人数柱状图
            plt.subplot(2, 1, 2)
            
            # 定义20分一档的分数区间（300-750分）
            bins = range(300, 751, 20)
            labels = [f'{i}-{i+19}' for i in bins[:-1]]
            
            # 将分数分段并统计各段人数总和
            df_physics['分数段'] = pd.cut(df_physics['分数'], bins=bins, labels=labels, right=False)
            segment_counts = df_physics.groupby('分数段')['物理人数'].sum()
            
            ax = segment_counts.plot(kind='bar', color='green')
            plt.title('2025年河北省高考物理类分数段人数分布（详细分段）', fontsize=16)
            plt.xlabel('分数段', fontsize=12)
            plt.ylabel('人数', fontsize=12)
            plt.xticks(rotation=45, fontsize=10)
            plt.grid(axis='y', alpha=0.3)
            
            # 在柱状图上标注数值
            for i, v in enumerate(segment_counts):
                ax.text(i, v + 50, str(v), ha='center', fontsize=9)
            
            plt.tight_layout()
            output_path = 'static_charts/高考物理类成绩分布按人数分析.png'
            plt.savefig(output_path, dpi=300)
            print(f'高考物理类成绩分布按人数分析图表已保存为 {output_path}')
            plt.close()
    
    # 处理历史类数据（逻辑与物理类相同）
    if '2025一分一档_历史' in data_dict:
        df_history = data_dict['2025一分一档_历史']
        if not df_history.empty:
            plt.figure(figsize=(14, 10))
            
            plt.subplot(2, 1, 1)
            plt.plot(df_history['分数'], df_history['历史人数'], 'r-', linewidth=2)
            plt.fill_between(df_history['分数'], df_history['历史人数'], alpha=0.3, color='red')
            plt.title('2025年河北省高考历史类一分一档分数-人数分布', fontsize=16)
            plt.xlabel('分数', fontsize=12)
            plt.ylabel('人数', fontsize=12)
            plt.grid(alpha=0.3)
            
            plt.subplot(2, 1, 2)
            
            bins = range(300, 751, 20)
            labels = [f'{i}-{i+19}' for i in bins[:-1]]
            
            df_history['分数段'] = pd.cut(df_history['分数'], bins=bins, labels=labels, right=False)
            segment_counts = df_history.groupby('分数段')['历史人数'].sum()
            
            ax = segment_counts.plot(kind='bar', color='orange')
            plt.title('2025年河北省高考历史类分数段人数分布（详细分段）', fontsize=16)
            plt.xlabel('分数段', fontsize=12)
            plt.ylabel('人数', fontsize=12)
            plt.xticks(rotation=45, fontsize=10)
            plt.grid(axis='y', alpha=0.3)
            
            for i, v in enumerate(segment_counts):
                ax.text(i, v + 20, str(v), ha='center', fontsize=9)
            
            plt.tight_layout()
            output_path = 'static_charts/高考历史类成绩分布按人数分析.png'
            plt.savefig(output_path, dpi=300)
            print(f'高考历史类成绩分布按人数分析图表已保存为 {output_path}')
            plt.close()

def plot_institution_avg_score_ranking(data_dict):
    """
    绘制院校平均分排名图表
    
    按院校类型分组，计算各院校的平均投档最低分，并生成排名图表。
    同时生成所有院校的综合排名图表。
    
    Args:
        data_dict (dict): 包含各年份、各科类数据的字典
    """
    print('正在生成院校平均分排名图表...')
    
    all_data = []
    # 收集所有年份和科类的数据
    for key in data_dict:
        if key in ['2024物理', '2025物理', '2024历史', '2025历史']:
            df = data_dict[key]
            if not df.empty and '院校名称' in df.columns and '投档最低分' in df.columns and '院校类型' in df.columns:
                # 按院校类型和院校名称分组，计算平均投档最低分
                uni_avg_scores = df.groupby(['院校类型', '院校名称'])['投档最低分'].mean().reset_index()
                uni_avg_scores['年份科目'] = key
                all_data.append(uni_avg_scores)
    
    if not all_data:
        print('院校数据不足，无法生成排名图表')
        return
    
    combined_df = pd.concat(all_data)
    
    # 按院校类型分组，为每种类型生成排名图表
    type_groups = combined_df.groupby('院校类型')
    
    for type_name, group_data in type_groups:
        # 计算各院校在所有年份和科类中的平均分
        overall_avg = group_data.groupby('院校名称')['投档最低分'].mean().reset_index()
        overall_avg = overall_avg.sort_values('投档最低分', ascending=False)  # 按分数降序排列
        
        top_20 = overall_avg.head(20)  # 取前20名
        
        plt.figure(figsize=(16, 10))
        
        # 绘制水平柱状图
        bars = plt.barh(top_20['院校名称'], top_20['投档最低分'], color='skyblue')
        
        # 在柱状图上标注分数值
        for i, (_, row) in enumerate(top_20.iterrows()):
            plt.text(row['投档最低分'] + 0.5, i, f"{row['投档最低分']:.1f}", va='center')
        
        plt.title(f'{type_name}院校专业平均分排名（前20名）', fontsize=16)
        plt.xlabel('平均投档最低分', fontsize=12)
        plt.ylabel('院校名称', fontsize=12)
        plt.gca().invert_yaxis()  # 反转y轴，使最高分在上方
        plt.grid(axis='x', alpha=0.3)
        plt.tight_layout()
        
        output_path = f'static_charts/{type_name}_院校平均分排名.png'
        plt.savefig(output_path, dpi=300)
        print(f'{type_name}院校平均分排名图表已保存为 {output_path}')
        plt.close()
    
    # 生成所有院校的综合排名（不分类型）
    overall_all = combined_df.groupby('院校名称')['投档最低分'].mean().reset_index()
    overall_all = overall_all.sort_values('投档最低分', ascending=False).head(30)  # 取前30名
    
    plt.figure(figsize=(16, 12))
    bars = plt.barh(overall_all['院校名称'], overall_all['投档最低分'], color='lightgreen')
    
    for i, (_, row) in enumerate(overall_all.iterrows()):
        plt.text(row['投档最低分'] + 0.5, i, f"{row['投档最低分']:.1f}", va='center')
    
    plt.title('所有院校专业平均分综合排名（前30名）', fontsize=16)
    plt.xlabel('平均投档最低分', fontsize=12)
    plt.ylabel('院校名称', fontsize=12)
    plt.gca().invert_yaxis()
    plt.grid(axis='x', alpha=0.3)
    plt.tight_layout()
    
    output_path = 'static_charts/所有院校平均分综合排名.png'
    plt.savefig(output_path, dpi=300)
    print(f'所有院校平均分综合排名图表已保存为 {output_path}')
    plt.close()

def analyze_major(data_dict):
    """
    专业分析功能
    
    根据用户输入的专业名称和科目类型，查找匹配的专业数据，
    按院校类型分组，生成交互式图表（玫瑰图或条形图）展示
    不同院校该专业的投档最低分对比。
    
    如果匹配的专业数量<=10，使用玫瑰图；否则使用条形图。
    
    Args:
        data_dict (dict): 包含各年份、各科类数据的字典
    """
    print('\n开始专业分析...')
    
    # 获取用户输入
    major_name = input('请输入专业名称: ').strip()
    subject = input('请输入科目类型 (物理/历史): ').strip()
    
    if subject not in ['物理', '历史']:
        print('科目类型输入错误，请输入"物理"或"历史"')
        return
    
    years = ['2024', '2025']
    all_data = []
    
    # 遍历所有年份，查找匹配的专业
    for year in years:
        key = f'{year}{subject}'
        if key in data_dict:
            df = data_dict[key].copy()
            
            if '专业名称' in df.columns:
                # 定义专业名称匹配函数
                def match_major(professional_name):
                    """
                    匹配专业名称
                    
                    支持两种匹配方式：
                    1. 直接包含用户输入的专业名称
                    2. 去除括号内容后包含用户输入的专业名称
                    """
                    p_name = str(professional_name)
                    # 直接匹配
                    if major_name in p_name:
                        return True
                    # 去除括号内容后匹配（如"计算机科学与技术(软件工程)"）
                    base_name = re.sub(r'\s*\(.*?\)\s*', '', p_name)
                    if major_name in base_name:
                        return True
                    return False
                
                # 应用匹配函数，筛选数据
                mask = df['专业名称'].apply(match_major)
                matched_df = df[mask].copy()
                
                if not matched_df.empty:
                    matched_df['年份'] = year
                    all_data.append(matched_df)
    
    if not all_data:
        print(f'未找到包含"{major_name}"的专业数据')
        return
    
    combined_df = pd.concat(all_data)
    
    # 按院校类型分组分析
    if '院校类型' in combined_df.columns:
        type_groups = combined_df.groupby('院校类型')
        
        os.makedirs('interactive_charts', exist_ok=True)
        
        for type_name, group_data in type_groups:
            print(f'\n正在分析 {type_name} 类型院校...')
            
            # 准备绘图数据
            plot_data = []
            for _, row in group_data.iterrows():
                plot_data.append({
                    '院校名称': row['院校名称'],
                    '专业名称': row['专业名称'],
                    '投档最低分': row['投档最低分'],
                    '年份': row['年份']
                })
            
            plot_df = pd.DataFrame(plot_data)
            plot_df = plot_df.sort_values('投档最低分', ascending=False)
            
            # 如果数据量少（<=10），使用玫瑰图
            if len(plot_df) <= 10:
                pie_data = []
                for _, row in plot_df.iterrows():
                    label = f"{row['院校名称']}\n{row['专业名称']}\n分数: {row['投档最低分']}"
                    pie_data.append([label, row['投档最低分']])
                
                pie = Pie()
                pie.width = "100%"
                pie.height = "800px"
                
                pie.add(
                    "投档最低分",
                    pie_data,
                    radius=["30%", "70%"],
                    rosetype="radius"
                )
                
                pie.set_global_opts(
                    title_opts=get_title_opts(f"{major_name}专业 - {type_name}院校投档最低分对比"), 
                    legend_opts={"show": True, "pos_left": "center", "pos_top": "5%", "orient": "horizontal", "name": "院校专业"}
                )
                
                pie.set_series_opts(
                    label_opts={"formatter": "{b}"}
                )
                
                output_path = f'interactive_charts/{major_name}_{subject}_{type_name}_玫瑰图.html'
                pie.render(output_path)
                print(f'{type_name}院校南丁格尔玫瑰图已保存为 {output_path}')
            else:
                # 如果数据量大（>10），使用条形图，并支持年份对比
                x_data = []
                y_data_2024 = []
                y_data_2025 = []
                
                # 按院校和专业分组，提取各年份的分数
                for (uni_name, major), group in plot_df.groupby(['院校名称', '专业名称']):
                    label = f"{uni_name}\n{major}"
                    x_data.append(label)
                    
                    # 提取2024年分数
                    score_2024 = group[group['年份'] == '2024']['投档最低分'].values
                    y_data_2024.append(score_2024[0] if len(score_2024) > 0 else 0)
                    
                    # 提取2025年分数
                    score_2025 = group[group['年份'] == '2025']['投档最低分'].values
                    y_data_2025.append(score_2025[0] if len(score_2025) > 0 else 0)
                
                bar = Bar()
                bar.width = "100%"
                bar.height = "800px"
                
                bar.add_xaxis(x_data)
                bar.add_yaxis("2024年", y_data_2024)
                bar.add_yaxis("2025年", y_data_2025)
                
                bar.set_global_opts(
                    title_opts=get_title_opts(f"{major_name}专业 - {type_name}院校投档最低分对比"), 
                    xaxis_opts={"name": "院校-专业", "axisLabel": {"rotate": 45}},  # x轴标签旋转45度
                    yaxis_opts={"name": "投档最低分"},
                    tooltip_opts={"trigger": "axis"},
                    legend_opts={"show": True, "pos_left": "center", "pos_top": "5%", "orient": "horizontal"},
                    # 添加数据缩放功能，方便查看大量数据
                    datazoom_opts=[
                        opts.DataZoomOpts(type_="slider", range_start=0, range_end=50),  # 滑动条缩放
                        opts.DataZoomOpts(type_="inside", range_start=0, range_end=50)   # 内置缩放
                    ]
                )
                
                output_path = f'interactive_charts/{major_name}_{subject}_{type_name}_条形图.html'
                bar.render(output_path)
                print(f'{type_name}院校条形图已保存为 {output_path}')
    
    print('\n专业分析完成！')
    print('专业分析图表已保存到 interactive_charts 目录')

def main():
    """
    主函数
    
    执行完整的数据分析流程：
    1. 加载和清洗数据
    2. 生成静态图表（matplotlib/seaborn）
    3. 生成交互式图表（pyecharts）
    4. 执行专业分析（交互式输入）
    """
    print('开始河北省高考数据分析...')
    
    # 步骤1：加载和清洗数据
    data_dict = load_and_clean_data()
    
    # 步骤2：生成静态可视化图表
    print('\n开始静态可视化分析...')
    plot_score_distribution(data_dict)  # 分数分布核密度图
    plot_score_segment_bar(data_dict)  # 分数段人数柱状图
    plot_institution_type_bar(data_dict)  # 院校类型分布柱状图
    plot_score_boxplot(data_dict)  # 院校分数箱线图
    plot_wordcloud(data_dict)  # 院校名称词云图
    plot_score_distribution_area(data_dict)  # 成绩分布面积图
    plot_score_distribution_by_count(data_dict)  # 按人数分析的分布图
    plot_institution_avg_score_ranking(data_dict)  # 院校平均分排名图
    
    # 步骤3：生成交互式可视化图表
    print('\n开始交互可视化分析...')
    create_score_comparison_chart(data_dict)  # 分数对比折线图
    create_score_segment_rose(data_dict)  # 分数段分布玫瑰图
    create_heatmap(data_dict)  # 分数段分布热力图
    
    # 步骤4：专业分析（需要用户交互输入）
    analyze_major(data_dict)
    
    print('\n所有分析任务已完成！')

if __name__ == '__main__':
    main()