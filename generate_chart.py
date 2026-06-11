import pandas as pd
import plotly.express as px
import os

# 设置中文字体支持
import plotly.io as pio
pio.templates.default = 'plotly_white'

# 读取Excel文件
file_path = '/Users/yuqingchen/Desktop/LX系统化/输出中间数据/历史日数据/日数据-第五步-合并处理结果FY25.xlsx'
if not os.path.exists(file_path):
    raise FileNotFoundError(f'Excel文件不存在: {file_path}')

# 读取Excel数据
df = pd.read_excel('/Users/yuqingchen/Desktop/LX系统化/输出中间数据/历史日数据/日数据-第五步-合并处理结果FY25.xlsx')

# 数据预处理
df['日期'] = pd.to_datetime(df['日期'])

# 创建交互式折线图，优化数据展示
fig = px.line(df, 
              x='日期', 
              y='数值', 
              color='项目损益表游戏名称', 
              facet_row='指标', 
              title='游戏指标趋势分析',
              labels={'数值': '指标值', '日期': '日期', '项目损益表游戏名称': '游戏名称'}, 
              hover_data={'项目损益表游戏名称': True, '指标': True, '数值': ':.2f'}, 
              template='plotly_white')

# 优化图表布局
fig.update_layout(
    height=800, 
    width=1200, 
    legend_title='游戏名称',
    hovermode='x unified',
    title_x=0.5
)

# 优化坐标轴
fig.update_xaxes(rangeslider_visible=True, title_standoff=15)
fig.update_yaxes(matches=None, showticklabels=True, title_standoff=15)

# 保存为HTML文件
fig.write_html('/Users/yuqingchen/Desktop/LX系统化/交互式折线图.html')
print('交互式折线图已生成：/Users/yuqingchen/Desktop/LX系统化/交互式折线图.html')