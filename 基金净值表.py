import plotly.graph_objects as go
import pandas as pd

df = pd.read_excel('datas.xlsx')  # 读取csv文件
df['日期'] = pd.to_datetime(df['日期'])  # 把日期列变为日期数据

# 计算最新数据的范围（最后30个）
latest_start = df['日期'].iloc[-5]  # 最新的开始数据
latest_end = df['日期'].iloc[-1]  # 最末尾的结束数据

Last_value = df['净值'].iloc[-1]  # 设置最后一个净值为对比基准点
print(Last_value)

df_with_share = df[df['份额'].notna()]  # 获取份额不为空的点位置

color_list = ['red' if round(val*0.08+val, 4) < Last_value else 'black' for val in df_with_share['净值']]  # 设置红色为可卖点，当净值*8%低于当前净值时，此点收益为8%以上
print(color_list)

fig = go.Figure()  # 创建图表（先初始化一个空图）

# 1. 添加线（只显示线，不显示点）
fig.add_trace(go.Scatter(
    x=df['日期'],  # 设置x轴数据
    y=df['净值'],  # 设置y轴数据

    mode='lines', # 设置模式（现在为线模式）
    name='净值趋势',  # 设置线段名称

    line=dict(
        color='blue',  # 线的颜色
        width=2,  # 线的宽度
        dash='solid'  # 线的类型（solid/dashed/dotted等）
    )
))

# 2. 添加点（只显示点，不显示线）
fig.add_trace(go.Scatter(
    x=df_with_share['日期'],  # 设置x轴数据
    y=df_with_share['净值'],  # 设置y轴数据

    mode='markers',  # 设置模式（现在为点模式）

    marker=dict(  # 自定义点的样式
        color=color_list,  # 点的颜色
        size=10,  # 点的大小
        symbol='circle',  # 点的形状（circle, square, diamond等）
        opacity=1  # 点的透明度
    ),

    hovertemplate='日期: %{x}<br>'  # 设置面板文字
                  '净值: %{y}<br>'
                  '份额：%{customdata}<br>'
                  '颜色: %{marker.color}<extra></extra>',
    customdata=df_with_share['份额'],  # 传递份额数据到hover
))

fig.update_xaxes(
    rangeslider_visible=True,  # 开启范围选择模块
    rangeselector=dict(  # 设置距离尺度
        buttons=list([  # 设置按钮
            dict(count=1, label="1个月", step="month", stepmode="backward"),  # （范围=1，标签=1个月，步距=月，步距模式=从后开始）
            dict(count=3, label="3个月", step="month", stepmode="backward"),  # （范围=3，标签=3个月，步距=月，步距模式=从后开始）
            dict(label="显示全部", step="all")  # （标签=显示全部，步距=全部）
        ])
    ),
    #rangebreaks = [  # 设置隐藏
    #    dict(bounds=["sat", "sun"])],  # 隐藏周末
)

fig.update_layout(
    xaxis=dict(
        #tick0=1,  # 起始刻度为1
        #dtick="D1",  # 刻度间隔为1天（Daily 1）  设为默认后，由plotly自动调节时间刻度
        tickformat='%y年%m月%d日',  # 刻度显示为“月-日”（可选）
        #tickangle=90,  # 旋转刻度标签，避免重叠
        range=[latest_start, latest_end],  # 设置显示范围
    ),
    hovermode="x unified",  # 设置x轴定位线
    title='基金净值图',  # 主标题
    xaxis_title = '天数',  # X轴标题
    yaxis_title = '净值',  # Y轴标题
)

fig.show()  # 开始绘图