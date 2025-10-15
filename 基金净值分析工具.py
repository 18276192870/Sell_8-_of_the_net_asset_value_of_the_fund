import dash
from dash import dcc, html, dash_table, Input, Output, State, callback_context, no_update
import plotly.graph_objects as go
import pandas as pd
import requests
import json
from datetime import datetime, date
import os
from openpyxl import load_workbook

excel_file = 'datas.xlsx'  # 你的Excel文件路径

# 检查文件是否存在，不存在则创建空数据
if os.path.exists(excel_file):  # exists 存在
    # 先读取第一个工作表的数据
    df = pd.read_excel(excel_file)
    df['日期'] = pd.to_datetime(df['日期']).dt.date  # 设置日期格式
    # 将数据转换为字典列表格式
    initial_data = df.to_dict('records')
else:
    # 如果文件不存在，创建初始空数据结构
    initial_data = [{"日期": date.today().strftime('%Y-%m-%d'), "净值": 1.00, "份额": None}]
    # 保存初始数据到新文件
    pd.DataFrame(initial_data).to_excel(excel_file, index=False)


# 获取所有工作表名称
def get_all_sheets():
    """获取当前Excel文件中所有工作表名称"""
    if os.path.exists(excel_file):
        xl = pd.ExcelFile(excel_file)
        return xl.sheet_names
    return ["默认工作表"]


initial_sheets = get_all_sheets()  # 获取所有工作表名称（返回列表）
default_sheet = initial_sheets[0]  # 默认获取第一个工作表名称


# 从指定工作表读取数据
def read_sheet_data(sheet_name):
    if os.path.exists(excel_file):
        df_initial = pd.read_excel(excel_file, sheet_name=sheet_name)
        # 确保日期格式正确
        if '日期' in df_initial.columns:
            df_initial['日期'] = pd.to_datetime(df_initial['日期'], errors='coerce').dt.date
        return df_initial.to_dict('records')
    return [{"日期": date.today().strftime('%Y-%m-%d'), "净值": 1.00, "份额": None}]


# 获取基金数据的函数
def get_fund_data(fund_code):
    try:
        url = f"http://fundgz.1234567.com.cn/js/{fund_code}.js"
        response = requests.get(url, timeout=10)

        # 处理JSONP格式
        if response.status_code == 200 and response.text.startswith('jsonpgz('):
            json_str = response.text[8:-2]  # 去掉开头的jsonpgz(和结尾的);
            return json.loads(json_str)
        return None
    except Exception as e:
        print(f"获取基金数据错误: {str(e)}")
        return None


# 创建Dash应用
app = dash.Dash(__name__)
server = app.server

# 定义应用布局
app.layout = html.Div([
    # 存储数据版本号：页面加载时自动设为1，触发数据刷新
    dcc.Store(id='data-version', data=1),
    # 存储工作表列表
    dcc.Store(id='sheet-list-store', data=initial_sheets),

    # 添加确认对话框组件
    dcc.ConfirmDialog(
        id='delete-confirm',
        message='确定要执行删除操作吗？',
    ),

    # 添加用于存储操作状态的组件
    dcc.Store(id='delete-state', data=''),

    html.H1('基金净值分析与数据查询', style={'textAlign': 'center', 'margin': '20px 0'}),

    # 基金查询区域
    html.Div([
        html.H3('基金数据查询', style={'textAlign': 'center', 'margin': '15px 0'}),
        html.Div([
            dcc.Input(
                id='fund-code-input',
                type='text',
                placeholder='输入基金代码（例如：000001）',
                value='000001',
                style={'width': '250px', 'marginRight': '10px', 'padding': '5px'}
            ),
            html.Button('查询基金数据', id='query-fund-btn',
                        style={'padding': '5px 15px', 'backgroundColor': '#2196F3', 'color': 'white', 'border': 'none',
                               'cursor': 'pointer'}),
            html.Button('添加到当前工作表', id='add-fund-to-sheet',
                        style={'padding': '5px 15px', 'marginLeft': '10px', 'backgroundColor': '#4CAF50',
                               'color': 'white', 'border': 'none', 'cursor': 'pointer'})
        ], style={'display': 'flex', 'justifyContent': 'center', 'marginBottom': '15px'}),

        # 基金数据显示区域
        html.Div(id='fund-data-display',
                 style={'border': '1px solid #ddd', 'borderRadius': '5px', 'padding': '15px', 'margin': '0 auto',
                        'width': '80%', 'backgroundColor': '#f9f9f9'})
    ], style={'backgroundColor': '#f0f2f6', 'padding': '20px', 'marginBottom': '30px', 'borderRadius': '8px'}),

    # 工作表管理区域
    html.Div([
        html.Label("工作表:", style={'marginRight': '10px'}),
        dcc.Dropdown(
            id='sheet-selector',
            options=[{'label': sheet, 'value': sheet} for sheet in initial_sheets],
            value=default_sheet,
            style={'width': '300px'},
            clearable=False,  # 关闭清空功能
            searchable=True  # 允许搜索工作表
        ),
    ], style={'display': 'flex', 'alignItems': 'center', 'marginBottom': '10px'}),

    html.Div([
        # 创建新工作表功能
        dcc.Input(
            id='new-sheet-name',
            type='text',
            placeholder='新工作表名称',
            style={'width': '200px', 'marginRight': '10px'}
        ),
        html.Button('创建新工作表', id='create-sheet-btn', n_clicks=0),

        # 重命名功能
        dcc.Input(
            id='rename-sheet-name',
            type='text',
            placeholder='新名称',
            style={'width': '150px', 'marginLeft': '20px', 'marginRight': '10px'}
        ),
        html.Button('重命名当前工作表', id='rename-sheet-btn', n_clicks=0,
                    style={'marginRight': '10px', 'backgroundColor': '#ffc107', 'color': 'black'}),

        # 删除当前工作表功能
        html.Button('删除当前工作表', id='delete-sheet-btn', n_clicks=0,
                    style={'marginLeft': '10px', 'backgroundColor': '#ff4444', 'color': 'white'})
    ], style={'display': 'flex', 'alignItems': 'center', 'marginBottom': '20px', 'flexWrap': 'wrap'}),

    # 累计份额显示区域
    html.Div([
        html.P('已选点累计份额：', style={'display': 'inline-block', 'fontWeight': 'bold'}),
        html.Span(id='total-shares', style={'fontSize': '1.2em', 'color': '#2c3e50'})
    ], style={'textAlign': 'center', 'margin': '10px 0', 'padding': '10px', 'backgroundColor': '#f8f9fa'}),

    # 图表部分
    html.Div([
        dcc.Graph(
            id='fund-net-value-chart'
        )
    ], style={'width': '100%', 'margin': '0 auto'}),

    # 已选点信息表格
    html.Div([
        html.H4('已选择的点：', style={'textAlign': 'center'}),
        dash_table.DataTable(
            id='selected-points-table',
            columns=[{"name": "日期", "id": "日期"}, {"name": "份额", "id": "份额"}],
            data=[],
            page_size=5,
            style_table={'overflowX': 'auto', 'margin': '0 auto', 'width': '80%'},
            style_header={'backgroundColor': 'lightgrey', 'fontWeight': 'bold'},
            style_cell={'textAlign': 'center', 'padding': '8px'}
        ),
        html.Button('清除选择', id='clear-selection',
                    style={'margin': '10px auto', 'display': 'block', 'padding': '5px 15px'})
    ]),

    # 表格部分和控制按钮
    html.Div([
        html.H3('可编辑数据表格', style={'textAlign': 'center', 'margin': '30px 0 15px'}),

        # 编辑说明
        html.P('提示：点击单元格可直接编辑，编辑后图表会自动更新',
               style={'textAlign': 'center', 'color': '#666'}),

        dash_table.DataTable(
            id='editable-table',
            data=initial_data,
            columns=[{"name": i, "id": i, "editable": True} for i in initial_data[0].keys()],
            page_size=10,
            style_table={
                'overflowX': 'auto',
                'margin': '0 auto',
                'width': '90%'
            },
            style_header={
                'backgroundColor': 'lightgrey',
                'fontWeight': 'bold',
                'textAlign': 'center'
            },
            style_cell={
                'textAlign': 'center',
                'padding': '8px',
                'minWidth': '100px', 'width': '100px', 'maxWidth': '200px',
                'whiteSpace': 'normal',
                'height': 'auto'
            },
            # 启用编辑功能
            editable=True,
            # 允许添加行
            row_deletable=True,
        ),

        # 添加新行按钮
        html.Div([
            html.Button('添加新行', id='add-row-btn',
                        style={'margin': '20px 10px', 'padding': '8px 16px'}),
            html.Button('保存数据到Excel', id='save-btn',
                        style={'margin': '20px 10px', 'padding': '8px 16px', 'backgroundColor': '#4CAF50',
                               'color': 'white'}),
            html.Span(id='save-status', style={'marginLeft': '20px', 'color': 'green'})
        ], style={'textAlign': 'center'}),
    ])
])


# 新增回调：监听工作表变化并更新sheet-selector
@app.callback(
    Output('sheet-selector', 'options'),
    Output('sheet-selector', 'value'),
    Output('sheet-list-store', 'data'),
    Input('data-version', 'data'),
    State('sheet-selector', 'value'),
    prevent_initial_call=False
)
def refresh_sheet_selector(data_version, current_value):
    """刷新工作表选择器，确保显示最新的工作表列表"""
    all_sheets = get_all_sheets()
    options = [{'label': sheet, 'value': sheet} for sheet in all_sheets]

    # 确保选中的值仍然有效
    if current_value in all_sheets:
        return options, current_value, all_sheets
    else:
        # 如果当前值无效，选中第一个工作表
        return options, all_sheets[0] if all_sheets else None, all_sheets


# 回调：查询基金数据
@app.callback(
    Output('fund-data-display', 'children'),
    Output('fund-data-display', 'style'),
    Input('query-fund-btn', 'n_clicks'),
    State('fund-code-input', 'value'),
    prevent_initial_call=True
)
def query_fund_data(n_clicks, fund_code):
    if not fund_code or len(fund_code.strip()) != 6:
        return (
            html.Div([
                html.P('请输入有效的6位基金代码', style={'color': 'red', 'fontWeight': 'bold'})
            ]),
            {'border': '1px solid #ddd', 'borderRadius': '5px', 'padding': '15px', 'margin': '0 auto', 'width': '80%',
             'backgroundColor': '#f9f9f9'}
        )

    fund_data = get_fund_data(fund_code.strip())

    if not fund_data:
        return (
            html.Div([
                html.P(f'无法获取基金代码 {fund_code} 的数据，请检查代码是否正确',
                       style={'color': 'red', 'fontWeight': 'bold'})
            ]),
            {'border': '1px solid #ddd', 'borderRadius': '5px', 'padding': '15px', 'margin': '0 auto', 'width': '80%',
             'backgroundColor': '#f9f9f9'}
        )

    # 格式化显示基金数据
    return (
        html.Div([
            html.H4(f"{fund_data['name']} ({fund_data['fundcode']})", style={'marginTop': '0'}),
            html.Table([
                html.Tr([html.Td('净值日期：', style={'fontWeight': 'bold'}), html.Td(fund_data['jzrq'])]),
                html.Tr([html.Td('单位净值：', style={'fontWeight': 'bold'}), html.Td(fund_data['dwjz'])]),
                html.Tr([html.Td('估算净值：', style={'fontWeight': 'bold'}), html.Td(fund_data['gsz'])]),
                html.Tr([html.Td('估算涨幅：', style={'fontWeight': 'bold'}),
                         html.Td(f"{fund_data['gszzl']}%",
                                 style={'color': 'red' if float(fund_data['gszzl']) < 0 else 'green'})]),
                html.Tr([html.Td('估值时间：', style={'fontWeight': 'bold'}), html.Td(fund_data['gztime'])]),
            ], style={'width': '100%', 'borderCollapse': 'collapse', 'marginTop': '10px'}),
        ]),
        {'border': '1px solid #2196F3', 'borderRadius': '5px', 'padding': '15px', 'margin': '0 auto', 'width': '80%',
         'backgroundColor': '#f9f9f9', 'boxShadow': '0 2px 5px rgba(0,0,0,0.1)'}
    )


# 回调：将基金数据添加到当前工作表
@app.callback(
    Output('editable-table', 'data', allow_duplicate=True),
    Output('save-status', 'children', allow_duplicate=True),
    Input('add-fund-to-sheet', 'n_clicks'),
    State('fund-code-input', 'value'),
    State('editable-table', 'data'),
    prevent_initial_call=True
)
def add_fund_data_to_sheet(n_clicks, fund_code, current_data):
    if not fund_code or len(fund_code.strip()) != 6:
        return current_data, "❌ 请先输入有效的6位基金代码并查询"

    fund_data = get_fund_data(fund_code.strip())
    if not fund_data:
        return current_data, f"❌ 无法获取基金代码 {fund_code} 的数据"

    try:
        # 创建新行数据
        new_row = {
            "日期": fund_data['jzrq'],
            "净值": float(fund_data['dwjz']),
            "份额": None  # 份额需要用户手动输入
        }

        # 添加到现有数据中
        updated_data = current_data + [new_row]
        return updated_data, f"✅ 已添加 {fund_data['name']} 的数据到当前工作表"
    except Exception as e:
        return current_data, f"❌ 添加失败：{str(e)}"


# 回调：显示删除确认对话框
@app.callback(
    Output('delete-confirm', 'displayed'),
    Output('delete-confirm', 'message'),
    Output('delete-state', 'data'),
    Input('delete-sheet-btn', 'n_clicks'),
    State('sheet-selector', 'value'),
    prevent_initial_call=True
)
def show_delete_confirm(n_clicks, current_sheet):
    if n_clicks > 0 and current_sheet:
        # 显示确认对话框，并提供明确的提示信息
        return True, f'确定要删除工作表 "{current_sheet}" 吗？此操作不可撤销！', current_sheet
    return False, '', ''


# 回调：处理删除确认后的操作
@app.callback(
    Output('sheet-selector', 'options', allow_duplicate=True),
    Output('sheet-selector', 'value', allow_duplicate=True),
    Output('data-version', 'data', allow_duplicate=True),  # 触发数据刷新
    Input('delete-confirm', 'submit_n_clicks'),
    State('delete-state', 'data'),
    State('sheet-selector', 'options'),
    State('data-version', 'data'),
    prevent_initial_call=True
)
def handle_delete_confirmation(submit_n_clicks, current_sheet, current_options, current_version):
    # 如果用户点击了确认按钮且有有效的工作表名称
    if submit_n_clicks > 0 and current_sheet:
        # 防止删除最后一个工作表
        if len(current_options) <= 1:
            return current_options, current_sheet, current_version

        try:
            # 读取所有工作表数据，除了要删除的
            xl = pd.ExcelFile(excel_file)
            all_sheets = xl.sheet_names
            sheets_to_keep = [sheet for sheet in all_sheets if sheet != current_sheet]

            # 写入保留的工作表
            with pd.ExcelWriter(excel_file, engine='openpyxl', mode='w') as writer:
                for sheet in sheets_to_keep:
                    df = pd.read_excel(xl, sheet_name=sheet)
                    df.to_excel(writer, sheet_name=sheet, index=False)

            # 更新选项和选中值，增加版本号触发刷新
            new_options = [opt for opt in current_options if opt['value'] != current_sheet]
            new_value = new_options[0]['value'] if new_options else None
            return new_options, new_value, current_version + 1
        except Exception as e:
            print(f"删除工作表错误: {str(e)}")
            return current_options, current_sheet, current_version

    # 如果用户取消了删除操作，返回当前状态
    return current_options, current_sheet, current_version


# 回调：创建新工作表
@app.callback(
    Output('sheet-selector', 'options', allow_duplicate=True),
    Output('sheet-selector', 'value', allow_duplicate=True),
    Output('data-version', 'data', allow_duplicate=True),  # 触发数据刷新
    Input('create-sheet-btn', 'n_clicks'),
    State('new-sheet-name', 'value'),
    State('sheet-selector', 'options'),
    State('data-version', 'data'),
    prevent_initial_call=True
)
def create_new_sheet(n_clicks, new_sheet_name, current_options, current_version):
    # 获取当前所有工作表名称
    current_sheets = [opt['value'] for opt in current_options]

    # 处理工作表名称
    if not new_sheet_name or new_sheet_name.strip() == '':
        # 生成默认工作表名称
        new_sheet_num = 1
        while f'工作表{new_sheet_num}' in current_sheets:
            new_sheet_num += 1
        new_sheet_name = f'工作表{new_sheet_num}'
    else:
        # 确保名称唯一
        base_name = new_sheet_name.strip()
        counter = 1
        new_sheet_name = base_name
        while new_sheet_name in current_sheets:
            new_sheet_name = f'{base_name}_{counter}'
            counter += 1

    # 添加新工作表到Excel文件
    try:
        with pd.ExcelWriter(excel_file, engine='openpyxl', mode='a', if_sheet_exists='new') as writer:
            pd.DataFrame([{"日期": date.today().strftime('%Y-%m-%d'), "净值": 1.00, "份额": None}]).to_excel(writer,
                                                                                                             sheet_name=new_sheet_name,
                                                                                                             index=False)

        # 更新下拉选项，增加版本号触发刷新
        new_options = current_options + [{'label': new_sheet_name, 'value': new_sheet_name}]
        return new_options, new_sheet_name, current_version + 1
    except Exception as e:
        print(f"创建新工作表错误: {str(e)}")
        return current_options, current_options[0]['value'], current_version


# 回调：重命名当前工作表
@app.callback(
    Output('sheet-selector', 'options', allow_duplicate=True),
    Output('sheet-selector', 'value', allow_duplicate=True),
    Output('rename-sheet-name', 'value'),  # 清空输入框
    Output('data-version', 'data', allow_duplicate=True),  # 触发数据刷新
    Input('rename-sheet-btn', 'n_clicks'),
    State('sheet-selector', 'value'),
    State('sheet-selector', 'options'),
    State('rename-sheet-name', 'value'),
    State('data-version', 'data'),
    prevent_initial_call=True
)
def rename_current_sheet(n_clicks, current_sheet, current_options, new_name, current_version):
    # 验证当前工作表是否存在
    if not current_sheet:
        return current_options, current_sheet, new_name, current_version

    # 验证是否输入新名称
    if not new_name or new_name.strip() == '':
        return current_options, current_sheet, new_name, current_version

    new_name = new_name.strip()

    # 检查是否与当前名称相同
    if new_name == current_sheet:
        return current_options, current_sheet, '', current_version

    # 检查新名称是否已存在
    current_sheets = [opt['value'] for opt in current_options]
    if new_name in current_sheets:
        print(f"重命名错误: 名称 '{new_name}' 已存在")
        return current_options, current_sheet, new_name, current_version

    try:
        # 加载工作簿并重命名工作表
        book = load_workbook(excel_file)
        if current_sheet in book.sheetnames:
            # 重命名工作表
            sheet = book[current_sheet]
            sheet.title = new_name
            book.save(excel_file)
            book.close()

            # 更新下拉选项
            new_options = []
            for opt in current_options:
                if opt['value'] == current_sheet:
                    new_options.append({'label': new_name, 'value': new_name})
                else:
                    new_options.append(opt)

            return new_options, new_name, '', current_version + 1
        else:
            print(f"重命名错误: 工作表 '{current_sheet}' 不存在")
            return current_options, current_sheet, new_name, current_version

    except Exception as e:
        print(f"重命名工作表错误: {str(e)}")
        return current_options, current_sheet, new_name, current_version


# 回调：更新数据表格，依赖data-version触发刷新
@app.callback(
    Output('editable-table', 'columns'),
    Output('editable-table', 'data'),
    Input('sheet-selector', 'value'),
    Input('data-version', 'data'),  # 新增：页面加载时触发
    prevent_initial_call=False  # 改为False，允许页面加载时自动执行
)
def update_data_table(selected_sheet, data_version):
    if not selected_sheet:
        return [], []

    try:
        # 页面加载/刷新时，重新读取Excel最新数据（覆盖旧数据）
        df = pd.read_excel(
            'datas.xlsx',
            sheet_name=selected_sheet,
            engine='openpyxl'
        )

        # 处理日期格式
        if '日期' in df.columns:
            df['日期'] = pd.to_datetime(df['日期'], errors='coerce').dt.date

        # 准备表格列定义
        columns = [{'name': str(i), 'id': str(i), 'editable': True} for i in df.columns]

        # 准备表格行数据
        data = df.to_dict('records')

        return columns, data

    except Exception as e:
        # 打印错误信息以便调试
        print(f"更新数据表格时出错: {str(e)}")
        # 出错时返回空表格
        return [], []


# 修改图表回调，确保图表也同步刷新
@app.callback(
    Output('fund-net-value-chart', 'figure'),
    Input('editable-table', 'data'),  # 表格数据刷新后，图表自动更新
    Input('data-version', 'data'),  # 双重保障：页面加载时触发图表刷新
    prevent_initial_call=False
)
def update_chart(table_data, data_version):
    # 将表格数据转换为DataFrame
    df = pd.DataFrame(table_data)

    # 处理数据类型
    if not df.empty:
        df['日期'] = pd.to_datetime(df['日期'], errors='coerce')
        df['净值'] = pd.to_numeric(df['净值'], errors='coerce')
        df['份额'] = pd.to_numeric(df['份额'], errors='coerce')

        # 确保数据按日期排序
        df = df.sort_values('日期')

    # 计算最新数据的范围（最后10个）
    if len(df) >= 10:
        latest_start = df['日期'].iloc[-10]
        latest_end = df['日期'].iloc[-1]
    elif len(df) > 0:
        latest_start = df['日期'].iloc[0]
        latest_end = df['日期'].iloc[-1]
    else:
        latest_start = None
        latest_end = None

    # 设置最后一个净值为对比基准点
    Last_value = df['净值'].iloc[-1] if len(df) > 0 and not pd.isna(df['净值'].iloc[-1]) else 0

    # 获取份额不为空的点位置
    df_with_share = df[df['份额'].notna()] if not df.empty else pd.DataFrame()

    # 设置点的颜色列表
    color_list = []
    if not df_with_share.empty:
        color_list = ['red' if round(val * 0.08 + val, 4) < Last_value else 'black'
                      for val in df_with_share['净值']]

    # 创建图表
    fig = go.Figure()

    # 添加线图
    fig.add_trace(go.Scatter(
        x=df['日期'],
        y=df['净值'],
        mode='lines',
        name='净值趋势',
        line=dict(
            color='blue',
            width=2,
            dash='solid'
        )
    ))

    # 添加点图
    if not df_with_share.empty:
        fig.add_trace(go.Scatter(
            x=df_with_share['日期'],
            y=df_with_share['净值'],
            mode='markers',
            marker=dict(
                color=color_list,
                size=10,
                symbol='circle',
                opacity=1
            ),
            hovertemplate='日期: %{x}<br>'
                          '净值: %{y}<br>'
                          '份额：%{customdata}<br>'
                          '颜色: %{marker.color}<extra></extra>',
            customdata=df_with_share['份额'],
            name='份额点'
        ))

    # 设置图表布局
    fig.update_layout(
        xaxis=dict(
            tickformat='%y年%m月%d日',
            range=[latest_start, latest_end] if latest_start and latest_end else None,
            rangeslider_visible=True,
            rangeselector=dict(
                buttons=list([
                    dict(count=1, label="1个月", step="month", stepmode="backward"),
                    dict(count=3, label="3个月", step="month", stepmode="backward"),
                    dict(label="显示全部", step="all")
                ])
            )
        ),
        yaxis_title='净值',
        xaxis_title='日期',
        hovermode="x unified",
        title='基金净值趋势与份额点',
        height=600,
    )

    return fig


# 回调：计算累计份额的回调
@app.callback(
    [Output('total-shares', 'children'),
     Output('selected-points-table', 'data')],
    [Input('fund-net-value-chart', 'selectedData'),
     Input('clear-selection', 'n_clicks'),
     Input('editable-table', 'data')],
    prevent_initial_call=True
)
def calculate_total_shares(selected_data, clear_clicks, table_data):
    # 清除选择
    ctx = callback_context
    if ctx.triggered[0]['prop_id'].split('.')[0] == 'clear-selection':
        return "0", []

    df = pd.DataFrame(table_data)
    if df.empty:
        return "0", []

    # 处理数据格式
    df['日期'] = pd.to_datetime(df['日期'], errors='coerce')
    df['日期_str'] = df['日期'].dt.strftime('%Y-%m-%d')
    df['份额'] = pd.to_numeric(df['份额'], errors='coerce')
    df_with_share = df[df['份额'].notna()].reset_index(drop=True)

    # 计算选中点的累计份额
    total = 0
    selected_points_data = []

    if selected_data and 'points' in selected_data:
        # 提取选中点的索引
        selected_indices = [point['pointIndex'] for point in selected_data['points']
                            if point['curveNumber'] == 1]  # 只处理份额点

        # 计算总和并收集选中点信息
        for idx in selected_indices:
            if 0 <= idx < len(df_with_share):
                share_value = df_with_share.iloc[idx]['份额']
                if not pd.isna(share_value):
                    total += share_value
                    selected_points_data.append({
                        '日期': df_with_share.iloc[idx]['日期_str'],
                        '份额': share_value
                    })

    return f"{total:.2f}", selected_points_data


# 回调：添加新行
@app.callback(
    Output('editable-table', 'data', allow_duplicate=True),
    Input('add-row-btn', 'n_clicks'),
    State('editable-table', 'data'),
    prevent_initial_call=True
)
def add_new_row(n_clicks, current_data):
    # 获取当前日期作为默认日期
    today = datetime.today().strftime('%Y-%m-%d')
    # 添加新行
    current_data.append({"日期": today, "净值": 0.0, "份额": None})
    return current_data


# 回调：保存数据到Excel
@app.callback(
    Output('save-status', 'children'),
    Input('save-btn', 'n_clicks'),
    State('editable-table', 'data'),
    State('sheet-selector', 'value'),
    prevent_initial_call=True
)
def save_data_to_excel(n_clicks, table_data, current_sheet):
    try:
        # 将表格数据转换为DataFrame
        df = pd.DataFrame(table_data)

        # 确保日期格式正确
        if '日期' in df.columns:
            df['日期'] = pd.to_datetime(df['日期'], errors='coerce').dt.date

        # 先读取所有现有工作表
        xl = pd.ExcelFile(excel_file, engine='openpyxl')  # 明确指定引擎
        all_sheets = xl.sheet_names

        # 写入所有工作表，更新当前工作表
        with pd.ExcelWriter(excel_file, engine='openpyxl', mode='w') as writer:
            for sheet in all_sheets:
                if sheet == current_sheet:
                    # 写入更新的数据
                    df.to_excel(writer, sheet_name=sheet, index=False)
                else:
                    # 写入其他工作表的原始数据
                    df_other = pd.read_excel(xl, sheet_name=sheet)
                    df_other.to_excel(writer, sheet_name=sheet, index=False)

        # 返回成功消息
        return f"✅ 数据已成功保存到 {excel_file}（{datetime.now().strftime('%H:%M:%S')}）"

    except Exception as e:
        # 返回错误消息
        return f"❌ 保存失败：{str(e)}"


if __name__ == '__main__':
    app.run(debug=True)
