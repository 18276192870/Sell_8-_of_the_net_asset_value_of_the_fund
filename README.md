# 8%基金净值卖出表
基于plotly图表，当有个点的基金净值大于8%后，该点位显示为红色，视为可卖点，我们卖出他的份额后即可获取8%的收益

# 下载
该项目基于python开发，所以需要到[python官网](https://www.python.org/)下载最新版的python

下载python完成后需要下载各项所需要的库

安装plotly库：
```
pip install plotly
```

安装pandas库：
```
pip install pandas
```

如果数据表格需要使用excel表格的话，需要安装适配的pandas库：
```
pip install openpyxl
```

# 使用程序

项目中有这两个内容，我们只需要改变datas.xlsx的表格，然后运行程序后就可以开启图表

<img width="121" height="62" alt="image" src="https://github.com/user-attachments/assets/38cf31cc-d83e-4c1c-8044-7cdd8e985350" />

当我们点开datas.xlsx文档后，会出现以下的内容，我们至少需要有五天的净值作为数据基础

<img width="221" height="252" alt="image" src="https://github.com/user-attachments/assets/d50465e5-8d17-45df-b6ec-779bab48e2f7" />

运行程序后可以看见以下的内容

<img width="1914" height="940" alt="image" src="https://github.com/user-attachments/assets/1c24efd3-a211-4db0-8984-500ee2d9efe5" />

点击右上角的pan后可以移动表格

<img width="276" height="64" alt="image" src="https://github.com/user-attachments/assets/4ec10da0-0189-4707-bffe-45aa6071979f" />

下面的图表滑块可以看见全部的趋势
<img width="1728" height="140" alt="image" src="https://github.com/user-attachments/assets/e62b7861-5b03-4da6-ab75-47730039a219" />

当我们滑动鼠标到红色的点后，可以看见该点的详细信息和份额
<img width="1896" height="712" alt="image" src="https://github.com/user-attachments/assets/efe06af7-13bf-4b0f-8c96-2af110756961" />

此时我们只需要卖出该点的份额即可获利8%
