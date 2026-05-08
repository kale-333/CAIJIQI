# 减减采集器 v2.1

网页文字与链接采集工具。只采集网页所有文字和对应超链接及当前网址。

## 功能
- 输入网址，一键采集网页内容
- 提取所有可见文字内容和超链接
- 支持批量网址导入（文件导入或粘贴，无上限）
- 支持导出 Excel / CSV / TXT / JSON 格式
- Excel导出包含三个Sheet（超链接/文字内容/采集汇总）
- 超链接含来源网址标题信息
- 实时预览采集结果
- 自定义LOGO图标

## 使用
双击 `减减采集器.exe` 运行，无需安装。

## 源码运行
```
pip install requests beautifulsoup4 lxml openpyxl Pillow
python create_icon.py
python collector.py
```
