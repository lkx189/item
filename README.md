# 猎聘网岗位数据采集（liepin-spider）

《数据采集与预处理技术》期末报告任务一的采集程序：以“销售”为关键词抓取猎聘 PC 站岗位信息，输出 CSV 与 Excel。

## 采集字段

职位名称、公司名称、工作地区、薪资范围；采集阶段按要求不去重，重复岗位交由下游 Kettle 处理。

## 运行方式

```powershell
pip install -r requirements.txt
python liepin_spider_pc.py
```

输出：`jobs.csv`（中间结果）、`data.xls`（最终结果，4 列）。

## 实现要点

- 先发 requests 静态请求，返回 HTML 含 `jobDetailBox` 时直接解析；否则用本机 Edge 的 `--headless=new --dump-dom` 渲染兜底。
- lxml 按 class 关键字模糊定位岗位卡片（站点 class 带混淆哈希，不写死完整类名）。
- 轮换桌面端 User-Agent，避免被引导到移动站；记录先写 utf-8-sig 的 CSV，再由 xlwt 逐单元格写出 .xls。
- Windows 下的无头浏览器处理：独立临时 `--user-data-dir`、输出重定向到临时文件而非管道、超时用 `taskkill /F /T` 清理进程树，并按 120/60/45 秒递增时限重试。

## 环境

Python 3.13.12、requests 2.34.2、lxml 6.1.3、xlwt 1.3.0，渲染依赖本机 Edge。
