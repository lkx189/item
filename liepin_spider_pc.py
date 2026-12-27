# -*- coding: utf-8 -*-
"""
第 3 章 网络数据采集综合练习：猎聘网岗位信息采集
=================================================
按教材第 3 章的知识点分步实现，每个函数对应一节内容：

  3.1.3 反爬虫机制     —— 目标页面由 JavaScript 渲染，静态源码中没有岗位节点
  3.1.4 爬取策略制订   —— 采集入口、字段、页码范围、访问间隔
  3.3   requests 库    —— Session 会话对象发起 GET 请求
  3.4   定制请求头     —— 轮换 User-Agent、设置 Accept-Language、设置 timeout
  3.6   XPath 解析     —— etree.HTML() 建树，xpath() 定位节点取文本
  3.9   数据存储       —— 先写 CSV，再由 CSV 转存 Excel(.xls)

采集字段：职位名称 / 公司名称 / 工作地区 / 薪资范围
输出文件：jobs.csv（中间结果）、data.xls（最终结果）
"""
import csv
import os
import random
import shutil
import subprocess
import sys
import tempfile
import time

import requests
import xlwt
from lxml import etree

# 3.4 定制请求头：准备多个 UA 轮换使用，降低被识别为脚本的概率
UA_POOL = [
    ('Mozilla/5.0 (Linux; Android 13; PGT-AN10) AppleWebKit/537.36 '
     '(KHTML, like Gecko) Chrome/120.0.0.0 Mobile Safari/537.36'),
    ('Mozilla/5.0 (iPhone; CPU iPhone OS 16_6 like Mac OS X) '
     'AppleWebKit/605.1.15 (KHTML, like Gecko) Version/16.6 Mobile/15E148 Safari/604.1'),
    ('Mozilla/5.0 (Linux; Android 12; SM-G991B) AppleWebKit/537.36 '
     '(KHTML, like Gecko) Chrome/119.0.0.0 Mobile Safari/537.36'),
]

# 3.6 XPath：class 属性按完整取值匹配，防止命中 job-card-company 之类的子节点
CARD_XPATH = '//div[contains(concat(" ", normalize-space(@class), " "), " job-card ")]'

URL_TEMPLATE = 'https://m.liepin.com/zhaopin/?dqs={code}&keyword={word}&pageIndex={page}'

# 本机浏览器内核（未装 Chrome 时使用 Edge，两者渲染参数一致）
BROWSER_CANDIDATES = [
    r'C:\Program Files\Google\Chrome\Application\chrome.exe',
    r'C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe',
]

MAX_PAGE = 1        # 每个城市取 1 页；重复行由不同城市页交叉产生，供 Kettle 去重演示
CITY_FILE = 'cities.txt'
RENDER_TIMEOUT = 45   # 单次浏览器渲染最长等待秒数
RENDER_RETRY = 2      # 渲染结果里没有岗位节点时重试次数


def read_city_list(path=CITY_FILE):
    """读取城市配置：每行“城市编码,城市名称”，# 开头为注释"""
    cities = []
    if not os.path.exists(path):
        print('缺少城市配置文件 %s，使用默认城市' % path)
        return [('410', '全国')]
    with open(path, encoding='utf-8') as fp:
        for line in fp:
            line = line.strip()
            if not line or line.startswith('#'):
                continue
            code, sep, label = line.partition(',')
            cities.append((code.strip(), label.strip() or code.strip()))
    return cities


def choose_browser():
    """选择一个可用的浏览器内核"""
    for exe in BROWSER_CANDIDATES:
        if os.path.isfile(exe):
            return exe
    return ''


def render_by_browser(url, browser, agent):
    """3.1.3 应对动态渲染：让浏览器执行脚本后导出完整 DOM

    三个关键点（也是之前"渲染超时、无数据"的原因）：
    1. 每次用独立的临时 --user-data-dir，避免上一次的进程锁定默认配置目录导致新进程卡住；
    2. stdout 重定向到临时文件而不是管道，Windows 下子进程会继承管道句柄，父进程退出后
       communicate() 仍会一直等，表现为假死/超时；
    3. 超时后按进程树强杀，避免残留 msedge 进程越积越多。
    """
    for attempt in range(1, RENDER_RETRY + 1):
        profile = tempfile.mkdtemp(prefix='liepin_dom_')
        dom_file = os.path.join(profile, 'dom.html')
        args = [browser, '--headless=new', '--disable-gpu', '--no-first-run',
                '--no-default-browser-check', '--disable-extensions',
                '--user-data-dir=' + profile,
                '--user-agent=' + agent, '--virtual-time-budget=9000',
                '--dump-dom', url]
        document = ''
        try:
            with open(dom_file, 'wb') as sink:
                process = subprocess.Popen(args, stdout=sink,
                                           stderr=subprocess.DEVNULL)
                try:
                    process.wait(timeout=RENDER_TIMEOUT)
                except subprocess.TimeoutExpired:
                    # Windows 下用 taskkill 连子进程一起结束
                    subprocess.run(['taskkill', '/F', '/T', '/PID',
                                    str(process.pid)], capture_output=True)
                    print('    第%d次渲染超时（%d秒），重试' % (attempt, RENDER_TIMEOUT))
            if os.path.exists(dom_file):
                with open(dom_file, 'rb') as fp:
                    document = fp.read().decode('utf-8', 'ignore')
        finally:
            shutil.rmtree(profile, ignore_errors=True)
        if 'job-card' in document:
            return document
        if attempt < RENDER_RETRY:
            time.sleep(2)
    return document


def request_document(session, url, browser):
    """3.3 requests 发起请求；源码中没有岗位节点时转交浏览器渲染"""
    agent = random.choice(UA_POOL)
    session.headers['User-Agent'] = agent
    try:
        answer = session.get(url, timeout=15)
        answer.encoding = 'utf-8'
        body = answer.text
    except requests.exceptions.RequestException as problem:
        print('    请求异常：%s' % problem)
        return ''

    if 'job-card' in body:
        return body
    return render_by_browser(url, browser, agent)


def take_text(node, path):
    """取节点集合里的全部文本并拼接、去空白"""
    return ''.join(node.xpath(path)).strip()


def parse_page(document):
    """3.6 用 XPath 抽取岗位字段"""
    result = []
    if not document:
        return result
    tree = etree.HTML(document)
    if tree is None:
        return result

    for card in tree.xpath(CARD_XPATH):
        # 职位名只取第一个 span，避免把“急聘”角标带进来
        name = take_text(card, './/h3//span[1]/text()')
        if not name:
            continue
        row = [
            name,
            take_text(card, './/*[contains(@class,"job-card-company")]//text()'),
            take_text(card, './/label[1]//text()'),
            take_text(card, './/h3//small//text()').replace(' ', ''),
        ]
        result.append(row)
    return result


def collect(keyword, cities, browser, max_page=MAX_PAGE):
    """按城市、按页码循环采集

    说明：不同城市页之间会有岗位交叉（同一岗位在全国页和城市页都会出现），
    实验要求第 4 点需要在 data.xls 中保留重复行，交给 Kettle 做去重操作，
    因此采集阶段不做去重，原样落盘。
    """
    session = requests.Session()
    session.headers['Accept-Language'] = 'zh-CN,zh;q=0.9'

    records = []
    for code, label in cities:
        for page in range(1, max_page + 1):
            url = URL_TEMPLATE.format(code=code, word=keyword, page=page)
            rows = parse_page(request_document(session, url, browser))
            if not rows:
                print('  %s 第%d页无数据，结束该城市' % (label, page))
                break
            records.extend(rows)
            print('  %s 第%d页 %d 条，累计 %d 条' % (label, page, len(rows), len(records)))
            time.sleep(2)
    return records


def save_csv(records, filename='jobs.csv'):
    """3.9 先把采集结果写入 CSV 文件"""
    with open(filename, 'w', newline='', encoding='utf-8-sig') as fp:
        writer = csv.writer(fp)
        writer.writerow(['职位', '公司', '地区', '工资'])
        writer.writerows(records)
    print('中间结果已写入 %s，共 %d 条' % (filename, len(records)))


def csv_to_xls(csv_file='jobs.csv', xls_file='data.xls'):
    """3.9 读取 CSV 内容再写入 Excel(.xls) 文件"""
    book = xlwt.Workbook(encoding='utf-8')
    sheet = book.add_sheet('data')
    with open(csv_file, encoding='utf-8-sig') as fp:
        for row_no, line in enumerate(csv.reader(fp)):
            for col_no, value in enumerate(line):
                sheet.write(row_no, col_no, value)
    book.save(xls_file)
    print('最终结果已写入 %s' % xls_file)


if __name__ == '__main__':
    word = sys.argv[1] if len(sys.argv) > 1 else '销售'
    kernel = choose_browser()
    if not kernel:
        print('未找到可用的浏览器内核，无法渲染页面')
        sys.exit(1)
    print('关键词：%s   渲染内核：%s' % (word, kernel))

    city_list = read_city_list()
    print('待采集城市：%s' % '、'.join(name for _, name in city_list))

    jobs = collect(word, city_list, kernel)
    if not jobs:
        print('未采集到数据')
        sys.exit(1)

    save_csv(jobs)
    csv_to_xls()

    print('-------------- 前 5 条 --------------')
    for item in jobs[:5]:
        print(item)
