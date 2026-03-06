# 重庆公共资源交易网中标结果抓取器

> 轻量、可增量更新的招投标公告抓取脚本（Python）

用于抓取重庆公共资源交易网“中标结果公示”数据，自动分页、解析详情页，并导出 `CSV` / `Excel`。

- 目标页：`https://www.cqggzy.com/xxhz/014001/014001004/transaction_detail.html`
- 默认范围：最近 `90` 天
- 输出文件：`output/bid_results_3months.csv`、`output/bid_results_3months.xlsx`

## 亮点

- 自动翻页抓取列表 + 逐条解析详情
- 字段兼容提取（不同页面标签写法）
- 支持增量：历史完整记录自动跳过
- 终端显示实时进度与完整率

## 抓取字段

- `项目名称`
- `公开时间`
- `评标委员会组建方式`
- `评标委员会成员名单`
- `成员1...成员N`
- `详情链接`

## 快速开始

```bash
cd /Users/Zhuanz1/Desktop/code/crawler_for_biddingprofile/cqggzy_crawler
python3 -m venv .venv
source .venv/bin/activate
pip install -U pip
pip install -r requirements.txt
```

## 一条命令运行

```bash
cd /Users/Zhuanz1/Desktop/code/crawler_for_biddingprofile/cqggzy_crawler
source .venv/bin/activate
NO_PROXY='www.cqggzy.com,cqggzy.com' no_proxy='www.cqggzy.com,cqggzy.com' python main.py --delay 0.05
```

## 常用参数

- `--days`：抓取最近多少天（默认 `90`）
- `--max-pages`：最多抓取页数（默认全部）
- `--timeout`：请求超时秒数（默认 `30`）
- `--delay`：详情页请求间隔（默认 `0.1`）

示例（先小范围验证）：

```bash
python main.py --max-pages 1 --delay 0
```

## 冒烟测试

```bash
python smoke_test.py
```

## 项目结构

```text
cqggzy_crawler/
├── main.py
├── smoke_test.py
├── requirements.txt
├── README.md
└── output/
```

## 说明

本项目仅用于学习与技术研究，请遵守目标站点规则与相关法律法规，合理控制抓取频率。