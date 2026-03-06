from main import crawl


def main():
    rows = crawl(days=90, max_pages=1, timeout=30, delay=0.0)
    print(f"smoke rows: {len(rows)}")
    if not rows:
        raise RuntimeError("未抓取到数据")
    required_keys = ["项目名称", "公开时间", "评标委员会组建方式", "评标委员会成员名单"]
    missing = [key for key in required_keys if key not in rows[0]]
    if missing:
        raise RuntimeError(f"缺少字段: {missing}")
    print("smoke test passed")


if __name__ == "__main__":
    main()
