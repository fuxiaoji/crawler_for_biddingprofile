import argparse
import datetime as dt
import json
import os
import re
import sys
import time
from typing import Dict, List, Optional, Tuple
from urllib.parse import urljoin

import pandas as pd
import requests
from bs4 import BeautifulSoup

BASE_HOST = "https://www.cqggzy.com"
LIST_URL = "https://www.cqggzy.com/xxhz/014001/014001004/transaction_detail.html"
API_URL = f"{BASE_HOST}/inteligentsearch/rest/esinteligentsearch/getFullTextDataNew"
OUTPUT_DIR = "output"
OUTPUT_CSV = "bid_results_3months.csv"
OUTPUT_XLSX = "bid_results_3months.xlsx"
PAGE_SIZE = 20
CATEGORY_CODE = "014001004"

LABEL_PROJECT_NAME = ["项目名称"]
LABEL_COMMITTEE_MODE = ["评标委员会组建方式", "评标委员会组成方式", "评委组成方式"]
LABEL_COMMITTEE_MEMBERS = ["评标委员会成员名单", "评标委员会组成人员名单", "评委组成人员名单"]
LABEL_PUBLISH_TIME_PRIMARY = ["公示时间"]
LABEL_PUBLISH_TIME_FALLBACK = ["发布时间", "中标公告发布时间"]

REQUEST_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36",
    "Referer": LIST_URL,
    "Origin": BASE_HOST,
    "X-Requested-With": "XMLHttpRequest",
    "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
}


def normalize_text(value: str) -> str:
    return re.sub(r"\s+", " ", value or "").strip()


def split_members(text: str) -> List[str]:
    cleaned = normalize_text(text)
    if not cleaned:
        return []
    parts = re.split(r"[，,、;；\s\n\r\t]+", cleaned)
    return [item.strip() for item in parts if item.strip()]


def build_payload(page_start: int, start_time: str, end_time: str) -> Dict:
    return {
        "token": "",
        "pn": page_start,
        "rn": PAGE_SIZE,
        "sdt": "",
        "edt": "",
        "wd": "",
        "inc_wd": "",
        "exc_wd": "",
        "fields": "",
        "cnum": "001",
        "sort": '{"istop":"0","ordernum":"0","webdate":"0","newid":"0"}',
        "ssort": "",
        "cl": 10000,
        "terminal": "",
        "condition": [
            {
                "fieldName": "categorynum",
                "equal": CATEGORY_CODE,
                "notEqual": None,
                "equalList": None,
                "notEqualList": ["014001018", "004002005", "014001015", "014005014", "014008011"],
                "isLike": True,
                "likeType": 2,
            }
        ],
        "time": [{"fieldName": "webdate", "startTime": start_time, "endTime": end_time}],
        "highlights": "",
        "statistics": None,
        "unionCondition": [],
        "accuracy": "",
        "noParticiple": "1",
        "searchRange": None,
        "noWd": True,
    }


def fetch_list_page(session: requests.Session, page_start: int, start_time: str, end_time: str, timeout: int) -> Tuple[int, List[Dict]]:
    payload = build_payload(page_start=page_start, start_time=start_time, end_time=end_time)
    response = session.post(API_URL, headers=REQUEST_HEADERS, data=json.dumps(payload, ensure_ascii=False), timeout=timeout)
    response.raise_for_status()
    result = response.json()
    if result.get("code") != 200:
        raise RuntimeError(f"列表接口返回异常: {result}")
    content = json.loads(result["content"])
    total_count = int(content["result"].get("totalcount", 0))
    records = content["result"].get("records", [])
    return total_count, records


def find_value_near_label(soup: BeautifulSoup, labels: List[str]) -> str:
    for label in labels:
        nodes = soup.find_all(string=lambda s: s and label in s)
        for raw in nodes:
            text = normalize_text(raw)
            matched = re.search(rf"{re.escape(label)}\s*[：:]\s*(.+)", text)
            if matched:
                return normalize_text(matched.group(1))

            parent = raw.parent
            if parent is None:
                continue

            cell_parent = parent
            while cell_parent is not None and cell_parent.name not in {"td", "th"}:
                cell_parent = cell_parent.parent

            if cell_parent is not None and cell_parent.name in {"td", "th"}:
                sibling = cell_parent.find_next_sibling(["td", "th"])
                if sibling:
                    sibling_text = normalize_text(sibling.get_text(" ", strip=True))
                    if sibling_text:
                        return sibling_text

            sibling = parent.find_next_sibling()
            while sibling:
                sibling_text = normalize_text(sibling.get_text(" ", strip=True))
                if sibling_text:
                    return sibling_text
                sibling = sibling.find_next_sibling()

    page_text = soup.get_text("\n", strip=True)
    for label in labels:
        regex = re.search(rf"{re.escape(label)}\s*[：:]\s*([^\n]+)", page_text)
        if regex:
            return normalize_text(regex.group(1))
    return ""


def extract_publish_time(soup: BeautifulSoup) -> str:
    primary = find_value_near_label(soup, LABEL_PUBLISH_TIME_PRIMARY)
    if primary:
        return primary
    fallback = find_value_near_label(soup, LABEL_PUBLISH_TIME_FALLBACK)
    if fallback:
        return fallback

    text = soup.get_text(" ", strip=True)
    regex = re.search(r"(20\d{2}年\d{1,2}月\d{1,2}日)", text)
    return regex.group(1) if regex else ""


def extract_project_name(soup: BeautifulSoup, record_title: str) -> str:
    project_name = find_value_near_label(soup, LABEL_PROJECT_NAME)
    if project_name:
        return project_name
    header = soup.select_one("h1")
    if header:
        return normalize_text(header.get_text(" ", strip=True))
    return normalize_text(record_title)


def parse_detail(html: str, record_title: str) -> Dict:
    soup = BeautifulSoup(html, "lxml")
    project_name = extract_project_name(soup, record_title=record_title)
    publish_time = extract_publish_time(soup)
    committee_mode = find_value_near_label(soup, LABEL_COMMITTEE_MODE)
    committee_members_raw = find_value_near_label(soup, LABEL_COMMITTEE_MEMBERS)
    committee_members = split_members(committee_members_raw)
    return {
        "项目名称": project_name,
        "公开时间": publish_time,
        "评标委员会组建方式": committee_mode,
        "评标委员会成员名单": committee_members_raw,
        "_members": committee_members,
    }


def ensure_session(session: requests.Session, timeout: int) -> None:
    session.get(LIST_URL, headers={"User-Agent": REQUEST_HEADERS["User-Agent"]}, timeout=timeout)


def print_progress(current: int, total: int, prefix: str = "进度") -> None:
    """打印进度条"""
    if total <= 0:
        return
    percent = 100.0 * current / total
    filled = int(50 * current // total)
    bar = "█" * filled + "-" * (50 - filled)
    sys.stdout.write(f"\r{prefix}: |{bar}| {percent:.1f}% ({current}/{total})")
    sys.stdout.flush()
    if current == total:
        sys.stdout.write("\n")


def is_row_complete(row: Dict) -> bool:
    required_fields = ["项目名称", "公开时间", "评标委员会组建方式", "评标委员会成员名单"]
    return all(normalize_text(str(row.get(field, ""))) for field in required_fields)


def load_existing_rows() -> Dict[str, Dict]:
    csv_path = os.path.join(OUTPUT_DIR, OUTPUT_CSV)
    if not os.path.exists(csv_path):
        return {}

    dataframe = pd.read_csv(csv_path, dtype=str, keep_default_na=False)
    if "详情链接" not in dataframe.columns:
        return {}

    existing_map: Dict[str, Dict] = {}
    for _, item in dataframe.iterrows():
        row = item.to_dict()
        detail_url = normalize_text(row.get("详情链接", ""))
        if not detail_url:
            continue

        members = []
        member_cols = [col for col in dataframe.columns if col.startswith("成员")]
        for col in member_cols:
            member_val = normalize_text(row.get(col, ""))
            if member_val:
                members.append(member_val)
        if not members:
            members = split_members(row.get("评标委员会成员名单", ""))

        existing_map[detail_url] = {
            "项目名称": normalize_text(row.get("项目名称", "")),
            "公开时间": normalize_text(row.get("公开时间", "")),
            "评标委员会组建方式": normalize_text(row.get("评标委员会组建方式", "")),
            "评标委员会成员名单": normalize_text(row.get("评标委员会成员名单", "")),
            "详情链接": detail_url,
            "_members": members,
        }
    return existing_map


def crawl(days: int, max_pages: Optional[int], timeout: int, delay: float) -> List[Dict]:
    now = dt.datetime.now()
    start_time = (now - dt.timedelta(days=days)).strftime("%Y-%m-%d 00:00:00")
    end_time = now.strftime("%Y-%m-%d 23:59:59")

    session = requests.Session()
    ensure_session(session, timeout=timeout)

    total_count, first_records = fetch_list_page(
        session=session,
        page_start=0,
        start_time=start_time,
        end_time=end_time,
        timeout=timeout,
    )
    total_pages = (total_count + PAGE_SIZE - 1) // PAGE_SIZE
    if max_pages is not None:
        total_pages = min(total_pages, max_pages)

    print(f"命中公告总数: {total_count}，计划抓取页数: {total_pages}")

    existing_rows = load_existing_rows()
    if existing_rows:
        print(f"检测到历史数据: {len(existing_rows)} 条，将跳过已完整提取记录")

    all_rows: List[Dict] = []
    visited_urls = set()
    processed_count = 0
    complete_count = 0
    skipped_complete = 0

    for page_idx in range(total_pages):
        if page_idx == 0:
            records = first_records
        else:
            _, records = fetch_list_page(
                session=session,
                page_start=page_idx * PAGE_SIZE,
                start_time=start_time,
                end_time=end_time,
                timeout=timeout,
            )

        print(f"抓取第 {page_idx + 1}/{total_pages} 页，条数: {len(records)}")
        for idx, record in enumerate(records):
            link = record.get("linkurl", "")
            detail_url = urljoin(BASE_HOST, link)
            if not detail_url or detail_url in visited_urls:
                continue
            visited_urls.add(detail_url)

            old_row = existing_rows.get(detail_url)
            if old_row and is_row_complete(old_row):
                all_rows.append(old_row)
                processed_count += 1
                complete_count += 1
                skipped_complete += 1
                rate = (complete_count / processed_count * 100.0) if processed_count else 0.0
                print_progress(
                    processed_count,
                    total_count,
                    prefix=f"详情页抓取(完整率 {rate:.1f}%, 跳过 {skipped_complete})",
                )
                continue

            title = normalize_text(record.get("title") or record.get("titlenew") or "")
            publish_from_list = normalize_text(record.get("infodate") or "")

            try:
                response = session.get(detail_url, headers={"User-Agent": REQUEST_HEADERS["User-Agent"], "Referer": LIST_URL}, timeout=timeout)
                response.raise_for_status()
                parsed = parse_detail(response.text, record_title=title)
            except Exception as exc:
                parsed = {
                    "项目名称": title,
                    "公开时间": publish_from_list,
                    "评标委员会组建方式": "",
                    "评标委员会成员名单": "",
                    "_members": [],
                }
                print(f"详情解析失败: {detail_url} -> {exc}")

            if not parsed.get("公开时间"):
                parsed["公开时间"] = publish_from_list

            parsed["详情链接"] = detail_url
            all_rows.append(parsed)
            processed_count += 1
            if is_row_complete(parsed):
                complete_count += 1
            rate = (complete_count / processed_count * 100.0) if processed_count else 0.0
            print_progress(
                processed_count,
                total_count,
                prefix=f"详情页抓取(完整率 {rate:.1f}%, 跳过 {skipped_complete})",
            )

            if delay > 0:
                time.sleep(delay)

    return all_rows


def save(rows: List[Dict]) -> Tuple[str, str]:
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    max_members = max((len(item.get("_members", [])) for item in rows), default=0)

    export_rows = []
    for row in rows:
        item = {
            "项目名称": row.get("项目名称", ""),
            "公开时间": row.get("公开时间", ""),
            "评标委员会组建方式": row.get("评标委员会组建方式", ""),
            "评标委员会成员名单": row.get("评标委员会成员名单", ""),
            "详情链接": row.get("详情链接", ""),
        }
        members = row.get("_members", [])
        for idx in range(max_members):
            item[f"成员{idx + 1}"] = members[idx] if idx < len(members) else ""
        export_rows.append(item)

    dataframe = pd.DataFrame(export_rows)
    csv_path = os.path.join(OUTPUT_DIR, OUTPUT_CSV)
    xlsx_path = os.path.join(OUTPUT_DIR, OUTPUT_XLSX)
    dataframe.to_csv(csv_path, index=False, encoding="utf-8-sig")
    dataframe.to_excel(xlsx_path, index=False)
    return csv_path, xlsx_path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="抓取重庆公共资源交易网近三个月中标结果公示")
    parser.add_argument("--days", type=int, default=90, help="抓取最近多少天，默认90")
    parser.add_argument("--max-pages", type=int, default=None, help="最多抓取页数，默认抓取全部")
    parser.add_argument("--timeout", type=int, default=30, help="HTTP超时秒数")
    parser.add_argument("--delay", type=float, default=0.1, help="每条详情之间延时秒数")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    rows = crawl(days=args.days, max_pages=args.max_pages, timeout=args.timeout, delay=args.delay)
    csv_path, xlsx_path = save(rows)
    print(f"抓取完成，共 {len(rows)} 条")
    print(f"CSV: {csv_path}")
    print(f"XLSX: {xlsx_path}")


if __name__ == "__main__":
    main()
