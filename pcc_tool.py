"""政府採購公告關鍵字監控：依關鍵字搜尋、篩選、去重，匯出 Excel。

資料來源：g0v 社群整理的政府電子採購網資料 API（pcc-api.openfun.app）。
使用時請註明「資料來源：政府電子採購網」。
"""
import argparse
import sys
from datetime import date, datetime

import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

API_BASE = "https://pcc-api.openfun.app/api"
TIMEOUT = 20
HEADERS = ["公告日期", "機關名稱", "標案案號", "標案名稱", "類型", "分類", "詳細資料連結"]


def parse_date(value):
    """把 API 的日期（例如 20261210）轉成 date；格式不認得就回傳 None。"""
    s = str(value).strip()
    for fmt in ("%Y%m%d", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    return None


def fetch_keyword(keyword, session=None):
    """向 API 搜尋一個關鍵字，回傳 records 清單。失敗時丟出清楚的錯誤訊息。"""
    http = session or requests
    url = f"{API_BASE}/searchbytitle"
    try:
        resp = http.get(url, params={"query": keyword}, timeout=TIMEOUT)
        resp.raise_for_status()
        data = resp.json()
    except requests.RequestException as e:
        raise RuntimeError(f"連線失敗（關鍵字：{keyword}）：{e}") from e
    except ValueError as e:
        raise RuntimeError(f"回傳內容不是 JSON（關鍵字：{keyword}）") from e
    records = data.get("records") if isinstance(data, dict) else None
    if not isinstance(records, list):
        raise RuntimeError(f"回傳格式和預期不同，找不到 records（關鍵字：{keyword}）")
    return records


def to_row(rec):
    brief = rec.get("brief") or {}
    d = parse_date(rec.get("date"))
    unit_id = rec.get("unit_id", "")
    job = rec.get("job_number", "")
    link = rec.get("tender_api_url") or f"{API_BASE}/tender?unit_id={unit_id}&job_number={job}"
    return {
        "date": d,
        "unit_id": unit_id,
        "unit_name": rec.get("unit_name", ""),
        "job_number": job,
        "title": brief.get("title", ""),
        "type": brief.get("type", ""),
        "category": brief.get("category", ""),
        "link": link,
    }


def filter_rows(records, since=None, exclude=(), types=()):
    """轉成列、依條件篩選，並以（機關, 案號）去重，只留日期最新的一筆。"""
    best = {}
    for rec in records:
        row = to_row(rec)
        if since and (row["date"] is None or row["date"] < since):
            continue
        if any(x and x in row["title"] for x in exclude):
            continue
        if types and not any(t in row["type"] for t in types):
            continue
        key = (row["unit_id"], row["job_number"])
        old = best.get(key)
        if old is None or (row["date"] and (old["date"] is None or row["date"] > old["date"])):
            best[key] = row
    rows = list(best.values())
    rows.sort(key=lambda r: r["date"] or date.min, reverse=True)
    return rows


def export_excel(rows, path, keywords):
    wb = Workbook()
    ws = wb.active
    ws.title = "標案清單"
    ws.append(HEADERS)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="305496")
    for r in rows:
        ws.append([r["date"], r["unit_name"], r["job_number"], r["title"],
                   r["type"], r["category"], r["link"]])
    for row in ws.iter_rows(min_row=2, min_col=1, max_col=1):
        row[0].number_format = "yyyy-mm-dd"
    widths = [12, 28, 18, 60, 14, 14, 60]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    info = wb.create_sheet("說明")
    info.append(["搜尋關鍵字", "、".join(keywords)])
    info.append(["產生時間", datetime.now().strftime("%Y-%m-%d %H:%M")])
    info.append(["筆數", len(rows)])
    info.append(["資料來源", "政府電子採購網（經 g0v 社群 API 整理）"])
    info.column_dimensions["A"].width = 14
    info.column_dimensions["B"].width = 60
    wb.save(path)


def main(argv=None):
    p = argparse.ArgumentParser(description="政府採購公告關鍵字監控，匯出 Excel")
    p.add_argument("keywords", nargs="+", help="搜尋關鍵字，可多個")
    p.add_argument("--since", help="只留此日期（含）之後的公告，格式 YYYY-MM-DD")
    p.add_argument("--exclude", nargs="*", default=[], help="標題含這些字就排除")
    p.add_argument("--types", nargs="*", default=[], help="只留類型含這些字的公告，例如 招標 決標")
    p.add_argument("--out", default="tenders.xlsx", help="輸出 Excel 檔名")
    args = p.parse_args(argv)

    since = None
    if args.since:
        since = parse_date(args.since)
        if since is None:
            sys.exit("--since 格式請用 YYYY-MM-DD，例如 2026-11-01")

    all_records = []
    with requests.Session() as s:
        for kw in args.keywords:
            try:
                recs = fetch_keyword(kw, s)
            except RuntimeError as e:
                print(f"[略過] {e}", file=sys.stderr)
                continue
            print(f"關鍵字「{kw}」：取得 {len(recs)} 筆")
            all_records.extend(recs)

    if not all_records:
        sys.exit("沒有取得任何資料，未產生檔案。")
    rows = filter_rows(all_records, since, args.exclude, args.types)
    export_excel(rows, args.out, args.keywords)
    print(f"篩選後 {len(rows)} 筆，已輸出 {args.out}")


if __name__ == "__main__":
    main()
