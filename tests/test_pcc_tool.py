"""用假資料驗證篩選、去重、匯出邏輯（不連網）。假資料格式依社群 API 的欄位推測。"""
import sys
from datetime import date
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import pcc_tool as t
from openpyxl import load_workbook

FAKE = [
    {"date": 20261210, "unit_id": "A1", "unit_name": "某某市政府", "job_number": "001",
     "brief": {"title": "資料爬蟲系統委外", "type": "招標公告", "category": "勞務類"}},
    {"date": 20261201, "unit_id": "A1", "unit_name": "某某市政府", "job_number": "001",
     "brief": {"title": "資料爬蟲系統委外", "type": "招標公告", "category": "勞務類"}},  # 重複，較舊
    {"date": 20261105, "unit_id": "B2", "unit_name": "某某大學", "job_number": "002",
     "brief": {"title": "爬蟲與資料分析平台", "type": "決標公告", "category": "勞務類"}},
    {"date": 20260801, "unit_id": "C3", "unit_name": "某某局", "job_number": "003",
     "brief": {"title": "網站爬蟲維護", "type": "招標公告", "category": "勞務類"}},  # 太舊
    {"date": 20261209, "unit_id": "D4", "unit_name": "某某處", "job_number": "004",
     "brief": {"title": "道路爬蟲式路面工程", "type": "招標公告", "category": "工程類"}},  # 排除詞
    {"date": "壞日期", "unit_id": "E5", "unit_name": "某某所", "job_number": "005",
     "brief": {"title": "爬蟲測試", "type": "招標公告", "category": "勞務類"}},
    {"date": 20261207, "unit_id": "F6", "unit_name": "缺欄位機關", "job_number": "006"},  # 沒有 brief
]


def test_dedupe_keeps_latest():
    rows = t.filter_rows(FAKE)
    a1 = [r for r in rows if r["unit_id"] == "A1"]
    assert len(a1) == 1 and a1[0]["date"] == date(2026, 12, 10)


def test_since_and_exclude():
    rows = t.filter_rows(FAKE, since=date(2026, 11, 1), exclude=["工程"])
    ids = {r["unit_id"] for r in rows}
    assert ids == {"A1", "B2", "F6"}  # C3 太舊、D4 被排除、E5 日期無法解析被濾掉


def test_types():
    rows = t.filter_rows(FAKE, types=["決標"])
    assert [r["unit_id"] for r in rows] == ["B2"]


def test_sorted_newest_first():
    rows = t.filter_rows(FAKE, since=date(2026, 11, 1))
    dates = [r["date"] for r in rows]
    assert dates == sorted(dates, reverse=True)


def test_export(tmp_path):
    rows = t.filter_rows(FAKE, since=date(2026, 11, 1), exclude=["工程"])
    out = tmp_path / "x.xlsx"
    t.export_excel(rows, out, ["爬蟲"])
    wb = load_workbook(out)
    ws = wb["標案清單"]
    assert [c.value for c in ws[1]] == t.HEADERS
    assert ws.max_row == len(rows) + 1
    assert ws["A2"].value.date() == date(2026, 12, 10)
    assert wb["說明"]["B1"].value == "爬蟲"


def test_cli_end_to_end(tmp_path, capsys):
    out = tmp_path / "o.xlsx"
    with patch.object(t, "fetch_keyword", return_value=FAKE):
        t.main(["爬蟲", "--since", "2026-11-01", "--exclude", "工程", "--out", str(out)])
    assert out.exists()
    assert "篩選後 3 筆" in capsys.readouterr().out


def test_bad_format_raises():
    class R:
        def raise_for_status(self): pass
        def json(self): return {"oops": 1}
    class S:
        def get(self, *a, **k): return R()
    try:
        t.fetch_keyword("x", S())
    except RuntimeError as e:
        assert "records" in str(e)
    else:
        raise AssertionError("應該要丟錯")
