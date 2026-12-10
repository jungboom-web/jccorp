import os
import io
import json
import base64
from datetime import date, datetime, timedelta
from typing import Optional, List
import zoneinfo

import httpx
from fastapi import FastAPI, HTTPException, Query, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, StreamingResponse
from pydantic import BaseModel

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

app = FastAPI(title="무역 손익 정산 & MLCC 견적 관리 시스템 (다크 모드)")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FRANKFURTER_BASE = "https://api.frankfurter.app"
RATE_LABEL = "서울 외환시장 기준가"
LOGO_DATA_URI = "data:image/png;base64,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"
KST = zoneinfo.ZoneInfo("Asia/Seoul")

DEFAULT_USD_JPY = 160.350
DEFAULT_PREV_USD_JPY = 159.930

DATA_DIR = os.environ.get("DATA_DIR") or os.environ.get("QUOTES_DIR") or BASE_DIR
try:
    os.makedirs(DATA_DIR, exist_ok=True)
except Exception:
    DATA_DIR = BASE_DIR

QUOTES_FILE = os.path.join(DATA_DIR, "mlcc_quotes.json")
BACKUP_QUOTES_FILE = os.path.join(BASE_DIR, "mlcc_quotes.json")
TMP_QUOTES_FILE = "/tmp/jccorp_mlcc_quotes_backup.json"
DELETED_IDS_FILE = os.path.join(DATA_DIR, "deleted_quote_ids.json")

GITHUB_TOKEN = (os.environ.get("GITHUB_TOKEN") or os.environ.get("GH_TOKEN") or "").strip()
GITHUB_REPO = (os.environ.get("GITHUB_REPO") or os.environ.get("GITHUB_REPOSITORY") or "").strip()
GITHUB_BRANCH = (os.environ.get("GITHUB_BRANCH") or "main").strip()
GITHUB_QUOTES_PATH = (os.environ.get("GITHUB_QUOTES_PATH") or "mlcc_quotes.json").strip().lstrip("/")

GITHUB_SYNC_STATE = {
    "enabled": bool(GITHUB_TOKEN and GITHUB_REPO),
    "repo": GITHUB_REPO or None,
    "branch": GITHUB_BRANCH,
    "path": GITHUB_QUOTES_PATH,
    "last_pull_at": None,
    "last_pull_ok": None,
    "last_push_at": None,
    "last_push_ok": None,
    "last_error": None,
    "last_sha": None,
}

DEFAULT_SEED_QUOTES = [
    {
        "id": "20261203090000000001",
        "submission_date": "2026-12-03",
        "created_at": "2026-12-03 09:00:00",
        "mlcc_type": "GRM033C80J105ME05D",
        "vendor": "삼호테크",
        "purchase_currency": "JPY",
        "purchase_amount": 1.0,
        "purchase_formatted": "1.000",
        "purchase_krw": "8.22",
        "purchase_usd": "0.006197",
        "sales_currency": "KRW",
        "sales_amount": 30.0,
        "sales_formatted": "30.00",
        "sales_krw": "30.00",
        "sales_usd": "0.022599",
        "overhead_pct": "3.00",
        "net_profit_krw": "21.53",
        "net_profit_usd": "0.016220",
        "margin_rate": "71.76",
        "calc_basis": "원화(KRW) 기준",
        "applied_rates": "1 USD = 161.36 JPY (1 USD = 1,327.39 KRW)",
        "notes": ""
    }
]


def _quote_sort_key(item: dict) -> tuple:
    return (
        str(item.get("submission_date") or ""),
        int(item.get("created_seq") or 0),
        str(item.get("created_at") or ""),
        str(item.get("id") or ""),
    )


def _load_deleted_ids() -> set[str]:
    if os.path.exists(DELETED_IDS_FILE):
        try:
            with open(DELETED_IDS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list):
                    return {str(x) for x in data if x}
        except Exception:
            pass
    return set()


def _save_deleted_ids(ids: set[str]) -> None:
    try:
        parent = os.path.dirname(DELETED_IDS_FILE)
        if parent:
            os.makedirs(parent, exist_ok=True)
        with open(DELETED_IDS_FILE, "w", encoding="utf-8") as f:
            json.dump(sorted(ids), f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"Deleted IDs save warning: {e}")


DELETED_QUOTE_IDS: set[str] = _load_deleted_ids()


def _github_headers() -> dict:
    return {
        "Authorization": f"Bearer {GITHUB_TOKEN}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "JCCorp-MLCC-Dashboard-Sync",
    }


def _github_contents_url() -> str:
    return f"https://api.github.com/repos/{GITHUB_REPO}/contents/{GITHUB_QUOTES_PATH}"


async def github_pull_quotes() -> tuple[Optional[List[dict]], Optional[str]]:
    if not (GITHUB_TOKEN and GITHUB_REPO):
        return None, None
    now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
    try:
        async with httpx.AsyncClient(timeout=10.0) as client:
            resp = await client.get(
                _github_contents_url(),
                headers=_github_headers(),
                params={"ref": GITHUB_BRANCH},
            )
            if resp.status_code == 404:
                GITHUB_SYNC_STATE.update({
                    "last_pull_at": now_str,
                    "last_pull_ok": True,
                    "last_error": None,
                    "last_sha": None,
                })
                return [], None
            if resp.status_code != 200:
                err_msg = f"GitHub PULL 실패 ({resp.status_code}): {resp.text[:180]}"
                GITHUB_SYNC_STATE.update({
                    "last_pull_at": now_str,
                    "last_pull_ok": False,
                    "last_error": err_msg,
                })
                return None, None

            body = resp.json()
            sha = body.get("sha")
            raw_b64 = body.get("content", "")
            decoded = base64.b64decode(raw_b64).decode("utf-8")
            data = json.loads(decoded)
            if not isinstance(data, list):
                data = []

            GITHUB_SYNC_STATE.update({
                "last_pull_at": now_str,
                "last_pull_ok": True,
                "last_error": None,
                "last_sha": sha,
            })
            return data, sha
    except Exception as e:
        GITHUB_SYNC_STATE.update({
            "last_pull_at": now_str,
            "last_pull_ok": False,
            "last_error": f"GitHub PULL 예외: {str(e)}",
        })
        return None, None


async def github_push_quotes(quotes: List[dict], commit_message: Optional[str] = None) -> bool:
    if not (GITHUB_TOKEN and GITHUB_REPO):
        return False
    now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
    msg = commit_message or f"chore(quotes): auto sync mlcc_quotes.json ({now_str} KST)"
    payload_str = json.dumps(quotes, ensure_ascii=False, indent=2)
    encoded_b64 = base64.b64encode(payload_str.encode("utf-8")).decode("ascii")

    try:
        async with httpx.AsyncClient(timeout=12.0) as client:
            sha = GITHUB_SYNC_STATE.get("last_sha")
            get_resp = await client.get(
                _github_contents_url(),
                headers=_github_headers(),
                params={"ref": GITHUB_BRANCH},
            )
            if get_resp.status_code == 200:
                sha = get_resp.json().get("sha")
            elif get_resp.status_code == 404:
                sha = None

            put_body = {
                "message": msg,
                "content": encoded_b64,
                "branch": GITHUB_BRANCH,
            }
            if sha:
                put_body["sha"] = sha

            put_resp = await client.put(
                _github_contents_url(),
                headers=_github_headers(),
                json=put_body,
            )
            if put_resp.status_code in (200, 201):
                new_sha = (put_resp.json().get("content") or {}).get("sha")
                GITHUB_SYNC_STATE.update({
                    "last_push_at": now_str,
                    "last_push_ok": True,
                    "last_error": None,
                    "last_sha": new_sha or sha,
                })
                return True

            err_msg = f"GitHub PUSH 실패 ({put_resp.status_code}): {put_resp.text[:180]}"
            GITHUB_SYNC_STATE.update({
                "last_push_at": now_str,
                "last_push_ok": False,
                "last_error": err_msg,
            })
            return False
    except Exception as e:
        GITHUB_SYNC_STATE.update({
            "last_push_at": now_str,
            "last_push_ok": False,
            "last_error": f"GitHub PUSH 예외: {str(e)}",
        })
        return False


def _read_json_quotes(path: str) -> List[dict]:
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list):
                    return data
        except Exception:
            pass
    return []


def _merge_quote_lists(*lists: List[dict]) -> List[dict]:
    merged_by_id = {}
    for q_list in lists:
        if not q_list:
            continue
        for item in q_list:
            if not isinstance(item, dict):
                continue
            qid = str(item.get("id") or "")
            key = qid if qid else f"{item.get('submission_date','')}_{item.get('mlcc_type','')}_{item.get('vendor','')}_{item.get('created_at','')}"
            existing = merged_by_id.get(key)
            if not existing:
                merged_by_id[key] = item
            else:
                prev_ts = existing.get("updated_at") or existing.get("created_at") or ""
                curr_ts = item.get("updated_at") or item.get("created_at") or ""
                if curr_ts >= prev_ts:
                    merged_by_id[key] = item
    return list(merged_by_id.values())


def load_quotes(persist_if_missing: bool = False) -> List[dict]:
    primary = _read_json_quotes(QUOTES_FILE)
    backup = _read_json_quotes(BACKUP_QUOTES_FILE)
    tmp_bak = _read_json_quotes(TMP_QUOTES_FILE)

    has_any_file = any(os.path.exists(p) for p in (QUOTES_FILE, BACKUP_QUOTES_FILE, TMP_QUOTES_FILE))
    base_lists = [backup, tmp_bak, primary] if has_any_file else [DEFAULT_SEED_QUOTES]
    merged = _merge_quote_lists(*base_lists)

    if DELETED_QUOTE_IDS:
        merged = [q for q in merged if str(q.get("id")) not in DELETED_QUOTE_IDS]

    if not merged and not has_any_file:
        merged = list(DEFAULT_SEED_QUOTES)

    if persist_if_missing or not has_any_file:
        save_quotes(merged)

    return merged


def extract_submitted_mlcc_types(quotes: List[dict], q_filter: Optional[str] = None) -> List[dict]:
    stats_by_type: dict[str, dict] = {}
    sorted_quotes = sorted(quotes, key=_quote_sort_key, reverse=True)
    needle = (q_filter or "").strip().lower()

    for item in sorted_quotes:
        if not isinstance(item, dict):
            continue
        raw_type = str(item.get("mlcc_type") or "").strip()
        if not raw_type:
            continue
        vendor = str(item.get("vendor") or "").strip()
        sub_date = str(item.get("submission_date") or "").strip()

        if raw_type not in stats_by_type:
            stats_by_type[raw_type] = {
                "mlcc_type": raw_type,
                "count": 1,
                "latest_date": sub_date,
                "latest_vendor": vendor,
                "vendors": [vendor] if vendor else [],
            }
        else:
            entry = stats_by_type[raw_type]
            entry["count"] += 1
            if vendor and vendor not in entry["vendors"]:
                entry["vendors"].append(vendor)
            if sub_date and (not entry["latest_date"] or sub_date > entry["latest_date"]):
                entry["latest_date"] = sub_date
                if vendor:
                    entry["latest_vendor"] = vendor

    result = list(stats_by_type.values())
    if needle:
        result = [
            r for r in result
            if needle in r["mlcc_type"].lower()
            or needle in r["latest_vendor"].lower()
            or any(needle in v.lower() for v in r["vendors"])
        ]
    return result


def save_quotes(quotes: List[dict]):
    payload = json.dumps(quotes, ensure_ascii=False, indent=2)
    for target in {QUOTES_FILE, BACKUP_QUOTES_FILE, TMP_QUOTES_FILE}:
        try:
            parent = os.path.dirname(target)
            if parent:
                os.makedirs(parent, exist_ok=True)
            tmp_path = f"{target}.tmp.{os.getpid()}"
            with open(tmp_path, "w", encoding="utf-8") as f:
                f.write(payload)
            os.replace(tmp_path, target)
        except Exception as e:
            print(f"Quote save warning ({target}): {e}")


def _to_float_safe(val, default: float = 0.0) -> float:
    if val is None:
        return default
    if isinstance(val, (int, float)):
        return float(val)
    cleaned = str(val).replace(",", "").replace("$", "").replace("원", "").replace("%", "").strip()
    try:
        return float(cleaned)
    except Exception:
        return default


def build_quotes_excel_bytes(quotes: List[dict], filter_label: str = "전체 품목") -> bytes:
    if not HAS_OPENPYXL:
        raise HTTPException(status_code=500, detail="서버에 openpyxl 패키지가 설치되어 있지 않습니다.")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "MLCC 견적 내역"
    ws.views.sheetView[0].showGridLines = True

    navy_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    sub_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    total_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")

    title_font = Font(name="맑은 고딕", size=14, bold=True, color="FFFFFF")
    meta_font = Font(name="맑은 고딕", size=9.5, bold=False, color="334155")
    header_font = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="맑은 고딕", size=10, bold=False, color="0F172A")
    bold_font = Font(name="맑은 고딕", size=10, bold=True, color="0F172A")
    plus_font = Font(name="맑은 고딕", size=10, bold=True, color="DC2626")
    minus_font = Font(name="맑은 고딕", size=10, bold=True, color="2563EB")

    thin_side = Side(border_style="thin", color="CBD5E1")
    med_navy = Side(border_style="medium", color="1E293B")
    double_bottom = Side(border_style="double", color="0F172A")

    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_border = Border(left=thin_side, right=thin_side, top=med_navy, bottom=med_navy)
    total_border = Border(left=thin_side, right=thin_side, top=med_navy, bottom=double_bottom)

    ws.merge_cells("A1:N1")
    ws["A1"] = "JC CORP · MLCC 품목별·업체별 제출 견적서 내역"
    ws["A1"].font = title_font
    ws["A1"].fill = navy_fill
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 32

    now_kst = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S KST")
    ws.merge_cells("A2:N2")
    ws["A2"] = f"조회 필터: {filter_label} | 총 건수: {len(quotes):,}건 | 출력 일시: {now_kst}"
    ws["A2"].font = meta_font
    ws["A2"].fill = sub_fill
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 22

    headers = [
        "No.", "제출일자", "MLCC 종류 (Part No.)", "업체명", "적용 환율",
        "매입통화", "매입금액", "매입 원화환산(KRW)", "부대비(%)",
        "매출통화", "매출금액", "매출 원화환산(KRW)", "정산 이익금액(기준)", "매출이익률(%)",
    ]
    header_row = 4
    ws.row_dimensions[header_row].height = 26
    for col_idx, h_text in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=h_text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = header_border

    sorted_quotes = sorted(quotes, key=_quote_sort_key, reverse=True)

    start_data_row = 5
    for idx, q in enumerate(sorted_quotes, start=1):
        r = start_data_row + idx - 1
        ws.row_dimensions[r].height = 22

        p_curr = str(q.get("purchase_currency") or "USD").upper()
        s_curr = str(q.get("sales_currency") or "USD").upper()
        p_amt = _to_float_safe(q.get("purchase_amount"))
        s_amt = _to_float_safe(q.get("sales_amount"))
        p_krw = _to_float_safe(q.get("purchase_krw"))
        s_krw = _to_float_safe(q.get("sales_krw"))
        overhead_pct = _to_float_safe(q.get("overhead_pct"))
        margin_rate = _to_float_safe(q.get("margin_rate"))

        p_rate = q.get("purchase_rate")
        if p_rate is not None and _to_float_safe(p_rate) > 0:
            dec = 3 if p_curr == "JPY" else (6 if p_curr == "USD" else 2)
            prefix = q.get("rate_mode") or ("1USD→JPY" if p_curr == "JPY" else ("USD→USD" if p_curr == "USD" else "원화→원화"))
            rate_str = f"{prefix}: {_to_float_safe(p_rate):,.{dec}f}"
        else:
            rate_str = str(q.get("applied_rates") or "")

        if s_curr == "KRW":
            profit_val = _to_float_safe(q.get("net_profit_krw"))
            profit_fmt = "#,##0.00\" 원\""
        else:
            profit_val = _to_float_safe(q.get("net_profit_usd"))
            profit_fmt = "$#,##0.000000"

        p_fmt = "#,##0.000" if p_curr == "JPY" else ("#,##0.000000" if p_curr == "USD" else "#,##0.00")
        s_fmt = "#,##0.000" if s_curr == "JPY" else ("#,##0.000000" if s_curr == "USD" else "#,##0.00")

        row_values = [
            idx, str(q.get("submission_date") or ""), str(q.get("mlcc_type") or ""),
            str(q.get("vendor") or ""), rate_str, p_curr, p_amt, p_krw, overhead_pct,
            s_curr, s_amt, s_krw, profit_val, margin_rate,
        ]

        is_even = (idx % 2 == 0)
        for c_idx, val in enumerate(row_values, start=1):
            cell = ws.cell(row=r, column=c_idx, value=val)
            cell.font = body_font
            cell.border = cell_border
            if is_even:
                cell.fill = zebra_fill

            if c_idx in (1, 2, 6, 10):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx in (3, 4, 5):
                cell.alignment = Alignment(horizontal="left", vertical="center")
                if c_idx == 3:
                    cell.font = bold_font
            else:
                cell.alignment = Alignment(horizontal="right", vertical="center")

        ws.cell(row=r, column=7).number_format = p_fmt
        ws.cell(row=r, column=8).number_format = "#,##0.00"
        ws.cell(row=r, column=9).number_format = "0.00\"%\""
        ws.cell(row=r, column=11).number_format = s_fmt
        ws.cell(row=r, column=12).number_format = "#,##0.00"
        ws.cell(row=r, column=13).number_format = profit_fmt
        ws.cell(row=r, column=14).number_format = "0.00\"%\""

        sign_font = plus_font if margin_rate >= 0 else minus_font
        ws.cell(row=r, column=13).font = sign_font
        ws.cell(row=r, column=14).font = sign_font

    end_data_row = start_data_row + len(sorted_quotes) - 1
    total_row = end_data_row + 1 if sorted_quotes else start_data_row
    ws.row_dimensions[total_row].height = 24

    for c_idx in range(1, 15):
        c = ws.cell(row=total_row, column=c_idx)
        c.fill = total_fill
        c.border = total_border
        c.font = bold_font

    ws.cell(row=total_row, column=1, value="합계").alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(row=total_row, column=3, value=f"총 {len(sorted_quotes):,}건").alignment = Alignment(horizontal="left", vertical="center")

    if sorted_quotes:
        ws.cell(row=total_row, column=8, value=f"=SUM(H{start_data_row}:H{end_data_row})").number_format = "#,##0.00"
        ws.cell(row=total_row, column=8).alignment = Alignment(horizontal="right", vertical="center")

        ws.cell(row=total_row, column=9, value=f"=AVERAGE(I{start_data_row}:I{end_data_row})").number_format = "0.00\"%\""
        ws.cell(row=total_row, column=9).alignment = Alignment(horizontal="right", vertical="center")

        ws.cell(row=total_row, column=12, value=f"=SUM(L{start_data_row}:L{end_data_row})").number_format = "#,##0.00"
        ws.cell(row=total_row, column=12).alignment = Alignment(horizontal="right", vertical="center")

        ws.cell(row=total_row, column=14, value=f"=AVERAGE(N{start_data_row}:N{end_data_row})").number_format = "0.00\"%\""
        ws.cell(row=total_row, column=14).alignment = Alignment(horizontal="right", vertical="center")

    col_widths = {
        1: 7, 2: 14, 3: 25, 4: 18, 5: 26, 6: 10, 7: 16,
        8: 18, 9: 12, 10: 10, 11: 16, 12: 18, 13: 19, 14: 14,
    }
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "A5"
    if sorted_quotes:
        ws.auto_filter.ref = f"A4:N{end_data_row}"

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


class TradeRequest(BaseModel):
    jpy_total_price: float
    purchase_date: str
    usd_total_price: float
    sales_date: str
    other_expenses_krw: Optional[float] = 0.0
    rate_type: Optional[str] = RATE_LABEL


class QuoteRequest(BaseModel):
    id: Optional[str] = None
    submission_date: str
    mlcc_type: str
    vendor: str
    purchase_currency: str
    purchase_amount: float
    purchase_rate: Optional[float] = None
    rate_mode: Optional[str] = None
    sales_currency: str
    sales_amount: float
    overhead_pct: float
    applied_rates: Optional[str] = None
    created_seq: Optional[int] = None
    notes: Optional[str] = ""


class QuotePreviewRequest(BaseModel):
    purchase_currency: str
    purchase_amount: float
    sales_currency: str
    sales_amount: float
    overhead_pct: float


class QuoteSyncBulkRequest(BaseModel):
    quotes: List[dict]
    deleted_ids: Optional[List[str]] = []


class QuoteExcelExportRequest(BaseModel):
    quotes: Optional[List[dict]] = None
    mlcc_type: Optional[str] = None


def fmt_num(val: Optional[float], decimals: int = 2) -> Optional[str]:
    if val is None:
        return None
    if decimals == 0:
        return f"{round(val):,}"
    return f"{round(val, decimals):,.{decimals}f}"


def get_previous_business_days(ref_date: date, count: int = 3) -> list[date]:
    business_days: list[date] = []
    curr = ref_date - timedelta(days=1)
    while len(business_days) < count:
        if curr.weekday() < 5:
            business_days.append(curr)
        curr -= timedelta(days=1)
    return business_days


def load_index_html(default_date: str) -> str:
    paths = [
        os.path.join(BASE_DIR, "templates", "index.html"),
        os.path.join(BASE_DIR, "index.html"),
    ]
    for p in paths:
        if os.path.exists(p):
            with open(p, "r", encoding="utf-8") as f:
                content = f.read()
            return content.replace("{{ default_date }}", default_date)
    return "<html><body style='background:#0f172a;color:#fff;'><h1>index.html 로드 실패</h1></body></html>"


async def fetch_realtime_usd_jpy() -> dict:
    price = DEFAULT_USD_JPY
    prev_close = DEFAULT_PREV_USD_JPY
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
    }
    try:
        async with httpx.AsyncClient(headers=headers, timeout=5.0, follow_redirects=True) as client:
            resp = await client.get("https://query1.finance.yahoo.com/v8/finance/chart/USDJPY=X?interval=1d&range=5d")
            if resp.status_code == 200:
                meta = (resp.json().get("chart") or {}).get("result", [{}])[0].get("meta", {})
                live_p = meta.get("regularMarketPrice") or meta.get("chartPreviousClose")
                live_prev = meta.get("chartPreviousClose") or meta.get("previousClose")
                if live_p and float(live_p) > 0:
                    price = round(float(live_p), 3)
                if live_prev and float(live_prev) > 0:
                    prev_close = round(float(live_prev), 3)
    except Exception as e:
        print(f"USD/JPY live fetch fallback: {e}")

    diff = round(price - prev_close, 3)
    rate = (diff / prev_close * 100.0) if prev_close else 0.0
    sign = "+" if diff > 0 else ""
    return {
        "rate": f"{price:,.3f}",
        "d1_rate": f"{price:,.3f}",
        "prev_rate": f"{prev_close:,.3f}",
        "change_val": f"{sign}{diff:,.3f}",
        "change_rate": f"{sign}{rate:.2f}%",
        "display_val": f"{price:,.3f} JPY",
        "display_change": f"전일비 {sign}{diff:,.3f}엔 ({sign}{rate:.2f}%)",
        "is_up": diff > 0,
        "is_down": diff < 0,
    }


async def fetch_real_oil_prices(ref_date_str: str) -> dict:
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
    }
    oil_result = {
        "date": ref_date_str,
        "wti": {"close": "75.00", "change_val": "0.00", "change_rate": "0.00%", "is_up": False, "is_down": False},
        "brent": {"close": "78.00", "change_val": "0.00", "change_rate": "0.00%", "is_up": False, "is_down": False},
    }
    try:
        async with httpx.AsyncClient(headers=headers, timeout=5.0, follow_redirects=True) as client:
            wti_resp = await client.get("https://query1.finance.yahoo.com/v8/finance/chart/CL=F?interval=1d&range=5d")
            brent_resp = await client.get("https://query1.finance.yahoo.com/v8/finance/chart/BZ=F?interval=1d&range=5d")

            if wti_resp.status_code == 200:
                meta = wti_resp.json()["chart"]["result"][0]["meta"]
                price = meta.get("regularMarketPrice") or meta.get("chartPreviousClose")
                prev_close = meta.get("previousClose") or meta.get("chartPreviousClose")
                if price and prev_close:
                    diff = price - prev_close
                    rate = (diff / prev_close) * 100
                    sign = "+" if diff > 0 else ""
                    oil_result["wti"] = {
                        "close": fmt_num(price, 2),
                        "change_val": f"{sign}{fmt_num(diff, 2)}",
                        "change_rate": f"{sign}{fmt_num(rate, 2)}%",
                        "is_up": diff > 0,
                        "is_down": diff < 0
                    }
            if brent_resp.status_code == 200:
                meta = brent_resp.json()["chart"]["result"][0]["meta"]
                price = meta.get("regularMarketPrice") or meta.get("chartPreviousClose")
                prev_close = meta.get("previousClose") or meta.get("chartPreviousClose")
                if price and prev_close:
                    diff = price - prev_close
                    rate = (diff / prev_close) * 100
                    sign = "+" if diff > 0 else ""
                    oil_result["brent"] = {
                        "close": fmt_num(price, 2),
                        "change_val": f"{sign}{fmt_num(diff, 2)}",
                        "change_rate": f"{sign}{fmt_num(rate, 2)}%",
                        "is_up": diff > 0,
                        "is_down": diff < 0
                    }
    except Exception as e:
        print(f"Oil price fetch error: {e}")
    return oil_result


@app.get("/", response_class=HTMLResponse)
async def home(request: Request):
    try:
        today = datetime.now(KST).date()
        default_date = today.isoformat()
        html_content = load_index_html(default_date)
        return HTMLResponse(
            content=html_content,
            headers={
                "Cache-Control": "no-store, no-cache, must-revalidate, max-age=0",
                "Pragma": "no-cache",
                "Expires": "0",
            },
        )
    except Exception as e:
        return HTMLResponse(content=f"<h3>서버 내부 오류: {str(e)}</h3>", status_code=500)


@app.get("/health")
async def health_check():
    return {
        "status": "ok",
        "logo_configured": bool(LOGO_DATA_URI),
        "excel_export_enabled": HAS_OPENPYXL,
        "github_sync": GITHUB_SYNC_STATE,
    }


@app.get("/api/sync/status")
async def get_sync_status():
    return {
        "status": "ok",
        "github_sync": GITHUB_SYNC_STATE,
    }


@app.post("/api/sync/pull")
async def manual_or_auto_pull():
    if not GITHUB_SYNC_STATE["enabled"]:
        return {
            "status": "disabled",
            "message": "GITHUB_TOKEN 또는 GITHUB_REPO 환경변수가 설정되지 않았습니다.",
            "github_sync": GITHUB_SYNC_STATE,
            "quotes": sorted(load_quotes(), key=_quote_sort_key, reverse=True),
        }
    remote_quotes, _ = await github_pull_quotes()
    local_quotes = load_quotes()
    if remote_quotes is not None:
        merged = _merge_quote_lists(local_quotes, remote_quotes)
        if DELETED_QUOTE_IDS:
            merged = [q for q in merged if str(q.get("id")) not in DELETED_QUOTE_IDS]
        save_quotes(merged)
        sorted_quotes = sorted(merged, key=_quote_sort_key, reverse=True)
        return {
            "status": "success",
            "message": f"GitHub PULL 완료 ({len(sorted_quotes)}건 동기화)",
            "github_sync": GITHUB_SYNC_STATE,
            "quotes": sorted_quotes,
        }
    return {
        "status": "error",
        "message": GITHUB_SYNC_STATE.get("last_error") or "GitHub PULL 실패",
        "github_sync": GITHUB_SYNC_STATE,
        "quotes": sorted(local_quotes, key=_quote_sort_key, reverse=True),
    }


@app.post("/api/sync/push")
async def manual_or_auto_push(req: Optional[QuoteSyncBulkRequest] = None):
    if req and req.deleted_ids:
        for did in req.deleted_ids:
            if did:
                DELETED_QUOTE_IDS.add(str(did))
        _save_deleted_ids(DELETED_QUOTE_IDS)

    local_quotes = load_quotes()
    if req and req.quotes:
        local_quotes = _merge_quote_lists(local_quotes, req.quotes)
        if DELETED_QUOTE_IDS:
            local_quotes = [q for q in local_quotes if str(q.get("id")) not in DELETED_QUOTE_IDS]

    save_quotes(local_quotes)
    pushed = await github_push_quotes(local_quotes, "chore(quotes): manual/client sync push")
    sorted_quotes = sorted(local_quotes, key=_quote_sort_key, reverse=True)
    return {
        "status": "success" if pushed else ("disabled" if not GITHUB_SYNC_STATE["enabled"] else "error"),
        "pushed": pushed,
        "message": (
            f"GitHub 자동 PUSH 완료 ({len(sorted_quotes)}건)"
            if pushed
            else ("GITHUB_TOKEN/GITHUB_REPO 미설정으로 로컬만 저장됨" if not GITHUB_SYNC_STATE["enabled"] else (GITHUB_SYNC_STATE.get("last_error") or "GitHub PUSH 실패"))
        ),
        "github_sync": GITHUB_SYNC_STATE,
        "quotes": sorted_quotes,
    }


async def get_current_rate_dict() -> dict:
    today = datetime.now(KST).date()
    fetch_start = (today - timedelta(days=7)).isoformat()
    url = f"{FRANKFURTER_BASE}/{fetch_start}..{today.isoformat()}"
    usd_jpy_info = await fetch_realtime_usd_jpy()
    live_usd_jpy = float(str(usd_jpy_info["rate"]).replace(",", "")) or DEFAULT_USD_JPY
    async with httpx.AsyncClient(timeout=10.0, follow_redirects=True) as client:
        resp = await client.get(url, params={"from": "USD", "to": "KRW,JPY"})
        if resp.status_code == 200:
            rates_data = resp.json().get("rates", {})
            if rates_data:
                latest_date = sorted(rates_data.keys())[-1]
                usd_krw = rates_data[latest_date].get("KRW", 1312.32)
                jpy_krw = (usd_krw / live_usd_jpy) if live_usd_jpy else 9.0
                return {"USD_KRW": usd_krw, "USD_JPY": live_usd_jpy, "JPY_KRW": jpy_krw, "JPY100_KRW": jpy_krw * 100}
    return {"USD_KRW": 1312.32, "USD_JPY": live_usd_jpy, "JPY_KRW": 1312.32 / live_usd_jpy, "JPY100_KRW": (1312.32 / live_usd_jpy) * 100}


async def get_month_end_rate(target_date_str: str, from_curr: str, to_curr: str) -> float:
    try:
        dt = datetime.strptime(target_date_str, "%Y-%m-%d").date()
    except ValueError:
        raise HTTPException(status_code=400, detail="올바른 날짜 형식이 아닙니다 (YYYY-MM-DD).")

    if dt.month == 12:
        next_month = date(dt.year + 1, 1, 1)
    else:
        next_month = date(dt.year, dt.month + 1, 1)

    month_end = next_month - timedelta(days=1)
    today = datetime.now(KST).date()

    query_date = month_end if month_end <= today else today
    start_search = query_date - timedelta(days=10)

    url = f"{FRANKFURTER_BASE}/{start_search.isoformat()}..{query_date.isoformat()}"
    params = {"from": from_curr, "to": to_curr}

    async with httpx.AsyncClient(timeout=15.0, follow_redirects=True) as client:
        resp = await client.get(url, params=params)

    if resp.status_code != 200:
        raise HTTPException(status_code=502, detail="월말 외환시장 기준가 정보를 가져오지 못했습니다.")

    payload = resp.json()
    rates = payload.get("rates", {})
    if not rates:
        raise HTTPException(status_code=404, detail="해당 기간의 환율 데이터가 없습니다.")

    last_date = sorted(rates.keys())[-1]
    rate_val = rates[last_date].get(to_curr)

    if not rate_val:
        raise HTTPException(status_code=502, detail=f"{to_curr} 환율 정보를 가져올 수 없습니다.")

    return rate_val


@app.get("/api/quotes/mlcc-types")
async def get_submitted_mlcc_types(q: Optional[str] = Query(default=None), pull: bool = Query(default=True)):
    if pull and GITHUB_SYNC_STATE["enabled"]:
        remote_quotes, _ = await github_pull_quotes()
        if remote_quotes is not None:
            merged = _merge_quote_lists(load_quotes(), remote_quotes)
            if DELETED_QUOTE_IDS:
                merged = [item for item in merged if str(item.get("id")) not in DELETED_QUOTE_IDS]
            save_quotes(merged)

    all_quotes = load_quotes()
    items = extract_submitted_mlcc_types(all_quotes, q_filter=q)
    return {
        "mlcc_types": [entry["mlcc_type"] for entry in items],
        "items": items,
        "total_quotes": len(all_quotes),
    }


@app.get("/api/quotes")
async def get_quotes(mlcc_type: Optional[str] = Query(default=None), pull: bool = Query(default=True)):
    if pull and GITHUB_SYNC_STATE["enabled"]:
        remote_quotes, _ = await github_pull_quotes()
        if remote_quotes is not None:
            local_before = load_quotes()
            merged = _merge_quote_lists(local_before, remote_quotes)
            if DELETED_QUOTE_IDS:
                merged = [q for q in merged if str(q.get("id")) not in DELETED_QUOTE_IDS]
            save_quotes(merged)
            remote_ids = {str(q.get("id")) for q in remote_quotes if q.get("id")}
            merged_ids = {str(q.get("id")) for q in merged if q.get("id")}
            if merged_ids != remote_ids:
                await github_push_quotes(merged, "chore(quotes): reconcile local and remote quotes")

    all_quotes = load_quotes()
    submitted_mlcc_items = extract_submitted_mlcc_types(all_quotes)
    quotes = all_quotes
    if mlcc_type:
        quotes = [q for q in quotes if q.get("mlcc_type") == mlcc_type]
    sorted_quotes = sorted(quotes, key=_quote_sort_key, reverse=True)
    return {
        "quotes": sorted_quotes,
        "submitted_mlcc_types": [entry["mlcc_type"] for entry in submitted_mlcc_items],
        "submitted_mlcc_items": submitted_mlcc_items,
        "github_sync": GITHUB_SYNC_STATE,
    }


@app.get("/api/quotes/export-excel")
async def export_quotes_excel_get(mlcc_type: Optional[str] = Query(default=None)):
    quotes = load_quotes()
    if mlcc_type:
        quotes = [q for q in quotes if q.get("mlcc_type") == mlcc_type]
    filter_label = mlcc_type if mlcc_type else "전체 품목"
    xlsx_bytes = build_quotes_excel_bytes(quotes, filter_label=filter_label)
    today_tag = datetime.now(KST).strftime("%Y%m%d")
    filename = f"MLCC_Quotes_{today_tag}.xlsx"
    return StreamingResponse(
        io.BytesIO(xlsx_bytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.post("/api/quotes/export-excel")
async def export_quotes_excel_post(req: Optional[QuoteExcelExportRequest] = None):
    if req and req.quotes is not None:
        quotes = req.quotes
    else:
        quotes = load_quotes()
    if req and req.mlcc_type:
        quotes = [q for q in quotes if q.get("mlcc_type") == req.mlcc_type]
    filter_label = (req.mlcc_type if req and req.mlcc_type else "전체 품목")
    xlsx_bytes = build_quotes_excel_bytes(quotes, filter_label=filter_label)
    today_tag = datetime.now(KST).strftime("%Y%m%d")
    filename = f"MLCC_Quotes_{today_tag}.xlsx"
    return StreamingResponse(
        io.BytesIO(xlsx_bytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


async def calculate_quote_metrics(
    purchase_curr: str,
    purchase_amt: float,
    sales_curr: str,
    sales_amt: float,
    overhead_pct: float,
    custom_purchase_rate: Optional[float] = None,
):
    rates = await get_current_rate_dict()
    usd_krw = rates["USD_KRW"]
    jpy100_krw = rates["JPY100_KRW"]
    market_usd_jpy = rates["USD_JPY"] or DEFAULT_USD_JPY

    p_curr = purchase_curr.upper()
    s_curr = sales_curr.upper()

    if custom_purchase_rate and custom_purchase_rate > 0:
        active_rate = custom_purchase_rate
    else:
        active_rate = market_usd_jpy if p_curr == "JPY" else 1.0

    if p_curr == "JPY":
        purchase_usd = purchase_amt / active_rate if active_rate else 0.0
        purchase_krw = purchase_usd * usd_krw
    elif p_curr == "USD":
        purchase_usd = purchase_amt * active_rate
        purchase_krw = purchase_usd * usd_krw
    else:
        purchase_krw = purchase_amt * active_rate
        purchase_usd = purchase_krw / usd_krw if usd_krw else 0.0

    if s_curr == "USD":
        sales_usd = sales_amt
        sales_krw = sales_amt * usd_krw
    elif s_curr == "JPY":
        sales_krw = sales_amt * (jpy100_krw / 100.0)
        sales_usd = sales_krw / usd_krw if usd_krw else 0.0
    else:
        sales_krw = sales_amt
        sales_usd = sales_amt / usd_krw if usd_krw else 0.0

    overhead_krw = purchase_krw * (overhead_pct / 100.0)
    total_cost_krw = purchase_krw + overhead_krw

    overhead_usd = purchase_usd * (overhead_pct / 100.0)
    total_cost_usd = purchase_usd + overhead_usd

    if s_curr == "KRW":
        net_profit_main = sales_krw - total_cost_krw
        margin_rate = (net_profit_main / sales_krw * 100.0) if sales_krw > 0 else 0.0
        calc_basis = "원화(KRW) 기준"
    else:
        net_profit_main = sales_usd - total_cost_usd
        margin_rate = (net_profit_main / sales_usd * 100.0) if sales_usd > 0 else 0.0
        calc_basis = "달러(USD) 환산 기준"

    def format_by_currency(amt: float, curr: str) -> str:
        curr = curr.upper()
        if curr == "JPY":
            return fmt_num(amt, 3)
        elif curr == "USD":
            return fmt_num(amt, 6)
        else:
            return fmt_num(amt, 2)

    rate_desc = f"1 USD = {fmt_num(market_usd_jpy, 3)} JPY (1 USD = {fmt_num(usd_krw, 2)} KRW)"

    return {
        "purchase_krw": fmt_num(purchase_krw, 2),
        "purchase_usd": fmt_num(purchase_usd, 6),
        "sales_krw": fmt_num(sales_krw, 2),
        "sales_usd": fmt_num(sales_usd, 6),
        "net_profit_krw": fmt_num(sales_krw - total_cost_krw, 2),
        "net_profit_usd": fmt_num(sales_usd - total_cost_usd, 6),
        "net_profit_main_raw": net_profit_main,
        "margin_rate": fmt_num(margin_rate, 2),
        "margin_rate_raw": round(margin_rate, 2),
        "calc_basis": calc_basis,
        "purchase_formatted": format_by_currency(purchase_amt, p_curr),
        "sales_formatted": format_by_currency(sales_amt, s_curr),
        "applied_rates": rate_desc,
        "usd_krw_rate": fmt_num(usd_krw, 2),
        "usd_jpy_rate": fmt_num(market_usd_jpy, 3),
        "jpy100_krw_rate": fmt_num(jpy100_krw, 2),
    }


@app.post("/api/quotes/preview")
async def preview_quote(req: QuotePreviewRequest):
    metrics = await calculate_quote_metrics(
        req.purchase_currency, req.purchase_amount,
        req.sales_currency, req.sales_amount,
        req.overhead_pct
    )
    return {"status": "success", "metrics": metrics}


@app.post("/api/quotes")
async def create_quote(req: QuoteRequest):
    purchase_curr = req.purchase_currency.upper()
    sales_curr = req.sales_currency.upper()

    metrics = await calculate_quote_metrics(
        purchase_curr, req.purchase_amount,
        sales_curr, req.sales_amount,
        req.overhead_pct,
        req.purchase_rate,
    )

    quote_id = req.id or datetime.now(KST).strftime("%Y%m%d%H%M%S%f")
    if str(quote_id) in DELETED_QUOTE_IDS:
        DELETED_QUOTE_IDS.discard(str(quote_id))
        _save_deleted_ids(DELETED_QUOTE_IDS)

    new_quote = {
        "id": quote_id,
        "submission_date": req.submission_date,
        "created_at": datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S"),
        "mlcc_type": req.mlcc_type.strip(),
        "vendor": req.vendor.strip(),
        "purchase_currency": purchase_curr,
        "purchase_amount": req.purchase_amount,
        "purchase_formatted": metrics["purchase_formatted"],
        "purchase_rate": req.purchase_rate,
        "rate_mode": req.rate_mode,
        "purchase_krw": metrics["purchase_krw"],
        "purchase_usd": metrics["purchase_usd"],
        "sales_currency": sales_curr,
        "sales_amount": req.sales_amount,
        "sales_formatted": metrics["sales_formatted"],
        "sales_krw": metrics["sales_krw"],
        "sales_usd": metrics["sales_usd"],
        "overhead_pct": fmt_num(req.overhead_pct, 2),
        "net_profit_krw": metrics["net_profit_krw"],
        "net_profit_usd": metrics["net_profit_usd"],
        "margin_rate": metrics["margin_rate"],
        "calc_basis": req.sales_currency.upper() + " 매출 기준",
        "applied_rates": req.applied_rates or metrics["applied_rates"],
        "created_seq": req.created_seq,
        "notes": req.notes or ""
    }

    quotes = load_quotes()
    quotes = [q for q in quotes if str(q.get("id")) != str(quote_id)]
    quotes.append(new_quote)
    save_quotes(quotes)

    github_pushed = await github_push_quotes(
        quotes,
        f"feat(quotes): add {req.mlcc_type} ({req.vendor})"
    )

    return {
        "status": "success",
        "quote": new_quote,
        "github_pushed": github_pushed,
        "github_sync": GITHUB_SYNC_STATE,
    }


class QuoteUpdateRequest(BaseModel):
    submission_date: str
    mlcc_type: str
    vendor: str
    purchase_currency: str
    purchase_amount: float
    purchase_rate: Optional[float] = None
    rate_mode: Optional[str] = None
    sales_currency: str
    sales_amount: float
    overhead_pct: float
    applied_rates: Optional[str] = None
    notes: Optional[str] = ""


@app.put("/api/quotes/{quote_id}")
async def update_quote(quote_id: str, req: QuoteUpdateRequest):
    quotes = load_quotes()
    idx = next((i for i, q in enumerate(quotes) if str(q.get("id")) == str(quote_id)), None)
    if idx is None:
        raise HTTPException(status_code=404, detail="해당 견적 내역을 찾을 수 없습니다.")

    purchase_curr = req.purchase_currency.upper()
    sales_curr = req.sales_currency.upper()

    metrics = await calculate_quote_metrics(
        purchase_curr, req.purchase_amount,
        sales_curr, req.sales_amount,
        req.overhead_pct,
        req.purchase_rate,
    )

    quotes[idx].update({
        "submission_date": req.submission_date,
        "mlcc_type": req.mlcc_type.strip(),
        "vendor": req.vendor.strip(),
        "purchase_currency": purchase_curr,
        "purchase_amount": req.purchase_amount,
        "purchase_formatted": metrics["purchase_formatted"],
        "purchase_rate": req.purchase_rate,
        "rate_mode": req.rate_mode,
        "purchase_krw": metrics["purchase_krw"],
        "purchase_usd": metrics["purchase_usd"],
        "sales_currency": sales_curr,
        "sales_amount": req.sales_amount,
        "sales_formatted": metrics["sales_formatted"],
        "sales_krw": metrics["sales_krw"],
        "sales_usd": metrics["sales_usd"],
        "overhead_pct": fmt_num(req.overhead_pct, 2),
        "net_profit_krw": metrics["net_profit_krw"],
        "net_profit_usd": metrics["net_profit_usd"],
        "margin_rate": metrics["margin_rate"],
        "calc_basis": sales_curr + " 매출 기준",
        "applied_rates": req.applied_rates or metrics["applied_rates"],
        "notes": req.notes or "",
        "updated_at": datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
    })

    save_quotes(quotes)
    github_pushed = await github_push_quotes(
        quotes,
        f"chore(quotes): update {req.mlcc_type} ({req.vendor})"
    )

    return {
        "status": "success",
        "quote": quotes[idx],
        "github_pushed": github_pushed,
        "github_sync": GITHUB_SYNC_STATE,
    }


@app.delete("/api/quotes/{quote_id}")
async def delete_quote(quote_id: str):
    quotes = load_quotes()
    target = next((q for q in quotes if str(q.get("id")) == str(quote_id)), None)
    new_quotes = [q for q in quotes if str(q.get("id")) != str(quote_id)]
    if len(new_quotes) == len(quotes):
        raise HTTPException(status_code=404, detail="해당 견적 내역을 찾을 수 없습니다.")
    DELETED_QUOTE_IDS.add(str(quote_id))
    _save_deleted_ids(DELETED_QUOTE_IDS)
    save_quotes(new_quotes)

    label = target.get("mlcc_type", quote_id) if target else quote_id
    github_pushed = await github_push_quotes(
        new_quotes,
        f"chore(quotes): delete {label}"
    )

    return {
        "status": "success",
        "message": "견적 내역이 삭제되었습니다.",
        "github_pushed": github_pushed,
        "github_sync": GITHUB_SYNC_STATE,
    }


@app.get("/api/rates")
async def get_rates(
    end_date: Optional[str] = Query(default=None, description="YYYY-MM-DD (기준일)"),
    base: str = Query(default="KRW", min_length=3, max_length=3),
):
    base_currency = base.upper()
    today = datetime.now(KST).date()
    try:
        target_end_date = datetime.strptime(end_date, "%Y-%m-%d").date() if end_date else today
    except ValueError:
        raise HTTPException(status_code=400, detail="올바른 날짜 형식이 아닙니다 (YYYY-MM-DD).")

    b_days = get_previous_business_days(target_end_date, count=3)
    d1_date = b_days[0]
    d2_date = b_days[1]
    d3_date = b_days[2]

    s_date = d2_date.isoformat()
    e_date = d1_date.isoformat()

    fetch_start = (d3_date - timedelta(days=7)).isoformat()
    fetch_end = target_end_date.isoformat()

    targets = [c for c in ["USD", "JPY", "KRW"] if c != base_currency]
    symbols_param = ",".join(targets)

    url = f"{FRANKFURTER_BASE}/{fetch_start}..{fetch_end}"
    params = {"from": base_currency, "to": symbols_param}

    async with httpx.AsyncClient(timeout=15.0, follow_redirects=True) as client:
        resp = await client.get(url, params=params)
        if resp.status_code != 200:
            raise HTTPException(status_code=502, detail="환율 데이터를 불러오지 못했습니다.")
        payload = resp.json()
        raw_rates: dict = payload.get("rates", {})

    prior_dates = sorted([d for d in raw_rates.keys() if d < target_end_date.isoformat()], reverse=True)
    target_d1_str = d1_date.isoformat()
    target_d2_str = d2_date.isoformat()

    d1_match = target_d1_str if target_d1_str in raw_rates else (prior_dates[0] if len(prior_dates) > 0 else None)
    d2_match = (
        target_d2_str
        if (target_d2_str in raw_rates and target_d2_str != d1_match)
        else next((d for d in prior_dates if d != d1_match), None)
    )

    def get_usd_krw_raw(d_str):
        if not d_str or d_str not in raw_rates:
            return None
        usd_per_krw = raw_rates[d_str].get("USD")
        return (1.0 / usd_per_krw) if usd_per_krw else None

    d1_usd_krw = get_usd_krw_raw(d1_match)
    d2_usd_krw = get_usd_krw_raw(d2_match)

    usd_summary = None
    if d1_usd_krw is not None and d2_usd_krw is not None:
        change_val = d1_usd_krw - d2_usd_krw
        change_rate = (change_val / d2_usd_krw) * 100.0 if d2_usd_krw else 0.0
        sign = "+" if change_val > 0 else ""
        usd_summary = {
            "today_date": target_end_date.isoformat(),
            "d1_date": d1_match,
            "d2_date": d2_match,
            "d1_rate": fmt_num(d1_usd_krw, 2),
            "d2_rate": fmt_num(d2_usd_krw, 2),
            "change_val": f"{sign}{fmt_num(change_val, 2)}",
            "change_rate": f"{sign}{fmt_num(change_rate, 2)}%",
            "is_up": change_val > 0,
            "is_down": change_val < 0,
        }

    usd_jpy_summary = await fetch_realtime_usd_jpy()
    oil_summary = await fetch_real_oil_prices(d1_match or today.isoformat())

    target_items = [("D-1", d1_match), ("D-2", d2_match)]
    rows = []

    for gubun, d in target_items:
        if not d or d not in raw_rates:
            continue

        day_data = raw_rates[d]
        row = {"gubun": gubun, "date": d, "rate_type": RATE_LABEL}

        if base_currency == "KRW":
            usd_per_krw = day_data.get("USD")
            jpy_per_krw = day_data.get("JPY")
            usd_krw = (1.0 / usd_per_krw) if usd_per_krw else None
            jpy_krw = (1.0 / jpy_per_krw) if jpy_per_krw else None

            row["usd_krw"] = fmt_num(usd_krw, 2)
            row["jpy_krw"] = fmt_num(jpy_krw, 4)
            row["jpy100_krw"] = fmt_num(jpy_krw * 100, 2) if jpy_krw else None
            row["usd_jpy"] = fmt_num(jpy_per_krw / usd_per_krw, 3) if (usd_per_krw and jpy_per_krw) else usd_jpy_summary["rate"]

        rows.append(row)

    return {
        "base": base_currency,
        "rate_type": RATE_LABEL,
        "reference_date": target_end_date.isoformat(),
        "start_date": s_date,
        "end_date": e_date,
        "count": len(rows),
        "usd_summary": usd_summary,
        "usd_jpy_summary": usd_jpy_summary,
        "usd_jpy_rate": usd_jpy_summary["rate"],
        "oil_summary": oil_summary,
        "rows": rows,
    }


@app.post("/api/calculate-trade")
async def calculate_trade(req: TradeRequest):
    jpy_per_krw = await get_month_end_rate(req.purchase_date, "KRW", "JPY")
    applied_jpy100_rate = round((1.0 / jpy_per_krw) * 100, 2)

    total_jpy_purchase = req.jpy_total_price
    krw_purchase = total_jpy_purchase * (applied_jpy100_rate / 100.0)

    usd_per_krw = await get_month_end_rate(req.sales_date, "KRW", "USD")
    applied_usd_rate = round(1.0 / usd_per_krw, 2)

    total_usd_sales = req.usd_total_price
    krw_sales = total_usd_sales * applied_usd_rate

    other_expenses = req.other_expenses_krw or 0.0
    net_profit = krw_sales - krw_purchase - other_expenses
    margin_rate = (net_profit / krw_sales * 100.0) if krw_sales > 0 else 0.0

    return {
        "rate_type": req.rate_type or RATE_LABEL,
        "purchase_date": req.purchase_date,
        "sales_date": req.sales_date,
        "applied_jpy100_rate": fmt_num(applied_jpy100_rate, 2),
        "applied_usd_rate": fmt_num(applied_usd_rate, 2),
        "total_jpy_purchase": fmt_num(total_jpy_purchase, 3),
        "krw_purchase": fmt_num(krw_purchase, 2),
        "total_usd_sales": fmt_num(total_usd_sales, 6),
        "krw_sales": fmt_num(krw_sales, 2),
        "other_expenses": fmt_num(other_expenses, 2),
        "net_profit": fmt_num(net_profit, 2),
        "net_profit_raw": round(net_profit, 2),
        "margin_rate": fmt_num(margin_rate, 2),
    }


@app.on_event("startup")
async def on_startup():
    local_quotes = load_quotes(persist_if_missing=True)
    if GITHUB_SYNC_STATE["enabled"]:
        remote_quotes, _ = await github_pull_quotes()
        if remote_quotes is not None:
            merged = _merge_quote_lists(local_quotes, remote_quotes)
            if DELETED_QUOTE_IDS:
                merged = [q for q in merged if str(q.get("id")) not in DELETED_QUOTE_IDS]
            save_quotes(merged)
            if len(merged) != len(remote_quotes):
                await github_push_quotes(merged, "chore(quotes): startup auto-sync push")


if __name__ == "__main__":
    import uvicorn
    port = int(os.environ.get("PORT", 8000))
    uvicorn.run("app:app", host="0.0.0.0", port=port)