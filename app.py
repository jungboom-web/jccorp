import os
import json
import base64
from datetime import date, datetime, timedelta
from typing import Optional, List
import zoneinfo

import httpx
from fastapi import FastAPI, HTTPException, Query, Request
from fastapi.responses import HTMLResponse
from pydantic import BaseModel

app = FastAPI(title="무역 손익 정산 & MLCC 견적 관리 시스템 (다크 모드)")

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


def save_quotes(quotes: List[dict]):
    payload = json.dumps(quotes, ensure_ascii=False, indent=2)
    for target in {QUOTES_FILE, BACKUP_QUOTES_FILE, TMP_QUOTES_FILE}:
        try:
            parent = os.path.dirname(target)
            if parent:
                os.makedirs(parent, exist_ok=True)
            with open(target, "w", encoding="utf-8") as f:
                f.write(payload)
        except Exception as e:
            print(f"Quote save warning ({target}): {e}")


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
        return HTMLResponse(content=html_content)
    except Exception as e:
        return HTMLResponse(content=f"<h3>서버 내부 오류: {str(e)}</h3>", status_code=500)


@app.get("/health")
async def health_check():
    return {
        "status": "ok",
        "logo_configured": bool(LOGO_DATA_URI),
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
            "quotes": load_quotes(),
        }
    remote_quotes, _ = await github_pull_quotes()
    local_quotes = load_quotes()
    if remote_quotes is not None:
        merged = _merge_quote_lists(local_quotes, remote_quotes)
        if DELETED_QUOTE_IDS:
            merged = [q for q in merged if str(q.get("id")) not in DELETED_QUOTE_IDS]
        save_quotes(merged)
        sorted_quotes = sorted(merged, key=lambda x: (x.get("submission_date", ""), x.get("created_at", "")), reverse=True)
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
        "quotes": local_quotes,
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
    sorted_quotes = sorted(local_quotes, key=lambda x: (x.get("submission_date", ""), x.get("created_at", "")), reverse=True)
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


@app.get("/api/quotes")
async def get_quotes(mlcc_type: Optional[str] = Query(default=None), pull: bool = Query(default=True)):
    if pull and GITHUB_SYNC_STATE["enabled"]:
        remote_quotes, _ = await github_pull_quotes()
        if remote_quotes is not None:
            merged = _merge_quote_lists(load_quotes(), remote_quotes)
            if DELETED_QUOTE_IDS:
                merged = [q for q in merged if str(q.get("id")) not in DELETED_QUOTE_IDS]
            save_quotes(merged)

    quotes = load_quotes()
    if mlcc_type:
        quotes = [q for q in quotes if q.get("mlcc_type") == mlcc_type]
    sorted_quotes = sorted(quotes, key=lambda x: (x.get("submission_date", ""), x.get("created_at", "")), reverse=True)
    return {"quotes": sorted_quotes, "github_sync": GITHUB_SYNC_STATE}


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
        "mlcc_type": req.mlcc_type,
        "vendor": req.vendor,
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
        "mlcc_type": req.mlcc_type,
        "vendor": req.vendor,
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
