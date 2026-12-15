from __future__ import annotations
import os
import ast
import json
import base64
import asyncio
from datetime import datetime, timedelta
from typing import Optional, List, Dict, Any
import zoneinfo

import httpx
from fastapi import FastAPI, HTTPException, Query, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse
from pydantic import BaseModel

PROGRAM_ID = "jccorp-kr-stock-trend-v1"
PROGRAM_VERSION = "20261215-STOCK-V1.00"

app = FastAPI(
    title="한국주식 추세추종 대시보드 (지정 10종목 집중 · 주봉 채널 & 주봉 6이평선)",
    version=PROGRAM_VERSION,
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
KST = zoneinfo.ZoneInfo("Asia/Seoul")
MAX_WATCHLIST_STOCKS = 10

LOGO_DATA_URI = "data:image/png;base64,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"

DATA_DIR = os.environ.get("DATA_DIR") or BASE_DIR
try:
    os.makedirs(DATA_DIR, exist_ok=True)
except Exception:
    DATA_DIR = BASE_DIR

STOCK_WATCHLIST_FILE = os.path.join(DATA_DIR, "stock_watchlist.json")
STOCK_LEARNING_FILE = os.path.join(DATA_DIR, "stock_trend_learning.json")

GITHUB_TOKEN = (os.environ.get("GITHUB_TOKEN") or os.environ.get("GH_TOKEN") or "").strip()
GITHUB_REPO = (os.environ.get("GITHUB_REPO") or os.environ.get("GITHUB_REPOSITORY") or "").strip()
GITHUB_BRANCH = (os.environ.get("GITHUB_BRANCH") or "main").strip()
GITHUB_STOCK_WATCHLIST_PATH = (os.environ.get("GITHUB_STOCK_WATCHLIST_PATH") or "stock_watchlist.json").strip().lstrip("/")
GITHUB_STOCK_LEARNING_PATH = (os.environ.get("GITHUB_STOCK_LEARNING_PATH") or "stock_trend_learning.json").strip().lstrip("/")

GITHUB_SYNC_STATE = {
    "program_id": PROGRAM_ID,
    "enabled": bool(GITHUB_TOKEN and GITHUB_REPO),
    "repo": GITHUB_REPO or None,
    "branch": GITHUB_BRANCH,
    "watchlist_path": GITHUB_STOCK_WATCHLIST_PATH,
    "learning_path": GITHUB_STOCK_LEARNING_PATH,
    "last_sync_at": None,
    "last_error": None,
}

DEFAULT_LEARNING_MODEL = {
    "version": "1.0",
    "program_id": PROGRAM_ID,
    "global_params": {
        "lookback_weeks": 52,
        "upper_mult": 1.00,
        "lower_mult": 1.00,
        "slope_bias": 0.00,
        "pivot_weight": 0.65,
        "feedback_count": 0,
        "updated_at": None,
    },
    "symbols": {},
    "history": [],
}

YAHOO_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "ko-KR,ko;q=0.9,en-US;q=0.8,en;q=0.7",
}

NAVER_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Referer": "https://finance.naver.com/",
    "Accept": "application/json, text/plain, */*",
}

DEFAULT_FOCUS10_LIST = [
    {"code": "005930", "symbol": "005930.KS", "name": "삼성전자", "market": "KOSPI", "sector": "반도체", "custom": True},
    {"code": "000660", "symbol": "000660.KS", "name": "SK하이닉스", "market": "KOSPI", "sector": "반도체", "custom": True},
    {"code": "068270", "symbol": "068270.KS", "name": "셀트리온", "market": "KOSPI", "sector": "바이오·제약", "custom": True},
    {"code": "000270", "symbol": "000270.KS", "name": "기아", "market": "KOSPI", "sector": "자동차", "custom": True},
    {"code": "005070", "symbol": "005070.KS", "name": "코스모신소재", "market": "KOSPI", "sector": "2차전지소재", "custom": True},
    {"code": "028300", "symbol": "028300.KQ", "name": "HLB", "market": "KOSDAQ", "sector": "바이오·신약", "custom": True},
    {"code": "029460", "symbol": "029460.KS", "name": "케이씨", "market": "KOSPI", "sector": "반도체장비·소재", "custom": True},
    {"code": "086670", "symbol": "086670.KQ", "name": "비엠티", "market": "KOSDAQ", "sector": "피팅·밸브·반도체", "custom": True},
    {"code": "032500", "symbol": "032500.KQ", "name": "케이엠더블유", "market": "KOSDAQ", "sector": "5G·통신장비", "custom": True},
    {"code": "007810", "symbol": "007810.KS", "name": "코리아써키트", "market": "KOSPI", "sector": "PCB·반도체기판", "custom": True},
]


def _github_headers() -> dict:
    return {
        "Authorization": f"Bearer {GITHUB_TOKEN}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "JCCorp-KR-Stock-Trend-Tracker",
    }


def _github_contents_url_for(repo_path: str) -> str:
    clean_path = repo_path.strip().lstrip("/")
    return f"https://api.github.com/repos/{GITHUB_REPO}/contents/{clean_path}"


async def github_pull_json_file(repo_path: str) -> tuple[Optional[Any], Optional[str]]:
    if not (GITHUB_TOKEN and GITHUB_REPO):
        return None, None
    try:
        async with httpx.AsyncClient(timeout=10.0) as client:
            resp = await client.get(
                _github_contents_url_for(repo_path),
                headers=_github_headers(),
                params={"ref": GITHUB_BRANCH},
            )
            if resp.status_code != 200:
                return None, None
            body = resp.json()
            sha = body.get("sha")
            raw_b64 = body.get("content", "")
            decoded = base64.b64decode(raw_b64).decode("utf-8")
            GITHUB_SYNC_STATE["last_sync_at"] = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
            return json.loads(decoded), sha
    except Exception as e:
        GITHUB_SYNC_STATE["last_error"] = str(e)
        return None, None


async def github_push_json_file(repo_path: str, data_obj: Any, commit_message: str) -> bool:
    if not (GITHUB_TOKEN and GITHUB_REPO):
        return False
    payload_str = json.dumps(data_obj, ensure_ascii=False, indent=2)
    encoded_b64 = base64.b64encode(payload_str.encode("utf-8")).decode("ascii")
    try:
        async with httpx.AsyncClient(timeout=12.0) as client:
            sha = None
            get_resp = await client.get(
                _github_contents_url_for(repo_path),
                headers=_github_headers(),
                params={"ref": GITHUB_BRANCH},
            )
            if get_resp.status_code == 200:
                sha = get_resp.json().get("sha")

            put_body = {
                "message": commit_message,
                "content": encoded_b64,
                "branch": GITHUB_BRANCH,
            }
            if sha:
                put_body["sha"] = sha

            put_resp = await client.put(
                _github_contents_url_for(repo_path),
                headers=_github_headers(),
                json=put_body,
            )
            ok = put_resp.status_code in (200, 201)
            if ok:
                GITHUB_SYNC_STATE["last_sync_at"] = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
                GITHUB_SYNC_STATE["last_error"] = None
            return ok
    except Exception as e:
        GITHUB_SYNC_STATE["last_error"] = str(e)
        return False


def _normalize_watchlist_items(items: List[dict]) -> List[dict]:
    dedup: Dict[str, dict] = {}
    for s in items:
        if isinstance(s, dict) and s.get("symbol"):
            sym = str(s["symbol"]).strip().upper()
            if sym not in dedup and len(dedup) < MAX_WATCHLIST_STOCKS:
                dedup[sym] = {
                    "symbol": sym,
                    "code": sym.split(".")[0],
                    "name": str(s.get("name") or sym.split(".")[0]).strip(),
                    "market": "KOSDAQ" if sym.endswith(".KQ") else "KOSPI",
                    "sector": str(s.get("sector") or "지정종목").strip(),
                    "custom": True,
                }
    return list(dedup.values())


def load_stock_watchlist() -> List[dict]:
    items = []
    if os.path.exists(STOCK_WATCHLIST_FILE):
        try:
            with open(STOCK_WATCHLIST_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list) and data:
                    items = data
        except Exception:
            pass

    if not items:
        items = [dict(x) for x in DEFAULT_FOCUS10_LIST]

    return _normalize_watchlist_items(items)


def save_stock_watchlist(watchlist: List[dict]) -> None:
    trimmed = _normalize_watchlist_items(watchlist)
    try:
        parent = os.path.dirname(STOCK_WATCHLIST_FILE)
        if parent:
            os.makedirs(parent, exist_ok=True)
        with open(STOCK_WATCHLIST_FILE, "w", encoding="utf-8") as f:
            json.dump(trimmed, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"Stock watchlist save warning: {e}")


def load_stock_learning() -> dict:
    model = json.loads(json.dumps(DEFAULT_LEARNING_MODEL))
    if os.path.exists(STOCK_LEARNING_FILE):
        try:
            with open(STOCK_LEARNING_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    model["global_params"].update(data.get("global_params") or {})
                    if isinstance(data.get("symbols"), dict):
                        model["symbols"] = data["symbols"]
                    if isinstance(data.get("history"), list):
                        model["history"] = data["history"][-100:]
        except Exception:
            pass
    return model


def save_stock_learning(model: dict) -> None:
    try:
        parent = os.path.dirname(STOCK_LEARNING_FILE)
        if parent:
            os.makedirs(parent, exist_ok=True)
        with open(STOCK_LEARNING_FILE, "w", encoding="utf-8") as f:
            json.dump(model, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"Stock learning save warning: {e}")


def normalize_kr_symbol(raw_input: str) -> str:
    s = raw_input.strip().upper()
    if s.endswith(".KS") or s.endswith(".KQ"):
        return s
    digits = "".join(ch for ch in s if ch.isdigit())
    if len(digits) == 6:
        for item in load_stock_watchlist():
            if item["code"] == digits:
                return item["symbol"]
        return f"{digits}.KS"
    return s


async def search_naver_kr_stocks(query: str, client: httpx.AsyncClient) -> List[dict]:
    results: List[dict] = []
    try:
        resp = await client.get(
            "https://ac.stock.naver.com/ac",
            params={"q": query, "target": "stock,index,marketindicator"},
            headers={
                "User-Agent": NAVER_HEADERS["User-Agent"],
                "Referer": "https://m.stock.naver.com/",
            },
        )
        if resp.status_code == 200:
            data = resp.json()
            items = data.get("items") or []
            for it in items:
                code = str(it.get("code") or "").strip()
                if len(code) != 6 or not code.isdigit():
                    continue
                nation = str(it.get("nationCode") or "KOR").upper()
                if nation != "KOR":
                    continue
                type_code = str(it.get("typeCode") or "").upper()
                if "KOSDAQ" in type_code:
                    suffix, mkt = ".KQ", "KOSDAQ"
                elif "KOSPI" in type_code or "KONEX" in type_code:
                    suffix, mkt = ".KS", "KOSPI"
                else:
                    continue
                results.append({
                    "symbol": f"{code}{suffix}",
                    "code": code,
                    "name": str(it.get("name") or code).strip(),
                    "market": mkt,
                    "sector": str(it.get("typeName") or mkt).strip(),
                })
    except Exception as e:
        print(f"Naver stock autocomplete fallback: {e}")
    return results


async def resolve_korean_stock(query: str, client: httpx.AsyncClient) -> dict:
    q = query.strip()
    if not q:
        raise HTTPException(status_code=400, detail="종목명 또는 종목코드를 입력해 주세요.")

    watchlist = load_stock_watchlist()
    q_upper = q.upper()
    for item in watchlist:
        if (
            item["symbol"].upper() == q_upper
            or item["code"] == q_upper
            or item["name"].upper() == q_upper
        ):
            return item

    naver_hits = await search_naver_kr_stocks(q, client)
    if naver_hits:
        exact = next(
            (h for h in naver_hits if h["name"].upper() == q_upper or h["code"] == q_upper),
            naver_hits[0],
        )
        return exact

    for item in watchlist:
        if q_upper in item["name"].upper():
            return item

    digits = "".join(ch for ch in q if ch.isdigit())
    if len(digits) == 6:
        for suffix, mkt in [(".KS", "KOSPI"), (".KQ", "KOSDAQ")]:
            sym = f"{digits}{suffix}"
            for host in ("query1.finance.yahoo.com", "query2.finance.yahoo.com"):
                try:
                    resp = await client.get(
                        f"https://{host}/v8/finance/chart/{sym}",
                        params={"interval": "1d", "range": "5d"},
                    )
                    if resp.status_code == 200:
                        res_list = (resp.json().get("chart") or {}).get("result") or []
                        if res_list:
                            meta = res_list[0].get("meta") or {}
                            name = meta.get("shortName") or meta.get("longName") or digits
                            return {"symbol": sym, "code": digits, "name": name, "market": mkt, "sector": "지정종목"}
                except Exception:
                    continue

    try:
        s_resp = await client.get(
            "https://query2.finance.yahoo.com/v1/finance/search",
            params={"q": q, "quotesCount": 10, "newsCount": 0},
        )
        if s_resp.status_code == 200:
            quotes = s_resp.json().get("quotes") or []
            for item in quotes:
                sym = str(item.get("symbol") or "").upper()
                if sym.endswith(".KS") or sym.endswith(".KQ"):
                    return {
                        "symbol": sym,
                        "code": sym.split(".")[0],
                        "name": item.get("shortname") or item.get("longname") or sym.split(".")[0],
                        "market": "KOSDAQ" if sym.endswith(".KQ") else "KOSPI",
                        "sector": item.get("sectorDisp") or "지정종목",
                    }
    except Exception:
        pass

    raise HTTPException(status_code=404, detail=f"한국 주식시장(.KS/.KQ)에서 '{q}' 종목을 찾지 못했습니다. 정확한 한글 종목명 또는 6자리 코드를 입력해 주세요.")


async def fetch_naver_candles_fallback(symbol: str, interval: str, client: httpx.AsyncClient) -> Optional[dict]:
    """야후 파이낸스(429/차단 등) 실패 시 네이버 금융 차트 API 자동 폴백 (ast.literal_eval 안전 파싱 적용)"""
    code = symbol.split(".")[0].strip()
    if len(code) != 6 or not code.isdigit():
        return None
    timeframe = "week" if interval == "1wk" else "day"
    count = 260 if interval == "1wk" else 520
    try:
        resp = await client.get(
            "https://api.finance.naver.com/siseJson.naver",
            params={
                "symbol": code,
                "requestType": "1",
                "startTime": (datetime.now(KST).date() - timedelta(days=2000 if interval == "1wk" else 800)).strftime("%Y%m%d"),
                "endTime": datetime.now(KST).strftime("%Y%m%d"),
                "timeframe": timeframe,
            },
            headers=NAVER_HEADERS,
        )
        if resp.status_code != 200:
            return None
        raw_text = resp.text.strip()
        rows = ast.literal_eval(raw_text)
        if not isinstance(rows, list) or len(rows) < 2:
            return None
        candles = []
        for row in rows[1:]:
            if not isinstance(row, list) or len(row) < 6:
                continue
            d_raw = str(row[0]).strip()
            if len(d_raw) == 8 and d_raw.isdigit():
                dt_str = f"{d_raw[:4]}-{d_raw[4:6]}-{d_raw[6:8]}"
            else:
                continue
            o, h, l, c, v = float(row[1]), float(row[2]), float(row[3]), float(row[4]), int(float(row[5] or 0))
            if c <= 0 or o <= 0 or h <= 0 or l <= 0:
                continue
            candles.append({
                "date": dt_str,
                "open": round(o, 2),
                "high": round(h, 2),
                "low": round(l, 2),
                "close": round(c, 2),
                "volume": v,
            })
        if not candles:
            return None
        candles = candles[-count:]
        last_c = candles[-1]["close"]
        prev_c = candles[-2]["close"] if len(candles) >= 2 else last_c
        return {
            "meta": {
                "regularMarketPrice": last_c,
                "previousClose": prev_c,
                "source": "naver_fallback",
            },
            "candles": candles,
        }
    except Exception as e:
        print(f"Naver fallback chart error ({symbol}, {interval}): {e}")
        return None


async def fetch_yahoo_candles(symbol: str, interval: str, range_str: str, client: httpx.AsyncClient) -> dict:
    last_status = 0
    payload = None
    for host in ("query1.finance.yahoo.com", "query2.finance.yahoo.com"):
        url = f"https://{host}/v8/finance/chart/{symbol}"
        params = {"interval": interval, "range": range_str, "includePrePost": "false"}
        try:
            resp = await client.get(url, params=params)
            last_status = resp.status_code
            if resp.status_code == 200:
                payload = resp.json()
                break
        except Exception:
            continue

    if payload is None:
        naver_data = await fetch_naver_candles_fallback(symbol, interval, client)
        if naver_data and naver_data.get("candles"):
            return naver_data
        raise HTTPException(status_code=502, detail=f"시세 데이터 조회 실패 ({symbol}, HTTP {last_status})")

    chart = payload.get("chart") or {}
    if chart.get("error"):
        naver_data = await fetch_naver_candles_fallback(symbol, interval, client)
        if naver_data and naver_data.get("candles"):
            return naver_data
        raise HTTPException(status_code=404, detail=f"차트 데이터 오류 ({symbol}): {chart['error']}")

    results = chart.get("result") or []
    if not results:
        naver_data = await fetch_naver_candles_fallback(symbol, interval, client)
        if naver_data and naver_data.get("candles"):
            return naver_data
        raise HTTPException(status_code=404, detail=f"차트 데이터가 비어 있습니다 ({symbol}).")

    res0 = results[0]
    meta = res0.get("meta") or {}
    timestamps = res0.get("timestamp") or []
    quote = ((res0.get("indicators") or {}).get("quote") or [{}])[0]
    opens = quote.get("open") or []
    highs = quote.get("high") or []
    lows = quote.get("low") or []
    closes = quote.get("close") or []
    volumes = quote.get("volume") or []

    candles = []
    for i, ts in enumerate(timestamps):
        if i >= len(closes):
            break
        c = closes[i]
        o = opens[i] if i < len(opens) else c
        h = highs[i] if i < len(highs) else c
        l = lows[i] if i < len(lows) else c
        v = volumes[i] if i < len(volumes) else 0
        if c is None or o is None or h is None or l is None:
            continue
        dt_str = datetime.fromtimestamp(ts, tz=KST).strftime("%Y-%m-%d")
        candles.append({
            "date": dt_str,
            "open": round(float(o), 2),
            "high": round(float(h), 2),
            "low": round(float(l), 2),
            "close": round(float(c), 2),
            "volume": int(v or 0),
        })

    if not candles:
        naver_data = await fetch_naver_candles_fallback(symbol, interval, client)
        if naver_data and naver_data.get("candles"):
            return naver_data

    return {"meta": meta, "candles": candles}


def _calc_sma_series(closes: List[float], period: int) -> List[Optional[float]]:
    n = len(closes)
    out: List[Optional[float]] = [None] * n
    if n < period:
        return out
    window_sum = sum(closes[:period])
    out[period - 1] = round(window_sum / period, 2)
    for i in range(period, n):
        window_sum += closes[i] - closes[i - period]
        out[i] = round(window_sum / period, 2)
    return out


def analyze_daily_ma_structure(symbol_info: dict, daily_data: dict) -> Optional[dict]:
    candles = daily_data.get("candles") or []
    meta = daily_data.get("meta") or {}
    if not candles:
        return None

    closes = [c["close"] for c in candles]
    last_candle = candles[-1]
    prev_candle = candles[-2] if len(candles) >= 2 else last_candle
    curr_price = float(meta.get("regularMarketPrice") or last_candle["close"])
    prev_close = float(meta.get("previousClose") or meta.get("chartPreviousClose") or prev_candle["close"])
    change_val = curr_price - prev_close
    change_pct = (change_val / prev_close * 100.0) if prev_close else 0.0

    periods = [5, 10, 20, 60, 120, 200]
    ma_series = {p: _calc_sma_series(closes, p) for p in periods}
    latest_ma = {p: ma_series[p][-1] for p in periods}
    prev_ma = {p: (ma_series[p][-2] if len(ma_series[p]) >= 2 else None) for p in periods}

    has_all_200 = all(latest_ma[p] is not None for p in periods)

    is_full_bullish = False
    is_full_bearish = False
    is_grand_golden_cross = False
    ggc_detail = ""

    if has_all_200:
        is_full_bullish = (
            curr_price > latest_ma[5] > latest_ma[10] > latest_ma[20] > latest_ma[60] > latest_ma[120] > latest_ma[200]
        )
        is_full_bearish = (
            curr_price < latest_ma[5] < latest_ma[10] < latest_ma[20] < latest_ma[60] < latest_ma[120] < latest_ma[200]
        )

        lookback = min(15, len(candles) - 1)
        idx_now = len(candles) - 1
        idx_past = idx_now - lookback

        short_above_long_now = (
            latest_ma[5] > latest_ma[60]
            and latest_ma[10] > latest_ma[120]
            and latest_ma[20] > latest_ma[200]
            and curr_price > latest_ma[20]
        )
        was_below_recently = False
        for k in range(idx_past, idx_now):
            m5, m10, m20 = ma_series[5][k], ma_series[10][k], ma_series[20][k]
            m60, m120, m200 = ma_series[60][k], ma_series[120][k], ma_series[200][k]
            if None not in (m5, m10, m20, m60, m120, m200):
                if (m5 <= m60) or (m10 <= m120) or (m20 <= m200):
                    was_below_recently = True
                    break

        long_ma_cross_recent = False
        for k in range(idx_past, idx_now):
            m60_k, m120_k, m200_k = ma_series[60][k], ma_series[120][k], ma_series[200][k]
            if None not in (m60_k, m120_k, m200_k):
                if (m60_k <= m120_k and latest_ma[60] > latest_ma[120]) or (m60_k <= m200_k and latest_ma[60] > latest_ma[200]):
                    long_ma_cross_recent = True
                    break

        if (short_above_long_now and was_below_recently) or (long_ma_cross_recent and curr_price > latest_ma[60]):
            is_grand_golden_cross = True
            ggc_detail = "단기(5·10·20) 장기(60·120·200) 다중 골든크로스 돌파" if (short_above_long_now and was_below_recently) else "중장기(60·120·200) 그랜드 골든크로스"

    ma200 = latest_ma[200]
    gap_200_pct = round(((curr_price - ma200) / ma200 * 100.0), 2) if ma200 else None

    tags = []
    if is_full_bullish:
        tags.append("완전정배열")
    if is_full_bearish:
        tags.append("완전역배열")
    if is_grand_golden_cross:
        tags.append("그랜드골든크로스")

    return {
        "symbol": symbol_info["symbol"],
        "code": symbol_info["code"],
        "name": symbol_info["name"],
        "market": symbol_info["market"],
        "sector": symbol_info.get("sector", ""),
        "date": last_candle["date"],
        "price": round(curr_price, 0),
        "change_val": round(change_val, 0),
        "change_pct": round(change_pct, 2),
        "volume": last_candle["volume"],
        "ma": {str(p): (round(latest_ma[p], 0) if latest_ma[p] is not None else None) for p in periods},
        "prev_ma": {str(p): (round(prev_ma[p], 0) if prev_ma[p] is not None else None) for p in periods},
        "gap_200_pct": gap_200_pct,
        "is_full_bullish": is_full_bullish,
        "is_full_bearish": is_full_bearish,
        "is_grand_golden_cross": is_grand_golden_cross,
        "ggc_detail": ggc_detail,
        "tags": tags,
        "candles_recent": candles[-120:],
        "ma_series_recent": {str(p): ma_series[p][-120:] for p in periods},
    }


def analyze_weekly_ma_structure(weekly_candles: List[dict], curr_price: float) -> dict:
    periods = [5, 10, 20, 60, 120, 200]
    if not weekly_candles:
        return {
            "ma": {str(p): None for p in periods},
            "ma_series": {str(p): [] for p in periods},
            "is_full_bullish": False,
            "is_full_bearish": False,
            "is_grand_golden_cross": False,
            "ggc_detail": "",
            "gap_200_pct": None,
            "tags": [],
            "status_label": "데이터 부족",
        }

    closes = [c["close"] for c in weekly_candles]
    ma_series = {p: _calc_sma_series(closes, p) for p in periods}
    latest_ma = {p: ma_series[p][-1] for p in periods}

    avail_periods = [p for p in periods if latest_ma[p] is not None]
    is_full_bullish = False
    is_full_bearish = False
    is_grand_golden_cross = False
    ggc_detail = ""

    if len(avail_periods) >= 4:
        ordered_vals = [curr_price] + [latest_ma[p] for p in avail_periods]
        is_full_bullish = all(ordered_vals[i] > ordered_vals[i + 1] for i in range(len(ordered_vals) - 1))
        is_full_bearish = all(ordered_vals[i] < ordered_vals[i + 1] for i in range(len(ordered_vals) - 1))

    if latest_ma[5] and latest_ma[10] and latest_ma[20] and latest_ma[60]:
        long_ref_1 = latest_ma[120] or latest_ma[60]
        long_ref_2 = latest_ma[200] or latest_ma[120] or latest_ma[60]
        short_above_long_now = (
            latest_ma[5] > latest_ma[60]
            and latest_ma[10] > long_ref_1
            and latest_ma[20] > long_ref_2
            and curr_price > latest_ma[20]
        )
        lookback = min(8, len(weekly_candles) - 1)
        idx_now = len(weekly_candles) - 1
        idx_past = idx_now - lookback
        was_below_recently = False
        for k in range(idx_past, idx_now):
            m5, m10, m20 = ma_series[5][k], ma_series[10][k], ma_series[20][k]
            m60 = ma_series[60][k]
            m120 = ma_series[120][k] or m60
            m200 = ma_series[200][k] or m120
            if None not in (m5, m10, m20, m60):
                if (m5 <= m60) or (m10 <= m120) or (m20 <= m200):
                    was_below_recently = True
                    break
        if short_above_long_now and was_below_recently:
            is_grand_golden_cross = True
            ggc_detail = "주봉 단기(5·10·20주) → 장기(60·120·200주) 그랜드 골든크로스 돌파"

    ma200 = latest_ma[200]
    gap_200_pct = round(((curr_price - ma200) / ma200 * 100.0), 2) if ma200 else None

    tags = []
    if is_full_bullish:
        tags.append("주봉완전정배열")
    if is_full_bearish:
        tags.append("주봉완전역배열")
    if is_grand_golden_cross:
        tags.append("주봉그랜드골든크로스")

    status_label = " · ".join(tags) if tags else "주봉 이평선 수렴/혼조 구간"

    return {
        "ma": {str(p): (round(latest_ma[p], 0) if latest_ma[p] is not None else None) for p in periods},
        "ma_series": ma_series,
        "is_full_bullish": is_full_bullish,
        "is_full_bearish": is_full_bearish,
        "is_grand_golden_cross": is_grand_golden_cross,
        "ggc_detail": ggc_detail,
        "gap_200_pct": gap_200_pct,
        "tags": tags,
        "status_label": status_label,
    }


def compute_weekly_trend_channel(
    symbol: str,
    weekly_candles: List[dict],
    learning_model: dict,
    override_params: Optional[dict] = None,
) -> dict:
    if not weekly_candles:
        raise HTTPException(status_code=404, detail="주봉 데이터가 존재하지 않습니다.")

    global_p = learning_model.get("global_params") or {}
    sym_p = (learning_model.get("symbols") or {}).get(symbol) or {}

    lookback = int(
        (override_params or {}).get("lookback_weeks")
        or sym_p.get("lookback_weeks")
        or global_p.get("lookback_weeks")
        or 52
    )
    lookback = max(12, min(156, lookback))

    upper_mult = float(
        (override_params or {}).get("upper_mult")
        if (override_params and override_params.get("upper_mult") is not None)
        else sym_p.get("upper_mult", global_p.get("upper_mult", 1.0))
    )
    lower_mult = float(
        (override_params or {}).get("lower_mult")
        if (override_params and override_params.get("lower_mult") is not None)
        else sym_p.get("lower_mult", global_p.get("lower_mult", 1.0))
    )
    slope_bias = float(
        (override_params or {}).get("slope_bias")
        if (override_params and override_params.get("slope_bias") is not None)
        else sym_p.get("slope_bias", global_p.get("slope_bias", 0.0))
    )
    anchor_shift_pct = float(
        (override_params or {}).get("anchor_shift_pct")
        if (override_params and override_params.get("anchor_shift_pct") is not None)
        else sym_p.get("anchor_shift_pct", 0.0)
    )

    display_len = max(lookback, 75)
    display_candles = weekly_candles[-display_len:]
    n_total = len(display_candles)
    fit_len = min(lookback, n_total)
    fit_start_idx = n_total - fit_len
    fit_slice = display_candles[fit_start_idx:]

    xs = list(range(fit_len))
    ys = [c["close"] for c in fit_slice]
    mean_x = sum(xs) / fit_len
    mean_y = sum(ys) / fit_len

    denom = sum((x - mean_x) ** 2 for x in xs) or 1.0
    raw_slope = sum((xs[i] - mean_x) * (ys[i] - mean_y) for i in range(fit_len)) / denom
    adj_slope = raw_slope * (1.0 + slope_bias)
    intercept = mean_y - adj_slope * mean_x + (mean_y * (anchor_shift_pct / 100.0))

    upper_residuals = []
    lower_residuals = []
    pivot_highs = []
    pivot_lows = []

    for i in range(fit_len):
        mid_val = intercept + adj_slope * i
        c = fit_slice[i]
        u_res = max(0.0, c["high"] - mid_val)
        l_res = max(0.0, mid_val - c["low"])
        upper_residuals.append(u_res)
        lower_residuals.append(l_res)

        if 1 <= i <= fit_len - 2:
            if c["high"] >= fit_slice[i - 1]["high"] and c["high"] >= fit_slice[i + 1]["high"]:
                pivot_highs.append({"index": fit_start_idx + i, "date": c["date"], "price": c["high"], "residual": u_res})
            if c["low"] <= fit_slice[i - 1]["low"] and c["low"] <= fit_slice[i + 1]["low"]:
                pivot_lows.append({"index": fit_start_idx + i, "date": c["date"], "price": c["low"], "residual": l_res})

    sorted_u = sorted(upper_residuals)
    sorted_l = sorted(lower_residuals)
    q90_idx = min(fit_len - 1, int(fit_len * 0.90))
    base_upper_spread = sorted_u[q90_idx] if sorted_u else (mean_y * 0.08)
    base_lower_spread = sorted_l[q90_idx] if sorted_l else (mean_y * 0.08)

    min_spread = mean_y * 0.02
    base_upper_spread = max(base_upper_spread, min_spread)
    base_lower_spread = max(base_lower_spread, min_spread)

    final_upper_spread = base_upper_spread * upper_mult
    final_lower_spread = base_lower_spread * lower_mult

    mid_line: List[Optional[float]] = [None] * n_total
    upper_line: List[Optional[float]] = [None] * n_total
    lower_line: List[Optional[float]] = [None] * n_total

    for i in range(fit_len):
        idx = fit_start_idx + i
        m = intercept + adj_slope * i
        mid_line[idx] = round(m, 0)
        upper_line[idx] = round(m + final_upper_spread, 0)
        lower_line[idx] = round(max(1.0, m - final_lower_spread), 0)

    curr_close = display_candles[-1]["close"]
    curr_mid = mid_line[-1] or curr_close
    curr_upper = upper_line[-1] or curr_close
    curr_lower = lower_line[-1] or curr_close
    channel_height = max(1.0, curr_upper - curr_lower)
    channel_pos_pct = round(((curr_close - curr_lower) / channel_height) * 100.0, 1)

    weekly_slope_pct = round((adj_slope / mean_y * 100.0), 2) if mean_y else 0.0
    if weekly_slope_pct > 0.25:
        trend_regime = "상승 추세 채널 (Uptrend)"
    elif weekly_slope_pct < -0.25:
        trend_regime = "하락 추세 채널 (Downtrend)"
    else:
        trend_regime = "횡보 박스권 채널 (Sideways)"

    if channel_pos_pct >= 85:
        signal_text = "상한 저항선 근접 · 분할 익절/돌파 여부 주시"
    elif channel_pos_pct <= 20:
        signal_text = "하한 지지선 근접 · 추세 지지 확인 후 분할 매수 구간"
    elif weekly_slope_pct > 0.25 and channel_pos_pct > 50:
        signal_text = "중심 추세선 상단 추종 · 상승 모멘텀 유지"
    else:
        signal_text = "채널 중단부 추이 관찰 구간"

    weekly_ma_full = analyze_weekly_ma_structure(weekly_candles, curr_close)
    sliced_ma_series = {
        p_str: (series[-n_total:] if len(series) >= n_total else ([None] * (n_total - len(series)) + series))
        for p_str, series in weekly_ma_full["ma_series"].items()
    }

    prev_candle = display_candles[-2] if n_total >= 2 else display_candles[-1]
    prev_close = prev_candle["close"]
    prev_low = prev_candle["low"]
    curr_open = display_candles[-1]["open"]
    curr_low = display_candles[-1]["low"]
    curr_high = display_candles[-1]["high"]

    prev_lower = lower_line[-2] if (n_total >= 2 and lower_line[-2] is not None) else curr_lower
    prev_upper = upper_line[-2] if (n_total >= 2 and upper_line[-2] is not None) else curr_upper

    touched_lower_zone = (
        (curr_low <= curr_lower * 1.035)
        or (prev_low <= prev_lower * 1.035)
        or (prev_close <= prev_lower * 1.02)
    )
    is_rebounding_up = (curr_close > curr_lower) and ((curr_close > curr_open) or (curr_close > prev_close))
    is_lower_rebound = bool(touched_lower_zone and is_rebounding_up)

    is_upper_breakout = bool(
        (curr_close > curr_upper and prev_close <= prev_upper * 1.01)
        or (curr_close > curr_upper * 1.002)
        or (curr_high > curr_upper and curr_close >= curr_upper * 0.995 and curr_close > curr_open)
    )

    trend_alerts = []
    if is_lower_rebound:
        trend_alerts.append({
            "type": "LOWER_REBOUND",
            "label": "🟢 추세 하단 반등",
            "short_label": "하단반등",
            "trigger_price": round(curr_lower, 0),
            "detail": f"주봉 하한 지지선({round(curr_lower):,}원) 터치 후 반등 확인",
        })
    if is_upper_breakout:
        trend_alerts.append({
            "type": "UPPER_BREAKOUT",
            "label": "🔥 추세 상단 돌파",
            "short_label": "상단돌파",
            "trigger_price": round(curr_upper, 0),
            "detail": f"주봉 상한 저항선({round(curr_upper):,}원) 상향 돌파 포착",
        })

    if is_upper_breakout:
        signal_text = f"🔥 추세 상단 돌파 발생! 상한선({round(curr_upper):,}원) 돌파 구간 · 추세추종 강세 전환"
    elif is_lower_rebound:
        signal_text = f"🟢 추세 하단 반등 포착! 하한 지지선({round(curr_lower):,}원) 지지 확인 후 반등 진행"

    return {
        "trend_alerts": trend_alerts,
        "candles": display_candles,
        "fit_start_idx": fit_start_idx,
        "mid_line": mid_line,
        "upper_line": upper_line,
        "lower_line": lower_line,
        "w_ma5": sliced_ma_series["5"],
        "w_ma10": sliced_ma_series["10"],
        "w_ma20": sliced_ma_series["20"],
        "w_ma60": sliced_ma_series["60"],
        "w_ma120": sliced_ma_series["120"],
        "w_ma200": sliced_ma_series["200"],
        "weekly_ma_analysis": {
            "ma": weekly_ma_full["ma"],
            "is_full_bullish": weekly_ma_full["is_full_bullish"],
            "is_full_bearish": weekly_ma_full["is_full_bearish"],
            "is_grand_golden_cross": weekly_ma_full["is_grand_golden_cross"],
            "ggc_detail": weekly_ma_full["ggc_detail"],
            "gap_200_pct": weekly_ma_full["gap_200_pct"],
            "tags": weekly_ma_full["tags"],
            "status_label": weekly_ma_full["status_label"],
        },
        "pivot_highs": pivot_highs[-8:],
        "pivot_lows": pivot_lows[-8:],
        "params": {
            "lookback_weeks": lookback,
            "upper_mult": round(upper_mult, 3),
            "lower_mult": round(lower_mult, 3),
            "slope_bias": round(slope_bias, 3),
            "anchor_shift_pct": round(anchor_shift_pct, 2),
            "learned_count": int(sym_p.get("feedback_count", 0)),
            "global_learned_count": int(global_p.get("feedback_count", 0)),
        },
        "summary": {
            "current_price": round(curr_close, 0),
            "upper_price": round(curr_upper, 0),
            "mid_price": round(curr_mid, 0),
            "lower_price": round(curr_lower, 0),
            "channel_pos_pct": channel_pos_pct,
            "weekly_slope_pct": weekly_slope_pct,
            "trend_regime": trend_regime,
            "signal_text": signal_text,
            "is_lower_rebound": is_lower_rebound,
            "is_upper_breakout": is_upper_breakout,
        },
    }


class WatchlistAddRequest(BaseModel):
    query: str
    sector: Optional[str] = "지정종목"


class TrendFeedbackRequest(BaseModel):
    symbol: str
    name: Optional[str] = ""
    lookback_weeks: int = 52
    upper_mult: float = 1.0
    lower_mult: float = 1.0
    slope_bias: float = 0.0
    anchor_shift_pct: float = 0.0
    note: Optional[str] = ""


def load_index_html() -> str:
    paths = [
        os.path.join(BASE_DIR, "templates", "index.html"),
        os.path.join(BASE_DIR, "index.html"),
    ]
    for p in paths:
        if os.path.exists(p):
            with open(p, "r", encoding="utf-8") as f:
                return f.read()
    return "<html><body style='background:#0f172a;color:#fff;'><h1>index.html 로드 실패</h1></body></html>"


@app.get("/", response_class=HTMLResponse)
async def home(request: Request):
    try:
        html_content = load_index_html()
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
        "program_id": PROGRAM_ID,
        "version": PROGRAM_VERSION,
        "logo_configured": bool(LOGO_DATA_URI),
        "github_sync": GITHUB_SYNC_STATE,
    }


@app.get("/api/program-info")
async def get_program_info():
    return {
        "program_id": PROGRAM_ID,
        "program_name": "한국주식 추세추종 대시보드 (지정 10종목 집중 엔진)",
        "version": PROGRAM_VERSION,
        "max_watchlist_stocks": MAX_WATCHLIST_STOCKS,
        "github_sync": GITHUB_SYNC_STATE,
    }


@app.get("/api/stocks/search")
async def search_korean_stocks_endpoint(q: str = Query(..., min_length=1)):
    async with httpx.AsyncClient(headers=YAHOO_HEADERS, timeout=10.0, follow_redirects=True) as client:
        hits = await search_naver_kr_stocks(q.strip(), client)
        if not hits:
            wl = load_stock_watchlist()
            q_up = q.strip().upper()
            hits = [
                x for x in wl
                if q_up in x["name"].upper() or q_up in x["code"] or q_up in x["symbol"]
            ]
        return {"status": "ok", "program_id": PROGRAM_ID, "results": hits[:15]}


@app.get("/api/stocks/candles")
async def get_korean_stock_candles_endpoint(
    symbol: str = Query(..., description="종목코드 또는 심볼 (예: 005930, 005930.KS)"),
    interval: str = Query(default="1d", description="1d 또는 1wk"),
    range_str: str = Query(default="2y", description="조회 기간 (예: 2y, 5y)"),
):
    sym = normalize_kr_symbol(symbol)
    async with httpx.AsyncClient(headers=YAHOO_HEADERS, timeout=14.0, follow_redirects=True) as client:
        data = await fetch_yahoo_candles(sym, interval, range_str, client)
        return {"status": "ok", "program_id": PROGRAM_ID, "symbol": sym, **data}


@app.get("/api/stocks/watchlist")
async def get_stocks_watchlist():
    wl = load_stock_watchlist()
    return {
        "status": "ok",
        "program_id": PROGRAM_ID,
        "count": len(wl),
        "max_limit": MAX_WATCHLIST_STOCKS,
        "watchlist": wl,
    }


@app.post("/api/stocks/watchlist")
async def add_stock_to_watchlist(req: WatchlistAddRequest):
    wl = load_stock_watchlist()
    async with httpx.AsyncClient(headers=YAHOO_HEADERS, timeout=10.0, follow_redirects=True) as client:
        info = await resolve_korean_stock(req.query, client)
        info["sector"] = (req.sector or info.get("sector") or "지정종목").strip()
        info["custom"] = True

        exists = any(x["symbol"] == info["symbol"] for x in wl)
        if not exists and len(wl) >= MAX_WATCHLIST_STOCKS:
            raise HTTPException(
                status_code=400,
                detail=f"지정 종목은 최대 {MAX_WATCHLIST_STOCKS}개까지만 등록할 수 있습니다. 기존 종목 1개를 삭제한 뒤 추가해 주세요.",
            )

        updated = [x for x in wl if x["symbol"] != info["symbol"]]
        updated.append(info)
        save_stock_watchlist(updated)
        await github_push_json_file(
            GITHUB_STOCK_WATCHLIST_PATH,
            updated,
            f"feat(stocks:{PROGRAM_ID}): add watchlist {info['name']} ({info['symbol']})",
        )
        return {
            "status": "success",
            "program_id": PROGRAM_ID,
            "stock": info,
            "count": len(updated),
            "max_limit": MAX_WATCHLIST_STOCKS,
            "watchlist": updated,
        }


@app.delete("/api/stocks/watchlist/{symbol}")
async def remove_stock_from_watchlist(symbol: str):
    sym = normalize_kr_symbol(symbol)
    wl = [x for x in load_stock_watchlist() if x["symbol"] != sym]
    save_stock_watchlist(wl)
    await github_push_json_file(
        GITHUB_STOCK_WATCHLIST_PATH,
        wl,
        f"chore(stocks:{PROGRAM_ID}): remove watchlist {sym}",
    )
    return {
        "status": "success",
        "program_id": PROGRAM_ID,
        "count": len(wl),
        "max_limit": MAX_WATCHLIST_STOCKS,
        "watchlist": wl,
    }


@app.get("/api/stocks/scan")
async def scan_korean_stocks_daily_ma(symbols: Optional[str] = Query(default=None)):
    watchlist = load_stock_watchlist()
    if symbols:
        target_syms = [normalize_kr_symbol(s) for s in symbols.split(",") if s.strip()]
        wl_map = {x["symbol"]: x for x in watchlist}
        resolved_list = []
        for sym in target_syms[:MAX_WATCHLIST_STOCKS]:
            if sym in wl_map:
                resolved_list.append(wl_map[sym])
            else:
                resolved_list.append({
                    "symbol": sym,
                    "code": sym.split(".")[0],
                    "name": sym.split(".")[0],
                    "market": "KOSDAQ" if sym.endswith(".KQ") else "KOSPI",
                    "sector": "지정종목",
                })
        watchlist = resolved_list

    if not watchlist:
        return {
            "status": "success",
            "program_id": PROGRAM_ID,
            "scanned_at": datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S KST"),
            "total_pool": 0,
            "max_limit": MAX_WATCHLIST_STOCKS,
            "scanned_count": 0,
            "counts": {"full_bullish": 0, "full_bearish": 0, "grand_golden_cross": 0},
            "full_bullish": [],
            "full_bearish": [],
            "grand_golden_cross": [],
            "all_stocks": [],
        }

    sem = asyncio.Semaphore(5)

    async def _scan_one(item: dict, client: httpx.AsyncClient) -> Optional[dict]:
        async with sem:
            try:
                daily_task = fetch_yahoo_candles(item["symbol"], "1d", "2y", client)
                weekly_task = fetch_yahoo_candles(item["symbol"], "1wk", "5y", client)
                daily_data, weekly_data = await asyncio.gather(daily_task, weekly_task)
                res = analyze_daily_ma_structure(item, daily_data)
                if res:
                    wk_ma = analyze_weekly_ma_structure(weekly_data.get("candles") or [], res["price"])
                    res["weekly_ma"] = wk_ma["ma"]
                    res["weekly_tags"] = wk_ma["tags"]
                    res["weekly_status_label"] = wk_ma["status_label"]
                    try:
                        l_model = load_stock_learning()
                        wk_candles = weekly_data.get("candles") or daily_data.get("candles") or []
                        wk_ch = compute_weekly_trend_channel(item["symbol"], wk_candles, l_model)
                        res["trend_channel_summary"] = wk_ch.get("summary") or {}
                        res["trend_alerts"] = wk_ch.get("trend_alerts") or []
                        res["is_lower_rebound"] = bool((wk_ch.get("summary") or {}).get("is_lower_rebound"))
                        res["is_upper_breakout"] = bool((wk_ch.get("summary") or {}).get("is_upper_breakout"))
                    except Exception:
                        res["trend_channel_summary"] = {}
                        res["trend_alerts"] = []
                        res["is_lower_rebound"] = False
                        res["is_upper_breakout"] = False
                return res
            except Exception:
                return None

    async with httpx.AsyncClient(headers=YAHOO_HEADERS, timeout=16.0, follow_redirects=True) as client:
        tasks = [_scan_one(item, client) for item in watchlist]
        raw_results = await asyncio.gather(*tasks)

    valid_items = [r for r in raw_results if r is not None]
    full_bullish = [r for r in valid_items if r["is_full_bullish"]]
    full_bearish = [r for r in valid_items if r["is_full_bearish"]]
    grand_gc = [r for r in valid_items if r["is_grand_golden_cross"]]

    return {
        "status": "success",
        "program_id": PROGRAM_ID,
        "scanned_at": datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S KST"),
        "total_pool": len(watchlist),
        "max_limit": MAX_WATCHLIST_STOCKS,
        "scanned_count": len(valid_items),
        "counts": {
            "full_bullish": len(full_bullish),
            "full_bearish": len(full_bearish),
            "grand_golden_cross": len(grand_gc),
        },
        "full_bullish": sorted(full_bullish, key=lambda x: x["change_pct"], reverse=True),
        "full_bearish": sorted(full_bearish, key=lambda x: x["change_pct"]),
        "grand_golden_cross": sorted(grand_gc, key=lambda x: x["change_pct"], reverse=True),
        "all_stocks": valid_items,
    }


@app.get("/api/stocks/analyze")
async def analyze_korean_stock_detail(
    query: str = Query(..., description="종목명 또는 종목코드 (예: 삼성전자, 005930, 009150.KS)"),
    lookback_weeks: Optional[int] = Query(default=None),
    upper_mult: Optional[float] = Query(default=None),
    lower_mult: Optional[float] = Query(default=None),
    slope_bias: Optional[float] = Query(default=None),
    anchor_shift_pct: Optional[float] = Query(default=None),
):
    try:
        async with httpx.AsyncClient(headers=YAHOO_HEADERS, timeout=16.0, follow_redirects=True) as client:
            info = await resolve_korean_stock(query, client)
            daily_task = fetch_yahoo_candles(info["symbol"], "1d", "2y", client)
            weekly_task = fetch_yahoo_candles(info["symbol"], "1wk", "5y", client)
            daily_data, weekly_data = await asyncio.gather(daily_task, weekly_task)

            daily_analysis = analyze_daily_ma_structure(info, daily_data)
            learning_model = load_stock_learning()

            overrides: Dict[str, Any] = {}
            if lookback_weeks is not None:
                overrides["lookback_weeks"] = lookback_weeks
            if upper_mult is not None:
                overrides["upper_mult"] = upper_mult
            if lower_mult is not None:
                overrides["lower_mult"] = lower_mult
            if slope_bias is not None:
                overrides["slope_bias"] = slope_bias
            if anchor_shift_pct is not None:
                overrides["anchor_shift_pct"] = anchor_shift_pct

            weekly_candles = weekly_data.get("candles") or []
            if not weekly_candles and daily_data.get("candles"):
                weekly_candles = daily_data["candles"]

            weekly_analysis = compute_weekly_trend_channel(
                info["symbol"],
                weekly_candles,
                learning_model,
                override_params=overrides if overrides else None,
            )

            return {
                "status": "success",
                "program_id": PROGRAM_ID,
                "stock": info,
                "daily": daily_analysis,
                "weekly": weekly_analysis,
                "learning_state": {
                    "global": learning_model.get("global_params"),
                    "symbol": (learning_model.get("symbols") or {}).get(info["symbol"]),
                    "recent_history": (learning_model.get("history") or [])[-10:][::-1],
                },
            }
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"종목 상세 분석 서버 처리 오류: {str(e)}")


@app.post("/api/stocks/learn")
async def save_stock_channel_learning(req: TrendFeedbackRequest):
    sym = normalize_kr_symbol(req.symbol)
    now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
    model = load_stock_learning()

    g = model["global_params"]
    g_count = int(g.get("feedback_count") or 0)
    lr = 0.25

    g["upper_mult"] = round(float(g.get("upper_mult", 1.0)) * (1 - lr) + req.upper_mult * lr, 4)
    g["lower_mult"] = round(float(g.get("lower_mult", 1.0)) * (1 - lr) + req.lower_mult * lr, 4)
    g["slope_bias"] = round(float(g.get("slope_bias", 0.0)) * (1 - lr) + req.slope_bias * lr, 4)
    g["lookback_weeks"] = int(round(float(g.get("lookback_weeks", 52)) * (1 - lr) + req.lookback_weeks * lr))
    g["feedback_count"] = g_count + 1
    g["updated_at"] = now_str

    sym_entry = model["symbols"].get(sym) or {
        "symbol": sym,
        "name": req.name or sym,
        "lookback_weeks": req.lookback_weeks,
        "upper_mult": req.upper_mult,
        "lower_mult": req.lower_mult,
        "slope_bias": req.slope_bias,
        "anchor_shift_pct": req.anchor_shift_pct,
        "feedback_count": 0,
    }
    sym_lr = 0.65
    if sym_entry["feedback_count"] == 0:
        sym_entry["upper_mult"] = round(req.upper_mult, 4)
        sym_entry["lower_mult"] = round(req.lower_mult, 4)
        sym_entry["slope_bias"] = round(req.slope_bias, 4)
        sym_entry["anchor_shift_pct"] = round(req.anchor_shift_pct, 3)
        sym_entry["lookback_weeks"] = int(req.lookback_weeks)
    else:
        sym_entry["upper_mult"] = round(sym_entry["upper_mult"] * (1 - sym_lr) + req.upper_mult * sym_lr, 4)
        sym_entry["lower_mult"] = round(sym_entry["lower_mult"] * (1 - sym_lr) + req.lower_mult * sym_lr, 4)
        sym_entry["slope_bias"] = round(sym_entry["slope_bias"] * (1 - sym_lr) + req.slope_bias * sym_lr, 4)
        sym_entry["anchor_shift_pct"] = round(sym_entry.get("anchor_shift_pct", 0.0) * (1 - sym_lr) + req.anchor_shift_pct * sym_lr, 3)
        sym_entry["lookback_weeks"] = int(req.lookback_weeks)

    sym_entry["name"] = req.name or sym_entry.get("name") or sym
    sym_entry["feedback_count"] = int(sym_entry.get("feedback_count", 0)) + 1
    sym_entry["updated_at"] = now_str
    model["symbols"][sym] = sym_entry

    model["history"].append({
        "timestamp": now_str,
        "symbol": sym,
        "name": sym_entry["name"],
        "lookback_weeks": req.lookback_weeks,
        "upper_mult": round(req.upper_mult, 3),
        "lower_mult": round(req.lower_mult, 3),
        "slope_bias": round(req.slope_bias, 3),
        "anchor_shift_pct": round(req.anchor_shift_pct, 2),
        "note": req.note or "사용자 상·하한 채널 피벗 보정 학습",
    })
    model["history"] = model["history"][-100:]

    save_stock_learning(model)
    github_pushed = await github_push_json_file(
        GITHUB_STOCK_LEARNING_PATH,
        model,
        f"chore(stocks-ai:{PROGRAM_ID}): learn weekly channel weights for {sym_entry['name']} ({sym})",
    )

    return {
        "status": "success",
        "program_id": PROGRAM_ID,
        "github_pushed": github_pushed,
        "learning_state": {
            "global": model["global_params"],
            "symbol": sym_entry,
            "recent_history": model["history"][-10:][::-1],
        },
    }


@app.on_event("startup")
async def on_startup():
    if not os.path.exists(STOCK_WATCHLIST_FILE):
        save_stock_watchlist(DEFAULT_FOCUS10_LIST)
    if GITHUB_SYNC_STATE["enabled"]:
        remote_wl, _ = await github_pull_json_file(GITHUB_STOCK_WATCHLIST_PATH)
        if isinstance(remote_wl, list) and remote_wl:
            local_wl = load_stock_watchlist()
            merged_wl = _normalize_watchlist_items(local_wl + remote_wl)
            save_stock_watchlist(merged_wl)

        remote_learn, _ = await github_pull_json_file(GITHUB_STOCK_LEARNING_PATH)
        if isinstance(remote_learn, dict) and remote_learn.get("global_params"):
            save_stock_learning(remote_learn)


if __name__ == "__main__":
    import uvicorn
    port = int(os.environ.get("PORT", 8001))
    uvicorn.run("app:app", host="0.0.0.0", port=port)
