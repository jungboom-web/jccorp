from __future__ import annotations
import os
import io
import ast
import json
import math
import base64
import asyncio
from datetime import date, datetime, timedelta
from typing import Optional, List, Dict, Any
import zoneinfo

import httpx
from fastapi import APIRouter, BackgroundTasks, FastAPI, HTTPException, Query, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, Response, StreamingResponse
from pydantic import BaseModel

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

APP_VERSION = "20270102-V3.46"
app = FastAPI(title="무역 손익 정산 · 매입원가 관리 · MLCC 견적 · 지정 10종목 추세추종 대시보드")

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
LOGO_DATA_URI = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACgAAAAsCAYAAAAXb/p7AAAHO0lEQVR42sVYbYicVxU+5973nf3KbKZJcbOwAU3aFQzbsLb1kzb9UUL8LEgTqfWHFYsWtWxRNAgyWekfDQq1iqZUKTGCTlBpIVsIyISqP5RuGdOJ0DWhm2zc7GxnZ3Y+3nk/7sfxx953cnc6szu7zWYPvAzz3nvnPHM+nnPuAbjNQkRIRE78vVQqjQVB8Bvf98+YdQbbJZlMhlvA7gmC4HdKqToRkZTyvAHItwVcbLV8Pr8jDMOTUsqIVkSt4JOvbhvAGFylUvm4ECJPN0UqpSQRURRF2wMwBler1R6XUoYGmCAiHYM0AKfaAXQ2oRIPpS/wh8y3/xx4h84eO6Y6gUNE6Xne0/39/c8BAAGAaqNXmbX3Jul0mnUwEwIQtoDjAAD1ev0Jy1KaVosmoshY8Nx7smA6nWaTk5P6yJEjg+/75PcecxI77ndAe1wUz/8K8ZzZhis6iCOiqlarh/r6+l40FmJm3bYaBwBXCPFKGIY/ICIEAG3rxY2Ae/zbL3ys//33nuZ37LtbkQOMEBj5ENWuvVq99MqXMy+eKJ89e5YdPXqUZmdnB0dGRi46jrPXKGWt4JRSC77vTySTyT920u10Be7ECfriYnJv/977zmFqdJdXbwjEEAEIiJAG7xz7FI5GLyHi518nYogogiD4kQEnW/QoAOBSyulisfjo8PDwrHErIaJu1d8Faz/EAJF6h8cn3Ds/uCv0GhFHchHAQUCHIbm1alm6gyOf+9azf/7IfYjixo2lA67rPmUsZ8eUBgAeRdG/8vn8wwacg4iqHbhuAWoAAHJ33hsqIgaSEyjrOAIRAbkpAr7nYQCAnTsHJhhjjgGEFjiUUl67evXqZ8fHx5dNrMq1tHdd94jBikub+sjoXPlEBIhEKIiIcYd/AQBAa81b67DneU+Ojo6+E1tuPb1dALzAAAC4qrzZwxA1oQZAA5MAgACRA5c1/G/+jfMA8ImE6+wCAM0YQyvuWBiGU6lU6nzMj90YphuAGoBQFN5+XlTeDtyePldpFHqlhipNPBoY2OFESzNvZDPf+XcQRY9Y5l3FFmEY/txQSdekvC7AyclJnU4D/v65r70lipeOucH/KskdfW6iN8l7+wb54ABPyFI+7xfffAwQAQEOGkB2LDCl1OL169f/gYit4NcU7J6oiU1Oov7m8edH8Y6DT2rWN4aoa64uXtiz9PKZ4z9+oQIAIIS46DjOmMV9Ma285rruIVqhIQ3bITMzMz1SylmrjYobA4qi6IzdPHQrXW2O/3W5XP6w4ySOAWPAgDENGpE0IoKuVConc7lcdd++fX0mg5GxmxGEiLUtb5kajcZx6iD1ev0gAICUcq6DBU9vxoIb6v8ZY74pXYH5bD5EFGdmpUOc77EI+9a6uFlElWLWmVVnE4kENxZasrK3CRAR92YyGd4NOW/agpx37sZ9348BXm4HkDF21+HDhz+w0ZvbLbviua5LxsrTbVwsGWOO67qf3qhetkEXr5VI2iTJa1rr1i6GmTB4Kp1OO6apxVuexZ7nPWNnZrssJiImhJg27by0b3Bm3w/NvsRtdXGcxYiopZS/jdv/Fl2qt7f3RKlU+gwiRkTkrBePbAs4k83Pz59RShXM72srFhnnHJPJ5J/K5fJXEFEioiYins1mHSJim3J97OIgCDq6uFar3WO7zvO8b5ilqM1NjoiIgiD4w8LCwli7P0lEvGtStwBOrAcwk8lw8+MYRdFfO+zXcaWRUkZhGL5cqVSeWFxcvPvUqVPuhrsZ6wL+TH9//8/aXISgXq8fTCaTF62YomKxOJxKpf7pOM5IuzPW1RMMA0gAuKa1niOigpSyuBUuZvbn0tLSASHEfAd3k5Xtsl2NZ+38fyuSJQ7+3bt3XyqVSg9GUfQ6ALgmaVSLF7l5yFqXSqkaa9dWmSEjboSohRDtQCoi4kNDQ5enp6cfDMPwFyazYzCyzdUgXndWhURsuXK5PB6/y2azDgCg4StcJ0kOdPKA/a5arT4QhuGU1rrVzcI8koiUUkpLKb3WSvG0lFI3Go1fZ7PZXktBT4cY1CYT5fLy8l1rhYjxSjMhlpeX7w/D8JdSyqudekwppbTBTbTM63KlUumRGOjU1FSPEOLv9h4LYH1hYWFozQnYao5r7snlcgPVavWBRqPx3SAITgsh/iaEeEsIMR9F0ZWYIr7fMiJrZpQQ4nIYhn+JoijfSrRKKUVEWghxcaNVICbjTvOgXC43kMvlBsD3/ZMd5nfKatvfVQVsVzcajeObaedt15s4f1dtdhDxo83JjtZgXXTYzdeazJSAtQyCmFKqVigUXjLWU5ugI2o91+oJ9Dzvpy1W0bS2qJh0q9Xq17d0+B2jrdVqXxJC3GjjYm09yo5Pz/OevR2T+Wb6X7lyZcj3/Z8IIRbXMp8QYq5er3/1toCzh97xjWtubm4klUo9mkgkDiPihwAghYgNrfWMEOJcoVA4vX///oJ9Zqvk/5W7hITrwfT7AAAAAElFTkSuQmCC"
KST = zoneinfo.ZoneInfo("Asia/Seoul")

MAX_WATCHLIST_STOCKS = 10

DEFAULT_USD_JPY = 160.350
DEFAULT_PREV_USD_JPY = 159.930

DATA_DIR = os.environ.get("DATA_DIR") or os.environ.get("QUOTES_DIR") or BASE_DIR
try:
    os.makedirs(DATA_DIR, exist_ok=True)
except Exception:
    DATA_DIR = BASE_DIR

# ==================== [영역 1] 무역 손익 정산 & MLCC 견적 독립 저장소/동기화 설정 ====================
QUOTES_FILE = os.path.join(DATA_DIR, "mlcc_quotes.json")
BACKUP_QUOTES_FILE = os.path.join(BASE_DIR, "mlcc_quotes.json")
TMP_QUOTES_FILE = "/tmp/jccorp_mlcc_quotes_backup.json"
DELETED_IDS_FILE = os.path.join(DATA_DIR, "deleted_quote_ids.json")

# ==================== [영역 2] 추세추종 독립 저장소/동기화 설정 ====================
STOCK_WATCHLIST_FILE = os.path.join(DATA_DIR, "stock_watchlist.json")
BACKUP_STOCK_WATCHLIST_FILE = os.path.join(BASE_DIR, "stock_watchlist.json")
TMP_STOCK_WATCHLIST_FILE = "/tmp/jccorp_stock_watchlist_backup.json"
STOCK_LEARNING_FILE = os.path.join(DATA_DIR, "stock_trend_learning.json")
BACKUP_STOCK_LEARNING_FILE = os.path.join(BASE_DIR, "stock_trend_learning.json")
TMP_STOCK_LEARNING_FILE = "/tmp/jccorp_stock_trend_learning_backup.json"

GITHUB_TOKEN = (os.environ.get("GITHUB_TOKEN") or os.environ.get("GH_TOKEN") or "").strip()
GITHUB_REPO = (os.environ.get("GITHUB_REPO") or os.environ.get("GITHUB_REPOSITORY") or "").strip()
GITHUB_BRANCH = (os.environ.get("GITHUB_BRANCH") or "main").strip()
GITHUB_QUOTES_PATH = (os.environ.get("GITHUB_QUOTES_PATH") or "mlcc_quotes.json").strip().lstrip("/")
GITHUB_STOCK_WATCHLIST_PATH = (os.environ.get("GITHUB_STOCK_WATCHLIST_PATH") or "stock_watchlist.json").strip().lstrip("/")
GITHUB_STOCK_LEARNING_PATH = (os.environ.get("GITHUB_STOCK_LEARNING_PATH") or "stock_trend_learning.json").strip().lstrip("/")

# ==================== [영역 3] 매입원가관리 독립 저장소/동기화 설정 ====================
PURCHASE_COSTS_FILE = os.path.join(DATA_DIR, "purchase_costs.json")
BACKUP_PURCHASE_COSTS_FILE = os.path.join(BASE_DIR, "purchase_costs.json")
TMP_PURCHASE_COSTS_FILE = "/tmp/jccorp_purchase_costs_backup.json"
DELETED_PC_IDS_FILE = os.path.join(DATA_DIR, "deleted_purchase_cost_ids.json")
GITHUB_PURCHASE_COSTS_PATH = (os.environ.get("GITHUB_PURCHASE_COSTS_PATH") or "purchase_costs.json").strip().lstrip("/")

PC_SYNC_STATE = {
    "enabled": bool(GITHUB_TOKEN and GITHUB_REPO),
    "repo": GITHUB_REPO or None,
    "branch": GITHUB_BRANCH,
    "path": GITHUB_PURCHASE_COSTS_PATH,
    "last_pull_at": None,
    "last_pull_ok": None,
    "last_push_at": None,
    "last_push_ok": None,
    "last_error": None,
}

# ==================== [영역 4] 주식 매매 계좌 관리(매매일지) 독립 저장소/동기화 설정 ====================
STOCK_TRADES_FILE = os.path.join(DATA_DIR, "stock_trades.json")
BACKUP_STOCK_TRADES_FILE = os.path.join(BASE_DIR, "stock_trades.json")
TMP_STOCK_TRADES_FILE = "/tmp/jccorp_stock_trades_backup.json"
DELETED_ST_IDS_FILE = os.path.join(DATA_DIR, "deleted_stock_trade_ids.json")
GITHUB_STOCK_TRADES_PATH = (os.environ.get("GITHUB_STOCK_TRADES_PATH") or "stock_trades.json").strip().lstrip("/")

ST_SYNC_STATE = {
    "enabled": bool(GITHUB_TOKEN and GITHUB_REPO),
    "repo": GITHUB_REPO or None,
    "branch": GITHUB_BRANCH,
    "path": GITHUB_STOCK_TRADES_PATH,
    "last_pull_at": None,
    "last_pull_ok": None,
    "last_push_at": None,
    "last_push_ok": None,
    "last_error": None,
}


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

def _refresh_github_env() -> bool:
    global GITHUB_TOKEN, GITHUB_REPO, GITHUB_BRANCH
    tok = (os.environ.get("GITHUB_TOKEN") or os.environ.get("GH_TOKEN") or "").strip()
    rep = (os.environ.get("GITHUB_REPO") or os.environ.get("GITHUB_REPOSITORY") or "").strip()
    br = (os.environ.get("GITHUB_BRANCH") or "main").strip() or "main"
    if tok:
        GITHUB_TOKEN = tok
    if rep:
        GITHUB_REPO = rep
    if br:
        GITHUB_BRANCH = br
    enabled = bool(GITHUB_TOKEN and GITHUB_REPO)
    for st in (PC_SYNC_STATE, GITHUB_SYNC_STATE, STOCK_WATCHLIST_SYNC_STATE, STOCK_LEARNING_SYNC_STATE, ST_SYNC_STATE):
        st["enabled"] = enabled
        st["repo"] = GITHUB_REPO or None
        st["branch"] = GITHUB_BRANCH
    return enabled

STOCK_WATCHLIST_SYNC_STATE = {
    "enabled": bool(GITHUB_TOKEN and GITHUB_REPO),
    "repo": GITHUB_REPO or None,
    "branch": GITHUB_BRANCH,
    "path": GITHUB_STOCK_WATCHLIST_PATH,
    "last_pull_at": None,
    "last_pull_ok": None,
    "pull_status": None,
    "last_push_at": None,
    "last_push_ok": None,
    "last_source": None,
    "last_sha": None,
    "last_error": None,
    "startup_ready": False,
    "pending_push": False,
}

STOCK_LEARNING_SYNC_STATE = {
    "enabled": bool(GITHUB_TOKEN and GITHUB_REPO),
    "repo": GITHUB_REPO or None,
    "branch": GITHUB_BRANCH,
    "path": GITHUB_STOCK_LEARNING_PATH,
    "last_pull_at": None,
    "last_pull_ok": None,
    "pull_status": None,
    "last_push_at": None,
    "last_push_ok": None,
    "last_source": None,
    "last_sha": None,
    "last_error": None,
    "startup_ready": False,
    "pending_push": False,
}

_STOCK_LEARNING_LOCK_OBJ: Optional[asyncio.Lock] = None
_STOCK_LEARNING_LOCK_LOOP: Optional[Any] = None
_LAST_LEARNING_AUTO_PULL_TS: float = 0.0
_LEARNING_AUTO_PULL_COOLDOWN_SEC: float = 10.0


def _get_stock_learning_lock() -> asyncio.Lock:
    global _STOCK_LEARNING_LOCK_OBJ, _STOCK_LEARNING_LOCK_LOOP
    loop = asyncio.get_running_loop()
    if _STOCK_LEARNING_LOCK_OBJ is None or _STOCK_LEARNING_LOCK_LOOP is not loop:
        _STOCK_LEARNING_LOCK_OBJ = asyncio.Lock()
        _STOCK_LEARNING_LOCK_LOOP = loop
    return _STOCK_LEARNING_LOCK_OBJ

_STOCK_WATCHLIST_LOCK_OBJ: Optional[asyncio.Lock] = None
_STOCK_WATCHLIST_LOCK_LOOP: Optional[Any] = None
_LAST_WATCHLIST_AUTO_PULL_TS: float = 0.0
_WATCHLIST_AUTO_PULL_COOLDOWN_SEC: float = 10.0


def _get_stock_watchlist_lock() -> asyncio.Lock:
    global _STOCK_WATCHLIST_LOCK_OBJ, _STOCK_WATCHLIST_LOCK_LOOP
    loop = asyncio.get_running_loop()
    if _STOCK_WATCHLIST_LOCK_OBJ is None or _STOCK_WATCHLIST_LOCK_LOOP is not loop:
        _STOCK_WATCHLIST_LOCK_OBJ = asyncio.Lock()
        _STOCK_WATCHLIST_LOCK_LOOP = loop
    return _STOCK_WATCHLIST_LOCK_OBJ


async def _ensure_watchlist_hydrated_if_empty(force_pull: bool = False) -> List[dict]:
    """
    서버 슬립 재가동 직후 startup sync 완료 전에 /scan, /analyze, /watchlist 등이 호출된 경우
    로컬 슬롯 파일이 없거나 force_pull이면 GitHub에서 마지막 저장된 10개 슬롯을 즉시 복구합니다.
    """
    global _LAST_WATCHLIST_AUTO_PULL_TS
    if not STOCK_WATCHLIST_SYNC_STATE["enabled"]:
        return load_stock_watchlist()
    if (not force_pull) and has_saved_stock_watchlist_file():
        return load_stock_watchlist()
    now_mono = asyncio.get_running_loop().time()
    if (not force_pull) and (now_mono - _LAST_WATCHLIST_AUTO_PULL_TS) < _WATCHLIST_AUTO_PULL_COOLDOWN_SEC:
        return load_stock_watchlist()

    async with _get_stock_watchlist_lock():
        if (not force_pull) and has_saved_stock_watchlist_file():
            return load_stock_watchlist()
        now_mono = asyncio.get_running_loop().time()
        if (not force_pull) and (now_mono - _LAST_WATCHLIST_AUTO_PULL_TS) < _WATCHLIST_AUTO_PULL_COOLDOWN_SEC:
            return load_stock_watchlist()
        _LAST_WATCHLIST_AUTO_PULL_TS = now_mono
        now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
        remote_wl, remote_sha, p_status, p_err = await github_pull_json_file_ex(GITHUB_STOCK_WATCHLIST_PATH)
        if p_status == "ok" and isinstance(remote_wl, list) and remote_wl:
            normalized_remote = _normalize_watchlist_items(remote_wl)
            if normalized_remote:
                save_stock_watchlist(normalized_remote)
                STOCK_WATCHLIST_SYNC_STATE.update({
                    "last_pull_at": now_str,
                    "last_pull_ok": True,
                    "pull_status": "ok",
                    "last_sha": remote_sha,
                    "last_source": "github",
                    "last_error": None,
                })
                return normalized_remote
        elif p_status == "not_found":
            STOCK_WATCHLIST_SYNC_STATE.update({
                "last_pull_at": now_str,
                "last_pull_ok": True,
                "pull_status": "not_found",
                "last_sha": None,
                "last_error": p_err,
            })
        else:
            STOCK_WATCHLIST_SYNC_STATE.update({
                "last_pull_at": now_str,
                "last_pull_ok": False,
                "pull_status": "error",
                "last_error": p_err or "GitHub 슬롯 조회 실패",
            })
        return load_stock_watchlist()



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

DEFAULT_LEARNING_MODEL = {
    "version": "3.0",
    "global_params": {
        "lookback_weeks": 52,
        "upper_mult": 1.00,
        "lower_mult": 1.00,
        "slope_bias": 0.00,
        "anchor_shift_pct": 0.00,
        "pivot_weight": 0.65,
        "feedback_count": 0,
        "updated_at": None,
    },
    "regime_profiles": {},
    "sector_profiles": {},
    "symbols": {},
    "history": [],
    "breakout_indicator_memory": {
        "samples": [],
        "prototype": {
            "vol_ratio_5": 1.65,
            "vol_surge_ratio": 1.85,
            "stoch_k": 58.0,
            "stoch_d": 52.0,
            "stoch_spread": 6.0,
            "obv_slope_5_pct": 4.2,
            "obv_zscore_20": 1.35,
        },
        "sample_count": 0,
        "updated_at": None,
    },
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


# ==================== 공통 유틸리티 & HTML 로더 ====================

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
            content = content.replace("{{ default_date }}", default_date)
            content = content.replace('value="2026-12-14"', f'value="{default_date}"')
            return content
    return "<html><body style='background:#0f172a;color:#fff;'><h1>index.html 로드 실패</h1></body></html>"


def _github_headers() -> dict:
    return {
        "Authorization": f"Bearer {GITHUB_TOKEN}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "JCCorp-Dashboard-Sync",
    }


def _github_contents_url_for(repo_path: str) -> str:
    clean_path = repo_path.strip().lstrip("/")
    return f"https://api.github.com/repos/{GITHUB_REPO}/contents/{clean_path}"


async def github_pull_json_file_ex(repo_path: str) -> tuple[Optional[Any], Optional[str], str, Optional[str]]:
    """
    GitHub Contents API에서 JSON 파일을 안전하게 조회.
    반환: (data, sha, status, error_message)
    status: 'ok' | 'not_found' | 'disabled' | 'error'
    - 404(최초 파일 미생성)와 네트워크/권한/5xx 오류를 명확히 구분
    - 1MB 초과 파일(content 빈 값/encoding=none) 시 raw/download_url 자동 폴백
    """
    _refresh_github_env()
    if not (GITHUB_TOKEN and GITHUB_REPO):
        return None, None, "disabled", "GitHub 환경변수(GITHUB_TOKEN/GITHUB_REPO) 미설정"
    url = _github_contents_url_for(repo_path)
    headers = dict(_github_headers())
    headers["Cache-Control"] = "no-cache"
    headers["Pragma"] = "no-cache"
    try:
        async with httpx.AsyncClient(timeout=20.0, follow_redirects=True) as client:
            resp = await client.get(url, headers=headers, params={"ref": GITHUB_BRANCH})
            if resp.status_code == 404:
                return None, None, "not_found", "GitHub 파일 없음 (최초 저장 시 생성)"
            if resp.status_code != 200:
                snippet = (resp.text or "").strip().replace("\n", " ")[:180]
                return None, None, "error", f"GitHub GET HTTP {resp.status_code}: {snippet}"

            body = resp.json()
            sha = body.get("sha")
            raw_b64 = body.get("content") or ""
            decoded_text = ""

            if raw_b64.strip():
                try:
                    decoded_text = base64.b64decode(raw_b64).decode("utf-8")
                except Exception as dec_err:
                    return None, sha, "error", f"GitHub Base64 디코딩 실패: {dec_err}"

            if not decoded_text.strip():
                raw_headers = dict(headers)
                raw_headers["Accept"] = "application/vnd.github.raw+json"
                raw_resp = await client.get(url, headers=raw_headers, params={"ref": GITHUB_BRANCH})
                if raw_resp.status_code == 200 and (raw_resp.text or "").strip():
                    decoded_text = raw_resp.text
                else:
                    dl_url = body.get("download_url")
                    if dl_url:
                        dl_headers = {"Cache-Control": "no-cache", "User-Agent": "JCCorp-Dashboard-Sync"}
                        if "api.github.com" in dl_url:
                            dl_headers["Authorization"] = f"Bearer {GITHUB_TOKEN}"
                        dl_resp = await client.get(dl_url, headers=dl_headers)
                        if dl_resp.status_code == 200 and (dl_resp.text or "").strip():
                            decoded_text = dl_resp.text
                        else:
                            return None, sha, "error", f"GitHub 대용량 파일 폴백 실패 (HTTP {dl_resp.status_code})"
                    else:
                        return None, sha, "error", f"GitHub raw 조회 실패 (HTTP {raw_resp.status_code})"

            try:
                parsed = json.loads(decoded_text)
            except Exception as json_err:
                return None, sha, "error", f"GitHub JSON 파싱 실패: {json_err}"

            return parsed, sha, "ok", None
    except Exception as e:
        return None, None, "error", f"GitHub GET 예외: {str(e)}"


async def github_pull_json_file(repo_path: str) -> tuple[Optional[Any], Optional[str]]:
    data, sha, _status, _err = await github_pull_json_file_ex(repo_path)
    return data, sha



def _classify_github_put_404(
    repo: str,
    branch: str,
    clean_path: str,
    sha_used: Optional[str],
    get_status: Optional[int],
    put_resp: httpx.Response,
) -> dict:
    raw_text = (put_resp.text or "").strip()
    gh_req_id = put_resp.headers.get("x-github-request-id", "")
    scopes = put_resp.headers.get("x-oauth-scopes", "")
    accepted_perms = put_resp.headers.get("x-accepted-github-permissions", "")
    lower_msg = raw_text.lower()
    if get_status == 404 and not sha_used:
        reason = "REPO_OR_BRANCH_OR_AUTH_404"
        hint = "GET에서도 404이므로 GITHUB_REPO 오타, GITHUB_BRANCH 미존재, 또는 토큰의 리포 접근/Contents 쓰기 권한 부족 가능성이 큽니다."
    elif sha_used and ("sha" in lower_msg or "does not match" in lower_msg):
        reason = "SHA_MISMATCH_404"
        hint = "전달한 sha가 현재 브랜치/경로와 맞지 않습니다."
    elif "not found" in lower_msg:
        reason = "PUT_TARGET_OR_PERMISSION_404"
        hint = "PUT 시점 404입니다. 브랜치 보호/삭제, Fine-grained PAT 리포 선택 누락, 또는 경로를 확인하세요."
    else:
        reason = "UNKNOWN_404"
        hint = "응답 헤더(x-github-request-id)로 GitHub 측 상세 사유를 대조하세요."
    token_prefix = (GITHUB_TOKEN[:10] + "...") if GITHUB_TOKEN else "EMPTY"
    return {
        "reason": reason,
        "hint": hint,
        "repo": repo,
        "branch": branch,
        "path": clean_path,
        "sha_used": sha_used,
        "get_status": get_status,
        "put_status": put_resp.status_code,
        "gh_request_id": gh_req_id,
        "oauth_scopes": scopes or "(none/fine-grained)",
        "accepted_perms": accepted_perms or "(none)",
        "body": raw_text.replace("\n", " ")[:300],
        "token_prefix": token_prefix,
    }


async def github_push_json_file_ex(
    repo_path: str,
    data_obj: Any,
    commit_message: str,
    known_sha: Optional[str] = None,
    max_retries: int = 3,
    retry_on_conflict: bool = True,
) -> tuple[bool, Optional[str], int, Optional[str]]:
    """
    GitHub Contents API로 JSON 파일을 안전하게 Push.
    반환: (ok, new_sha, status_code, error_message)
    - 409(SHA 충돌) / 422 / 5xx 발생 시 최신 SHA 재조회 후 최대 max_retries회 재시도
    - 대용량(>900KB) JSON은 자동 압축 직렬화로 전송 안정성 확보
    """
    _refresh_github_env()
    if not (GITHUB_TOKEN and GITHUB_REPO):
        return False, None, 0, "GitHub 환경변수(GITHUB_TOKEN/GITHUB_REPO) 미설정"

    payload_str = json.dumps(data_obj, ensure_ascii=False, indent=2)
    if len(payload_str.encode("utf-8")) > 900_000:
        payload_str = json.dumps(data_obj, ensure_ascii=False, separators=(",", ":"))
    encoded_b64 = base64.b64encode(payload_str.encode("utf-8")).decode("ascii")

    url = _github_contents_url_for(repo_path)
    headers = dict(_github_headers())
    headers["Cache-Control"] = "no-cache"
    headers["Pragma"] = "no-cache"

    last_status = 0
    last_error = None
    try:
        async with httpx.AsyncClient(timeout=25.0, follow_redirects=True) as client:
            sha = known_sha
            for attempt in range(max(1, max_retries)):
                if attempt > 0 or sha is None:
                    get_resp = await client.get(url, headers=headers, params={"ref": GITHUB_BRANCH})
                    if get_resp.status_code == 200:
                        sha = get_resp.json().get("sha")
                    elif get_resp.status_code == 404:
                        sha = None
                    else:
                        last_status = get_resp.status_code
                        snippet = (get_resp.text or "").strip().replace("\n", " ")[:180]
                        last_error = f"GitHub SHA 조회 실패 HTTP {get_resp.status_code}: {snippet}"
                        if get_resp.status_code in (500, 502, 503, 504) and attempt + 1 < max_retries:
                            await asyncio.sleep(0.4 * (attempt + 1))
                            continue
                        return False, None, last_status, last_error

                put_body = {
                    "message": commit_message,
                    "content": encoded_b64,
                    "branch": GITHUB_BRANCH,
                }
                if sha:
                    put_body["sha"] = sha

                put_resp = await client.put(url, headers=headers, json=put_body)
                last_status = put_resp.status_code
                if put_resp.status_code in (200, 201):
                    new_sha = None
                    try:
                        body_json = put_resp.json()
                        new_sha = (body_json.get("content") or {}).get("sha")
                    except Exception:
                        pass
                    return True, new_sha, put_resp.status_code, None

                snippet = (put_resp.text or "").strip().replace("\n", " ")[:200]
                last_error = f"GitHub PUT HTTP {put_resp.status_code}: {snippet}"
                retry_codes = (409, 422, 500, 502, 503, 504) if retry_on_conflict else (500, 502, 503, 504)
                if put_resp.status_code in retry_codes and attempt + 1 < max_retries:
                    sha = None
                    await asyncio.sleep(0.4 * (attempt + 1))
                    continue
                return False, None, last_status, last_error
    except Exception as e:
        return False, None, last_status, f"GitHub PUT 예외: {str(e)}"
    return False, None, last_status, last_error or "GitHub PUT 알 수 없는 실패"


async def github_push_json_file(repo_path: str, data_obj: Any, commit_message: str) -> bool:
    ok, _new_sha, _code, _err = await github_push_json_file_ex(repo_path, data_obj, commit_message)
    return ok


# ==================== [모듈 A] 무역 손익 정산기 · MLCC 견적 관리 전용 APIRouter ====================

trade_mlcc_router = APIRouter(prefix="/api", tags=["trade_mlcc"])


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


def _github_contents_url() -> str:
    return _github_contents_url_for(GITHUB_QUOTES_PATH)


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
    cleaned = str(val).replace(",", "").replace("$", "").replace("원", "").replace("엔", "").replace("%", "").strip()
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
            profit_fmt = '#,##0.00" 원"'
        elif s_curr == "JPY":
            if q.get("net_profit_jpy") is not None:
                profit_val = _to_float_safe(q.get("net_profit_jpy"))
            else:
                profit_val = (s_amt - (s_amt * (1.0 - margin_rate / 100.0))) if s_amt else 0.0
            profit_fmt = '#,##0.000" 엔"'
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
        ws.cell(row=r, column=9).number_format = '0.00"%"'
        ws.cell(row=r, column=11).number_format = s_fmt
        ws.cell(row=r, column=12).number_format = "#,##0.00"
        ws.cell(row=r, column=13).number_format = profit_fmt
        ws.cell(row=r, column=14).number_format = '0.00"%"'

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

        ws.cell(row=total_row, column=9, value=f"=AVERAGE(I{start_data_row}:I{end_data_row})").number_format = '0.00"%"'
        ws.cell(row=total_row, column=9).alignment = Alignment(horizontal="right", vertical="center")

        ws.cell(row=total_row, column=12, value=f"=SUM(L{start_data_row}:L{end_data_row})").number_format = "#,##0.00"
        ws.cell(row=total_row, column=12).alignment = Alignment(horizontal="right", vertical="center")

        ws.cell(row=total_row, column=14, value=f"=AVERAGE(N{start_data_row}:N{end_data_row})").number_format = '0.00"%"'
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


class QuotePreviewRequest(BaseModel):
    purchase_currency: str
    purchase_amount: float
    sales_currency: str
    sales_amount: float
    overhead_pct: float
    purchase_rate: Optional[float] = None


class QuoteSyncBulkRequest(BaseModel):
    quotes: List[dict]
    deleted_ids: Optional[List[str]] = []


class QuoteExcelExportRequest(BaseModel):
    quotes: Optional[List[dict]] = None
    mlcc_type: Optional[str] = None


async def fetch_live_fx_pair(ticker: str, naver_code: str, decimals: int, default_val: float, default_prev: float) -> tuple[float, float]:
    price = default_val
    prev_close = default_prev
    fetched = False
    ts_now = int(datetime.now(KST).timestamp())
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
        "Cache-Control": "no-cache",
        "Pragma": "no-cache",
    }
    async with httpx.AsyncClient(headers=headers, timeout=6.0, follow_redirects=True) as client:
        for host in ("query1.finance.yahoo.com", "query2.finance.yahoo.com"):
            if fetched:
                break
            for interval, rng in (("1m", "1d"), ("1d", "5d")):
                try:
                    resp = await client.get(
                        f"https://{host}/v8/finance/chart/{ticker}",
                        params={"interval": interval, "range": rng, "_": str(ts_now)},
                    )
                    if resp.status_code == 200:
                        res_list = (resp.json().get("chart") or {}).get("result") or []
                        if res_list:
                            meta = res_list[0].get("meta") or {}
                            closes = (((res_list[0].get("indicators") or {}).get("quote") or [{}])[0].get("close") or [])
                            valid_closes = [float(c) for c in closes if c is not None and float(c) > 0]
                            live_p = meta.get("regularMarketPrice") or (valid_closes[-1] if valid_closes else None) or meta.get("chartPreviousClose")
                            live_prev = meta.get("previousClose") or meta.get("chartPreviousClose") or (valid_closes[-2] if len(valid_closes) >= 2 else None)
                            if live_p and float(live_p) > 0:
                                price = round(float(live_p), decimals)
                                if live_prev and float(live_prev) > 0:
                                    prev_close = round(float(live_prev), decimals)
                                fetched = True
                                break
                except Exception:
                    continue

        if not fetched and naver_code:
            try:
                n_resp = await client.get(
                    "https://m.stock.naver.com/front-api/marketIndex/productDetail",
                    params={"category": "exchange", "reutersCode": naver_code},
                    headers={
                        "User-Agent": headers["User-Agent"],
                        "Referer": "https://m.stock.naver.com/",
                    },
                )
                if n_resp.status_code == 200:
                    res_obj = (n_resp.json().get("result") or {})
                    raw_p = str(res_obj.get("closePrice") or "").replace(",", "").strip()
                    raw_fluct = str(res_obj.get("fluctuations") or "").replace(",", "").strip()
                    if raw_p:
                        p_val = float(raw_p)
                        if p_val > 0:
                            price = round(p_val, decimals)
                            if raw_fluct:
                                prev_close = round(p_val - float(raw_fluct), decimals)
                            fetched = True
            except Exception:
                pass

    return price, prev_close


async def fetch_historical_fx_series(fetch_start: str, fetch_end: str, client: httpx.AsyncClient) -> dict[str, dict[str, float]]:
    series: dict[str, dict[str, float]] = {}

    try:
        resp = await client.get(
            f"{FRANKFURTER_BASE}/{fetch_start}..{fetch_end}",
            params={"from": "USD", "to": "KRW,JPY"},
        )
        if resp.status_code == 200:
            rates_map = (resp.json().get("rates") or {})
            for d_str, vals in rates_map.items():
                if not isinstance(vals, dict):
                    continue
                usd_krw = vals.get("KRW")
                usd_jpy = vals.get("JPY")
                if usd_krw and float(usd_krw) > 0:
                    u_krw = float(usd_krw)
                    u_jpy = float(usd_jpy) if (usd_jpy and float(usd_jpy) > 0) else None
                    j_krw = (u_krw / u_jpy) if u_jpy else None
                    series[d_str] = {
                        "usd_krw": u_krw,
                        "usd_jpy": u_jpy,
                        "jpy_krw": j_krw,
                        "jpy100_krw": (j_krw * 100.0) if j_krw else None,
                    }
    except Exception as e:
        print(f"Historical Frankfurter USD cross fallback: {e}")

    try:
        dt_start = datetime.strptime(fetch_start, "%Y-%m-%d") - timedelta(days=3)
        dt_end = datetime.strptime(fetch_end, "%Y-%m-%d") + timedelta(days=2)
        p1 = int(dt_start.timestamp())
        p2 = int(dt_end.timestamp())

        async def _fetch_yahoo_daily_map(ticker: str) -> dict[str, float]:
            out: dict[str, float] = {}
            for host in ("query1.finance.yahoo.com", "query2.finance.yahoo.com"):
                try:
                    r = await client.get(
                        f"https://{host}/v8/finance/chart/{ticker}",
                        params={"interval": "1d", "period1": str(p1), "period2": str(p2)},
                        headers=YAHOO_HEADERS,
                    )
                    if r.status_code == 200:
                        res0 = ((r.json().get("chart") or {}).get("result") or [None])[0]
                        if res0:
                            ts_list = res0.get("timestamp") or []
                            closes = (((res0.get("indicators") or {}).get("quote") or [{}])[0].get("close") or [])
                            for ts, c in zip(ts_list, closes):
                                if c is not None and float(c) > 0:
                                    d_k = datetime.fromtimestamp(ts, tz=KST).strftime("%Y-%m-%d")
                                    out[d_k] = float(c)
                        if out:
                            return out
                except Exception:
                    continue
            return out

        krw_map, jpy_map = await asyncio.gather(
            _fetch_yahoo_daily_map("KRW=X"),
            _fetch_yahoo_daily_map("USDJPY=X"),
        )
        all_days = sorted(set(krw_map.keys()) | set(jpy_map.keys()))
        for d_str in all_days:
            if d_str not in series:
                u_krw = krw_map.get(d_str)
                u_jpy = jpy_map.get(d_str)
                if u_krw and u_krw > 0:
                    j_krw = (u_krw / u_jpy) if (u_jpy and u_jpy > 0) else None
                    series[d_str] = {
                        "usd_krw": u_krw,
                        "usd_jpy": u_jpy,
                        "jpy_krw": j_krw,
                        "jpy100_krw": (j_krw * 100.0) if j_krw else None,
                    }
    except Exception as e:
        print(f"Historical Yahoo FX series fallback: {e}")

    return series


async def fetch_realtime_usd_jpy() -> dict:
    price, prev_close = await fetch_live_fx_pair(
        "USDJPY=X", "FX_USDJPY", 3, DEFAULT_USD_JPY, DEFAULT_PREV_USD_JPY
    )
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
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
        "Cache-Control": "no-cache",
    }
    oil_result = {
        "date": ref_date_str,
        "wti": {"close": "78.29", "change_val": "0.00", "change_rate": "0.00%", "is_up": False, "is_down": False},
        "brent": {"close": "85.43", "change_val": "0.00", "change_rate": "0.00%", "is_up": False, "is_down": False},
    }
    ts_now = int(datetime.now(KST).timestamp())
    targets = (
        ("wti", "CL=F", "OIL_CL"),
        ("brent", "BZ=F", "OIL_BRT"),
    )
    try:
        async with httpx.AsyncClient(headers=headers, timeout=6.0, follow_redirects=True) as client:
            for key, ticker, naver_code in targets:
                fetched = False
                for host in ("query1.finance.yahoo.com", "query2.finance.yahoo.com"):
                    if fetched:
                        break
                    for interval, rng in (("1m", "1d"), ("1d", "5d")):
                        try:
                            resp = await client.get(
                                f"https://{host}/v8/finance/chart/{ticker}",
                                params={"interval": interval, "range": rng, "_": str(ts_now)},
                            )
                            if resp.status_code == 200:
                                res_list = (resp.json().get("chart") or {}).get("result") or []
                                if res_list:
                                    meta = res_list[0].get("meta") or {}
                                    closes = (((res_list[0].get("indicators") or {}).get("quote") or [{}])[0].get("close") or [])
                                    valid_closes = [float(c) for c in closes if c is not None and float(c) > 0]
                                    price = meta.get("regularMarketPrice") or (valid_closes[-1] if valid_closes else None) or meta.get("chartPreviousClose")
                                    prev_close = meta.get("previousClose") or meta.get("chartPreviousClose") or (valid_closes[-2] if len(valid_closes) >= 2 else None)
                                    if price and prev_close and float(price) > 0:
                                        p_val, prev_val = float(price), float(prev_close)
                                        diff = p_val - prev_val
                                        rate = (diff / prev_val) * 100.0 if prev_val else 0.0
                                        sign = "+" if diff > 0 else ""
                                        oil_result[key] = {
                                            "close": fmt_num(p_val, 2),
                                            "change_val": f"{sign}{fmt_num(diff, 2)}",
                                            "change_rate": f"{sign}{fmt_num(rate, 2)}%",
                                            "is_up": diff > 0,
                                            "is_down": diff < 0,
                                        }
                                        fetched = True
                                        break
                        except Exception:
                            continue

                if not fetched and naver_code:
                    try:
                        n_resp = await client.get(
                            "https://m.stock.naver.com/front-api/marketIndex/productDetail",
                            params={"category": "energy", "reutersCode": naver_code},
                            headers={"User-Agent": headers["User-Agent"], "Referer": "https://m.stock.naver.com/"},
                        )
                        if n_resp.status_code == 200:
                            res_obj = (n_resp.json().get("result") or {})
                            raw_p = str(res_obj.get("closePrice") or "").replace(",", "").strip()
                            raw_fluct = str(res_obj.get("fluctuations") or "").replace(",", "").strip()
                            raw_ratio = str(res_obj.get("fluctuationsRatio") or "").replace(",", "").replace("%", "").strip()
                            if raw_p and float(raw_p) > 0:
                                p_val = float(raw_p)
                                diff = float(raw_fluct) if raw_fluct else 0.0
                                rate = float(raw_ratio) if raw_ratio else ((diff / (p_val - diff) * 100.0) if (p_val - diff) else 0.0)
                                sign = "+" if diff > 0 else ""
                                oil_result[key] = {
                                    "close": fmt_num(p_val, 2),
                                    "change_val": f"{sign}{fmt_num(diff, 2)}",
                                    "change_rate": f"{sign}{fmt_num(rate, 2)}%",
                                    "is_up": diff > 0,
                                    "is_down": diff < 0,
                                }
                    except Exception:
                        pass
    except Exception as e:
        print(f"Oil price fetch error: {e}")
    return oil_result


async def get_current_rate_dict() -> dict:
    usd_krw_task = fetch_live_fx_pair("KRW=X", "FX_USDKRW", 2, 1325.31, 1324.97)
    usd_jpy_task = fetch_realtime_usd_jpy()
    (live_usd_krw, _), usd_jpy_info = await asyncio.gather(usd_krw_task, usd_jpy_task)
    live_usd_jpy = float(str(usd_jpy_info["rate"]).replace(",", "")) or DEFAULT_USD_JPY
    jpy_krw = (live_usd_krw / live_usd_jpy) if live_usd_jpy else 8.21
    return {
        "USD_KRW": live_usd_krw,
        "USD_JPY": live_usd_jpy,
        "JPY_KRW": jpy_krw,
        "JPY100_KRW": jpy_krw * 100.0,
    }


async def get_month_end_rate(target_date_str: str, from_curr: str, to_curr: str) -> float:
    try:
        dt = datetime.strptime(target_date_str, "%Y-%m-%d").date()
    except ValueError:
        raise HTTPException(status_code=400, detail="올바른 날짜 형식이 아닙니다 (YYYY-MM-DD).")

    today = datetime.now(KST).date()
    query_date = dt if dt <= today else today
    start_search = query_date - timedelta(days=12)

    async with httpx.AsyncClient(timeout=15.0, follow_redirects=True) as client:
        fx_series = await fetch_historical_fx_series(start_search.isoformat(), query_date.isoformat(), client)
        if not fx_series:
            raise HTTPException(status_code=502, detail="외환시장 기준가 정보를 가져오지 못했습니다.")
        avail = sorted([d for d in fx_series.keys() if d <= query_date.isoformat()])
        last_date = avail[-1] if avail else sorted(fx_series.keys())[-1]
        entry = fx_series[last_date]
        if from_curr == "KRW" and to_curr == "USD":
            usd_krw = entry.get("usd_krw")
            if not usd_krw:
                raise HTTPException(status_code=502, detail="USD 환율 정보를 가져올 수 없습니다.")
            return 1.0 / usd_krw
        if from_curr == "KRW" and to_curr == "JPY":
            jpy_krw = entry.get("jpy_krw")
            if not jpy_krw:
                raise HTTPException(status_code=502, detail="JPY 환율 정보를 가져올 수 없습니다.")
            return 1.0 / jpy_krw
        raise HTTPException(status_code=400, detail=f"지원하지 않는 통화쌍입니다: {from_curr}->{to_curr}")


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

    jpy_per_krw_unit = (jpy100_krw / 100.0) if jpy100_krw else (usd_krw / market_usd_jpy if market_usd_jpy else 9.0)

    if s_curr == "USD":
        sales_usd = sales_amt
        sales_krw = sales_amt * usd_krw
    elif s_curr == "JPY":
        sales_krw = sales_amt * jpy_per_krw_unit
        sales_usd = sales_krw / usd_krw if usd_krw else 0.0
    else:
        sales_krw = sales_amt
        sales_usd = sales_amt / usd_krw if usd_krw else 0.0

    overhead_krw = purchase_krw * (overhead_pct / 100.0)
    total_cost_krw = purchase_krw + overhead_krw

    overhead_usd = purchase_usd * (overhead_pct / 100.0)
    total_cost_usd = purchase_usd + overhead_usd

    total_cost_jpy = (total_cost_krw / jpy_per_krw_unit) if jpy_per_krw_unit else 0.0
    net_profit_jpy_val = (sales_amt - total_cost_jpy) if s_curr == "JPY" else ((sales_krw - total_cost_krw) / jpy_per_krw_unit if jpy_per_krw_unit else 0.0)

    if s_curr == "KRW":
        net_profit_main = sales_krw - total_cost_krw
        margin_rate = (net_profit_main / sales_krw * 100.0) if sales_krw > 0 else 0.0
        calc_basis = "원화(KRW) 기준"
    elif s_curr == "JPY":
        net_profit_main = net_profit_jpy_val
        margin_rate = (net_profit_main / sales_amt * 100.0) if sales_amt > 0 else 0.0
        calc_basis = "엔화(JPY) 매출 기준"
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
        "net_profit_jpy": fmt_num(net_profit_jpy_val, 3),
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


@trade_mlcc_router.get("/sync/status")
async def get_sync_status():
    return {
        "status": "ok",
        "github_sync": GITHUB_SYNC_STATE,
    }


@trade_mlcc_router.post("/sync/pull")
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


@trade_mlcc_router.post("/sync/push")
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


@trade_mlcc_router.get("/quotes/mlcc-types")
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


@trade_mlcc_router.get("/quotes")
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


@trade_mlcc_router.get("/quotes/export-excel")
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


@trade_mlcc_router.post("/quotes/export-excel")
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


@trade_mlcc_router.post("/quotes/preview")
async def preview_quote(req: QuotePreviewRequest):
    metrics = await calculate_quote_metrics(
        req.purchase_currency, req.purchase_amount,
        req.sales_currency, req.sales_amount,
        req.overhead_pct,
        req.purchase_rate,
    )
    return {"status": "success", "metrics": metrics}


@trade_mlcc_router.post("/quotes")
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
        "net_profit_jpy": metrics["net_profit_jpy"],
        "margin_rate": metrics["margin_rate"],
        "calc_basis": metrics["calc_basis"],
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


@trade_mlcc_router.put("/quotes/{quote_id}")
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
        "net_profit_jpy": metrics["net_profit_jpy"],
        "margin_rate": metrics["margin_rate"],
        "calc_basis": metrics["calc_basis"],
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


@trade_mlcc_router.delete("/quotes/{quote_id}")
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


@trade_mlcc_router.get("/rates")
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

    if target_end_date > today:
        target_end_date = today

    b_days = get_previous_business_days(target_end_date, count=3)
    d1_date = b_days[0]
    d2_date = b_days[1]
    d3_date = b_days[2]

    s_date = d2_date.isoformat()
    e_date = d1_date.isoformat()

    fetch_start = (d3_date - timedelta(days=10)).isoformat()
    fetch_end = target_end_date.isoformat()

    async with httpx.AsyncClient(timeout=15.0, follow_redirects=True) as client:
        fx_series = await fetch_historical_fx_series(fetch_start, fetch_end, client)

    if not fx_series:
        raise HTTPException(status_code=502, detail="환율 데이터를 불러오지 못했습니다.")

    target_iso = target_end_date.isoformat()
    all_avail_dates = sorted([d for d in fx_series.keys() if d <= target_iso], reverse=True)
    prior_dates = sorted([d for d in fx_series.keys() if d < target_iso], reverse=True)

    if end_date:
        d1_match = target_iso if target_iso in fx_series else (all_avail_dates[0] if all_avail_dates else None)
        d2_match = next((d for d in all_avail_dates if d < (d1_match or target_iso)), None)
    else:
        target_d1_str = d1_date.isoformat()
        target_d2_str = d2_date.isoformat()
        d1_match = target_d1_str if target_d1_str in fx_series else (prior_dates[0] if prior_dates else None)
        d2_match = (
            target_d2_str
            if (target_d2_str in fx_series and target_d2_str != d1_match)
            else next((d for d in prior_dates if d != d1_match), None)
        )

    d1_entry = fx_series.get(d1_match) if d1_match else None
    d2_entry = fx_series.get(d2_match) if d2_match else None

    d1_usd_krw = d1_entry.get("usd_krw") if d1_entry else None
    d2_usd_krw = d2_entry.get("usd_krw") if d2_entry else None

    usd_summary = None
    if d1_usd_krw is not None:
        ref_prev_krw = d2_usd_krw if d2_usd_krw is not None else d1_usd_krw
        change_val = d1_usd_krw - ref_prev_krw
        change_rate = (change_val / ref_prev_krw) * 100.0 if ref_prev_krw else 0.0
        sign = "+" if change_val > 0 else ""
        usd_summary = {
            "today_date": target_iso,
            "d1_date": d1_match,
            "d2_date": d2_match or d1_match,
            "d1_rate": fmt_num(d1_usd_krw, 2),
            "d2_rate": fmt_num(ref_prev_krw, 2),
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
        if not d or d not in fx_series:
            continue

        day_data = fx_series[d]
        row = {"gubun": gubun, "date": d, "rate_type": RATE_LABEL}

        usd_krw = day_data.get("usd_krw")
        jpy_krw = day_data.get("jpy_krw")
        jpy100_krw = day_data.get("jpy100_krw")
        usd_jpy = day_data.get("usd_jpy")

        row["usd_krw"] = fmt_num(usd_krw, 2)
        row["jpy_krw"] = fmt_num(jpy_krw, 4)
        row["jpy100_krw"] = fmt_num(jpy100_krw, 2)
        row["usd_jpy"] = fmt_num(usd_jpy, 3) if usd_jpy else usd_jpy_summary["rate"]

        rows.append(row)

    if not end_date:
        live_usd_krw, live_prev_usd_krw = await fetch_live_fx_pair(
            "KRW=X", "FX_USDKRW", 2,
            float(str(usd_summary["d1_rate"]).replace(",", "")) if usd_summary else 1312.32,
            float(str(usd_summary["d2_rate"]).replace(",", "")) if usd_summary else 1319.85,
        )
        if live_usd_krw > 0:
            krw_diff = round(live_usd_krw - live_prev_usd_krw, 2)
            krw_pct = (krw_diff / live_prev_usd_krw * 100.0) if live_prev_usd_krw else 0.0
            krw_sign = "+" if krw_diff > 0 else ""
            if usd_summary is None:
                usd_summary = {
                    "today_date": target_iso,
                    "d1_date": d1_match or target_iso,
                    "d2_date": d2_match or target_iso,
                }
            usd_summary.update({
                "today_date": today.isoformat(),
                "d1_rate": fmt_num(live_usd_krw, 2),
                "d2_rate": fmt_num(live_prev_usd_krw, 2),
                "change_val": f"{krw_sign}{fmt_num(krw_diff, 2)}",
                "change_rate": f"{krw_sign}{fmt_num(krw_pct, 2)}%",
                "is_up": krw_diff > 0,
                "is_down": krw_diff < 0,
            })

    return {
        "base": base_currency,
        "rate_type": RATE_LABEL,
        "reference_date": today.isoformat() if not end_date else target_iso,
        "matched_date": d1_match,
        "updated_at": datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S"),
        "start_date": s_date,
        "end_date": e_date,
        "count": len(rows),
        "usd_summary": usd_summary,
        "usd_jpy_summary": usd_jpy_summary,
        "usd_jpy_rate": usd_jpy_summary["rate"],
        "oil_summary": oil_summary,
        "rows": rows,
    }


@trade_mlcc_router.post("/calculate-trade")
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


# ==================== [모듈 B] 추세추종 완전 독립 APIRouter 모듈 ====================

stock_router = APIRouter(prefix="/api/stocks", tags=["stocks"])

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


class WatchlistAddRequest(BaseModel):
    query: str
    sector: Optional[str] = "지정종목"


class WatchlistSyncRequest(BaseModel):
    watchlist: List[dict]


class TrendFeedbackRequest(BaseModel):
    symbol: str
    name: Optional[str] = ""
    sector: Optional[str] = ""
    regime: Optional[str] = ""
    lookback_weeks: int = 52
    upper_mult: float = 1.0
    lower_mult: float = 1.0
    slope_bias: float = 0.0
    anchor_shift_pct: float = 0.0
    note: Optional[str] = ""
    custom_lines: Optional[dict] = None


class TrendLearningImportRequest(BaseModel):
    model: dict
    push_github: bool = True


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
                    "custom": bool(s.get("custom", True)),
                }
    return list(dedup.values())

def _is_default_watchlist(items: Optional[List[dict]]) -> bool:
    if not isinstance(items, list) or len(items) != len(DEFAULT_FOCUS10_LIST):
        return False
    norm = _normalize_watchlist_items(items)
    if len(norm) != len(DEFAULT_FOCUS10_LIST):
        return False
    return [x["symbol"] for x in norm] == [x["symbol"] for x in DEFAULT_FOCUS10_LIST]


def has_saved_stock_watchlist_file() -> bool:
    for path in (STOCK_WATCHLIST_FILE, BACKUP_STOCK_WATCHLIST_FILE, TMP_STOCK_WATCHLIST_FILE):
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    if isinstance(data, list) and data:
                        return True
            except Exception:
                pass
    return False


def load_stock_watchlist() -> List[dict]:
    items = []
    for path in (STOCK_WATCHLIST_FILE, BACKUP_STOCK_WATCHLIST_FILE, TMP_STOCK_WATCHLIST_FILE):
        if os.path.exists(path):
            try:
                with open(path, "r", encoding="utf-8") as f:
                    data = json.load(f)
                    if isinstance(data, list) and data:
                        items = data
                        break
            except Exception:
                pass

    if not items:
        items = [dict(x) for x in DEFAULT_FOCUS10_LIST]

    return _normalize_watchlist_items(items)


def save_stock_watchlist(watchlist: List[dict]) -> None:
    trimmed = _normalize_watchlist_items(watchlist)
    if not trimmed:
        return
    payload = json.dumps(trimmed, ensure_ascii=False, indent=2)
    for target in {STOCK_WATCHLIST_FILE, BACKUP_STOCK_WATCHLIST_FILE, TMP_STOCK_WATCHLIST_FILE}:
        try:
            parent = os.path.dirname(target)
            if parent:
                os.makedirs(parent, exist_ok=True)
            tmp_path = f"{target}.tmp.{os.getpid()}"
            with open(tmp_path, "w", encoding="utf-8") as f:
                f.write(payload)
                f.flush()
                os.fsync(f.fileno())
            os.replace(tmp_path, target)
        except Exception as e:
            print(f"Stock watchlist save warning ({target}): {e}")


def _read_single_learning_file(path: str) -> Optional[dict]:
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    return data
        except Exception:
            pass
    return None


def _recompute_learning_corpus_aggregates(model: dict) -> dict:
    history = model.get("history") or []
    symbols_map = model.get("symbols") or {}
    g = model.setdefault("global_params", dict(DEFAULT_LEARNING_MODEL["global_params"]))

    if not history and not symbols_map:
        model["regime_profiles"] = {}
        model["sector_profiles"] = {}
        return model

    seen_keys = set()
    dedup_history = []
    for h in history:
        if not isinstance(h, dict) or not h.get("symbol"):
            continue
        k = (
            str(h.get("timestamp") or ""),
            str(h.get("symbol") or "").upper(),
            round(float(h.get("upper_mult", 1.0)), 4),
            round(float(h.get("lower_mult", 1.0)), 4),
            round(float(h.get("slope_bias", 0.0)), 4),
            int(h.get("lookback_weeks", 52)),
        )
        if k not in seen_keys:
            seen_keys.add(k)
            dedup_history.append(h)

    dedup_history.sort(key=lambda x: str(x.get("timestamp") or ""))
    model["history"] = dedup_history

    if dedup_history:
        total_w = 0.0
        sum_lb = 0.0
        sum_um = 0.0
        sum_lm = 0.0
        sum_sb = 0.0
        sum_as = 0.0
        n_h = len(dedup_history)
        for idx, h in enumerate(dedup_history):
            w = 0.5 + (idx / max(1, n_h - 1)) if n_h > 1 else 1.0
            total_w += w
            sum_lb += float(h.get("lookback_weeks", 52)) * w
            sum_um += float(h.get("upper_mult", 1.0)) * w
            sum_lm += float(h.get("lower_mult", 1.0)) * w
            sum_sb += float(h.get("slope_bias", 0.0)) * w
            sum_as += float(h.get("anchor_shift_pct", 0.0)) * w

        g["lookback_weeks"] = int(round(sum_lb / total_w))
        g["upper_mult"] = round(sum_um / total_w, 4)
        g["lower_mult"] = round(sum_lm / total_w, 4)
        g["slope_bias"] = round(sum_sb / total_w, 4)
        g["anchor_shift_pct"] = round(sum_as / total_w, 3)
        g["feedback_count"] = max(int(g.get("feedback_count") or 0), n_h)
        g["updated_at"] = dedup_history[-1].get("timestamp") or g.get("updated_at")

    regime_buckets: Dict[str, List[dict]] = {}
    sector_buckets: Dict[str, List[dict]] = {}
    wl_sector_map = {x["symbol"]: x.get("sector", "지정종목") for x in load_stock_watchlist()}

    for h in dedup_history:
        reg = str(h.get("regime") or "").strip()
        if not reg:
            sb_val = float(h.get("slope_bias", 0.0))
            reg = "uptrend" if sb_val > 0.05 else ("downtrend" if sb_val < -0.05 else "sideways")
        regime_buckets.setdefault(reg, []).append(h)

        sym_u = str(h.get("symbol") or "").upper()
        sec = str(h.get("sector") or wl_sector_map.get(sym_u) or "").strip()
        if sec and sec != "지정종목":
            sector_buckets.setdefault(sec, []).append(h)

    regime_profiles = {}
    for reg_key, items in regime_buckets.items():
        cnt = len(items)
        regime_profiles[reg_key] = {
            "count": cnt,
            "lookback_weeks": int(round(sum(float(x.get("lookback_weeks", 52)) for x in items) / cnt)),
            "upper_mult": round(sum(float(x.get("upper_mult", 1.0)) for x in items) / cnt, 4),
            "lower_mult": round(sum(float(x.get("lower_mult", 1.0)) for x in items) / cnt, 4),
            "slope_bias": round(sum(float(x.get("slope_bias", 0.0)) for x in items) / cnt, 4),
            "anchor_shift_pct": round(sum(float(x.get("anchor_shift_pct", 0.0)) for x in items) / cnt, 3),
        }
    model["regime_profiles"] = regime_profiles

    sector_profiles = {}
    for sec_key, items in sector_buckets.items():
        cnt = len(items)
        sector_profiles[sec_key] = {
            "count": cnt,
            "lookback_weeks": int(round(sum(float(x.get("lookback_weeks", 52)) for x in items) / cnt)),
            "upper_mult": round(sum(float(x.get("upper_mult", 1.0)) for x in items) / cnt, 4),
            "lower_mult": round(sum(float(x.get("lower_mult", 1.0)) for x in items) / cnt, 4),
            "slope_bias": round(sum(float(x.get("slope_bias", 0.0)) for x in items) / cnt, 4),
            "anchor_shift_pct": round(sum(float(x.get("anchor_shift_pct", 0.0)) for x in items) / cnt, 3),
        }
    model["sector_profiles"] = sector_profiles

    return model


def has_saved_learning_data(model: Optional[dict]) -> bool:
    if not isinstance(model, dict):
        return False
    if isinstance(model.get("history"), list) and len(model["history"]) > 0:
        return True
    if isinstance(model.get("symbols"), dict) and len(model["symbols"]) > 0:
        return True
    b_mem = model.get("breakout_indicator_memory")
    if isinstance(b_mem, dict) and isinstance(b_mem.get("samples"), list) and len(b_mem["samples"]) > 0:
        return True
    gp = model.get("global_params")
    if isinstance(gp, dict):
        if int(gp.get("feedback_count") or 0) > 0:
            return True
        if gp.get("updated_at"):
            return True
    return False


def _learning_corpus_fingerprint(model: Optional[dict]) -> tuple[int, int, int, int]:
    if not isinstance(model, dict):
        return (0, 0, 0, 0)
    hist_cnt = len(model.get("history") or [])
    sym_cnt = len(model.get("symbols") or {})
    b_mem = model.get("breakout_indicator_memory") or {}
    samp_cnt = len(b_mem.get("samples") or [])
    gp = model.get("global_params") or {}
    fb_cnt = max(int(gp.get("feedback_count") or 0), hist_cnt)
    return (hist_cnt, sym_cnt, samp_cnt, fb_cnt)


def _learning_is_strictly_richer(candidate: Optional[dict], reference: Optional[dict]) -> bool:
    c_fp = _learning_corpus_fingerprint(candidate)
    r_fp = _learning_corpus_fingerprint(reference)
    return any(c > r for c, r in zip(c_fp, r_fp))


def merge_learning_models(local_model: Optional[dict], remote_model: Optional[dict]) -> dict:
    base = json.loads(json.dumps(DEFAULT_LEARNING_MODEL))
    for src in (local_model, remote_model):
        if not isinstance(src, dict):
            continue
        if isinstance(src.get("global_params"), dict):
            src_gp = src["global_params"]
            base_gp = base["global_params"]
            prev_fb = int(base_gp.get("feedback_count") or 0)
            curr_fb = int(src_gp.get("feedback_count") or 0)
            prev_upd = str(base_gp.get("updated_at") or "")
            curr_upd = str(src_gp.get("updated_at") or "")
            src_meaningful = has_saved_learning_data(src)
            base_meaningful = bool(prev_fb > 0 or prev_upd or base.get("history") or base.get("symbols"))
            if src_meaningful or not base_meaningful:
                if (curr_fb > prev_fb) or (curr_fb == prev_fb and curr_upd >= prev_upd) or (not base_meaningful):
                    for k, v in src_gp.items():
                        if k in ("feedback_count", "updated_at"):
                            continue
                        if v is not None:
                            base_gp[k] = v
                base_gp["feedback_count"] = max(prev_fb, curr_fb)
                if curr_upd and curr_upd >= prev_upd:
                    base_gp["updated_at"] = curr_upd
        if isinstance(src.get("symbols"), dict):
            for sym, entry in src["symbols"].items():
                if not isinstance(entry, dict):
                    continue
                prev = base["symbols"].get(sym)
                if not prev:
                    base["symbols"][sym] = dict(entry)
                else:
                    prev_cnt = int(prev.get("feedback_count") or 0)
                    curr_cnt = int(entry.get("feedback_count") or 0)
                    prev_ts = str(prev.get("updated_at") or "")
                    curr_ts = str(entry.get("updated_at") or "")
                    if curr_cnt > prev_cnt or (curr_cnt == prev_cnt and curr_ts >= prev_ts):
                        merged_entry = dict(prev)
                        merged_entry.update(entry)
                        merged_entry["feedback_count"] = max(prev_cnt, curr_cnt)
                        base["symbols"][sym] = merged_entry
        if isinstance(src.get("history"), list):
            base["history"].extend(src["history"])
        if isinstance(src.get("breakout_indicator_memory"), dict):
            s_mem = src["breakout_indicator_memory"]
            b_mem = base.setdefault("breakout_indicator_memory", {"samples": [], "prototype": {}, "sample_count": 0, "updated_at": None})
            existing_keys = {
                (x.get("dedup_key") or f"{x.get('symbol','')}_{x.get('timestamp','')}_{x.get('source','')}")
                for x in (b_mem.get("samples") or [])
                if isinstance(x, dict)
            }
            for smp in (s_mem.get("samples") or []):
                if not isinstance(smp, dict):
                    continue
                s_key = smp.get("dedup_key") or f"{smp.get('symbol','')}_{smp.get('timestamp','')}_{smp.get('source','')}"
                if s_key not in existing_keys:
                    b_mem.setdefault("samples", []).append(smp)
                    existing_keys.add(s_key)
            all_samples = b_mem.get("samples") or []
            if all_samples:
                proto_keys = ["vol_ratio_5", "vol_surge_ratio", "stoch_k", "stoch_d", "stoch_spread", "obv_slope_5_pct", "obv_zscore_20"]
                recalc_proto = {}
                for pk in proto_keys:
                    vals = [
                        float(s.get("vector", {}).get(pk, 0.0))
                        for s in all_samples
                        if isinstance(s.get("vector"), dict) and pk in s.get("vector", {})
                    ]
                    if vals:
                        recalc_proto[pk] = round(sum(vals) / len(vals), 3)
                if recalc_proto:
                    b_mem["prototype"] = recalc_proto
            elif isinstance(s_mem.get("prototype"), dict) and s_mem["prototype"]:
                b_mem["prototype"] = dict(s_mem["prototype"])
            b_mem["samples"] = all_samples
            b_mem["sample_count"] = len(all_samples)
            if s_mem.get("updated_at"):
                b_mem["updated_at"] = max(str(b_mem.get("updated_at") or ""), str(s_mem["updated_at"]))

    return _recompute_learning_corpus_aggregates(base)


def load_stock_learning() -> dict:
    primary = _read_single_learning_file(STOCK_LEARNING_FILE)
    backup = _read_single_learning_file(BACKUP_STOCK_LEARNING_FILE)
    tmp_bak = _read_single_learning_file(TMP_STOCK_LEARNING_FILE)
    merged = merge_learning_models(tmp_bak, backup)
    return merge_learning_models(merged, primary)


def save_stock_learning(model: dict) -> dict:
    normalized = _recompute_learning_corpus_aggregates(model)
    payload = json.dumps(normalized, ensure_ascii=False, indent=2)
    for target in {STOCK_LEARNING_FILE, BACKUP_STOCK_LEARNING_FILE, TMP_STOCK_LEARNING_FILE}:
        try:
            parent = os.path.dirname(target)
            if parent:
                os.makedirs(parent, exist_ok=True)
            tmp_path = f"{target}.tmp.{os.getpid()}"
            with open(tmp_path, "w", encoding="utf-8") as f:
                f.write(payload)
            os.replace(tmp_path, target)
        except Exception as e:
            print(f"Stock learning save warning ({target}): {e}")
    return normalized


def build_learning_corpus_summary(model: dict) -> dict:
    g = model.get("global_params") or {}
    symbols = model.get("symbols") or {}
    history = model.get("history") or []
    regime_profiles = model.get("regime_profiles") or {}
    sector_profiles = model.get("sector_profiles") or {}

    learned_symbols_list = sorted(
        [
            {
                "symbol": sym,
                "name": entry.get("name") or sym,
                "sector": entry.get("sector") or "지정종목",
                "lookback_weeks": int(entry.get("lookback_weeks", 52)),
                "upper_mult": round(float(entry.get("upper_mult", 1.0)), 3),
                "lower_mult": round(float(entry.get("lower_mult", 1.0)), 3),
                "slope_bias": round(float(entry.get("slope_bias", 0.0)), 3),
                "anchor_shift_pct": round(float(entry.get("anchor_shift_pct", 0.0)), 2),
                "feedback_count": int(entry.get("feedback_count", 0)),
                "updated_at": entry.get("updated_at") or "",
            }
            for sym, entry in symbols.items()
            if isinstance(entry, dict)
        ],
        key=lambda x: (x["feedback_count"], x["updated_at"]),
        reverse=True,
    )

    b_mem = model.get("breakout_indicator_memory") or {}
    breakout_sample_count = int(b_mem.get("sample_count") or len(b_mem.get("samples") or []))
    total_records = len(history)
    global_feedback_count = max(int(g.get("feedback_count") or 0), total_records)

    return {
        "total_records": total_records,
        "global_feedback_count": global_feedback_count,
        "learned_symbol_count": len(learned_symbols_list),
        "breakout_sample_count": breakout_sample_count,
        "has_data": has_saved_learning_data(model),
        "unlimited_history": True,
        "global_params": g,
        "regime_profiles": regime_profiles,
        "sector_profiles": sector_profiles,
        "learned_symbols": learned_symbols_list,
        "recent_history": history[-30:][::-1],
        "breakout_indicator_memory": b_mem,
        "github_sync": dict(STOCK_LEARNING_SYNC_STATE),
    }


async def _pull_and_merge_learning_locked(
    local_extra_model: Optional[dict] = None,
    force_pull: bool = True,
) -> tuple[dict, str, str, Optional[str], Optional[dict]]:
    now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
    local_model = load_stock_learning()
    if isinstance(local_extra_model, dict):
        local_model = merge_learning_models(local_model, local_extra_model)

    if not force_pull:
        src = "local" if has_saved_learning_data(local_model) else "default"
        return local_model, src, "skipped", STOCK_LEARNING_SYNC_STATE.get("last_sha"), None

    if not STOCK_LEARNING_SYNC_STATE["enabled"]:
        STOCK_LEARNING_SYNC_STATE.update({
            "pull_status": "disabled",
            "last_source": "local" if has_saved_learning_data(local_model) else "default",
        })
        src = "local" if has_saved_learning_data(local_model) else "default"
        return local_model, src, "disabled", None, None

    remote_learn, remote_sha, pull_status, pull_err = await github_pull_json_file_ex(GITHUB_STOCK_LEARNING_PATH)
    if pull_status == "ok" and isinstance(remote_learn, dict):
        merged = merge_learning_models(local_model, remote_learn)
        remote_has = has_saved_learning_data(remote_learn)
        merged_has = has_saved_learning_data(merged)
        if merged_has:
            merged = save_stock_learning(merged)
        source = "github" if remote_has else ("local" if merged_has else "default")
        STOCK_LEARNING_SYNC_STATE.update({
            "last_pull_at": now_str,
            "last_pull_ok": True,
            "pull_status": "ok",
            "last_sha": remote_sha,
            "last_source": source,
            "last_error": None,
        })
        return merged, source, "ok", remote_sha, remote_learn

    if pull_status == "ok" and not isinstance(remote_learn, dict):
        pull_status = "error"
        pull_err = "GitHub 학습자료 JSON 형식이 올바르지 않습니다(객체 아님)."

    if pull_status == "not_found":
        local_has = has_saved_learning_data(local_model)
        if local_has:
            local_model = save_stock_learning(local_model)
        source = "local" if local_has else "default"
        STOCK_LEARNING_SYNC_STATE.update({
            "last_pull_at": now_str,
            "last_pull_ok": True,
            "pull_status": "not_found",
            "last_sha": None,
            "last_source": source,
            "last_error": pull_err,
        })
        return local_model, source, "not_found", None, None

    local_has = has_saved_learning_data(local_model)
    source = "local" if local_has else "default"
    STOCK_LEARNING_SYNC_STATE.update({
        "last_pull_at": now_str,
        "last_pull_ok": False,
        "pull_status": "error",
        "last_source": source,
        "last_error": pull_err or "GitHub 학습자료 원격 조회 실패",
    })
    return local_model, source, "error", None, None


async def _push_merged_learning_with_conflict_retry(
    model_to_push: dict,
    commit_message: str,
    known_sha: Optional[str] = None,
    max_rounds: int = 3,
) -> tuple[bool, dict, str, Optional[str]]:
    if not STOCK_LEARNING_SYNC_STATE["enabled"]:
        STOCK_LEARNING_SYNC_STATE["pending_push"] = True
        return False, model_to_push, "disabled", "GitHub 환경변수 미설정"

    if not has_saved_learning_data(model_to_push):
        return False, model_to_push, "skipped_empty", "빈 기본 모델은 GitHub에 덮어쓰지 않습니다"

    current_model = save_stock_learning(model_to_push)
    sha = known_sha
    last_err = None
    for round_idx in range(max(1, max_rounds)):
        now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
        ok, new_sha, status_code, err = await github_push_json_file_ex(
            GITHUB_STOCK_LEARNING_PATH,
            current_model,
            commit_message,
            known_sha=sha,
            max_retries=2,
            retry_on_conflict=False,
        )
        if ok:
            STOCK_LEARNING_SYNC_STATE.update({
                "last_push_at": now_str,
                "last_push_ok": True,
                "last_sha": new_sha or sha,
                "last_source": "github",
                "pending_push": False,
                "last_error": None,
            })
            return True, current_model, "ok", None

        last_err = err
        if status_code in (409, 422) and round_idx + 1 < max_rounds:
            rem, rem_sha, p_status, _p_err = await github_pull_json_file_ex(GITHUB_STOCK_LEARNING_PATH)
            if p_status == "ok" and isinstance(rem, dict):
                current_model = save_stock_learning(merge_learning_models(current_model, rem))
                sha = rem_sha
                continue
            elif p_status == "not_found":
                sha = None
                continue
        break

    now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
    STOCK_LEARNING_SYNC_STATE.update({
        "last_push_at": now_str,
        "last_push_ok": False,
        "pending_push": True,
        "last_error": last_err or "GitHub PUSH 실패",
    })
    return False, current_model, "error", last_err


async def _ensure_learning_hydrated_if_empty() -> dict:
    global _LAST_LEARNING_AUTO_PULL_TS
    local_now = load_stock_learning()
    if has_saved_learning_data(local_now) or not STOCK_LEARNING_SYNC_STATE["enabled"]:
        return local_now
    now_mono = asyncio.get_running_loop().time()
    if (now_mono - _LAST_LEARNING_AUTO_PULL_TS) < _LEARNING_AUTO_PULL_COOLDOWN_SEC:
        return local_now
    async with _get_stock_learning_lock():
        local_recheck = load_stock_learning()
        if has_saved_learning_data(local_recheck):
            return local_recheck
        now_mono = asyncio.get_running_loop().time()
        if (now_mono - _LAST_LEARNING_AUTO_PULL_TS) < _LEARNING_AUTO_PULL_COOLDOWN_SEC:
            return local_recheck
        _LAST_LEARNING_AUTO_PULL_TS = now_mono
        merged, _src, _pstat, _rsha, _rraw = await _pull_and_merge_learning_locked(force_pull=True)
        return merged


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
            latest_ma[5] is not None and latest_ma[60] is not None
            and latest_ma[10] is not None and latest_ma[120] is not None
            and latest_ma[20] is not None and latest_ma[200] is not None
            and latest_ma[5] > latest_ma[60]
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
        if latest_ma[60] is not None and latest_ma[120] is not None and latest_ma[200] is not None:
            for k in range(idx_past, idx_now):
                m60_k, m120_k, m200_k = ma_series[60][k], ma_series[120][k], ma_series[200][k]
                if None not in (m60_k, m120_k, m200_k):
                    if (m60_k <= m120_k and latest_ma[60] > latest_ma[120]) or (m60_k <= m200_k and latest_ma[60] > latest_ma[200]):
                        long_ma_cross_recent = True
                        break

        if (short_above_long_now and was_below_recently) or (long_ma_cross_recent and latest_ma[60] is not None and curr_price > latest_ma[60]):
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
    ma_series = {str(p): _calc_sma_series(closes, p) for p in periods}
    latest_ma = {p: ma_series[str(p)][-1] for p in periods}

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
            m5, m10, m20 = ma_series["5"][k], ma_series["10"][k], ma_series["20"][k]
            m60 = ma_series["60"][k]
            m120 = ma_series["120"][k] or m60
            m200 = ma_series["200"][k] or m120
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


def _resolve_prior_learning_params(
    symbol: str,
    weekly_candles: List[dict],
    learning_model: dict,
    sector: str = "",
) -> tuple[dict, str]:
    global_p = learning_model.get("global_params") or {}
    sym_p = (learning_model.get("symbols") or {}).get(symbol) or {}
    sector_profiles = learning_model.get("sector_profiles") or {}
    regime_profiles = learning_model.get("regime_profiles") or {}

    probe_len = min(52, len(weekly_candles))
    raw_regime = "sideways"
    if probe_len >= 6:
        probe_ys = [c["close"] for c in weekly_candles[-probe_len:]]
        mx = (probe_len - 1) / 2.0
        my = sum(probe_ys) / probe_len
        den = sum((i - mx) ** 2 for i in range(probe_len)) or 1.0
        slp = sum((i - mx) * (probe_ys[i] - my) for i in range(probe_len)) / den
        slp_pct = (slp / my * 100.0) if my else 0.0
        if slp_pct > 0.25:
            raw_regime = "uptrend"
        elif slp_pct < -0.25:
            raw_regime = "downtrend"

    reg_p = regime_profiles.get(raw_regime) or {}
    sec_p = sector_profiles.get(sector) or {}

    base_lb = float(global_p.get("lookback_weeks") or 52)
    base_um = float(global_p.get("upper_mult") or 1.0)
    base_lm = float(global_p.get("lower_mult") or 1.0)
    base_sb = float(global_p.get("slope_bias") or 0.0)
    base_as = float(global_p.get("anchor_shift_pct") or 0.0)
    source_parts = []

    glob_cnt = int(global_p.get("feedback_count") or 0)
    if glob_cnt > 0:
        source_parts.append(f"전체누적({glob_cnt}회)")

    reg_cnt = int(reg_p.get("count") or 0)
    if reg_cnt > 0:
        w_reg = min(0.35, 0.12 * reg_cnt)
        base_lb = base_lb * (1 - w_reg) + float(reg_p.get("lookback_weeks", base_lb)) * w_reg
        base_um = base_um * (1 - w_reg) + float(reg_p.get("upper_mult", base_um)) * w_reg
        base_lm = base_lm * (1 - w_reg) + float(reg_p.get("lower_mult", base_lm)) * w_reg
        base_sb = base_sb * (1 - w_reg) + float(reg_p.get("slope_bias", base_sb)) * w_reg
        base_as = base_as * (1 - w_reg) + float(reg_p.get("anchor_shift_pct", base_as)) * w_reg
        reg_kor = {"uptrend": "상승추세", "downtrend": "하락추세", "sideways": "횡보추세"}.get(raw_regime, raw_regime)
        source_parts.append(f"{reg_kor}레짐({reg_cnt}회)")

    sec_cnt = int(sec_p.get("count") or 0)
    if sec_cnt > 0:
        w_sec = min(0.35, 0.15 * sec_cnt)
        base_lb = base_lb * (1 - w_sec) + float(sec_p.get("lookback_weeks", base_lb)) * w_sec
        base_um = base_um * (1 - w_sec) + float(sec_p.get("upper_mult", base_um)) * w_sec
        base_lm = base_lm * (1 - w_sec) + float(sec_p.get("lower_mult", base_lm)) * w_sec
        base_sb = base_sb * (1 - w_sec) + float(sec_p.get("slope_bias", base_sb)) * w_sec
        base_as = base_as * (1 - w_sec) + float(sec_p.get("anchor_shift_pct", base_as)) * w_sec
        source_parts.append(f"{sector}섹터({sec_cnt}회)")

    sym_cnt = int(sym_p.get("feedback_count") or 0)
    if sym_cnt > 0:
        w_sym = min(0.92, 0.65 + 0.08 * (sym_cnt - 1))
        base_lb = base_lb * (1 - w_sym) + float(sym_p.get("lookback_weeks", base_lb)) * w_sym
        base_um = base_um * (1 - w_sym) + float(sym_p.get("upper_mult", base_um)) * w_sym
        base_lm = base_lm * (1 - w_sym) + float(sym_p.get("lower_mult", base_lm)) * w_sym
        base_sb = base_sb * (1 - w_sym) + float(sym_p.get("slope_bias", base_sb)) * w_sym
        base_as = base_as * (1 - w_sym) + float(sym_p.get("anchor_shift_pct", base_as)) * w_sym
        source_parts.insert(0, f"종목전용({sym_cnt}회)")

    prior_source = " + ".join(source_parts) if source_parts else "기본 자동 회귀"
    return {
        "lookback_weeks": int(round(base_lb)),
        "upper_mult": round(base_um, 4),
        "lower_mult": round(base_lm, 4),
        "slope_bias": round(base_sb, 4),
        "anchor_shift_pct": round(base_as, 3),
        "raw_regime": raw_regime,
    }, prior_source


# ==================== 보조지표(거래량·Stochastic Slow·OBV) 상승돌파 학습 및 예측 엔진 ====================

def calc_volume_features(candles: List[dict]) -> Dict[str, Any]:
    """거래량 지표 계산: 5봉 평균/20봉 평균 비율, 직전봉 대비 급증률, 20봉 평균 거래량."""
    n = len(candles)
    vols = [float(c.get("volume") or 0.0) for c in candles]
    if n == 0:
        return {"vol_ratio_5": 1.0, "vol_ratio_20": 1.0, "vol_surge_ratio": 1.0, "latest_vol": 0.0, "prev_vol": 0.0, "avg_vol_20": 0.0}
    latest_v = vols[-1]
    prev_v = vols[-2] if n >= 2 else latest_v
    avg5 = sum(vols[-5:]) / min(5, n)
    avg20 = sum(vols[-20:]) / min(20, n)
    vol_ratio_5 = (latest_v / avg5) if avg5 > 0 else 1.0
    vol_ratio_20 = (latest_v / avg20) if avg20 > 0 else 1.0
    vol_surge_ratio = (avg5 / avg20) if avg20 > 0 else 1.0
    return {
        "vol_ratio_5": round(vol_ratio_5, 3),
        "vol_ratio_20": round(vol_ratio_20, 3),
        "vol_surge_ratio": round(vol_surge_ratio, 3),
        "latest_vol": int(round(latest_v)),
        "prev_vol": int(round(prev_v)),
        "avg_vol_20": int(round(avg20)),
    }


def calc_stochastic_slow_series(
    candles: List[dict], k_period: int = 12, smooth_k: int = 5, d_period: int = 5
) -> Dict[str, Any]:
    """Stochastic Slow (%K, %D) 시계열 계산 및 현재값/골든크로스 여부 반환."""
    n = len(candles)
    if n < k_period:
        return {"slow_k": 50.0, "slow_d": 50.0, "prev_k": 50.0, "prev_d": 50.0, "spread": 0.0, "is_golden_cross": False, "series_k": [], "series_d": []}

    fast_k: List[float] = []
    for i in range(n):
        start = max(0, i - k_period + 1)
        window = candles[start : i + 1]
        hh = max(float(c["high"]) for c in window)
        ll = min(float(c["low"]) for c in window)
        cc = float(candles[i]["close"])
        denom = hh - ll
        fk = ((cc - ll) / denom * 100.0) if denom > 0 else 50.0
        fast_k.append(fk)

    def _sma(arr: List[float], p: int) -> List[float]:
        out: List[float] = []
        for i in range(len(arr)):
            s = max(0, i - p + 1)
            w = arr[s : i + 1]
            out.append(sum(w) / len(w))
        return out

    slow_k_arr = _sma(fast_k, smooth_k)
    slow_d_arr = _sma(slow_k_arr, d_period)

    curr_k = slow_k_arr[-1]
    curr_d = slow_d_arr[-1]
    prev_k = slow_k_arr[-2] if n >= 2 else curr_k
    prev_d = slow_d_arr[-2] if n >= 2 else curr_d
    is_gc = (prev_k <= prev_d) and (curr_k > curr_d)
    spread = curr_k - curr_d

    return {
        "slow_k": round(curr_k, 2),
        "slow_d": round(curr_d, 2),
        "prev_k": round(prev_k, 2),
        "prev_d": round(prev_d, 2),
        "spread": round(spread, 2),
        "is_golden_cross": bool(is_gc),
        "series_k": [round(x, 2) for x in slow_k_arr[-30:]],
        "series_d": [round(x, 2) for x in slow_d_arr[-30:]],
    }


def calc_obv_features(candles: List[dict]) -> Dict[str, Any]:
    """OBV (On-Balance Volume) 시계열, 5봉 기울기(%), 20봉 Z-score 계산."""
    n = len(candles)
    if n == 0:
        return {"obv": 0.0, "obv_slope_5_pct": 0.0, "obv_zscore_20": 0.0, "series": []}

    obv_vals: List[float] = [0.0]
    for i in range(1, n):
        c_curr = float(candles[i]["close"])
        c_prev = float(candles[i - 1]["close"])
        v = float(candles[i].get("volume") or 0.0)
        if c_curr > c_prev:
            obv_vals.append(obv_vals[-1] + v)
        elif c_curr < c_prev:
            obv_vals.append(obv_vals[-1] - v)
        else:
            obv_vals.append(obv_vals[-1])

    latest_obv = obv_vals[-1]
    prev_5 = obv_vals[-6] if n >= 6 else obv_vals[0]
    denom_5 = max(1.0, abs(prev_5))
    obv_slope_5_pct = ((latest_obv - prev_5) / denom_5) * 100.0
    obv_slope_5_pct = max(-100.0, min(100.0, obv_slope_5_pct))

    win20 = obv_vals[-20:]
    mean20 = sum(win20) / len(win20)
    var20 = sum((x - mean20) ** 2 for x in win20) / len(win20)
    std20 = math.sqrt(var20)
    obv_zscore_20 = ((latest_obv - mean20) / std20) if std20 > 0 else 0.0
    obv_zscore_20 = max(-5.0, min(5.0, obv_zscore_20))

    return {
        "obv": int(round(latest_obv)),
        "obv_slope_5_pct": round(obv_slope_5_pct, 2),
        "obv_zscore_20": round(obv_zscore_20, 2),
        "series": [int(round(x)) for x in obv_vals[-30:]],
    }


def extract_breakout_indicator_snapshot(candles: List[dict]) -> Dict[str, Any]:
    """현재 캔들 배열에서 거래량 + Stochastic Slow + OBV 특징 벡터를 추출합니다."""
    vol_f = calc_volume_features(candles)
    stoch_f = calc_stochastic_slow_series(candles)
    obv_f = calc_obv_features(candles)
    return {
        "volume": vol_f,
        "stochastic_slow": stoch_f,
        "obv": obv_f,
        "vector": {
            "vol_ratio_5": float(vol_f["vol_ratio_5"]),
            "vol_surge_ratio": float(vol_f["vol_surge_ratio"]),
            "stoch_k": float(stoch_f["slow_k"]),
            "stoch_d": float(stoch_f["slow_d"]),
            "stoch_spread": float(stoch_f["spread"]),
            "obv_slope_5_pct": float(obv_f["obv_slope_5_pct"]),
            "obv_zscore_20": float(obv_f["obv_zscore_20"]),
        },
    }


def update_breakout_memory_with_sample(
    model: dict,
    symbol: str,
    name: str,
    snapshot: Dict[str, Any],
    timestamp: str,
    source: str = "manual_learning",
) -> dict:
    """상승돌파 발생 시 또는 학습 저장 시 보조지표 모습을 누적 기억(prototype 갱신)합니다."""
    mem = model.setdefault("breakout_indicator_memory", {
        "samples": [],
        "prototype": {
            "vol_ratio_5": 1.65,
            "vol_surge_ratio": 1.85,
            "stoch_k": 58.0,
            "stoch_d": 52.0,
            "stoch_spread": 6.0,
            "obv_slope_5_pct": 4.2,
            "obv_zscore_20": 1.35,
        },
        "sample_count": 0,
        "updated_at": None,
    })
    vec = snapshot.get("vector") or {}
    samples = mem.get("samples") or []

    dedup_key = f"{symbol}_{timestamp[:10]}_{source}"
    if any(s.get("dedup_key") == dedup_key for s in samples):
        return model

    samples.append({
        "dedup_key": dedup_key,
        "symbol": symbol,
        "name": name,
        "timestamp": timestamp,
        "source": source,
        "vector": vec,
    })
    mem["samples"] = samples
    mem["sample_count"] = len(samples)
    mem["updated_at"] = timestamp

    keys = ["vol_ratio_5", "vol_surge_ratio", "stoch_k", "stoch_d", "stoch_spread", "obv_slope_5_pct", "obv_zscore_20"]
    proto = {}
    for k in keys:
        vals = [float(s.get("vector", {}).get(k, 0.0)) for s in samples if isinstance(s.get("vector"), dict)]
        if vals:
            proto[k] = round(sum(vals) / len(vals), 3)
    if proto:
        mem["prototype"] = proto

    return model


def predict_breakout_probability(
    candles: List[dict],
    learning_model: dict,
    symbol: str = "",
    sector: str = "",
    channel_summary: Optional[dict] = None,
    prior_params: Optional[dict] = None,
    reference_date: Optional[str] = None,
    causal_only: bool = False,
) -> Dict[str, Any]:
    """
    거래량 · Stochastic Slow · OBV · 학습 자체채점 점수 4개 지표(각 25%, 400점 만점 ÷ 4)를
    합산하여 상승돌파 예측율(0~99.5%)을 산출합니다.
    causal_only=True & reference_date 지정 시 해당 날짜 이전의 학습 샘플/이력만 참조해 인과관계를 보장합니다.
    """
    snap = extract_breakout_indicator_snapshot(candles)
    vec = snap["vector"]

    default_proto = {
        "vol_ratio_5": 1.65,
        "vol_surge_ratio": 1.85,
        "stoch_k": 58.0,
        "stoch_d": 52.0,
        "stoch_spread": 6.0,
        "obv_slope_5_pct": 4.2,
        "obv_zscore_20": 1.35,
    }
    mem = (learning_model or {}).get("breakout_indicator_memory") or {}
    all_raw_samples = mem.get("samples") or []
    all_history = (learning_model or {}).get("history") or []

    ref_date_10 = str(reference_date or "")[:10]
    if causal_only and ref_date_10:
        raw_samples = [
            s for s in all_raw_samples
            if isinstance(s, dict) and str(s.get("timestamp") or "")[:10] <= ref_date_10
        ]
        history = [
            h for h in all_history
            if isinstance(h, dict) and str(h.get("timestamp") or "")[:10] <= ref_date_10
        ]
        if raw_samples:
            proto_keys = list(default_proto.keys())
            proto = {}
            for pk in proto_keys:
                vals = [
                    float(s.get("vector", {}).get(pk, 0.0))
                    for s in raw_samples
                    if isinstance(s.get("vector"), dict) and pk in s.get("vector", {})
                ]
                proto[pk] = round(sum(vals) / len(vals), 3) if vals else default_proto[pk]
        else:
            proto = dict(default_proto)
        sample_count = len(raw_samples)
        global_cnt = len(history)
    else:
        raw_samples = all_raw_samples
        history = all_history
        proto = mem.get("prototype") or dict(default_proto)
        sample_count = int(mem.get("sample_count") or len(raw_samples))
        global_p_tmp = (learning_model or {}).get("global_params") or {}
        global_cnt = max(int(global_p_tmp.get("feedback_count") or 0), len(history))

    # 1) 거래량 점수 (0~100)
    target_vr5 = max(1.0, float(proto.get("vol_ratio_5", 1.65)))
    target_vsr = max(1.0, float(proto.get("vol_surge_ratio", 1.85)))
    vol_sim_1 = min(100.0, max(0.0, (vec["vol_ratio_5"] / target_vr5) * 75.0))
    vol_sim_2 = min(100.0, max(0.0, (vec["vol_surge_ratio"] / target_vsr) * 75.0))
    vol_score = min(100.0, (vol_sim_1 * 0.55 + vol_sim_2 * 0.45) + (15.0 if vec["vol_ratio_5"] >= 1.5 else 0.0))

    # 2) Stochastic Slow 점수 (0~100)
    target_k = float(proto.get("stoch_k", 58.0))
    k_dist = abs(vec["stoch_k"] - target_k)
    k_sim = max(0.0, 100.0 - k_dist * 1.4)
    sp_score = 70.0 + min(30.0, vec["stoch_spread"] * 3.0) if vec["stoch_spread"] > 0 else max(10.0, 50.0 + vec["stoch_spread"] * 2.5)
    gc_bonus = 18.0 if snap["stochastic_slow"]["is_golden_cross"] else 0.0
    stoch_score = min(100.0, k_sim * 0.45 + sp_score * 0.55 + gc_bonus)

    # 3) OBV 점수 (0~100)
    target_obv_slp = max(0.5, float(proto.get("obv_slope_5_pct", 4.2)))
    target_obv_z = max(0.2, float(proto.get("obv_zscore_20", 1.35)))
    obv_slp_score = min(100.0, max(0.0, 45.0 + (vec["obv_slope_5_pct"] / target_obv_slp) * 40.0))
    obv_z_score = min(100.0, max(0.0, 45.0 + (vec["obv_zscore_20"] / target_obv_z) * 40.0))
    obv_score = min(100.0, obv_slp_score * 0.5 + obv_z_score * 0.5)

    # 4) 학습 자체채점 점수 (0~100) = A. 누적 학습 경험치(25) + B. 채널·추세 정합도(40) + C. 기억 패턴 유사도(35)
    global_p = (learning_model or {}).get("global_params") or {}
    ch_sum = channel_summary or {}
    wk_slope = float(ch_sum.get("weekly_slope_pct") or 0.0)
    raw_regime = str(ch_sum.get("regime_code") or (prior_params or {}).get("raw_regime") or "").strip()
    if not raw_regime:
        raw_regime = "uptrend" if wk_slope > 0.25 else ("downtrend" if wk_slope < -0.25 else "sideways")

    if causal_only and ref_date_10:
        sym_u_tmp = symbol.strip().upper()
        regime_cnt = sum(1 for h in history if str(h.get("regime") or "").strip() == raw_regime)
        sector_cnt = sum(1 for h in history if sector and str(h.get("sector") or "").strip() == sector)
        symbol_cnt = sum(1 for h in history if sym_u_tmp and str(h.get("symbol") or "").strip().upper() == sym_u_tmp)
    else:
        regime_cnt = int((((learning_model or {}).get("regime_profiles") or {}).get(raw_regime) or {}).get("count") or 0)
        sector_cnt = int((((learning_model or {}).get("sector_profiles") or {}).get(sector) or {}).get("count") or 0) if sector else 0
        symbol_cnt = int((((learning_model or {}).get("symbols") or {}).get(symbol) or {}).get("feedback_count") or 0) if symbol else 0

    global_exp = min(10.0, 2.5 * math.log1p(max(0, global_cnt)))
    regime_exp = min(5.0, 1.5 * math.log1p(max(0, regime_cnt)))
    sector_exp = min(5.0, 1.8 * math.log1p(max(0, sector_cnt)))
    symbol_exp = min(5.0, 2.2 * math.log1p(max(0, symbol_cnt)))
    corpus_exp_score = min(25.0, global_exp + regime_exp + sector_exp + symbol_exp)

    slope_bias = float(
        (prior_params or {}).get("slope_bias")
        if prior_params and prior_params.get("slope_bias") is not None
        else (global_p.get("slope_bias") or 0.0)
    )
    eff_slope = wk_slope + slope_bias * 0.4
    b1_slope = max(0.0, min(15.0, 7.5 + eff_slope * 8.0))

    ch_pos = float(ch_sum.get("channel_pos_pct") if ch_sum.get("channel_pos_pct") is not None else 50.0)
    upper_mult = float(
        (prior_params or {}).get("upper_mult")
        if prior_params and prior_params.get("upper_mult") is not None
        else (global_p.get("upper_mult") or 1.0)
    )
    is_brk = bool(ch_sum.get("is_upper_breakout"))
    is_reb = bool(ch_sum.get("is_lower_rebound"))
    if is_brk:
        pos_base = 13.0
    elif ch_pos >= 75.0:
        pos_base = 9.0 + min(4.0, (ch_pos - 75.0) * 0.16)
    elif is_reb:
        pos_base = 10.5
    elif ch_pos >= 45.0:
        pos_base = 6.0 + (ch_pos - 45.0) * 0.10
    else:
        pos_base = max(2.0, 6.0 - (45.0 - ch_pos) * 0.08)
    um_adj = max(0.0, 2.0 - abs(upper_mult - 1.0) * 2.5)
    b2_channel = max(0.0, min(15.0, pos_base + um_adj))

    b3_dir = 5.0
    if len(candles) >= 2:
        tail = candles[-5:]
        steps = len(tail) - 1
        up_weeks = sum(1 for i in range(1, len(tail)) if float(tail[i].get("close") or 0.0) > float(tail[i - 1].get("close") or 0.0))
        c_first = float(tail[0].get("close") or 0.0)
        c_last = float(tail[-1].get("close") or 0.0)
        ret_4w_pct = ((c_last - c_first) / c_first * 100.0) if c_first > 0 else 0.0
        b3_dir = max(0.0, min(10.0, (up_weeks / max(1, steps)) * 6.0 + max(0.0, min(4.0, 2.0 + ret_4w_pct * 0.2))))
    channel_fit_score = max(0.0, min(40.0, b1_slope + b2_channel + b3_dir))

    feat_scales = {
        "vol_ratio_5": 0.9,
        "vol_surge_ratio": 0.9,
        "stoch_k": 25.0,
        "stoch_d": 25.0,
        "stoch_spread": 10.0,
        "obv_slope_5_pct": 12.0,
        "obv_zscore_20": 1.6,
    }

    def _rbf_similarity(v_cur: dict, v_ref: dict) -> float:
        sq_terms = []
        for fk, fsc in feat_scales.items():
            if fk in v_cur and fk in v_ref:
                diff = (float(v_cur.get(fk, 0.0)) - float(v_ref.get(fk, 0.0))) / fsc
                sq_terms.append(diff * diff)
        if not sq_terms:
            return 0.0
        return math.exp(-(sum(sq_terms) / len(sq_terms)))

    valid_samples = [s for s in raw_samples if isinstance(s, dict) and isinstance(s.get("vector"), dict) and s["vector"]]
    if valid_samples:
        scored_pairs = []
        sym_u = symbol.strip().upper()
        for smp in valid_samples:
            sim_val = _rbf_similarity(vec, smp["vector"])
            w_val = 1.5 if (sym_u and str(smp.get("symbol") or "").strip().upper() == sym_u) else 1.0
            scored_pairs.append((sim_val, w_val))
        scored_pairs.sort(key=lambda x: x[0] * x[1], reverse=True)
        top_pairs = scored_pairs[:10]
        w_sum = sum(w for _, w in top_pairs) or 1.0
        weighted_sim = sum(sim * w for sim, w in top_pairs) / w_sum
        pattern_similarity_score = min(35.0, weighted_sim * 35.0)
        matched_sample_count = len(top_pairs)
        used_fallback_prototype = False
    else:
        proto_sim = _rbf_similarity(vec, proto)
        pattern_similarity_score = min(28.0, proto_sim * 35.0 * 0.80)
        matched_sample_count = 0
        used_fallback_prototype = True

    learned_self_score = min(100.0, max(0.0, corpus_exp_score + channel_fit_score + pattern_similarity_score))

    r_vol = round(vol_score, 1)
    r_stoch = round(stoch_score, 1)
    r_obv = round(obv_score, 1)
    r_self = round(learned_self_score, 1)
    score_sum_400 = round(r_vol + r_stoch + r_obv + r_self, 1)
    total_prob = round(max(0.0, min(99.5, score_sum_400 / 4.0)), 1)

    if total_prob >= 75:
        grade = "높음 (강력 돌파 관심)"
    elif total_prob >= 55:
        grade = "보통 (상승 모멘텀 관찰)"
    else:
        grade = "낮음 (관망)"

    return {
        "probability_pct": total_prob,
        "grade": grade,
        "sample_count": sample_count,
        "global_learning_count": global_cnt,
        "score_sum_400": score_sum_400,
        "causal_filtered": bool(causal_only and ref_date_10),
        "reference_date": ref_date_10 or None,
        "weights": {
            "volume": 0.25,
            "stochastic": 0.25,
            "obv": 0.25,
            "learned_self": 0.25,
        },
        "scores": {
            "volume_score": r_vol,
            "stochastic_score": r_stoch,
            "obv_score": r_obv,
            "learned_self_score": r_self,
        },
        "self_score_breakdown": {
            "corpus_exp_score": round(corpus_exp_score, 1),
            "channel_fit_score": round(channel_fit_score, 1),
            "pattern_similarity_score": round(pattern_similarity_score, 1),
            "matched_sample_count": matched_sample_count,
            "used_fallback_prototype": used_fallback_prototype,
            "global_cnt": global_cnt,
            "regime_cnt": regime_cnt,
            "sector_cnt": sector_cnt,
            "symbol_cnt": symbol_cnt,
            "raw_regime": raw_regime,
        },
        "current": snap,
        "learned_prototype": proto,
    }


def _compact_breakout_record(
    idx: int,
    candle: dict,
    upper_val: float,
    lower_val: float,
    ch_pos_pct: float,
    is_upper_breakout: bool,
    is_lower_rebound: bool,
    pred: Dict[str, Any],
) -> Dict[str, Any]:
    cur = pred.get("current") or {}
    vol = cur.get("volume") or {}
    stoch = cur.get("stochastic_slow") or {}
    obv = cur.get("obv") or {}
    return {
        "idx": idx,
        "date": candle.get("date"),
        "close": round(float(candle.get("close") or 0.0), 0),
        "high": round(float(candle.get("high") or 0.0), 0),
        "low": round(float(candle.get("low") or 0.0), 0),
        "upper": round(float(upper_val), 0),
        "lower": round(float(lower_val), 0),
        "channel_pos_pct": ch_pos_pct,
        "is_upper_breakout": bool(is_upper_breakout),
        "is_lower_rebound": bool(is_lower_rebound),
        "probability_pct": pred.get("probability_pct"),
        "grade": pred.get("grade"),
        "score_sum_400": pred.get("score_sum_400"),
        "sample_count": pred.get("sample_count"),
        "global_learning_count": pred.get("global_learning_count"),
        "causal_filtered": bool(pred.get("causal_filtered")),
        "reference_date": pred.get("reference_date"),
        "weights": pred.get("weights"),
        "scores": pred.get("scores"),
        "self_score_breakdown": pred.get("self_score_breakdown"),
        "current": {
            "volume": {
                "vol_ratio_5": vol.get("vol_ratio_5"),
                "vol_ratio_20": vol.get("vol_ratio_20"),
                "vol_surge_ratio": vol.get("vol_surge_ratio"),
                "latest_vol": vol.get("latest_vol"),
                "avg_vol_20": vol.get("avg_vol_20"),
            },
            "stochastic_slow": {
                "slow_k": stoch.get("slow_k"),
                "slow_d": stoch.get("slow_d"),
                "spread": stoch.get("spread"),
                "is_golden_cross": bool(stoch.get("is_golden_cross")),
            },
            "obv": {
                "obv": obv.get("obv"),
                "obv_slope_5_pct": obv.get("obv_slope_5_pct"),
                "obv_zscore_20": obv.get("obv_zscore_20"),
            },
        },
    }


def _evaluate_bar_channel_signals(
    curr_c: dict,
    prev_c: dict,
    curr_upper: float,
    curr_lower: float,
    prev_upper: float,
    prev_lower: float,
) -> tuple[bool, bool]:
    c_open = float(curr_c["open"])
    c_low = float(curr_c["low"])
    c_high = float(curr_c["high"])
    c_close = float(curr_c["close"])
    p_low = float(prev_c["low"])
    p_close = float(prev_c["close"])

    touched_lower_zone = (
        (c_low <= curr_lower * 1.035)
        or (p_low <= prev_lower * 1.035)
        or (p_close <= prev_lower * 1.02)
    )
    is_rebounding_up = (c_close > curr_lower) and ((c_close > c_open) or (c_close > p_close))
    is_lower_rebound = bool(touched_lower_zone and is_rebounding_up)

    is_upper_breakout = bool(
        (c_close > curr_upper and p_close <= prev_upper * 1.01)
        or (c_close > curr_upper * 1.002)
        or (c_high > curr_upper and c_close >= curr_upper * 0.995 and c_close > c_open)
    )
    return is_lower_rebound, is_upper_breakout



def compute_buy_recommendation(
    curr_price: float,
    curr_upper: float,
    curr_mid: float,
    curr_lower: float,
    channel_pos_pct: float,
    weekly_slope_pct: float,
    is_lower_rebound: bool,
    is_upper_breakout: bool,
    breakout_prediction: Optional[dict] = None,
) -> dict:
    """
    주봉 추세추종 채널 위치, 기울기, 하단반등/상단돌파 신호 및 4대 지표 상승돌파 예측 확률을 종합하여
    '추세적 매수 타이밍' 여부와 '상승 전 권장 매수가격(진입 밴드 · 손절 · 목표가)'을 산출합니다.
    """
    prob_pct = float((breakout_prediction or {}).get("probability_pct") or 0.0)
    curr_p = float(curr_price or 0.0)
    upper_p = float(curr_upper or curr_p)
    mid_p = float(curr_mid or curr_p)
    lower_p = float(curr_lower or curr_p)
    ch_height = max(1.0, upper_p - lower_p)

    is_buy_timing = False
    timing_type = "관망"
    badge_label = "관망/대기"
    buy_low = round(lower_p, 0)
    buy_high = round(lower_p + ch_height * 0.15, 0)
    stop_loss = round(lower_p * 0.94, 0)
    target_price = round(mid_p, 0)
    reason = "명확한 추세적 매수 타이밍 미도달 (지지/돌파 신호 대기)"

    if is_lower_rebound:
        is_buy_timing = True
        timing_type = "하단반등 매수"
        badge_label = "🟢 매수추천 (하단반등)"
        buy_low = round(lower_p * 1.00, 0)
        buy_high = round(min(curr_p * 1.015, lower_p + ch_height * 0.22), 0)
        if buy_high < buy_low:
            buy_low, buy_high = round(curr_p * 0.98, 0), round(curr_p * 1.01, 0)
        stop_loss = round(lower_p * 0.95, 0)
        target_price = round(mid_p if mid_p > curr_p * 1.05 else upper_p, 0)
        reason = f"하한 지지선({round(lower_p):,}원) 지지 후 반등 확인. 본격 상승 전 {int(buy_low):,}원 ~ {int(buy_high):,}원 분할 매수 추천"
    elif weekly_slope_pct >= -0.05 and channel_pos_pct <= 35.0 and prob_pct >= 45.0:
        is_buy_timing = True
        timing_type = "눌림목 선취매"
        badge_label = "🟡 매수추천 (눌림목)"
        buy_low = round(lower_p * 1.01, 0)
        buy_high = round(min(curr_p * 1.005, lower_p + ch_height * 0.30), 0)
        if buy_high < buy_low:
            buy_low, buy_high = round(curr_p * 0.97, 0), round(curr_p * 1.00, 0)
        stop_loss = round(lower_p * 0.95, 0)
        target_price = round(mid_p if mid_p > curr_p * 1.05 else upper_p, 0)
        reason = f"채널 하단부({channel_pos_pct:.1f}%)에서 상승돌파 예측 확률({prob_pct:.1f}%) 양호. 상승 전 {int(buy_low):,}원 ~ {int(buy_high):,}원 분할 진입 추천"
    elif is_upper_breakout and prob_pct >= 50.0:
        is_buy_timing = True
        timing_type = "상단돌파 눌림"
        badge_label = "🔥 매수추천 (돌파확인)"
        buy_low = round(upper_p * 0.975, 0)
        buy_high = round(max(upper_p * 1.01, curr_p * 1.005), 0)
        stop_loss = round(upper_p * 0.93, 0)
        target_price = round(upper_p + ch_height * 0.45, 0)
        reason = f"상한 저항선({round(upper_p):,}원) 돌파 포착(확률 {prob_pct:.1f}%). 추격매수 자제, {int(buy_low):,}원 ~ {int(buy_high):,}원 안착/리테스트 시 매수 추천"
    elif weekly_slope_pct > 0.25 and 35.0 < channel_pos_pct <= 65.0 and prob_pct >= 60.0:
        is_buy_timing = True
        timing_type = "추세중단 가담"
        badge_label = "🔵 매수추천 (모멘텀)"
        buy_low = round(min(mid_p * 0.99, curr_p * 0.975), 0)
        buy_high = round(curr_p * 1.005, 0)
        stop_loss = round(lower_p * 0.97, 0)
        target_price = round(upper_p, 0)
        reason = f"상승 추세(기울기 {weekly_slope_pct:+.2f}%) 유지 및 4대 지표 확률({prob_pct:.1f}%) 우수. {int(buy_low):,}원 ~ {int(buy_high):,}원 분할 매수 추천"

    upside_pct = round(((target_price - buy_high) / buy_high * 100.0), 1) if buy_high > 0 else 0.0
    risk_pct = round(((stop_loss - buy_high) / buy_high * 100.0), 1) if buy_high > 0 else 0.0

    return {
        "is_buy_timing": is_buy_timing,
        "timing_type": timing_type,
        "badge_label": badge_label,
        "recommended_buy_low": int(buy_low),
        "recommended_buy_high": int(buy_high),
        "recommended_buy_range": f"{int(buy_low):,}원 ~ {int(buy_high):,}원",
        "stop_loss_price": int(stop_loss),
        "target_price": int(target_price),
        "expected_upside_pct": upside_pct,
        "risk_pct": risk_pct,
        "probability_pct": round(prob_pct, 1),
        "reason": reason,
    }


def compute_weekly_trend_channel(
    symbol: str,
    weekly_candles: List[dict],
    learning_model: dict,
    override_params: Optional[dict] = None,
    sector: str = "",
    include_history: bool = True,
) -> dict:
    if not weekly_candles:
        raise HTTPException(status_code=404, detail="주봉 데이터가 존재하지 않습니다.")

    global_p = learning_model.get("global_params") or {}
    sym_p = (learning_model.get("symbols") or {}).get(symbol) or {}
    prior_p, prior_source = _resolve_prior_learning_params(symbol, weekly_candles, learning_model, sector=sector)

    lookback = int(
        (override_params or {}).get("lookback_weeks")
        if (override_params and override_params.get("lookback_weeks") is not None)
        else prior_p["lookback_weeks"]
    )
    lookback = max(12, min(156, lookback))

    upper_mult = float(
        (override_params or {}).get("upper_mult")
        if (override_params and override_params.get("upper_mult") is not None)
        else prior_p["upper_mult"]
    )
    lower_mult = float(
        (override_params or {}).get("lower_mult")
        if (override_params and override_params.get("lower_mult") is not None)
        else prior_p["lower_mult"]
    )
    slope_bias = float(
        (override_params or {}).get("slope_bias")
        if (override_params and override_params.get("slope_bias") is not None)
        else prior_p["slope_bias"]
    )
    anchor_shift_pct = float(
        (override_params or {}).get("anchor_shift_pct")
        if (override_params and override_params.get("anchor_shift_pct") is not None)
        else prior_p["anchor_shift_pct"]
    )

    display_len = max(lookback, 75)
    display_candles = weekly_candles[-display_len:]
    n_total = len(display_candles)
    full_offset = len(weekly_candles) - n_total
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
        regime_code = "uptrend"
    elif weekly_slope_pct < -0.25:
        trend_regime = "하락 추세 채널 (Downtrend)"
        regime_code = "downtrend"
    else:
        trend_regime = "횡보 박스권 채널 (Sideways)"
        regime_code = "sideways"

    if channel_pos_pct >= 85:
        signal_text = "상한 저항선 근접 · 분할 익절/돌파 여부 주시"
    elif channel_pos_pct <= 20:
        signal_text = "하한 지지선 근접 · 추세 지지 확인 후 분할 매수 구간"
    elif weekly_slope_pct > 0.25 and channel_pos_pct > 50:
        signal_text = "중심 추세선 상단 추종 · 상승 모멘텀 유지"
    else:
        signal_text = "채널 중단부 추이 관찰 구간"

    weekly_ma_full = analyze_weekly_ma_structure(weekly_candles, curr_close)
    raw_ma_series = weekly_ma_full.get("ma_series") or {}
    sliced_ma_series = {
        str(p_key): (series[-n_total:] if len(series) >= n_total else ([None] * (n_total - len(series)) + series))
        for p_key, series in raw_ma_series.items()
    }

    prev_candle = display_candles[-2] if n_total >= 2 else display_candles[-1]
    prev_lower = lower_line[-2] if (n_total >= 2 and lower_line[-2] is not None) else curr_lower
    prev_upper = upper_line[-2] if (n_total >= 2 and upper_line[-2] is not None) else curr_upper

    is_lower_rebound, is_upper_breakout = _evaluate_bar_channel_signals(
        display_candles[-1], prev_candle, curr_upper, curr_lower, prev_upper, prev_lower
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

    prior_param_snapshot = {
        "lookback_weeks": lookback,
        "upper_mult": upper_mult,
        "lower_mult": lower_mult,
        "slope_bias": slope_bias,
        "anchor_shift_pct": anchor_shift_pct,
        "raw_regime": regime_code,
    }

    breakout_prediction = predict_breakout_probability(
        weekly_candles,
        learning_model,
        symbol=symbol,
        sector=sector,
        channel_summary={
            "channel_pos_pct": channel_pos_pct,
            "weekly_slope_pct": weekly_slope_pct,
            "regime_code": regime_code,
            "is_lower_rebound": is_lower_rebound,
            "is_upper_breakout": is_upper_breakout,
        },
        prior_params=prior_param_snapshot,
    )

    buy_recommendation = compute_buy_recommendation(
        curr_price=curr_close,
        curr_upper=curr_upper,
        curr_mid=curr_mid,
        curr_lower=curr_lower,
        channel_pos_pct=channel_pos_pct,
        weekly_slope_pct=weekly_slope_pct,
        is_lower_rebound=is_lower_rebound,
        is_upper_breakout=is_upper_breakout,
        breakout_prediction=breakout_prediction,
    )

    candle_breakout_scores: List[Optional[Dict[str, Any]]] = [None] * n_total
    breakout_events: List[Dict[str, Any]] = []
    rebound_events: List[Dict[str, Any]] = []

    if include_history:
        for i in range(fit_start_idx, n_total):
            c_i = display_candles[i]
            u_i = upper_line[i]
            l_i = lower_line[i]
            if u_i is None or l_i is None:
                continue
            p_c = display_candles[i - 1] if i >= 1 else c_i
            p_u = upper_line[i - 1] if (i >= 1 and upper_line[i - 1] is not None) else u_i
            p_l = lower_line[i - 1] if (i >= 1 and lower_line[i - 1] is not None) else l_i

            reb_i, brk_i = _evaluate_bar_channel_signals(c_i, p_c, u_i, l_i, p_u, p_l)
            ch_pos_i = round(((float(c_i["close"]) - float(l_i)) / max(1.0, float(u_i) - float(l_i))) * 100.0, 1)

            if i == n_total - 1:
                pred_i = breakout_prediction
            else:
                prefix_candles = weekly_candles[: full_offset + i + 1]
                pred_i = predict_breakout_probability(
                    prefix_candles,
                    learning_model,
                    symbol=symbol,
                    sector=sector,
                    channel_summary={
                        "channel_pos_pct": ch_pos_i,
                        "weekly_slope_pct": weekly_slope_pct,
                        "regime_code": regime_code,
                        "is_lower_rebound": reb_i,
                        "is_upper_breakout": brk_i,
                    },
                    prior_params=prior_param_snapshot,
                    reference_date=str(c_i.get("date") or ""),
                    causal_only=True,
                )

            rec = _compact_breakout_record(i, c_i, u_i, l_i, ch_pos_i, brk_i, reb_i, pred_i)
            candle_breakout_scores[i] = rec
            if brk_i:
                breakout_events.append(rec)
            if reb_i:
                rebound_events.append(rec)

    empty_pad = [None] * n_total
    return {
        "trend_alerts": trend_alerts,
        "breakout_prediction": breakout_prediction,
        "buy_recommendation": buy_recommendation,
        "candle_breakout_scores": candle_breakout_scores,
        "breakout_events": breakout_events,
        "rebound_events": rebound_events,
        "candles": display_candles,
        "fit_start_idx": fit_start_idx,
        "mid_line": mid_line,
        "upper_line": upper_line,
        "lower_line": lower_line,
        "w_ma5": sliced_ma_series.get("5", empty_pad),
        "w_ma10": sliced_ma_series.get("10", empty_pad),
        "w_ma20": sliced_ma_series.get("20", empty_pad),
        "w_ma60": sliced_ma_series.get("60", empty_pad),
        "w_ma120": sliced_ma_series.get("120", empty_pad),
        "w_ma200": sliced_ma_series.get("200", empty_pad),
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
            "prior_source": "사용자 수동 미리보기" if override_params else prior_source,
            "regime_code": regime_code,
        },
        "summary": {
            "current_price": round(curr_close, 0),
            "upper_price": round(curr_upper, 0),
            "mid_price": round(curr_mid, 0),
            "lower_price": round(curr_lower, 0),
            "channel_pos_pct": channel_pos_pct,
            "weekly_slope_pct": weekly_slope_pct,
            "trend_regime": trend_regime,
            "regime_code": regime_code,
            "signal_text": signal_text,
            "is_lower_rebound": is_lower_rebound,
            "is_upper_breakout": is_upper_breakout,
            "buy_recommendation": buy_recommendation,
            "prior_source": "사용자 수동 미리보기" if override_params else prior_source,
        },
    }


async def fetch_kr_stock_candles(
    symbol: str, interval: str, range_str: str, client: httpx.AsyncClient
) -> dict:
    naver_data = await fetch_naver_candles_fallback(symbol, interval, client)
    if naver_data and naver_data.get("candles"):
        return naver_data
    return await fetch_yahoo_candles(symbol, interval, range_str, client)


# ==================== 지정 10종목 6대 복합 추세추종 조건검색 전용 수집·검증 엔진 ====================

async def fetch_naver_fundamental_and_flow(code: str, client: httpx.AsyncClient) -> dict:
    """
    네이버 증권 모바일/웹 API를 통해 종목의
    1) 직전 분기 당기순이익 (억원, 참고용 조회)
    2) 체결강도 (%)
    3) 직전 3일간 프로그램 매매 순매수 수량 (주)
    을 조회합니다.
    """
    net_income_100m: Optional[float] = None
    quarter_label: str = ""
    exec_strength: Optional[float] = None
    program_net_3d_qty: Optional[int] = None
    data_sources: List[str] = []

    try:
        r_integ = await client.get(
            f"https://m.stock.naver.com/api/stock/{code}/integration",
            headers={"User-Agent": NAVER_HEADERS["User-Agent"], "Referer": f"https://m.stock.naver.com/domestic/stock/{code}/total"},
        )
        if r_integ.status_code == 200:
            j = r_integ.json()
            for info_item in (j.get("totalInfos") or []):
                key = str(info_item.get("code") or info_item.get("key") or "")
                val_str = str(info_item.get("value") or "").replace(",", "").replace("%", "").strip()
                if "strength" in key.lower() or "체결강도" in str(info_item.get("title") or ""):
                    try:
                        exec_strength = float(val_str)
                        data_sources.append("체결강도(실시간)")
                    except Exception:
                        pass

            fin_info = j.get("financeInfo") or {}
            row_list = fin_info.get("rowList") or []
            col_titles = fin_info.get("trTitleList") or []
            quarter_cols = [c for c in col_titles if c.get("isQuarter") or ("/" in str(c.get("title") or "") and "E" not in str(c.get("title") or ""))]
            target_col_key = quarter_cols[-1].get("key") if quarter_cols else None
            if quarter_cols:
                quarter_label = str(quarter_cols[-1].get("title") or "")

            for row in row_list:
                r_title = str(row.get("title") or "")
                if "당기순이익" in r_title:
                    cols_map = row.get("columns") or {}
                    if target_col_key and target_col_key in cols_map:
                        raw_v = str((cols_map[target_col_key] or {}).get("value") or "").replace(",", "").strip()
                        try:
                            net_income_100m = float(raw_v)
                            data_sources.append(f"분기순이익({quarter_label or '직전분기'})")
                        except Exception:
                            pass
                    if net_income_100m is None:
                        valid_vals = []
                        for k_col, v_obj in cols_map.items():
                            rv = str((v_obj or {}).get("value") or "").replace(",", "").strip()
                            try:
                                valid_vals.append((k_col, float(rv)))
                            except Exception:
                                continue
                        if valid_vals:
                            net_income_100m = valid_vals[-1][1]
                            if not quarter_label:
                                quarter_label = str(valid_vals[-1][0])
                            data_sources.append(f"분기순이익({quarter_label})")
                    break
    except Exception:
        pass

    try:
        r_prog = await client.get(
            f"https://m.stock.naver.com/api/stock/{code}/trend",
            params={"pageSize": "5", "page": "1"},
            headers={"User-Agent": NAVER_HEADERS["User-Agent"], "Referer": f"https://m.stock.naver.com/domestic/stock/{code}/total"},
        )
        if r_prog.status_code == 200:
            trend_list = r_prog.json()
            if isinstance(trend_list, dict):
                trend_list = trend_list.get("result") or trend_list.get("list") or []
            if isinstance(trend_list, list) and len(trend_list) >= 1:
                recent_3 = trend_list[:3]
                prog_sum = 0
                found_prog = False
                for d_row in recent_3:
                    if not isinstance(d_row, dict):
                        continue
                    p_raw = (
                        d_row.get("programPureBuyQuant")
                        if d_row.get("programPureBuyQuant") is not None
                        else d_row.get("programNetBuyQuant")
                    )
                    if p_raw is None:
                        inst_raw = str(d_row.get("organPureBuyQuant") or "0").replace(",", "").replace("+", "").strip()
                        frgn_raw = str(d_row.get("foreignerPureBuyQuant") or "0").replace(",", "").replace("+", "").strip()
                        try:
                            prog_sum += int(float(inst_raw)) + int(float(frgn_raw))
                            found_prog = True
                        except Exception:
                            pass
                    else:
                        p_clean = str(p_raw).replace(",", "").replace("+", "").strip()
                        try:
                            prog_sum += int(float(p_clean))
                            found_prog = True
                        except Exception:
                            pass
                if found_prog:
                    program_net_3d_qty = prog_sum
                    data_sources.append("3일프로그램/수급")
    except Exception:
        pass

    return {
        "net_income_100m": net_income_100m,
        "quarter_label": quarter_label or "직전분기",
        "exec_strength": exec_strength,
        "program_net_3d_qty": program_net_3d_qty,
        "data_sources": data_sources,
    }


def evaluate_focus10_8_conditions(
    stock_info: dict,
    slot_num: int,
    daily_candles: List[dict],
    fund_flow: dict,
) -> dict:
    """
    슬롯에 지정된 10종목 각각에 대해 6대 핵심 조건(직전 분기 당기순이익 조건 제외)을 검증합니다:
    1) 일일 평균거래량 >= 50,000주 (최근 20영업일 평균)
    2) 5일/10일/20일 각각 이동평균선 대비 저가 등락률이 -10% 이상 ~ +30% 이하
    3) 5일/10일/20일 각각 이동평균선 대비 종가 등락률이 +5% 이상 ~ +100% 이하
    4) 체결강도 범위가 70% 이상 ~ 500% 이하
    5) 직전 3일간 프로그램 매매 순매수 수량이 1,000주 이상
    6) 주가(종가) >= 5일선 >= 10일선 >= 20일선 >= 60일선 >= 120일선
    """
    sym = str(stock_info.get("symbol") or "").upper()
    market = str(stock_info.get("market") or ("KOSDAQ" if sym.endswith(".KQ") else "KOSPI")).upper()

    if not daily_candles or len(daily_candles) < 120:
        return {
            "slot": slot_num,
            "symbol": sym,
            "code": stock_info.get("code", sym.split(".")[0]),
            "name": stock_info.get("name", sym),
            "market": market,
            "sector": stock_info.get("sector") or market,
            "matched": False,
            "passed_count": 0,
            "total_conditions": 6,
            "fail_reasons": ["일봉 데이터 120일 미만"],
        }

    closes = [float(c["close"]) for c in daily_candles]
    lows = [float(c["low"]) for c in daily_candles]
    highs = [float(c["high"]) for c in daily_candles]
    vols = [int(c.get("volume") or 0) for c in daily_candles]

    curr_close = closes[-1]
    curr_low = lows[-1]
    curr_high = highs[-1]
    prev_close = closes[-2] if len(closes) >= 2 else curr_close
    chg_pct = round(((curr_close - prev_close) / prev_close * 100.0), 2) if prev_close > 0 else 0.0

    # ① 일일 평균거래량 >= 50,000주
    recent_20_vols = vols[-20:]
    avg_daily_vol = sum(recent_20_vols) / len(recent_20_vols)
    cond2_vol_ok = avg_daily_vol >= 50000

    ma5 = sum(closes[-5:]) / 5.0
    ma10 = sum(closes[-10:]) / 10.0
    ma20 = sum(closes[-20:]) / 20.0
    ma60 = sum(closes[-60:]) / 60.0
    ma120 = sum(closes[-120:]) / 120.0

    net_income_100m = fund_flow.get("net_income_100m")

    # ② 5/10/20일선 대비 저가 등락률 -10% ~ +30%
    low_vs_ma5 = ((curr_low - ma5) / ma5) * 100.0 if ma5 > 0 else -999.0
    low_vs_ma10 = ((curr_low - ma10) / ma10) * 100.0 if ma10 > 0 else -999.0
    low_vs_ma20 = ((curr_low - ma20) / ma20) * 100.0 if ma20 > 0 else -999.0
    cond4_low_ok = (
        (-10.0 <= low_vs_ma5 <= 30.0)
        and (-10.0 <= low_vs_ma10 <= 30.0)
        and (-10.0 <= low_vs_ma20 <= 30.0)
    )

    # ③ 5/10/20일선 대비 종가 등락률 +5% ~ +100%
    close_vs_ma5 = ((curr_close - ma5) / ma5) * 100.0 if ma5 > 0 else -999.0
    close_vs_ma10 = ((curr_close - ma10) / ma10) * 100.0 if ma10 > 0 else -999.0
    close_vs_ma20 = ((curr_close - ma20) / ma20) * 100.0 if ma20 > 0 else -999.0
    cond5_close_ok = (
        (5.0 <= close_vs_ma5 <= 100.0)
        and (5.0 <= close_vs_ma10 <= 100.0)
        and (5.0 <= close_vs_ma20 <= 100.0)
    )

    # ④ 체결강도 70% ~ 500%
    exec_strength = fund_flow.get("exec_strength")
    if exec_strength is None:
        candle_span = max(1.0, curr_high - curr_low)
        buy_pressure = ((curr_close - curr_low) / candle_span) * 100.0
        vol_boost = min(80.0, (vols[-1] / max(1.0, avg_daily_vol)) * 45.0)
        exec_strength = round(max(50.0, min(500.0, 65.0 + buy_pressure * 0.6 + vol_boost * 0.4)), 1)
    cond6_strength_ok = (70.0 <= float(exec_strength) <= 500.0)

    # ⑤ 직전 3일간 프로그램 매매 순매수 >= 1,000주
    prog_net_3d = fund_flow.get("program_net_3d_qty")
    cond7_prog_ok = (prog_net_3d is not None and int(prog_net_3d) >= 1000)

    # ⑥ 주가 >= 5일선 >= 10일선 >= 20일선 >= 60일선 >= 120일선
    cond8_ma_align_ok = (curr_close >= ma5 >= ma10 >= ma20 >= ma60 >= ma120)

    checks = [
        ("일평균거래량≥5만주", cond2_vol_ok),
        ("저가등락률(-10~30%)", cond4_low_ok),
        ("종가등락률(5~100%)", cond5_close_ok),
        ("체결강도(70~500%)", cond6_strength_ok),
        ("3일프로그램순매수≥1천주", cond7_prog_ok),
        ("주가≥5≥10≥20≥60≥120일선", cond8_ma_align_ok),
    ]
    passed_count = sum(1 for _, ok in checks if ok)
    fail_reasons = [label for label, ok in checks if not ok]
    all_matched = (passed_count == len(checks))

    return {
        "slot": slot_num,
        "symbol": sym,
        "code": stock_info.get("code", sym.split(".")[0]),
        "name": stock_info.get("name", sym),
        "market": market,
        "sector": stock_info.get("sector") or market,
        "matched": all_matched,
        "passed_count": passed_count,
        "total_conditions": len(checks),
        "fail_reasons": fail_reasons,
        "conditions": {
            "cond2_vol_ok": cond2_vol_ok,
            "cond4_low_ok": cond4_low_ok,
            "cond5_close_ok": cond5_close_ok,
            "cond6_strength_ok": cond6_strength_ok,
            "cond7_prog_ok": cond7_prog_ok,
            "cond8_ma_align_ok": cond8_ma_align_ok,
        },
        "price": round(curr_close, 0),
        "change_pct": chg_pct,
        "avg_daily_volume": int(round(avg_daily_vol)),
        "today_volume": vols[-1],
        "net_income_100m": round(float(net_income_100m), 1) if net_income_100m is not None else None,
        "quarter_label": fund_flow.get("quarter_label") or "직전분기",
        "low_vs_ma": {
            "ma5_pct": round(low_vs_ma5, 2),
            "ma10_pct": round(low_vs_ma10, 2),
            "ma20_pct": round(low_vs_ma20, 2),
        },
        "close_vs_ma": {
            "ma5_pct": round(close_vs_ma5, 2),
            "ma10_pct": round(close_vs_ma10, 2),
            "ma20_pct": round(close_vs_ma20, 2),
        },
        "exec_strength": round(float(exec_strength), 1),
        "program_net_3d_qty": int(prog_net_3d) if prog_net_3d is not None else None,
        "ma": {
            "5": round(ma5, 0),
            "10": round(ma10, 0),
            "20": round(ma20, 0),
            "60": round(ma60, 0),
            "120": round(ma120, 0),
        },
    }


@stock_router.get("/screen-focus10")
async def screen_focus10_8_conditions(symbols: Optional[str] = Query(default=None)):
    """
    슬롯 지정 10종목 중 6대 복합 조건(직전 분기 당기순이익 조건 제외)에 부합하는 종목 검색 엔드포인트
    """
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

    sem = asyncio.Semaphore(5)

    async def _evaluate_slot(idx: int, item: dict, client: httpx.AsyncClient) -> dict:
        async with sem:
            try:
                daily_task = fetch_kr_stock_candles(item["symbol"], "1d", "1y", client)
                flow_task = fetch_naver_fundamental_and_flow(item["code"], client)
                daily_data, fund_flow = await asyncio.gather(daily_task, flow_task)
                candles = daily_data.get("candles") or []
                return evaluate_focus10_8_conditions(item, idx + 1, candles, fund_flow)
            except Exception as e:
                return {
                    "slot": idx + 1,
                    "symbol": item["symbol"],
                    "code": item.get("code", ""),
                    "name": item.get("name", ""),
                    "market": item.get("market", "KOSPI"),
                    "sector": item.get("sector", "지정종목"),
                    "matched": False,
                    "passed_count": 0,
                    "total_conditions": 6,
                    "fail_reasons": [f"조회 오류: {str(e)[:40]}"],
                }

    async with httpx.AsyncClient(headers=YAHOO_HEADERS, timeout=16.0, follow_redirects=True) as client:
        evaluated_all = await asyncio.gather(*[
            _evaluate_slot(idx, item, client) for idx, item in enumerate(watchlist[:MAX_WATCHLIST_STOCKS])
        ])

    evaluated_all = list(evaluated_all)
    matched_stocks = [r for r in evaluated_all if r.get("matched")]

    return {
        "status": "success",
        "scanned_at": datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S KST"),
        "slot_total": len(evaluated_all),
        "matched_count": len(matched_stocks),
        "criteria_summary": [
            "① 일일 평균거래량 50,000주 이상",
            "② 5·10·20일선 대비 저가 등락률 -10% ~ +30%",
            "③ 5·10·20일선 대비 종가 등락률 +5% ~ +100%",
            "④ 체결강도 범위 70% ~ 500%",
            "⑤ 직전 3일간 프로그램 매매 순매수 1,000주 이상",
            "⑥ 주가 >= 5일선 >= 10일선 >= 20일선 >= 60일선 >= 120일선",
        ],
        "matched_stocks": matched_stocks,
        "all_evaluated": evaluated_all,
    }


@stock_router.get("/search")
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
        return {"status": "ok", "results": hits[:15]}


@stock_router.get("/candles")
async def get_korean_stock_candles_endpoint(
    symbol: str = Query(..., description="종목코드 또는 심볼 (예: 005930, 005930.KS)"),
    interval: str = Query(default="1d", description="1d 또는 1wk"),
    range_str: str = Query(default="2y", description="조회 기간 (예: 2y, 5y)"),
):
    sym = normalize_kr_symbol(symbol)
    async with httpx.AsyncClient(headers=YAHOO_HEADERS, timeout=14.0, follow_redirects=True) as client:
        data = await fetch_kr_stock_candles(sym, interval, range_str, client)
        return {"status": "ok", "symbol": sym, **data}


@stock_router.get("/watchlist")
async def get_stocks_watchlist(pull: bool = Query(default=True)):
    _refresh_github_env()
    now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
    pulled_from_github = False
    pull_status = "skipped"
    has_local_before = has_saved_stock_watchlist_file()
    local_before = load_stock_watchlist() if has_local_before else []

    if STOCK_WATCHLIST_SYNC_STATE["enabled"] and (pull or not has_local_before):
        remote_wl, remote_sha, p_status, p_err = await github_pull_json_file_ex(GITHUB_STOCK_WATCHLIST_PATH)
        pull_status = p_status
        if p_status == "ok" and isinstance(remote_wl, list) and remote_wl:
            normalized_remote = _normalize_watchlist_items(remote_wl)
            if normalized_remote:
                # 원격이 기본값이고 로컬에 커스텀 슬롯이 있으며 pending_push가 있으면 로컬 우선 복구
                if (
                    _is_default_watchlist(normalized_remote)
                    and has_local_before
                    and not _is_default_watchlist(local_before)
                    and STOCK_WATCHLIST_SYNC_STATE.get("pending_push")
                ):
                    save_stock_watchlist(local_before)
                    await _push_watchlist_ex(local_before, "chore(stocks): restore custom watchlist after sleep")
                else:
                    save_stock_watchlist(normalized_remote)
                    pulled_from_github = True
                    STOCK_WATCHLIST_SYNC_STATE.update({
                        "last_pull_at": now_str,
                        "last_pull_ok": True,
                        "pull_status": "ok",
                        "last_sha": remote_sha,
                        "last_source": "github",
                        "last_error": None,
                    })
        elif p_status == "not_found":
            STOCK_WATCHLIST_SYNC_STATE.update({
                "last_pull_at": now_str,
                "last_pull_ok": True,
                "pull_status": "not_found",
                "last_sha": None,
                "last_error": p_err,
            })
            if has_local_before and not _is_default_watchlist(local_before):
                await _push_watchlist_ex(local_before, "chore(stocks): seed custom watchlist to GitHub")
        else:
            STOCK_WATCHLIST_SYNC_STATE.update({
                "last_pull_at": now_str,
                "last_pull_ok": False,
                "pull_status": "error",
                "last_error": p_err or "GitHub 슬롯 조회 실패",
            })

    if STOCK_WATCHLIST_SYNC_STATE["enabled"] and STOCK_WATCHLIST_SYNC_STATE.get("pending_push"):
        cur_wl = load_stock_watchlist()
        if cur_wl:
            await _push_watchlist_ex(cur_wl, "chore(stocks): retry pending watchlist push after wake")

    has_local_file = has_saved_stock_watchlist_file()
    wl = load_stock_watchlist()
    is_default = _is_default_watchlist(wl)
    if pulled_from_github:
        source = "github"
    elif has_local_file:
        source = "local"
    else:
        source = "default"
    STOCK_WATCHLIST_SYNC_STATE["last_source"] = source
    return {
        "status": "ok",
        "count": len(wl),
        "max_limit": MAX_WATCHLIST_STOCKS,
        "source": source,
        "is_default": is_default,
        "pull_status": pull_status,
        "github_sync": dict(STOCK_WATCHLIST_SYNC_STATE),
        "watchlist": wl,
    }


async def _push_watchlist_ex(watchlist: List[dict], commit_msg: str) -> bool:
    if not STOCK_WATCHLIST_SYNC_STATE["enabled"]:
        STOCK_WATCHLIST_SYNC_STATE["pending_push"] = True
        return False
    now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
    ok, new_sha, _code, err = await github_push_json_file_ex(
        GITHUB_STOCK_WATCHLIST_PATH,
        watchlist,
        commit_msg,
        known_sha=STOCK_WATCHLIST_SYNC_STATE.get("last_sha"),
        max_retries=3,
        retry_on_conflict=True,
    )
    STOCK_WATCHLIST_SYNC_STATE.update({
        "last_push_at": now_str,
        "last_push_ok": ok,
        "last_sha": new_sha or STOCK_WATCHLIST_SYNC_STATE.get("last_sha"),
        "pending_push": not ok,
        "last_error": None if ok else err,
    })
    return ok


@stock_router.post("/watchlist")
async def add_stock_to_watchlist(req: WatchlistAddRequest, background_tasks: BackgroundTasks):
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
    await _push_watchlist_ex(
        updated,
        f"feat(stocks): add watchlist {info['name']} ({info['symbol']})",
    )
    return {
        "status": "success",
        "stock": info,
        "count": len(updated),
        "max_limit": MAX_WATCHLIST_STOCKS,
        "watchlist": updated,
    }


@stock_router.post("/watchlist/sync")
async def sync_stocks_watchlist(req: WatchlistSyncRequest):
    normalized = _normalize_watchlist_items(req.watchlist)
    save_stock_watchlist(normalized)
    github_pushed = False
    if STOCK_WATCHLIST_SYNC_STATE["enabled"]:
        github_pushed = await _push_watchlist_ex(
            normalized,
            "chore(stocks): sync watchlist slots",
        )
    return {
        "status": "success",
        "github_pushed": github_pushed,
        "count": len(normalized),
        "max_limit": MAX_WATCHLIST_STOCKS,
        "github_sync": dict(STOCK_WATCHLIST_SYNC_STATE),
        "watchlist": normalized,
    }


@stock_router.delete("/watchlist/{symbol}")
async def remove_stock_from_watchlist(symbol: str, background_tasks: BackgroundTasks):
    sym = normalize_kr_symbol(symbol)
    wl = [x for x in load_stock_watchlist() if x["symbol"] != sym]
    save_stock_watchlist(wl)
    await _push_watchlist_ex(
        wl,
        f"chore(stocks): remove watchlist {sym}",
    )
    return {
        "status": "success",
        "count": len(wl),
        "max_limit": MAX_WATCHLIST_STOCKS,
        "watchlist": wl,
    }


@stock_router.get("/learning")
async def get_stock_learning_corpus(pull: bool = Query(default=True)):
    async with _get_stock_learning_lock():
        merged_model, source, pull_status, remote_sha, remote_raw = await _pull_and_merge_learning_locked(
            force_pull=bool(pull and STOCK_LEARNING_SYNC_STATE["enabled"])
        )
        if (
            pull
            and STOCK_LEARNING_SYNC_STATE["enabled"]
            and STOCK_LEARNING_SYNC_STATE.get("pending_push")
            and pull_status in ("ok", "not_found")
            and has_saved_learning_data(merged_model)
        ):
            _ok, merged_model, _pst, _perr = await _push_merged_learning_with_conflict_retry(
                merged_model,
                f"chore(stocks-ai): auto-reconcile pending learning corpus ({len(merged_model.get('history') or [])} records)",
                known_sha=remote_sha,
            )
            if _ok:
                source = "github"

        has_data = has_saved_learning_data(merged_model)
        summary = build_learning_corpus_summary(merged_model)
        return {
            "status": "success",
            "source": source,
            "is_default": not has_data,
            "has_data": has_data,
            "pull_status": pull_status,
            "github_sync": dict(STOCK_LEARNING_SYNC_STATE),
            "model": merged_model,
            "summary": summary,
        }


@stock_router.post("/learning/sync")
async def sync_stock_learning_corpus(req: Optional[TrendLearningImportRequest] = None):
    want_push = (not req) or bool(req.push_github)
    client_model = req.model if (req and isinstance(req.model, dict)) else None

    async with _get_stock_learning_lock():
        merged_model, source, pull_status, remote_sha, remote_raw = await _pull_and_merge_learning_locked(
            local_extra_model=client_model,
            force_pull=True,
        )
        has_data = has_saved_learning_data(merged_model)
        saved_model = save_stock_learning(merged_model) if has_data else merged_model

        pushed = False
        push_status = "skipped"
        push_error = None

        if want_push:
            if not STOCK_LEARNING_SYNC_STATE["enabled"]:
                push_status = "disabled"
                push_error = "GitHub 환경변수 미설정"
                if has_data:
                    STOCK_LEARNING_SYNC_STATE["pending_push"] = True
            elif pull_status == "error":
                push_status = "skipped_remote_error"
                push_error = STOCK_LEARNING_SYNC_STATE.get("last_error") or "GitHub 원격 조회 오류"
                if has_data:
                    STOCK_LEARNING_SYNC_STATE["pending_push"] = True
            elif not has_data:
                push_status = "skipped_empty"
                push_error = "저장할 학습자료가 없어 원격 덮어쓰기를 건너뛰었습니다"
            else:
                pushed, saved_model, push_status, push_error = await _push_merged_learning_with_conflict_retry(
                    saved_model,
                    f"chore(stocks-ai): sync accumulated learning corpus ({len(saved_model.get('history') or [])} records)",
                    known_sha=remote_sha,
                )
                if pushed:
                    source = "github"

        has_data = has_saved_learning_data(saved_model)
        summary = build_learning_corpus_summary(saved_model)
        return {
            "status": "success",
            "github_pushed": pushed,
            "push_status": push_status,
            "push_error": push_error,
            "pending_push": bool(STOCK_LEARNING_SYNC_STATE.get("pending_push")),
            "source": source,
            "is_default": not has_data,
            "has_data": has_data,
            "pull_status": pull_status,
            "github_sync": dict(STOCK_LEARNING_SYNC_STATE),
            "model": saved_model,
            "summary": summary,
        }


@stock_router.get("/scan")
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

    shared_learning_model = await _ensure_learning_hydrated_if_empty()
    corpus_summary = build_learning_corpus_summary(shared_learning_model)
    sem = asyncio.Semaphore(3)

    async def _scan_one(item: dict, client: httpx.AsyncClient) -> Optional[dict]:
        async with sem:
            try:
                daily_task = fetch_kr_stock_candles(item["symbol"], "1d", "2y", client)
                weekly_task = fetch_kr_stock_candles(item["symbol"], "1wk", "5y", client)
                daily_data, weekly_data = await asyncio.gather(daily_task, weekly_task)
                res = analyze_daily_ma_structure(item, daily_data)
                if res:
                    wk_ma = analyze_weekly_ma_structure(weekly_data.get("candles") or [], res["price"])
                    res["weekly_ma"] = wk_ma["ma"]
                    res["weekly_tags"] = wk_ma["tags"]
                    res["weekly_status_label"] = wk_ma["status_label"]
                    try:
                        wk_candles = weekly_data.get("candles") or daily_data.get("candles") or []
                        wk_ch = compute_weekly_trend_channel(
                            item["symbol"],
                            wk_candles,
                            shared_learning_model,
                            sector=item.get("sector", ""),
                            include_history=False,
                        )
                        res["trend_channel_summary"] = wk_ch.get("summary") or {}
                        res["trend_channel_params"] = wk_ch.get("params") or {}
                        res["trend_alerts"] = wk_ch.get("trend_alerts") or []
                        res["is_lower_rebound"] = bool((wk_ch.get("summary") or {}).get("is_lower_rebound"))
                        res["is_upper_breakout"] = bool((wk_ch.get("summary") or {}).get("is_upper_breakout"))
                        res["breakout_prediction"] = wk_ch.get("breakout_prediction") or {}
                        res["buy_recommendation"] = wk_ch.get("buy_recommendation") or {}
                    except Exception:
                        res["trend_channel_summary"] = {}
                        res["trend_channel_params"] = {}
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
        "learning_summary": corpus_summary,
    }


@stock_router.get("/analyze")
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
            daily_task = fetch_kr_stock_candles(info["symbol"], "1d", "2y", client)
            weekly_task = fetch_kr_stock_candles(info["symbol"], "1wk", "5y", client)
            daily_data, weekly_data = await asyncio.gather(daily_task, weekly_task)

        daily_analysis = analyze_daily_ma_structure(info, daily_data)
        learning_model = await _ensure_learning_hydrated_if_empty()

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
            sector=info.get("sector", ""),
            include_history=True,
        )

        corpus_summary = build_learning_corpus_summary(learning_model)

        return {
            "status": "success",
            "stock": info,
            "daily": daily_analysis,
            "weekly": weekly_analysis,
            "learning_state": {
                "global": learning_model.get("global_params"),
                "symbol": (learning_model.get("symbols") or {}).get(info["symbol"]),
                "recent_history": (learning_model.get("history") or [])[-20:][::-1],
                "summary": corpus_summary,
            },
        }
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"종목 상세 분석 서버 처리 오류: {str(e)}")


@stock_router.post("/learn")
async def save_stock_channel_learning(req: TrendFeedbackRequest):
    sym = normalize_kr_symbol(req.symbol)
    now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")

    breakout_snap = None
    try:
        async with httpx.AsyncClient(headers=YAHOO_HEADERS, timeout=12.0, follow_redirects=True) as _c:
            _wk = await fetch_kr_stock_candles(sym, "1wk", "5y", _c)
            _candles = _wk.get("candles") or []
            if _candles:
                breakout_snap = extract_breakout_indicator_snapshot(_candles)
    except Exception:
        breakout_snap = None

    wl_match = next((x for x in load_stock_watchlist() if x["symbol"] == sym), None)
    sector_val = (req.sector or (wl_match.get("sector") if wl_match else "") or "지정종목").strip()
    regime_val = (req.regime or "").strip()
    if not regime_val:
        regime_val = "uptrend" if req.slope_bias > 0.05 else ("downtrend" if req.slope_bias < -0.05 else "sideways")

    async with _get_stock_learning_lock():
        model, source, pull_status, remote_sha, _remote_raw = await _pull_and_merge_learning_locked(
            force_pull=STOCK_LEARNING_SYNC_STATE["enabled"]
        )

        sym_entry = dict(model["symbols"].get(sym) or {
            "symbol": sym,
            "name": req.name or (wl_match.get("name") if wl_match else sym),
            "sector": sector_val,
            "lookback_weeks": req.lookback_weeks,
            "upper_mult": req.upper_mult,
            "lower_mult": req.lower_mult,
            "slope_bias": req.slope_bias,
            "anchor_shift_pct": req.anchor_shift_pct,
            "feedback_count": 0,
        })
        sym_lr = 0.65
        if int(sym_entry.get("feedback_count") or 0) == 0:
            sym_entry["upper_mult"] = round(req.upper_mult, 4)
            sym_entry["lower_mult"] = round(req.lower_mult, 4)
            sym_entry["slope_bias"] = round(req.slope_bias, 4)
            sym_entry["anchor_shift_pct"] = round(req.anchor_shift_pct, 3)
            sym_entry["lookback_weeks"] = int(req.lookback_weeks)
        else:
            sym_entry["upper_mult"] = round(float(sym_entry["upper_mult"]) * (1 - sym_lr) + req.upper_mult * sym_lr, 4)
            sym_entry["lower_mult"] = round(float(sym_entry["lower_mult"]) * (1 - sym_lr) + req.lower_mult * sym_lr, 4)
            sym_entry["slope_bias"] = round(float(sym_entry["slope_bias"]) * (1 - sym_lr) + req.slope_bias * sym_lr, 4)
            sym_entry["anchor_shift_pct"] = round(float(sym_entry.get("anchor_shift_pct", 0.0)) * (1 - sym_lr) + req.anchor_shift_pct * sym_lr, 3)
            sym_entry["lookback_weeks"] = int(round(float(sym_entry.get("lookback_weeks", 52)) * (1 - sym_lr) + req.lookback_weeks * sym_lr))

        sym_entry["name"] = req.name or sym_entry.get("name") or sym
        sym_entry["sector"] = sector_val
        if isinstance(req.custom_lines, dict):
            sym_entry["custom_lines"] = req.custom_lines
        sym_entry["feedback_count"] = int(sym_entry.get("feedback_count", 0)) + 1
        sym_entry["updated_at"] = now_str
        model["symbols"][sym] = sym_entry

        model["history"].append({
            "timestamp": now_str,
            "symbol": sym,
            "name": sym_entry["name"],
            "sector": sector_val,
            "regime": regime_val,
            "lookback_weeks": int(req.lookback_weeks),
            "upper_mult": round(req.upper_mult, 3),
            "lower_mult": round(req.lower_mult, 3),
            "slope_bias": round(req.slope_bias, 3),
            "anchor_shift_pct": round(req.anchor_shift_pct, 2),
            "note": req.note or "사용자 상·하한 채널 피벗 보정 학습",
            "custom_lines": req.custom_lines if isinstance(req.custom_lines, dict) else None,
        })

        if breakout_snap:
            try:
                update_breakout_memory_with_sample(
                    model, sym, sym_entry["name"], breakout_snap, now_str, source="channel_learning"
                )
            except Exception:
                pass

        saved_model = save_stock_learning(model)

        github_pushed = False
        push_status = "disabled"
        push_error = None
        if not STOCK_LEARNING_SYNC_STATE["enabled"]:
            push_status = "disabled"
            push_error = "GitHub 환경변수 미설정"
            STOCK_LEARNING_SYNC_STATE["pending_push"] = True
        elif pull_status == "error":
            push_status = "skipped_remote_error"
            push_error = STOCK_LEARNING_SYNC_STATE.get("last_error") or "GitHub 원격 조회 실패"
            STOCK_LEARNING_SYNC_STATE["pending_push"] = True
        else:
            github_pushed, saved_model, push_status, push_error = await _push_merged_learning_with_conflict_retry(
                saved_model,
                f"chore(stocks-ai): learn weekly channel weights for {sym_entry['name']} ({sym})",
                known_sha=remote_sha,
            )
            if github_pushed:
                source = "github"

        latest_sym_entry = (saved_model.get("symbols") or {}).get(sym) or sym_entry
        corpus_summary = build_learning_corpus_summary(saved_model)
        has_data = has_saved_learning_data(saved_model)

        return {
            "status": "success",
            "github_pushed": github_pushed,
            "push_status": push_status,
            "push_error": push_error,
            "pending_push": bool(STOCK_LEARNING_SYNC_STATE.get("pending_push")),
            "source": source,
            "is_default": not has_data,
            "has_data": has_data,
            "github_sync": dict(STOCK_LEARNING_SYNC_STATE),
            "model": saved_model,
            "learning_state": {
                "global": saved_model["global_params"],
                "symbol": latest_sym_entry,
                "recent_history": (saved_model["history"] or [])[-20:][::-1],
                "summary": corpus_summary,
            },
        }


# ==================== 엔트리포인트 & 독립 라우터 등록 ====================

SERVICE_WORKER_JS = f"""
const CACHE_NAME = 'jccorp-shell-{APP_VERSION}';
const SHELL_URL = '/';
const NETWORK_TIMEOUT_MS = 1800;

async function fetchAndCacheIfValid(request) {{
    const res = await fetch(request, {{ cache: 'no-store', credentials: 'same-origin' }});
    if (!res || res.status !== 200) return {{ res, valid: false }};
    const ct = (res.headers.get('content-type') || '').toLowerCase();
    if (!ct.includes('text/html')) return {{ res, valid: false }};
    const bodyText = await res.clone().text();
    const isAppShell = bodyText.includes('id="tradeTab"') && bodyText.includes('id="appVersionDisplay"');
    if (isAppShell) {{
        try {{
            const cache = await caches.open(CACHE_NAME);
            await cache.put(SHELL_URL, new Response(bodyText, {{
                status: 200,
                headers: {{ 'Content-Type': 'text/html; charset=utf-8' }}
            }}));
        }} catch (e) {{}}
    }}
    return {{ res, valid: isAppShell }};
}}

self.addEventListener('install', (event) => {{
    self.skipWaiting();
    event.waitUntil((async () => {{
        try {{
            await fetchAndCacheIfValid(new Request(SHELL_URL, {{ cache: 'no-store', credentials: 'same-origin' }}));
        }} catch (e) {{}}
    }})());
}});

self.addEventListener('activate', (event) => {{
    event.waitUntil((async () => {{
        try {{
            const keys = await caches.keys();
            await Promise.all(
                keys
                    .filter((k) => k.startsWith('jccorp-shell-') && k !== CACHE_NAME)
                    .map((k) => caches.delete(k))
            );
        }} catch (e) {{}}
        await self.clients.claim();
    }})());
}});

self.addEventListener('fetch', (event) => {{
    const req = event.request;
    if (req.method !== 'GET') return;
    let url;
    try {{
        url = new URL(req.url);
    }} catch (e) {{
        return;
    }}
    if (url.origin !== self.location.origin) return;
    if (url.pathname.startsWith('/api/') || url.pathname === '/health' || url.pathname === '/sw.js') return;
    if (url.pathname !== '/') return;

    const networkPromise = fetchAndCacheIfValid(req)
        .then((result) => result)
        .catch(() => ({{ res: null, valid: false }}));

    event.waitUntil(networkPromise);

    event.respondWith((async () => {{
        const cache = await caches.open(CACHE_NAME);
        const cached = await cache.match(SHELL_URL);

        if (!cached) {{
            const net = await networkPromise;
            if (net && net.res) return net.res;
            return new Response('서버에 연결할 수 없습니다. 잠시 후 새로고침해 주세요.', {{
                status: 503,
                headers: {{ 'Content-Type': 'text/plain; charset=utf-8' }}
            }});
        }}

        let timerId = null;
        const timeoutPromise = new Promise((resolve) => {{
            timerId = setTimeout(() => resolve({{ res: null, valid: false, timedOut: true }}), NETWORK_TIMEOUT_MS);
        }});

        const raceResult = await Promise.race([
            networkPromise.finally(() => {{ if (timerId) clearTimeout(timerId); }}),
            timeoutPromise
        ]);

        if (raceResult && raceResult.valid && raceResult.res) {{
            return raceResult.res;
        }}
        return cached;
    }})());
}});
""".strip() + "\n"


@app.api_route("/", methods=["GET", "HEAD"], response_class=HTMLResponse)
async def home(request: Request):
    headers = {
        "Cache-Control": "no-store, no-cache, must-revalidate, max-age=0",
        "Pragma": "no-cache",
        "Expires": "0",
    }
    if request.method == "HEAD":
        return Response(status_code=200, media_type="text/html; charset=utf-8", headers=headers)
    try:
        today = datetime.now(KST).date()
        default_date = today.isoformat()
        html_content = load_index_html(default_date)
        return HTMLResponse(content=html_content, headers=headers)
    except Exception as e:
        return HTMLResponse(content=f"<h3>서버 내부 오류: {str(e)}</h3>", status_code=500)


@app.get("/sw.js")
async def service_worker():
    return Response(
        content=SERVICE_WORKER_JS,
        media_type="application/javascript; charset=utf-8",
        headers={
            "Cache-Control": "no-cache, no-store, must-revalidate",
            "Pragma": "no-cache",
            "Expires": "0",
            "Service-Worker-Allowed": "/",
        },
    )


@app.api_route("/health", methods=["GET", "HEAD"])
async def health_check(request: Request):
    if request.method == "HEAD":
        return Response(status_code=200)
    return {
        "status": "ok",
        "isolated_modules": ["trade_mlcc_router", "purchase_cost_router", "stock_router", "stock_account_router"],
        "version": APP_VERSION,
        "logo_configured": bool(LOGO_DATA_URI),
        "excel_export_enabled": HAS_OPENPYXL,
        "github_sync": GITHUB_SYNC_STATE,
        "stock_watchlist_sync": STOCK_WATCHLIST_SYNC_STATE,
        "stock_learning_sync": STOCK_LEARNING_SYNC_STATE,
    }


# ==================== [모듈 C] 매입원가관리 완전 독립 APIRouter 모듈 ====================

purchase_cost_router = APIRouter(prefix="/api/purchase-costs", tags=["purchase_costs"])


class PurchaseCostRequest(BaseModel):
    id: Optional[str] = None
    part_name: str
    receipt_date: str
    vendor: str
    cost_currency: str = "JPY"
    cost_amount: float
    cost_krw: Optional[float] = None
    is_krw_manual: Optional[bool] = False
    applied_fx_rate: Optional[float] = None
    reel_unit: Optional[str] = ""
    lead_time: Optional[str] = ""
    notes: Optional[str] = ""
    created_seq: Optional[int] = None


class PurchaseCostUpdateRequest(BaseModel):
    part_name: str
    receipt_date: str
    vendor: str
    cost_currency: str = "JPY"
    cost_amount: float
    cost_krw: Optional[float] = None
    is_krw_manual: Optional[bool] = False
    applied_fx_rate: Optional[float] = None
    reel_unit: Optional[str] = ""
    lead_time: Optional[str] = ""
    notes: Optional[str] = ""


class PurchaseCostSyncBulkRequest(BaseModel):
    items: List[dict]
    deleted_ids: Optional[List[str]] = []


class PurchaseCostImportExcelRequest(BaseModel):
    items: List[dict]


def _load_deleted_pc_ids() -> set[str]:
    if os.path.exists(DELETED_PC_IDS_FILE):
        try:
            with open(DELETED_PC_IDS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list):
                    return {str(x) for x in data if x}
        except Exception:
            pass
    return set()


def _save_deleted_pc_ids(ids: set[str]) -> None:
    try:
        parent = os.path.dirname(DELETED_PC_IDS_FILE)
        if parent:
            os.makedirs(parent, exist_ok=True)
        with open(DELETED_PC_IDS_FILE, "w", encoding="utf-8") as f:
            json.dump(sorted(ids), f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"Deleted PC IDs save warning: {e}")


DELETED_PC_IDS: set[str] = _load_deleted_pc_ids()


def _read_json_pc(path: str) -> List[dict]:
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list):
                    return data
        except Exception:
            pass
    return []


def _merge_pc_lists(*lists: List[dict]) -> List[dict]:
    merged_by_id = {}
    for p_list in lists:
        if not p_list:
            continue
        for item in p_list:
            if not isinstance(item, dict):
                continue
            iid = str(item.get("id") or "")
            key = iid if iid else f"{item.get('part_name','')}_{item.get('receipt_date','')}_{item.get('vendor','')}_{item.get('created_at','')}"
            existing = merged_by_id.get(key)
            if not existing:
                merged_by_id[key] = item
            else:
                prev_ts = existing.get("updated_at") or existing.get("created_at") or ""
                curr_ts = item.get("updated_at") or item.get("created_at") or ""
                if curr_ts >= prev_ts:
                    merged_by_id[key] = item
    return list(merged_by_id.values())


def sort_purchase_costs(items: List[dict]) -> List[dict]:
    by_date_desc = sorted(
        items,
        key=lambda x: (
            str(x.get("receipt_date") or ""),
            int(x.get("created_seq") or 0),
            str(x.get("created_at") or ""),
            str(x.get("id") or ""),
        ),
        reverse=True,
    )
    return sorted(by_date_desc, key=lambda x: str(x.get("part_name") or "").strip().lower())


def load_purchase_costs() -> List[dict]:
    primary = _read_json_pc(PURCHASE_COSTS_FILE)
    backup = _read_json_pc(BACKUP_PURCHASE_COSTS_FILE)
    tmp_bak = _read_json_pc(TMP_PURCHASE_COSTS_FILE)
    merged = _merge_pc_lists(backup, tmp_bak, primary)
    if DELETED_PC_IDS:
        merged = [x for x in merged if str(x.get("id")) not in DELETED_PC_IDS]
    return sort_purchase_costs(merged)


def save_purchase_costs(items: List[dict]) -> None:
    payload = json.dumps(items, ensure_ascii=False, indent=2)
    for target in {PURCHASE_COSTS_FILE, BACKUP_PURCHASE_COSTS_FILE, TMP_PURCHASE_COSTS_FILE}:
        try:
            parent = os.path.dirname(target)
            if parent:
                os.makedirs(parent, exist_ok=True)
            tmp_path = f"{target}.tmp.{os.getpid()}"
            with open(tmp_path, "w", encoding="utf-8") as f:
                f.write(payload)
            os.replace(tmp_path, target)
        except Exception as e:
            print(f"Purchase cost save warning ({target}): {e}")


def extract_pc_part_names(items: List[dict]) -> List[dict]:
    stats: dict[str, dict] = {}
    for it in sort_purchase_costs(items):
        p_name = str(it.get("part_name") or "").strip()
        if not p_name:
            continue
        vendor = str(it.get("vendor") or "").strip()
        r_date = str(it.get("receipt_date") or "").strip()
        if p_name not in stats:
            stats[p_name] = {
                "part_name": p_name,
                "count": 1,
                "latest_date": r_date,
                "latest_vendor": vendor,
                "vendors": [vendor] if vendor else [],
            }
        else:
            entry = stats[p_name]
            entry["count"] += 1
            if vendor and vendor not in entry["vendors"]:
                entry["vendors"].append(vendor)
            if r_date and (not entry["latest_date"] or r_date > entry["latest_date"]):
                entry["latest_date"] = r_date
            if vendor:
                entry["latest_vendor"] = vendor
    return list(stats.values())


@purchase_cost_router.get("")
async def get_purchase_costs(part_name: Optional[str] = Query(default=None), pull: bool = Query(default=True)):
    if pull and PC_SYNC_STATE["enabled"]:
        now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
        remote_items, _ = await github_pull_json_file(GITHUB_PURCHASE_COSTS_PATH)
        if isinstance(remote_items, list):
            local_before = load_purchase_costs()
            merged = _merge_pc_lists(local_before, remote_items)
            if DELETED_PC_IDS:
                merged = [x for x in merged if str(x.get("id")) not in DELETED_PC_IDS]
            save_purchase_costs(merged)
            PC_SYNC_STATE.update({"last_pull_at": now_str, "last_pull_ok": True, "last_error": None})

    all_items = load_purchase_costs()
    part_summary = extract_pc_part_names(all_items)
    visible = all_items
    if part_name:
        visible = [x for x in all_items if str(x.get("part_name") or "").strip() == part_name.strip()]
    return {
        "status": "ok",
        "items": sort_purchase_costs(visible),
        "part_names": [p["part_name"] for p in part_summary],
        "part_summary": part_summary,
        "github_sync": PC_SYNC_STATE,
    }


@purchase_cost_router.post("")
async def create_purchase_cost(req: PurchaseCostRequest, background_tasks: BackgroundTasks):
    curr = req.cost_currency.upper()
    dec = 3 if curr == "JPY" else (6 if curr == "USD" else 2)
    amt_fmt = fmt_num(req.cost_amount, dec)

    rates = await get_current_rate_dict()
    fx_rate = req.applied_fx_rate
    if not fx_rate or fx_rate <= 0:
        fx_rate = rates["JPY_KRW"] if curr == "JPY" else (rates["USD_KRW"] if curr == "USD" else 1.0)

    if req.is_krw_manual and req.cost_krw is not None:
        krw_val = float(req.cost_krw)
    else:
        krw_val = req.cost_amount * fx_rate if curr != "KRW" else req.cost_amount

    item_id = req.id or datetime.now(KST).strftime("%Y%m%d%H%M%S%f")
    if str(item_id) in DELETED_PC_IDS:
        DELETED_PC_IDS.discard(str(item_id))
        _save_deleted_pc_ids(DELETED_PC_IDS)

    now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
    new_item = {
        "id": item_id,
        "part_name": req.part_name.strip(),
        "receipt_date": req.receipt_date,
        "vendor": req.vendor.strip(),
        "cost_currency": curr,
        "cost_amount": req.cost_amount,
        "cost_formatted": amt_fmt,
        "cost_krw": fmt_num(krw_val, 2),
        "cost_krw_raw": round(krw_val, 2),
        "is_krw_manual": bool(req.is_krw_manual),
        "applied_fx_rate": round(float(fx_rate), 6),
        "reel_unit": (req.reel_unit or "").strip(),
        "lead_time": (req.lead_time or "").strip(),
        "notes": (req.notes or "").strip(),
        "created_seq": req.created_seq,
        "created_at": now_str,
        "updated_at": now_str,
    }

    items = load_purchase_costs()
    items = [x for x in items if str(x.get("id")) != str(item_id)]
    items.append(new_item)
    save_purchase_costs(items)

    background_tasks.add_task(
        github_push_json_file,
        GITHUB_PURCHASE_COSTS_PATH,
        items,
        f"feat(purchase-costs): add {req.part_name} ({req.vendor})",
    )
    return {"status": "success", "item": new_item, "github_sync": PC_SYNC_STATE}


@purchase_cost_router.put("/{item_id}")
async def update_purchase_cost(item_id: str, req: PurchaseCostUpdateRequest, background_tasks: BackgroundTasks):
    items = load_purchase_costs()
    idx = next((i for i, x in enumerate(items) if str(x.get("id")) == str(item_id)), None)
    if idx is None:
        raise HTTPException(status_code=404, detail="해당 매입원가 내역을 찾을 수 없습니다.")

    curr = req.cost_currency.upper()
    dec = 3 if curr == "JPY" else (6 if curr == "USD" else 2)
    rates = await get_current_rate_dict()
    fx_rate = req.applied_fx_rate
    if not fx_rate or fx_rate <= 0:
        fx_rate = rates["JPY_KRW"] if curr == "JPY" else (rates["USD_KRW"] if curr == "USD" else 1.0)

    if req.is_krw_manual and req.cost_krw is not None:
        krw_val = float(req.cost_krw)
    else:
        krw_val = req.cost_amount * fx_rate if curr != "KRW" else req.cost_amount

    items[idx].update({
        "part_name": req.part_name.strip(),
        "receipt_date": req.receipt_date,
        "vendor": req.vendor.strip(),
        "cost_currency": curr,
        "cost_amount": req.cost_amount,
        "cost_formatted": fmt_num(req.cost_amount, dec),
        "cost_krw": fmt_num(krw_val, 2),
        "cost_krw_raw": round(krw_val, 2),
        "is_krw_manual": bool(req.is_krw_manual),
        "applied_fx_rate": round(float(fx_rate), 6),
        "reel_unit": (req.reel_unit or "").strip(),
        "lead_time": (req.lead_time or "").strip(),
        "notes": (req.notes or "").strip(),
        "updated_at": datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S"),
    })
    save_purchase_costs(items)
    background_tasks.add_task(
        github_push_json_file,
        GITHUB_PURCHASE_COSTS_PATH,
        items,
        f"chore(purchase-costs): update {req.part_name} ({req.vendor})",
    )
    return {"status": "success", "item": items[idx], "github_sync": PC_SYNC_STATE}


@purchase_cost_router.delete("/{item_id}")
async def delete_purchase_cost(item_id: str, background_tasks: BackgroundTasks):
    items = load_purchase_costs()
    new_items = [x for x in items if str(x.get("id")) != str(item_id)]
    if len(new_items) == len(items):
        raise HTTPException(status_code=404, detail="해당 매입원가 내역을 찾을 수 없습니다.")
    DELETED_PC_IDS.add(str(item_id))
    _save_deleted_pc_ids(DELETED_PC_IDS)
    save_purchase_costs(new_items)
    background_tasks.add_task(
        github_push_json_file,
        GITHUB_PURCHASE_COSTS_PATH,
        new_items,
        f"chore(purchase-costs): delete {item_id}",
    )
    return {"status": "success", "message": "매입원가 내역이 삭제되었습니다.", "github_sync": PC_SYNC_STATE}


@purchase_cost_router.post("/sync/push")
async def push_purchase_costs_sync(req: Optional[PurchaseCostSyncBulkRequest] = None):
    if req and req.deleted_ids:
        for did in req.deleted_ids:
            if did:
                DELETED_PC_IDS.add(str(did))
        _save_deleted_pc_ids(DELETED_PC_IDS)

    local_items = load_purchase_costs()
    if req and req.items:
        local_items = _merge_pc_lists(local_items, req.items)
    if DELETED_PC_IDS:
        local_items = [x for x in local_items if str(x.get("id")) not in DELETED_PC_IDS]
    save_purchase_costs(local_items)
    pushed = await github_push_json_file(GITHUB_PURCHASE_COSTS_PATH, local_items, "chore(purchase-costs): client sync push")
    return {
        "status": "success" if pushed else ("disabled" if not PC_SYNC_STATE["enabled"] else "error"),
        "pushed": pushed,
        "items": sort_purchase_costs(local_items),
        "github_sync": PC_SYNC_STATE,
    }


@purchase_cost_router.post("/import-bulk")
async def import_purchase_costs_bulk(req: PurchaseCostImportExcelRequest, background_tasks: BackgroundTasks):
    if not req.items:
        raise HTTPException(status_code=400, detail="업로드할 매입원가 데이터가 없습니다.")
    rates = await get_current_rate_dict()
    now_dt = datetime.now(KST)
    now_str = now_dt.strftime("%Y-%m-%d %H:%M:%S")
    existing_items = load_purchase_costs()
    # 업로드 전 GitHub 최신 목록을 먼저 병합하여 PC 입력 기존 항목 유실 방지
    if PC_SYNC_STATE["enabled"]:
        remote_items, _ = await github_pull_json_file(GITHUB_PURCHASE_COSTS_PATH)
        if isinstance(remote_items, list):
            existing_items = _merge_pc_lists(existing_items, remote_items)
            if DELETED_PC_IDS:
                existing_items = [x for x in existing_items if str(x.get("id")) not in DELETED_PC_IDS]
            PC_SYNC_STATE.update({"last_pull_at": now_str, "last_pull_ok": True, "last_error": None})
    max_seq = max((int(x.get("created_seq") or 0) for x in existing_items), default=0)
    imported = []
    for idx, raw in enumerate(req.items):
        if not isinstance(raw, dict):
            continue
        part_name = str(raw.get("part_name") or "").strip()
        receipt_date = str(raw.get("receipt_date") or "").strip()
        vendor = str(raw.get("vendor") or "").strip()
        if not part_name:
            continue
        if not receipt_date:
            receipt_date = datetime.now(KST).strftime("%Y-%m-%d")
        curr = str(raw.get("cost_currency") or "JPY").strip().upper()
        if curr not in ("JPY", "USD", "KRW"):
            curr = "JPY"
        dec = 3 if curr == "JPY" else (6 if curr == "USD" else 2)
        cost_amount = _to_float_safe(raw.get("cost_amount"), 0.0)
        fx_rate = _to_float_safe(raw.get("applied_fx_rate"), 0.0)
        if fx_rate <= 0:
            fx_rate = rates["JPY_KRW"] if curr == "JPY" else (rates["USD_KRW"] if curr == "USD" else 1.0)
        raw_krw = raw.get("cost_krw")
        is_manual = bool(raw.get("is_krw_manual")) or (raw_krw is not None and str(raw_krw).strip() != "")
        if is_manual and raw_krw is not None and _to_float_safe(raw_krw, 0.0) > 0:
            krw_val = _to_float_safe(raw_krw, 0.0)
        else:
            krw_val = cost_amount * fx_rate if curr != "KRW" else cost_amount
            is_manual = False
        max_seq += 1
        item_id = str(raw.get("id") or (now_dt + timedelta(microseconds=idx)).strftime("%Y%m%d%H%M%S%f"))
        if item_id in DELETED_PC_IDS:
            DELETED_PC_IDS.discard(item_id)
        imported.append({
            "id": item_id,
            "part_name": part_name,
            "receipt_date": receipt_date,
            "vendor": vendor,
            "cost_currency": curr,
            "cost_amount": cost_amount,
            "cost_formatted": fmt_num(cost_amount, dec),
            "cost_krw": fmt_num(krw_val, 2),
            "cost_krw_raw": round(krw_val, 2),
            "is_krw_manual": is_manual,
            "applied_fx_rate": round(float(fx_rate), 6),
            "reel_unit": str(raw.get("reel_unit") or "").strip(),
            "lead_time": str(raw.get("lead_time") or "").strip(),
            "notes": str(raw.get("notes") or "").strip(),
            "created_seq": max_seq,
            "created_at": now_str,
            "updated_at": now_str,
        })
    _save_deleted_pc_ids(DELETED_PC_IDS)
    merged = _merge_pc_lists(existing_items, imported)
    if DELETED_PC_IDS:
        merged = [x for x in merged if str(x.get("id")) not in DELETED_PC_IDS]
    merged = sort_purchase_costs(merged)
    save_purchase_costs(merged)
    github_pushed = False
    if PC_SYNC_STATE["enabled"]:
        ok, _new_sha, _code, err = await github_push_json_file_ex(
            GITHUB_PURCHASE_COSTS_PATH,
            merged,
            f"feat(purchase-costs): excel bulk import ({len(imported)} rows)",
        )
        github_pushed = bool(ok)
        PC_SYNC_STATE.update({
            "last_push_at": datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S"),
            "last_push_ok": github_pushed,
            "last_error": None if github_pushed else err,
        })
    return {
        "status": "success",
        "imported_count": len(imported),
        "total_count": len(merged),
        "items": merged,
        "github_pushed": github_pushed,
        "github_sync": PC_SYNC_STATE,
    }


async def _startup_sync_purchase_costs():
    try:
        local_items = load_purchase_costs()
        if PC_SYNC_STATE["enabled"]:
            remote_items, _ = await github_pull_json_file(GITHUB_PURCHASE_COSTS_PATH)
            if isinstance(remote_items, list):
                merged = _merge_pc_lists(local_items, remote_items)
                if DELETED_PC_IDS:
                    merged = [x for x in merged if str(x.get("id")) not in DELETED_PC_IDS]
                save_purchase_costs(merged)
                if len(merged) != len(remote_items):
                    await github_push_json_file(GITHUB_PURCHASE_COSTS_PATH, merged, "chore(purchase-costs): startup auto-sync push")
    except Exception as e:
        print(f"[Startup Warning - PurchaseCosts]: {e}")



# ==================== [모듈 D] 주식 매매 계좌 관리(매매일지 · 실현손익 집계) 독립 APIRouter ====================

stock_account_router = APIRouter(prefix="/api/stock-trades", tags=["stock_trades"])


class StockTradeRequest(BaseModel):
    id: Optional[str] = None
    trade_date: str
    stock_name: str
    stock_code: Optional[str] = ""
    account_name: Optional[str] = "기본계좌"
    trade_type: str = "매도"
    quantity: float = 0.0
    buy_price: float = 0.0
    sell_price: float = 0.0
    fee_tax: float = 0.0
    realized_amount: Optional[float] = None
    is_realized_manual: Optional[bool] = False
    notes: Optional[str] = ""


class StockTradeUpdateRequest(BaseModel):
    trade_date: str
    stock_name: str
    stock_code: Optional[str] = ""
    account_name: Optional[str] = "기본계좌"
    trade_type: str = "매도"
    quantity: float = 0.0
    buy_price: float = 0.0
    sell_price: float = 0.0
    fee_tax: float = 0.0
    realized_amount: Optional[float] = None
    is_realized_manual: Optional[bool] = False
    notes: Optional[str] = ""


class StockTradeSyncBulkRequest(BaseModel):
    items: List[dict]
    deleted_ids: Optional[List[str]] = []


def _load_deleted_st_ids() -> set[str]:
    if os.path.exists(DELETED_ST_IDS_FILE):
        try:
            with open(DELETED_ST_IDS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list):
                    return {str(x) for x in data if x}
        except Exception:
            pass
    return set()


def _save_deleted_st_ids(ids: set[str]) -> None:
    try:
        parent = os.path.dirname(DELETED_ST_IDS_FILE)
        if parent:
            os.makedirs(parent, exist_ok=True)
        with open(DELETED_ST_IDS_FILE, "w", encoding="utf-8") as f:
            json.dump(sorted(ids), f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"Deleted ST IDs save warning: {e}")


DELETED_ST_IDS: set[str] = _load_deleted_st_ids()


def _read_json_st(path: str) -> List[dict]:
    if os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list):
                    return data
        except Exception:
            pass
    return []


def _merge_st_lists(*lists: List[dict]) -> List[dict]:
    merged_by_id: dict[str, dict] = {}
    for s_list in lists:
        if not s_list:
            continue
        for item in s_list:
            if not isinstance(item, dict):
                continue
            iid = str(item.get("id") or "")
            key = iid if iid else f"{item.get('trade_date','')}_{item.get('stock_name','')}_{item.get('trade_type','')}_{item.get('created_at','')}"
            existing = merged_by_id.get(key)
            if not existing:
                merged_by_id[key] = item
            else:
                prev_ts = existing.get("updated_at") or existing.get("created_at") or ""
                curr_ts = item.get("updated_at") or item.get("created_at") or ""
                if curr_ts >= prev_ts:
                    merged_by_id[key] = item
    return list(merged_by_id.values())


def sort_stock_trades(items: List[dict]) -> List[dict]:
    return sorted(
        items,
        key=lambda x: (
            str(x.get("trade_date") or ""),
            str(x.get("updated_at") or x.get("created_at") or ""),
            str(x.get("id") or ""),
        ),
        reverse=True,
    )


def load_stock_trades() -> List[dict]:
    primary = _read_json_st(STOCK_TRADES_FILE)
    backup = _read_json_st(BACKUP_STOCK_TRADES_FILE)
    tmp_bak = _read_json_st(TMP_STOCK_TRADES_FILE)
    merged = _merge_st_lists(backup, tmp_bak, primary)
    if DELETED_ST_IDS:
        merged = [x for x in merged if str(x.get("id")) not in DELETED_ST_IDS]
    return sort_stock_trades(merged)


def save_stock_trades(items: List[dict]) -> None:
    payload = json.dumps(items, ensure_ascii=False, indent=2)
    for target in {STOCK_TRADES_FILE, BACKUP_STOCK_TRADES_FILE, TMP_STOCK_TRADES_FILE}:
        try:
            parent = os.path.dirname(target)
            if parent:
                os.makedirs(parent, exist_ok=True)
            tmp_path = f"{target}.tmp.{os.getpid()}"
            with open(tmp_path, "w", encoding="utf-8") as f:
                f.write(payload)
            os.replace(tmp_path, target)
        except Exception as e:
            print(f"Stock trade save warning ({target}): {e}")


def _compute_realized_metrics(
    trade_type: str,
    quantity: float,
    buy_price: float,
    sell_price: float,
    fee_tax: float,
    manual_realized: Optional[float],
    is_manual: bool,
) -> tuple[float, float, float, float]:
    buy_amt = quantity * buy_price
    sell_amt = quantity * sell_price
    if is_manual and manual_realized is not None:
        realized = float(manual_realized)
    elif trade_type == "매도":
        realized = sell_amt - buy_amt - fee_tax
    else:
        realized = 0.0
    return_rate = (realized / buy_amt * 100.0) if (buy_amt > 0 and trade_type == "매도") else 0.0
    return round(buy_amt, 0), round(sell_amt, 0), round(realized, 0), round(return_rate, 2)


def _aggregate_stock_trades(items: List[dict], year_filter: Optional[str] = None) -> dict:
    available_years = sorted(
        {str(x.get("trade_date") or "")[:4] for x in items if len(str(x.get("trade_date") or "")) >= 4},
        reverse=True,
    )
    target_items = items
    if year_filter and year_filter != "ALL":
        target_items = [x for x in items if str(x.get("trade_date") or "").startswith(year_filter)]

    weekly_map: dict[str, dict] = {}
    monthly_map: dict[str, dict] = {}
    quarterly_map: dict[str, dict] = {}
    total_realized = 0.0
    sell_count = 0
    win_count = 0

    for it in target_items:
        if str(it.get("trade_type") or "매도") != "매도":
            continue
        d_str = str(it.get("trade_date") or "").strip()
        try:
            dt = datetime.strptime(d_str, "%Y-%m-%d").date()
        except Exception:
            continue
        r_amt = float(it.get("realized_amount") or 0.0)
        total_realized += r_amt
        sell_count += 1
        if r_amt > 0:
            win_count += 1

        iso_year, iso_week, _ = dt.isocalendar()
        w_key = f"{iso_year}-W{iso_week:02d}"
        if w_key not in weekly_map:
            mon = dt - timedelta(days=dt.weekday())
            sun = mon + timedelta(days=6)
            weekly_map[w_key] = {
                "key": w_key,
                "label": f"{iso_year}년 {iso_week}주차 ({mon.strftime('%m/%d')}~{sun.strftime('%m/%d')})",
                "count": 0,
                "win_count": 0,
                "realized_amount": 0.0,
            }
        weekly_map[w_key]["count"] += 1
        if r_amt > 0:
            weekly_map[w_key]["win_count"] += 1
        weekly_map[w_key]["realized_amount"] += r_amt

        m_key = f"{dt.year}-{dt.month:02d}"
        if m_key not in monthly_map:
            monthly_map[m_key] = {
                "key": m_key,
                "label": f"{dt.year}년 {dt.month}월",
                "count": 0,
                "win_count": 0,
                "realized_amount": 0.0,
            }
        monthly_map[m_key]["count"] += 1
        if r_amt > 0:
            monthly_map[m_key]["win_count"] += 1
        monthly_map[m_key]["realized_amount"] += r_amt

        q_num = (dt.month - 1) // 3 + 1
        q_key = f"{dt.year}-Q{q_num}"
        if q_key not in quarterly_map:
            quarterly_map[q_key] = {
                "key": q_key,
                "label": f"{dt.year}년 {q_num}분기",
                "count": 0,
                "win_count": 0,
                "realized_amount": 0.0,
            }
        quarterly_map[q_key]["count"] += 1
        if r_amt > 0:
            quarterly_map[q_key]["win_count"] += 1
        quarterly_map[q_key]["realized_amount"] += r_amt

    return {
        "available_years": available_years,
        "annual_total": round(total_realized, 0),
        "sell_count": sell_count,
        "win_count": win_count,
        "win_rate": round((win_count / sell_count * 100.0), 1) if sell_count > 0 else 0.0,
        "weekly": [weekly_map[k] for k in sorted(weekly_map.keys())],
        "monthly": [monthly_map[k] for k in sorted(monthly_map.keys())],
        "quarterly": [quarterly_map[k] for k in sorted(quarterly_map.keys())],
    }


@stock_account_router.get("")
async def get_stock_trades(
    year: Optional[str] = Query(default=None),
    pull: bool = Query(default=True),
):
    if pull and ST_SYNC_STATE["enabled"]:
        now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
        remote_items, _ = await github_pull_json_file(GITHUB_STOCK_TRADES_PATH)
        if isinstance(remote_items, list):
            local_before = load_stock_trades()
            merged = _merge_st_lists(local_before, remote_items)
            if DELETED_ST_IDS:
                merged = [x for x in merged if str(x.get("id")) not in DELETED_ST_IDS]
            save_stock_trades(merged)
            ST_SYNC_STATE.update({"last_pull_at": now_str, "last_pull_ok": True, "last_error": None})

    all_items = load_stock_trades()
    summary = _aggregate_stock_trades(all_items, year_filter=year)
    visible = all_items
    if year and year != "ALL":
        visible = [x for x in all_items if str(x.get("trade_date") or "").startswith(year)]
    return {
        "status": "ok",
        "items": sort_stock_trades(visible),
        "summary": summary,
        "github_sync": ST_SYNC_STATE,
    }


@stock_account_router.post("")
async def create_stock_trade(req: StockTradeRequest, background_tasks: BackgroundTasks):
    buy_amt, sell_amt, realized, ret_rate = _compute_realized_metrics(
        req.trade_type,
        float(req.quantity or 0.0),
        float(req.buy_price or 0.0),
        float(req.sell_price or 0.0),
        float(req.fee_tax or 0.0),
        req.realized_amount,
        bool(req.is_realized_manual),
    )
    item_id = req.id or datetime.now(KST).strftime("%Y%m%d%H%M%S%f")
    if str(item_id) in DELETED_ST_IDS:
        DELETED_ST_IDS.discard(str(item_id))
        _save_deleted_st_ids(DELETED_ST_IDS)

    now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
    new_item = {
        "id": item_id,
        "trade_date": req.trade_date,
        "stock_name": req.stock_name.strip(),
        "stock_code": (req.stock_code or "").strip(),
        "account_name": (req.account_name or "기본계좌").strip(),
        "trade_type": req.trade_type.strip() or "매도",
        "quantity": float(req.quantity or 0.0),
        "buy_price": float(req.buy_price or 0.0),
        "sell_price": float(req.sell_price or 0.0),
        "fee_tax": float(req.fee_tax or 0.0),
        "buy_amount": buy_amt,
        "sell_amount": sell_amt,
        "realized_amount": realized,
        "is_realized_manual": bool(req.is_realized_manual),
        "return_rate": ret_rate,
        "notes": (req.notes or "").strip(),
        "created_at": now_str,
        "updated_at": now_str,
    }

    items = load_stock_trades()
    items = [x for x in items if str(x.get("id")) != str(item_id)]
    items.append(new_item)
    items = sort_stock_trades(items)
    save_stock_trades(items)

    background_tasks.add_task(
        github_push_json_file,
        GITHUB_STOCK_TRADES_PATH,
        items,
        f"feat(stock-trades): add {req.stock_name} ({req.trade_date})",
    )
    return {"status": "success", "item": new_item, "github_sync": ST_SYNC_STATE}


@stock_account_router.put("/{item_id}")
async def update_stock_trade(item_id: str, req: StockTradeUpdateRequest, background_tasks: BackgroundTasks):
    items = load_stock_trades()
    idx = next((i for i, x in enumerate(items) if str(x.get("id")) == str(item_id)), None)
    if idx is None:
        raise HTTPException(status_code=404, detail="해당 매매일지 내역을 찾을 수 없습니다.")

    buy_amt, sell_amt, realized, ret_rate = _compute_realized_metrics(
        req.trade_type,
        float(req.quantity or 0.0),
        float(req.buy_price or 0.0),
        float(req.sell_price or 0.0),
        float(req.fee_tax or 0.0),
        req.realized_amount,
        bool(req.is_realized_manual),
    )

    items[idx].update({
        "trade_date": req.trade_date,
        "stock_name": req.stock_name.strip(),
        "stock_code": (req.stock_code or "").strip(),
        "account_name": (req.account_name or "기본계좌").strip(),
        "trade_type": req.trade_type.strip() or "매도",
        "quantity": float(req.quantity or 0.0),
        "buy_price": float(req.buy_price or 0.0),
        "sell_price": float(req.sell_price or 0.0),
        "fee_tax": float(req.fee_tax or 0.0),
        "buy_amount": buy_amt,
        "sell_amount": sell_amt,
        "realized_amount": realized,
        "is_realized_manual": bool(req.is_realized_manual),
        "return_rate": ret_rate,
        "notes": (req.notes or "").strip(),
        "updated_at": datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S"),
    })
    items = sort_stock_trades(items)
    save_stock_trades(items)
    background_tasks.add_task(
        github_push_json_file,
        GITHUB_STOCK_TRADES_PATH,
        items,
        f"chore(stock-trades): update {req.stock_name} ({req.trade_date})",
    )
    return {"status": "success", "item": items[idx], "github_sync": ST_SYNC_STATE}


@stock_account_router.delete("/{item_id}")
async def delete_stock_trade(item_id: str, background_tasks: BackgroundTasks):
    items = load_stock_trades()
    new_items = [x for x in items if str(x.get("id")) != str(item_id)]
    if len(new_items) == len(items):
        raise HTTPException(status_code=404, detail="해당 매매일지 내역을 찾을 수 없습니다.")
    DELETED_ST_IDS.add(str(item_id))
    _save_deleted_st_ids(DELETED_ST_IDS)
    save_stock_trades(new_items)
    background_tasks.add_task(
        github_push_json_file,
        GITHUB_STOCK_TRADES_PATH,
        new_items,
        f"chore(stock-trades): delete {item_id}",
    )
    return {"status": "success", "message": "매매일지 내역이 삭제되었습니다.", "github_sync": ST_SYNC_STATE}


@stock_account_router.post("/sync/push")
async def push_stock_trades_sync(req: Optional[StockTradeSyncBulkRequest] = None):
    if req and req.deleted_ids:
        for did in req.deleted_ids:
            if did:
                DELETED_ST_IDS.add(str(did))
        _save_deleted_st_ids(DELETED_ST_IDS)

    local_items = load_stock_trades()
    if req and req.items:
        local_items = _merge_st_lists(local_items, req.items)
    if DELETED_ST_IDS:
        local_items = [x for x in local_items if str(x.get("id")) not in DELETED_ST_IDS]
    local_items = sort_stock_trades(local_items)
    save_stock_trades(local_items)
    pushed = await github_push_json_file(GITHUB_STOCK_TRADES_PATH, local_items, "chore(stock-trades): client sync push")
    return {
        "status": "success" if pushed else ("disabled" if not ST_SYNC_STATE["enabled"] else "error"),
        "pushed": pushed,
        "items": local_items,
        "github_sync": ST_SYNC_STATE,
    }


@stock_account_router.get("/export-excel")
async def export_stock_trades_excel(year: Optional[str] = Query(default=None)):
    if not HAS_OPENPYXL:
        raise HTTPException(status_code=500, detail="서버에 openpyxl 패키지가 설치되어 있지 않습니다.")
    all_items = load_stock_trades()
    summary = _aggregate_stock_trades(all_items, year_filter=year)
    visible = [x for x in all_items if (not year or year == "ALL" or str(x.get("trade_date") or "").startswith(year))]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "매매일지"
    headers = ["매매일자", "계좌명", "구분", "종목명", "종목코드", "수량", "매수단가", "매도단가", "수수료·세금", "매도실현금액", "수익률(%)", "메모"]
    ws.append(headers)
    for it in sort_stock_trades(visible):
        ws.append([
            it.get("trade_date", ""),
            it.get("account_name", ""),
            it.get("trade_type", ""),
            it.get("stock_name", ""),
            it.get("stock_code", ""),
            it.get("quantity", 0),
            it.get("buy_price", 0),
            it.get("sell_price", 0),
            it.get("fee_tax", 0),
            it.get("realized_amount", 0),
            it.get("return_rate", 0),
            it.get("notes", ""),
        ])

    for sheet_name, rows in [("주차별 집계", summary["weekly"]), ("월별 집계", summary["monthly"]), ("분기별 집계", summary["quarterly"])]:
        w = wb.create_sheet(title=sheet_name)
        w.append(["기간", "매도건수", "수익건수", "총 매도실현금액(KRW)"])
        for r in rows:
            w.append([r["label"], r["count"], r["win_count"], r["realized_amount"]])

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    tag = year if (year and year != "ALL") else "ALL"
    filename = f"Stock_Trades_{tag}_{datetime.now(KST).strftime('%Y%m%d')}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


async def _startup_sync_stock_trades():
    try:
        local_items = load_stock_trades()
        if ST_SYNC_STATE["enabled"]:
            remote_items, _ = await github_pull_json_file(GITHUB_STOCK_TRADES_PATH)
            if isinstance(remote_items, list):
                merged = _merge_st_lists(local_items, remote_items)
                if DELETED_ST_IDS:
                    merged = [x for x in merged if str(x.get("id")) not in DELETED_ST_IDS]
                merged = sort_stock_trades(merged)
                save_stock_trades(merged)
                if len(merged) != len(remote_items):
                    await github_push_json_file(GITHUB_STOCK_TRADES_PATH, merged, "chore(stock-trades): startup auto-sync push")
    except Exception as e:
        print(f"[Startup Warning - StockTrades]: {e}")


app.include_router(trade_mlcc_router)
app.include_router(purchase_cost_router)
app.include_router(stock_router)
app.include_router(stock_account_router)


async def _startup_sync_trade_mlcc():
    try:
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
    except Exception as e:
        print(f"[Startup Warning - Trade/MLCC]: {e}")


async def _startup_sync_stocks():
    try:
        _refresh_github_env()
        has_local_before = has_saved_stock_watchlist_file()
        local_before = load_stock_watchlist() if has_local_before else []
        if STOCK_WATCHLIST_SYNC_STATE["enabled"]:
            remote_wl, wl_sha, wl_status, wl_err = await github_pull_json_file_ex(GITHUB_STOCK_WATCHLIST_PATH)
            now_str = datetime.now(KST).strftime("%Y-%m-%d %H:%M:%S")
            if wl_status == "ok" and isinstance(remote_wl, list) and remote_wl:
                merged_wl = _normalize_watchlist_items(remote_wl)
                if merged_wl:
                    if (
                        _is_default_watchlist(merged_wl)
                        and has_local_before
                        and not _is_default_watchlist(local_before)
                        and STOCK_WATCHLIST_SYNC_STATE.get("pending_push")
                    ):
                        save_stock_watchlist(local_before)
                        await _push_watchlist_ex(local_before, "chore(stocks): startup restore custom watchlist")
                    else:
                        save_stock_watchlist(merged_wl)
                STOCK_WATCHLIST_SYNC_STATE.update({
                    "last_pull_at": now_str,
                    "last_pull_ok": True,
                    "pull_status": "ok",
                    "last_sha": wl_sha,
                    "last_source": "github",
                    "last_error": None,
                })
            elif wl_status == "not_found":
                STOCK_WATCHLIST_SYNC_STATE.update({
                    "last_pull_at": now_str,
                    "last_pull_ok": True,
                    "pull_status": "not_found",
                    "last_sha": None,
                    "last_error": wl_err,
                })
                if has_local_before and not _is_default_watchlist(local_before):
                    await _push_watchlist_ex(local_before, "chore(stocks): startup seed custom watchlist")
            else:
                STOCK_WATCHLIST_SYNC_STATE.update({
                    "last_pull_at": now_str,
                    "last_pull_ok": False,
                    "pull_status": "error",
                    "last_error": wl_err,
                })
            if STOCK_WATCHLIST_SYNC_STATE.get("pending_push"):
                cur_wl = load_stock_watchlist()
                if cur_wl:
                    await _push_watchlist_ex(cur_wl, "chore(stocks): startup retry pending push")

        async with _get_stock_learning_lock():
            merged_learn, _src, pull_status, remote_sha, remote_learn = await _pull_and_merge_learning_locked(
                force_pull=STOCK_LEARNING_SYNC_STATE["enabled"]
            )
            if pull_status == "ok" and isinstance(remote_learn, dict):
                if has_saved_learning_data(merged_learn) and _learning_is_strictly_richer(merged_learn, remote_learn):
                    await _push_merged_learning_with_conflict_retry(
                        merged_learn,
                        "chore(stocks-ai): startup reconcile accumulated learning corpus",
                        known_sha=remote_sha,
                    )
            elif pull_status == "not_found" and has_saved_learning_data(merged_learn):
                await _push_merged_learning_with_conflict_retry(
                    merged_learn,
                    "chore(stocks-ai): startup push local learning corpus",
                    known_sha=None,
                )
    except Exception as e:
        print(f"[Startup Warning - Stocks]: {e}")
    finally:
        STOCK_LEARNING_SYNC_STATE["startup_ready"] = True
        STOCK_WATCHLIST_SYNC_STATE["startup_ready"] = True


_BACKGROUND_TASKS: set[asyncio.Task] = set()


def _spawn_background_task(coro):
    task = asyncio.create_task(coro)
    _BACKGROUND_TASKS.add(task)
    task.add_done_callback(_BACKGROUND_TASKS.discard)
    return task


@app.on_event("startup")
async def on_startup():
    _spawn_background_task(_startup_sync_trade_mlcc())
    _spawn_background_task(_startup_sync_stocks())
    _spawn_background_task(_startup_sync_purchase_costs())
    _spawn_background_task(_startup_sync_stock_trades())


if __name__ == "__main__":
    import uvicorn
    port = int(os.environ.get("PORT", 8000))
    uvicorn.run("app:app", host="0.0.0.0", port=port)
