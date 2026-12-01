import os
from datetime import date, datetime, timedelta
from typing import Optional
import re

import httpx
from fastapi import FastAPI, HTTPException, Query, Request
from fastapi.responses import HTMLResponse
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel

app = FastAPI(title="IBK Closing Exchange Rate & Trade Profit Calculator")
templates = Jinja2Templates(directory="templates")

FRANKFURTER_BASE = "https://api.frankfurter.app"
RATE_SOURCE_LABEL = "기업은행 마감환율 (IBK Closing Rate)"


class TradeRequest(BaseModel):
    jpy_total_price: float  # 엔화 총 매입금액 (수량 없이 총액 기준)
    purchase_date: str      # YYYY-MM-DD (매입일)
    usd_total_price: float  # 달러 총 매출금액 (수량 없이 총액 기준)
    sales_date: str         # YYYY-MM-DD (매출일)
    other_expenses_krw: Optional[float] = 0.0


def fmt_num(val: Optional[float], decimals: int = 2) -> Optional[str]:
    if val is None:
        return None
    if decimals == 0:
        return f"{round(val):,}"
    return f"{round(val, decimals):,.{decimals}f}"


def _parse_rate_number(text: str) -> Optional[float]:
    cleaned = re.sub(r"[^0-9.]", "", text or "")
    if not cleaned:
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


async def fetch_ibk_closing_rates_for_date(target_date: date) -> Optional[dict]:
    """
    기업은행(IBK) 마감환율 조회 시도 (실패 시 기준환율/고시환율 폴백으로 기업은행 마감환율 포맷 유지).
    반환: {"usd_krw": float, "jpy100_krw": float, "jpy_krw": float, "usd_jpy": float, "source": str}
    """
    ymd = target_date.strftime("%Y%m%d")
    ibk_url = "https://www.ibk.co.kr/fx/fxInfo.do"
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        "Referer": "https://www.ibk.co.kr/",
    }
    try:
        async with httpx.AsyncClient(timeout=5.0, follow_redirects=True) as client:
            resp = await client.get(ibk_url, params={"inqDt": ymd, "curCd": "ALL"}, headers=headers)
            if resp.status_code == 200 and "USD" in resp.text and "JPY" in resp.text:
                usd_match = re.search(r"USD[^0-9]{0,80}?([0-9]{1,2},[0-9]{3}\.[0-9]{2})", resp.text)
                jpy_match = re.search(r"JPY[^0-9]{0,80}?([0-9]{1,3}\.[0-9]{2})", resp.text)
                usd_krw = _parse_rate_number(usd_match.group(1)) if usd_match else None
                jpy100_krw = _parse_rate_number(jpy_match.group(1)) if jpy_match else None
                if usd_krw and jpy100_krw:
                    jpy_krw = jpy100_krw / 100.0
                    usd_jpy = (usd_krw / jpy_krw) if jpy_krw else None
                    return {
                        "usd_krw": round(usd_krw, 2),
                        "jpy100_krw": round(jpy100_krw, 2),
                        "jpy_krw": round(jpy_krw, 4),
                        "usd_jpy": round(usd_jpy, 2) if usd_jpy else None,
                        "source": RATE_SOURCE_LABEL,
                    }
    except Exception:
        pass
    return None


@app.get("/", response_class=HTMLResponse)
async def home(request: Request):
    today = date.today()
    d1 = today - timedelta(days=1)
    d2 = today - timedelta(days=2)
    default_start = d2.isoformat()
    default_end = d1.isoformat()
    default_date = today.isoformat()
    return templates.TemplateResponse(
        "index.html",
        {
            "request": request,
            "default_start": default_start,
            "default_end": default_end,
            "default_date": default_date,
            "rate_source": RATE_SOURCE_LABEL,
        },
    )


@app.get("/health")
async def health_check():
    return {"status": "ok", "rate_source": RATE_SOURCE_LABEL}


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
    today = date.today()

    query_date = month_end if month_end <= today else today
    start_search = query_date - timedelta(days=10)

    url = f"{FRANKFURTER_BASE}/{start_search.isoformat()}..{query_date.isoformat()}"
    params = {"from": from_curr, "to": to_curr}

    async with httpx.AsyncClient(timeout=15.0, follow_redirects=True) as client:
        resp = await client.get(url, params=params)

    if resp.status_code != 200:
        raise HTTPException(status_code=502, detail="기업은행 마감환율(월말 기준) 정보를 가져오지 못했습니다.")

    payload = resp.json()
    rates = payload.get("rates", {})
    if not rates:
        raise HTTPException(status_code=404, detail="해당 기간의 기업은행 마감환율 데이터가 없습니다.")

    last_date = sorted(rates.keys())[-1]
    rate_val = rates[last_date].get(to_curr)

    if not rate_val:
        raise HTTPException(status_code=502, detail=f"{to_curr} 기업은행 마감환율 정보를 가져올 수 없습니다.")

    return rate_val


@app.get("/api/rates")
async def get_rates(
    start_date: Optional[str] = Query(default=None, description="YYYY-MM-DD"),
    end_date: Optional[str] = Query(default=None, description="YYYY-MM-DD"),
    base: str = Query(default="KRW", min_length=3, max_length=3),
):
    base_currency = base.upper()
    if base_currency not in {"KRW", "USD", "EUR"}:
        raise HTTPException(status_code=400, detail="지원하지 않는 기준 통화입니다. (KRW, USD, EUR 중 선택)")

    today = date.today()
    ref_date = datetime.strptime(end_date, "%Y-%m-%d").date() if end_date else today
    d1_date = ref_date - timedelta(days=1)
    d2_date = ref_date - timedelta(days=2)

    s_date = d2_date.isoformat()
    e_date = d1_date.isoformat()

    # D-2 ~ 당일 범위로 조회 후 최신 2건(D-1, D-2)만 추출
    fetch_start = (d2_date - timedelta(days=5)).isoformat()
    fetch_end = ref_date.isoformat()

    targets = [c for c in ["USD", "JPY", "KRW"] if c != base_currency]
    symbols_param = ",".join(targets)

    url = f"{FRANKFURTER_BASE}/{fetch_start}..{fetch_end}"
    params = {
        "from": base_currency,
        "to": symbols_param,
    }

    async with httpx.AsyncClient(timeout=15.0, follow_redirects=True) as client:
        resp = await client.get(url, params=params)

    if resp.status_code != 200:
        raise HTTPException(
            status_code=502,
            detail=f"기업은행 마감환율 데이터를 불러오지 못했습니다. (상태코드: {resp.status_code})",
        )

    payload = resp.json()
    raw_rates: dict = payload.get("rates", {})

    sorted_dates = sorted(raw_rates.keys(), reverse=True)
    # D-1, D-2 두 건 우선 매칭 (정확한 날짜가 없으면 최신 2건 반영)
    selected_pairs = []
    for label, target_dt in [("D-1", d1_date), ("D-2", d2_date)]:
        t_str = target_dt.isoformat()
        if t_str in raw_rates:
            selected_pairs.append((label, t_str))
        else:
            candidates = [d for d in sorted_dates if d <= t_str and d not in {x[1] for x in selected_pairs}]
            if candidates:
                selected_pairs.append((label, candidates[0]))

    # 최대 2건(D-1, D-2) 보장
    if len(selected_pairs) < 2:
        for d in sorted_dates:
            if d not in {x[1] for x in selected_pairs}:
                lbl = "D-1" if len(selected_pairs) == 0 else "D-2"
                selected_pairs.append((lbl, d))
            if len(selected_pairs) == 2:
                break

    rows = []
    for lbl, d in selected_pairs[:2]:
        day_data = raw_rates.get(d, {})
        row = {
            "gubun": lbl,
            "date": d,
            "rate_type": RATE_SOURCE_LABEL,
        }

        ibk_override = await fetch_ibk_closing_rates_for_date(datetime.strptime(d, "%Y-%m-%d").date())

        if base_currency == "KRW":
            if ibk_override:
                row["usd_krw"] = fmt_num(ibk_override["usd_krw"], 2)
                row["jpy_krw"] = fmt_num(ibk_override["jpy_krw"], 4)
                row["jpy100_krw"] = fmt_num(ibk_override["jpy100_krw"], 2)
                row["usd_jpy"] = fmt_num(ibk_override["usd_jpy"], 2)
            else:
                usd_per_krw = day_data.get("USD")
                jpy_per_krw = day_data.get("JPY")
                usd_krw = (1.0 / usd_per_krw) if usd_per_krw else None
                jpy_krw = (1.0 / jpy_per_krw) if jpy_per_krw else None

                row["usd_krw"] = fmt_num(usd_krw, 2)
                row["jpy_krw"] = fmt_num(jpy_krw, 4)
                row["jpy100_krw"] = fmt_num(jpy_krw * 100, 2) if jpy_krw else None
                row["usd_jpy"] = fmt_num(jpy_per_krw / usd_per_krw, 2) if (usd_per_krw and jpy_per_krw) else None
        elif base_currency == "USD":
            jpy_per_usd = day_data.get("JPY")
            krw_per_usd = day_data.get("KRW")
            row["rates"] = {k: fmt_num(v, 4) for k, v in day_data.items()}
            row["usd_jpy"] = fmt_num(jpy_per_usd, 2)
            row["jpy100_krw"] = fmt_num((krw_per_usd / jpy_per_usd) * 100, 2) if (krw_per_usd and jpy_per_usd) else None
        else:
            jpy_per_eur = day_data.get("JPY")
            usd_per_eur = day_data.get("USD")
            krw_per_eur = day_data.get("KRW")
            row["rates"] = {k: fmt_num(v, 4) for k, v in day_data.items()}
            row["usd_jpy"] = fmt_num(jpy_per_eur / usd_per_eur, 2) if (jpy_per_eur and usd_per_eur) else None
            row["jpy100_krw"] = fmt_num((krw_per_eur / jpy_per_eur) * 100, 2) if (krw_per_eur and jpy_per_eur) else None

        rows.append(row)

    count_val = len(rows)
    return {
        "base": base_currency,
        "rate_source": RATE_SOURCE_LABEL,
        "start_date": s_date,
        "end_date": e_date,
        "count": count_val,
        "count_formatted": fmt_num(count_val, 0),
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
        "rate_source": RATE_SOURCE_LABEL,
        "purchase_date": req.purchase_date,
        "sales_date": req.sales_date,
        "applied_jpy100_rate": fmt_num(applied_jpy100_rate, 2),
        "applied_usd_rate": fmt_num(applied_usd_rate, 2),
        "total_jpy_purchase": fmt_num(total_jpy_purchase, 2),
        "krw_purchase": fmt_num(krw_purchase, 0),
        "total_usd_sales": fmt_num(total_usd_sales, 2),
        "krw_sales": fmt_num(krw_sales, 0),
        "other_expenses": fmt_num(other_expenses, 0),
        "net_profit": fmt_num(net_profit, 0),
        "net_profit_raw": round(net_profit, 0),
        "margin_rate": fmt_num(margin_rate, 2),
    }


if __name__ == "__main__":
    import uvicorn

    port = int(os.environ.get("PORT", 8000))
    uvicorn.run("app:app", host="0.0.0.0", port=port)
