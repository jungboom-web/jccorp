import os
from datetime import date, datetime, timedelta
from typing import Optional

import httpx
from fastapi import FastAPI, HTTPException, Query, Request
from fastapi.responses import HTMLResponse
from fastapi.templating import Jinja2Templates
from pydantic import BaseModel

app = FastAPI(title="USD & JPY Trade Profit & Exchange Rate Calculator")
templates = Jinja2Templates(directory="templates")

FRANKFURTER_BASE = "https://api.frankfurter.app"
RATE_LABEL = "기업은행 마감환율"


class TradeRequest(BaseModel):
    jpy_total_price: float  # 엔화 총 매입금액 (수량 없이 총액 기준)
    purchase_date: str  # YYYY-MM-DD (매입일)
    usd_total_price: float  # 달러 총 매출금액 (수량 없이 총액 기준)
    sales_date: str  # YYYY-MM-DD (매출일)
    other_expenses_krw: Optional[float] = 0.0
    rate_type: Optional[str] = RATE_LABEL


def fmt_num(val: Optional[float], decimals: int = 2) -> Optional[str]:
    if val is None:
        return None
    return f"{round(val, decimals):,}"


@app.get("/", response_class=HTMLResponse)
async def home(request: Request):
    today = date.today()
    default_start = (today - timedelta(days=14)).isoformat()
    default_date = today.isoformat()
    return templates.TemplateResponse(
        "index.html",
        {
            "request": request,
            "default_start": default_start,
            "default_end": today.isoformat(),
            "default_date": default_date,
        },
    )


@app.get("/health")
async def health_check():
    return {"status": "ok"}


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
            raise HTTPException(status_code=502, detail="월말 마감 환율 정보를 가져오지 못했습니다.")

        payload = resp.json()
        rates = payload.get("rates", {})
        if not rates:
            raise HTTPException(status_code=404, detail="해당 기간의 고시 환율 데이터가 없습니다.")

        last_date = sorted(rates.keys())[-1]
        rate_val = rates[last_date].get(to_curr)

        if not rate_val:
            raise HTTPException(status_code=502, detail=f"{to_curr} 환율 정보를 가져올 수 없습니다.")

        return rate_val


@app.get("/api/rates")
async def get_rates(
    end_date: Optional[str] = Query(default=None, description="YYYY-MM-DD (기준일)"),
    base: str = Query(default="KRW", min_length=3, max_length=3),
):
    base_currency = base.upper()
    if base_currency not in {"KRW", "USD", "EUR"}:
        raise HTTPException(status_code=400, detail="지원하지 않는 기준 통화입니다. (KRW, USD, EUR 중 선택)")

    today = date.today()
    target_end_date = datetime.strptime(end_date, "%Y-%m-%d").date() if end_date else today

    d1_date = target_end_date - timedelta(days=1)
    d2_date = target_end_date - timedelta(days=2)

    # 영업일/휴일 고려를 위해 충분한 조회 범위 설정
    s_date = (d2_date - timedelta(days=7)).isoformat()
    e_date = target_end_date.isoformat()

    targets = [c for c in ["USD", "JPY", "KRW"] if c != base_currency]
    symbols_param = ",".join(targets)

    url = f"{FRANKFURTER_BASE}/{s_date}..{e_date}"
    params = {
        "from": base_currency,
        "to": symbols_param,
    }

    async with httpx.AsyncClient(timeout=15.0, follow_redirects=True) as client:
        resp = await client.get(url, params=params)

        if resp.status_code != 200:
            raise HTTPException(
                status_code=502,
                detail=f"환율 데이터를 불러오지 못했습니다. (상태코드: {resp.status_code})",
            )

        payload = resp.json()
        raw_rates: dict = payload.get("rates", {})

    sorted_dates = sorted(raw_rates.keys(), reverse=True)
    
    # 기준일 이하 영업일 날짜 리스트 추출
    valid_dates = [d for d in sorted_dates if d <= target_end_date.isoformat()]
    
    # D-1, D-2 매칭 (없을 경우 최근 영업일 2개 사용)
    target_d1_str = d1_date.isoformat()
    target_d2_str = d2_date.isoformat()

    d1_match = target_d1_str if target_d1_str in raw_rates else (valid_dates[0] if len(valid_dates) > 0 else None)
    d2_match = target_d2_str if target_d2_str in raw_rates else (valid_dates[1] if len(valid_dates) > 1 else None)

    target_items = [("D-1", d1_match), ("D-2", d2_match)]
    rows = []

    for gubun, d in target_items:
        if not d or d not in raw_rates:
            continue

        day_data = raw_rates[d]
        row = {
            "gubun": gubun,
            "date": d,
            "rate_type": RATE_LABEL
        }

        if base_currency == "KRW":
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

    return {
        "base": base_currency,
        "start_date": d2_date.isoformat(),
        "end_date": d1_date.isoformat(),
        "count": len(rows),
        "count_formatted": fmt_num(len(rows), 0),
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
        "purchase_date": req.purchase_date,
        "sales_date": req.sales_date,
        "rate_type": req.rate_type or RATE_LABEL,
        "applied_jpy100_rate": f"{applied_jpy100_rate:,.2f}",
        "applied_usd_rate": f"{applied_usd_rate:,.2f}",
        "total_jpy_purchase": f"{round(total_jpy_purchase, 2):,.2f}",
        "krw_purchase": f"{round(krw_purchase, 0):,.0f}",
        "total_usd_sales": f"{round(total_usd_sales, 2):,.2f}",
        "krw_sales": f"{round(krw_sales, 0):,.0f}",
        "other_expenses": f"{round(other_expenses, 0):,.0f}",
        "net_profit_raw": round(net_profit, 0),
        "net_profit": f"{round(net_profit, 0):,.0f}",
        "margin_rate": f"{round(margin_rate, 2):,.2f}",
    }


if __name__ == "__main__":
    import uvicorn

    port = int(os.environ.get("PORT", 8000))
    uvicorn.run("app:app", host="0.0.0.0", port=port)
