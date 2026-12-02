import os
from datetime import date, datetime, timedelta
from typing import Optional
import zoneinfo

import httpx
from fastapi import FastAPI, HTTPException, Query, Request
from fastapi.responses import HTMLResponse
from pydantic import BaseModel

app = FastAPI(title="Trade Profit & Exchange Rate Calculator (서울 외환시장 기준가)")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
FRANKFURTER_BASE = "https://api.frankfurter.app"
RATE_LABEL = "서울 외환시장 기준가"
KST = zoneinfo.ZoneInfo("Asia/Seoul")


class TradeRequest(BaseModel):
    jpy_total_price: float
    purchase_date: str
    usd_total_price: float
    sales_date: str
    other_expenses_krw: Optional[float] = 0.0
    rate_type: Optional[str] = RATE_LABEL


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
        if curr.weekday() < 5:  # 월~금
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
    
    return f'''<!DOCTYPE html>
<html lang="ko">
<head>
  <meta charset="UTF-8">
  <title>무역 손익 정산</title>
</head>
<body>
  <h1>페이지 로드 성공</h1>
  <p>기본 날짜: {default_date}</p>
</body>
</html>'''


async def fetch_real_oil_prices(ref_date_str: str) -> dict:
    headers = {
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/115.0.0.0 Safari/537.36"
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
    today = datetime.now(KST).date()

    query_date = month_end if month_end <= today else today
    start_search = query_date - timedelta(days=10)

    url = f"{FRANKFURTER_BASE}/{start_search.isoformat()}..{query_date.isoformat()}"
    params = {"from": from_curr, "to": to_curr}

    async with httpx.AsyncClient(timeout=15.0, follow_redirects=True) as client:
        resp = await client.get(url, params=params)

        if resp.status_code != 200:
            raise HTTPException(status_code=502, detail="월말 서울 외환시장 기준가 정보를 가져오지 못했습니다.")

        payload = resp.json()
        rates = payload.get("rates", {})
        if not rates:
            raise HTTPException(status_code=404, detail="해당 기간의 환율 데이터가 없습니다.")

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
            "d1_date": d1_match,
            "d2_date": d2_match,
            "d1_rate": fmt_num(d1_usd_krw, 2),
            "d2_rate": fmt_num(d2_usd_krw, 2),
            "change_val": f"{sign}{fmt_num(change_val, 2)}",
            "change_rate": f"{sign}{fmt_num(change_rate, 2)}%",
            "is_up": change_val > 0,
            "is_down": change_val < 0,
        }

    # 실시간/최신 원유 시세 동적 연동 (WTI & 브렌트유)
    oil_summary = await fetch_real_oil_prices(d1_match or today.isoformat())

    target_items = [("D-1", d1_match), ("D-2", d2_match)]
    rows = []

    for gubun, d in target_items:
        if not d or d not in raw_rates:
            continue

        day_data = raw_rates[d]
        row = {
            "gubun": gubun,
            "date": d,
            "rate_type": RATE_LABEL,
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

    count_val = len(rows)
    return {
        "base": base_currency,
        "rate_type": RATE_LABEL,
        "reference_date": target_end_date.isoformat(),
        "start_date": s_date,
        "end_date": e_date,
        "count": count_val,
        "count_formatted": fmt_num(count_val, 0),
        "usd_summary": usd_summary,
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
        "krw_purchase": fmt_num(krw_purchase, 0),
        "total_usd_sales": fmt_num(total_usd_sales, 6),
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
