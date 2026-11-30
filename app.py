import os
from datetime import date, timedelta
from typing import Optional

import httpx
from fastapi import FastAPI, HTTPException, Query, Request
from fastapi.responses import HTMLResponse
from fastapi.templating import Jinja2Templates

app = FastAPI(title="USD & JPY Daily Exchange Rate Lookup")
templates = Jinja2Templates(directory="templates")

FRANKFURTER_BASE = "https://api.frankfurter.app"


@app.get("/", response_class=HTMLResponse)
async def home(request: Request):
    today = date.today()
    default_start = today - timedelta(days=14)
    return templates.TemplateResponse(
        "index.html",
        {
            "request": request,
            "default_start": default_start.isoformat(),
            "default_end": today.isoformat(),
        },
    )


@app.get("/health")
async def health_check():
    return {"status": "ok"}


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
    s_date = start_date or (today - timedelta(days=14)).isoformat()
    e_date = end_date or today.isoformat()

    if s_date > e_date:
        raise HTTPException(status_code=400, detail="시작일이 종료일보다 늦을 수 없습니다.")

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

    rows = []
    for d in sorted(raw_rates.keys(), reverse=True):
        day_data = raw_rates[d]
        row = {"date": d}

        if base_currency == "KRW":
            usd_per_krw = day_data.get("USD")
            jpy_per_krw = day_data.get("JPY")
            usd_krw = (1.0 / usd_per_krw) if usd_per_krw else None
            jpy_krw = (1.0 / jpy_per_krw) if jpy_per_krw else None

            row["usd_krw"] = round(usd_krw, 2) if usd_krw else None
            row["jpy_krw"] = round(jpy_krw, 4) if jpy_krw else None
            row["jpy100_krw"] = round(jpy_krw * 100, 2) if jpy_krw else None
            # 1 USD 당 몇 JPY인지 (USD/JPY)
            row["usd_jpy"] = round(jpy_per_krw / usd_per_krw, 2) if (usd_per_krw and jpy_per_krw) else None
        elif base_currency == "USD":
            jpy_per_usd = day_data.get("JPY")
            krw_per_usd = day_data.get("KRW")
            row["rates"] = day_data
            row["usd_jpy"] = round(jpy_per_usd, 2) if jpy_per_usd else None
            row["jpy100_krw"] = round((krw_per_usd / jpy_per_usd) * 100, 2) if (krw_per_usd and jpy_per_usd) else None
        else:
            jpy_per_eur = day_data.get("JPY")
            usd_per_eur = day_data.get("USD")
            krw_per_eur = day_data.get("KRW")
            row["rates"] = day_data
            row["usd_jpy"] = round(jpy_per_eur / usd_per_eur, 2) if (jpy_per_eur and usd_per_eur) else None
            row["jpy100_krw"] = round((krw_per_eur / jpy_per_eur) * 100, 2) if (krw_per_eur and jpy_per_eur) else None

        rows.append(row)

    return {
        "base": base_currency,
        "start_date": s_date,
        "end_date": e_date,
        "count": len(rows),
        "rows": rows,
    }


if __name__ == "__main__":
    import uvicorn

    port = int(os.environ.get("PORT", 8000))
    uvicorn.run("app:app", host="0.0.0.0", port=port)
