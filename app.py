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