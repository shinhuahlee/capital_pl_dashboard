"""
損益計算(公式直接算，不用快照)

    每日損益 = 當日平倉損益 − 當日(手續費 + 交易稅) + (當日未平倉 − 前一日未平倉)
    累積損益 = 累積平倉損益 − 累積(手續費 + 交易稅) + 當日未平倉損益
    → 每日損益逐日加總 = 累積損益

當日平倉 / 手續費 / 交易稅 的來源(國內、海外各自判斷):
  1. 日期 <= 沖銷明細_歷史.xlsx 該市場的最後日期 → 用沖銷明細「每日彙總」(跟群益對帳單一致)
  2. 之後還沒匯出沖銷明細的日子 → 暫用 API 當日數字(fetch_pl_data.py 存的 {mk}_api_close/fee/tax)，
     下次匯入沖銷明細時會被取代
當日未平倉:history.json 的 tf_float_pl / of_float_pl(API 當日浮動損益)

執行: python pl_calc.py   (重算 docs/history.json)
"""
import json
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
HISTORY_PATH = os.path.join(BASE_DIR, "docs", "history.json")
MASTER_PATH = os.path.join(BASE_DIR, "沖銷明細_歷史.xlsx")
MARKETS = ("tf", "of")


def _f(val):
    try:
        return float(str(val).replace(",", "").strip() or 0)
    except Exception:
        return 0.0


def statement_daily():
    """沖銷明細_歷史.xlsx 每日彙總 → ({mk: {date: {close, fee, tax}}}, {mk: 最後日期})"""
    out = {"tf": {}, "of": {}}
    end = {"tf": None, "of": None}
    if not os.path.exists(MASTER_PATH):
        return out, end
    import pandas as pd
    s = pd.read_excel(MASTER_PATH, sheet_name="每日彙總")
    for _, r in s.iterrows():
        mk = "tf" if r["市場"] == "國內" else "of"
        d = str(r["日期"])[:10]
        out[mk][d] = {"close": _f(r["平倉損益"]), "fee": _f(r["手續費"]), "tax": _f(r["交易稅"])}
        end[mk] = max(end[mk] or d, d)
    return out, end


def apply(history, stmt=None, end=None):
    """在 history 每筆寫入:
         {mk}_close_gross / {mk}_fee / {mk}_tax / {mk}_pl_source("statement" | "api")
         {mk}_daily_pl / {mk}_cum_close / {mk}_cum_cost / {mk}_cum_pl
         daily_pl / cum_pl(國內+海外，台幣)
    """
    if stmt is None:
        stmt, end = statement_daily()

    by_date = {r["date"]: r for r in history}
    for mk in MARKETS:                       # 沖銷明細有、history 沒有的日期 → 補一列
        for d in stmt[mk]:
            if d not in by_date:
                by_date[d] = {"date": d}
                history.append(by_date[d])
    history.sort(key=lambda r: r["date"])

    for mk in MARKETS:
        cum_close = cum_cost = prev_float = 0.0
        seen_prev_bal = set()
        for rec in history:
            d = rec["date"]
            if end[mk] and d <= end[mk]:
                src, c = "statement", stmt[mk].get(d, {"close": 0.0, "fee": 0.0, "tax": 0.0})
            else:
                src = "api"
                c = {"close": _f(rec.get(f"{mk}_api_close")), "fee": _f(rec.get(f"{mk}_api_fee")),
                     "tax": _f(rec.get(f"{mk}_api_tax"))}
                # 休市日:昨日餘額跟之前某天一樣 = 群益還沒換日，是重複的數字，不計入
                pb = rec.get(f"{mk}_api_prev_balance")
                if pb is not None:
                    if pb in seen_prev_bal:
                        src, c = "api_dup", {"close": 0.0, "fee": 0.0, "tax": 0.0}
                    seen_prev_bal.add(pb)

            fl = _f(rec.get(f"{mk}_float_pl"))
            cost = c["fee"] + c["tax"]
            cum_close += c["close"]
            cum_cost += cost

            rec[f"{mk}_close_gross"] = round(c["close"], 2)
            rec[f"{mk}_fee"] = round(c["fee"], 2)
            rec[f"{mk}_tax"] = round(c["tax"], 2)
            rec[f"{mk}_pl_source"] = src
            rec[f"{mk}_daily_pl"] = round(c["close"] - cost + (fl - prev_float), 2)
            rec[f"{mk}_cum_close"] = round(cum_close, 2)
            rec[f"{mk}_cum_cost"] = round(cum_cost, 2)
            rec[f"{mk}_cum_pl"] = round(cum_close - cum_cost + fl, 2)
            prev_float = fl

    for rec in history:
        rec["daily_pl"] = round(rec["tf_daily_pl"] + rec["of_daily_pl"], 2)
        rec["cum_pl"] = round(rec["tf_cum_pl"] + rec["of_cum_pl"], 2)
    return history


def recompute_history_file():
    with open(HISTORY_PATH, "r", encoding="utf-8") as f:
        history = json.load(f)
    history = apply(history)
    with open(HISTORY_PATH, "w", encoding="utf-8") as f:
        json.dump(history, f, ensure_ascii=False, indent=2)
    last = history[-1]
    print(f"[pl_calc] 已重算 {len(history)} 天；{last['date']} 累積損益 {last['cum_pl']:,.0f}"
          f"(國內 {last['tf_cum_pl']:,.0f} / 海外 {last['of_cum_pl']:,.0f})")
    return history


if __name__ == "__main__":
    recompute_history_file()
