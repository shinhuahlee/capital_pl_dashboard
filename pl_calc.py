"""
平倉 + 費用 + 未平倉 損益計算(唯一的損益算法，不使用權益數/出入金)

    累積損益 = 累積平倉損益 − 累積(手續費 + 交易稅) + 當日未平倉損益
    每日損益 = 當日平倉損益 − 當日(手續費 + 交易稅) + (當日未平倉 − 前一日未平倉)

    → 每日損益逐日加總 = 累積損益(未平倉用「變動量」才不會重複計算留倉部位)
    群益 API 的 RealizedFee / TransactionTax 都是正數，所以公式裡用「減」。
    平倉損益一律是「毛額」(未扣費用)。

資料來源(每個市場、每一天各自決定):
  1. API_CUTOVER(2026-07-07) 之後:群益 API 權益數快照 (rights_log.json)
     - 國內 GetFutureRights: FuturesClosePL / RealizedFee / TransactionTax
     - 海外 GetOFFutureRights(NTD 基幣那筆): FuturesClosePLToday / RealizedFee
     快照一天抓兩次(05:30、14:30)，但群益的「當日」欄位在不同時間點代表不同區間:
       國內 05:30 平倉/手續費歸零但帳戶餘額已含夜盤；14:30 才是完整一個交易日
       海外 05:30 才有美盤平倉，14:30 已換到新的一期
     所以不能直接拿「每天最後一筆」加總，改用「期別」處理:
       同一個 昨日餘額(YesterdayBalance / PreviousDayBalance) = 同一期，
       期內只接受 手續費+稅 不減少 的快照(遇到歸零的中間狀態就略過)，
       每期取最後被接受的那筆，歸到「該期第一次出現交易」的日期。
  2. API_CUTOVER 之前且有沖銷明細:settlement_log.json 的 gross / fee / tax
  3. 其他:history.json 原本的 tf_close_pl / of_close_pl，視為淨額(手續費未拆，記 0)

未平倉損益:history.json 每天的 tf_float_pl / of_float_pl(當天最後一次抓到的浮動損益)

執行:
    python pl_calc.py            # 重算 docs/history.json
    python pl_calc.py --seed     # 第一次使用:從 git 歷史的 docs/data.json 建立 rights_log.json
"""
import json
import os
import subprocess
import sys

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
HISTORY_PATH = os.path.join(BASE_DIR, "docs", "history.json")
RIGHTS_LOG_PATH = os.path.join(BASE_DIR, "rights_log.json")
SETTLEMENT_LOG_PATH = os.path.join(BASE_DIR, "settlement_log.json")

# 從這天起 API 快照是連續的(6/17~7/6 沒有快照)；之前改用沖銷明細
API_CUTOVER = "2026-07-07"

MARKETS = ("tf", "of")


def _f(val):
    try:
        return float(str(val).replace(",", "").strip() or 0)
    except Exception:
        return 0.0


# ───────────────────────── rights_log(API 權益數快照) ─────────────────────────

def snapshot_from_output(output):
    """把 fetch_pl_data.py 的 output(= data.json 內容) 壓成一筆快照"""
    snap = {"updated_at": output["updated_at"]}
    tf = (output.get("tf_rights") or [None])[0]
    of = (output.get("of_rights") or [None])[0]
    if tf:
        snap["tf"] = {
            "prev_balance": _f(tf.get("yesterday_balance")),
            "balance": _f(tf.get("account_balance")),
            "close": _f(tf.get("futures_close_pl")),
            "fee": _f(tf.get("realized_fee")),
            "tax": _f(tf.get("transaction_tax")),
            "float": _f(tf.get("floating_pl")),
        }
    if of:
        snap["of"] = {
            "prev_balance": _f(of.get("previous_day_balance")),
            "balance": _f(of.get("account_balance")),
            "close": _f(of.get("futures_close_pl_today")),
            "fee": _f(of.get("realized_fee")),
            "tax": 0.0,  # 海外 API 沒有交易稅欄位
            "float": _f(of.get("futures_floating_pl")),
        }
    return snap


def load_rights_log():
    if not os.path.exists(RIGHTS_LOG_PATH):
        return []
    with open(RIGHTS_LOG_PATH, "r", encoding="utf-8") as f:
        return json.load(f)


def save_rights_log(log):
    log = sorted({s["updated_at"]: s for s in log}.values(), key=lambda s: s["updated_at"])
    with open(RIGHTS_LOG_PATH, "w", encoding="utf-8") as f:
        json.dump(log, f, ensure_ascii=False, indent=1)
    return log


def append_snapshot(output):
    log = load_rights_log()
    log.append(snapshot_from_output(output))
    return save_rights_log(log)


def seed_rights_log_from_git():
    """從 git 歷史裡每一版 docs/data.json 重建 rights_log.json(只需跑一次)"""
    commits = subprocess.run(
        ["git", "log", "--reverse", "--format=%h", "--", "docs/data.json"],
        cwd=BASE_DIR, capture_output=True, text=True, check=True,
    ).stdout.split()
    log = load_rights_log()
    for h in commits:
        raw = subprocess.run(["git", "show", f"{h}:docs/data.json"], cwd=BASE_DIR,
                             capture_output=True, encoding="utf-8").stdout
        try:
            out = json.loads(raw)
        except Exception:
            continue
        if out.get("tf_rights") or out.get("of_rights"):
            log.append(snapshot_from_output(out))
    log = save_rights_log(log)
    print(f"[seed] rights_log.json 共 {len(log)} 筆快照({log[0]['updated_at']} ~ {log[-1]['updated_at']})")
    return log


def api_daily(rights_log, mk):
    """快照 → {date: {close, fee, tax}}，期別邏輯見檔頭說明"""
    periods = []
    for s in sorted(rights_log, key=lambda s: s["updated_at"]):
        r = s.get(mk)
        if not r:
            continue
        active = r["close"] != 0 or r["fee"] != 0 or r["tax"] != 0
        cur = periods[-1] if periods and periods[-1]["prev_balance"] == r["prev_balance"] else None
        if cur is None:
            periods.append({"prev_balance": r["prev_balance"], "close": r["close"], "fee": r["fee"],
                            "tax": r["tax"], "date": s["updated_at"][:10] if active else None})
        elif active and r["fee"] + r["tax"] >= cur["fee"] + cur["tax"]:
            cur.update(close=r["close"], fee=r["fee"], tax=r["tax"])
            if cur["date"] is None:
                cur["date"] = s["updated_at"][:10]
    out = {}
    for p in periods:
        if p["date"] is None:
            continue
        d = out.setdefault(p["date"], {"close": 0.0, "fee": 0.0, "tax": 0.0})
        for k in ("close", "fee", "tax"):
            d[k] += p[k]
    return out


# ───────────────────────── 沖銷明細 ─────────────────────────

def statement_daily():
    """settlement_log.json → {'tf': {date: {close, fee, tax}}, 'of': {...}}"""
    out = {"tf": {}, "of": {}}
    if not os.path.exists(SETTLEMENT_LOG_PATH):
        return out
    with open(SETTLEMENT_LOG_PATH, "r", encoding="utf-8") as f:
        records = json.load(f)
    missing = 0
    for r in records:
        mk = r["key"].split("|", 1)[0].lower()
        if "gross" not in r:  # 舊格式只有淨額
            missing += 1
        d = out[mk].setdefault(r["date"], {"close": 0.0, "fee": 0.0, "tax": 0.0})
        d["close"] += r.get("gross", r["signed"])
        d["fee"] += r.get("fee", 0.0)
        d["tax"] += r.get("tax", 0.0)
    if missing:
        print(f"[!] settlement_log.json 有 {missing} 筆沒有 gross/fee/tax(舊格式)，先當淨額處理；"
              f"請重新執行 import_statements.py")
    return out


# ───────────────────────── 主計算 ─────────────────────────

def apply(history, rights_log=None, stmt=None):
    """在 history 每筆紀錄寫入:
         {mk}_close_gross / {mk}_fee / {mk}_tax / {mk}_pl_source
         {mk}_daily_pl / {mk}_cum_close / {mk}_cum_cost / {mk}_cum_pl
         daily_pl / cum_pl(國內+海外，台幣)
    """
    rights_log = load_rights_log() if rights_log is None else rights_log
    stmt = statement_daily() if stmt is None else stmt
    api = {mk: api_daily(rights_log, mk) for mk in MARKETS}

    by_date = {r["date"]: r for r in history}
    # API / 沖銷明細 有交易、但 history 沒有那天的紀錄 → 補一列
    for mk in MARKETS:
        extra = [d for d in api[mk] if d >= API_CUTOVER] + [d for d in stmt[mk] if d < API_CUTOVER]
        for d in extra:
            if d not in by_date:
                rec = {"date": d, "tf_close_pl": 0.0, "tf_float_pl": 0.0, "of_close_pl": 0.0,
                       "of_float_pl": 0.0}
                history.append(rec)
                by_date[d] = rec
    history.sort(key=lambda r: r["date"])

    for mk in MARKETS:
        cum_close = cum_cost = 0.0
        prev_float = 0.0
        for rec in history:
            d = rec["date"]
            if d >= API_CUTOVER:
                src, c = "api", api[mk].get(d, {"close": 0.0, "fee": 0.0, "tax": 0.0})
            elif d in stmt[mk]:
                src, c = "statement", stmt[mk][d]
            else:
                net = _f(rec.get(f"{mk}_close_pl", 0))
                src, c = ("history_net" if net else "none"), {"close": net, "fee": 0.0, "tax": 0.0}

            fl = _f(rec.get(f"{mk}_float_pl", 0))
            cost = c["fee"] + c["tax"]
            daily = c["close"] - cost + (fl - prev_float)
            cum_close += c["close"]
            cum_cost += cost

            rec[f"{mk}_close_gross"] = round(c["close"], 2)
            rec[f"{mk}_fee"] = round(c["fee"], 2)
            rec[f"{mk}_tax"] = round(c["tax"], 2)
            rec[f"{mk}_pl_source"] = src
            rec[f"{mk}_daily_pl"] = round(daily, 2)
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
    if "--seed" in sys.argv:
        seed_rights_log_from_git()
    recompute_history_file()
