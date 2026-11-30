"""
沖銷明細匯入 → 維護一份累積的「沖銷明細_歷史.xlsx」

使用方式:
  1. 在策略王按「匯出」，把國內「期貨沖銷明細」、海外「海期沖銷明細(完整)」存到 沖銷明細/ 資料夾
     (檔名隨意，程式用欄位自動判斷國內/海外)。之後只要匯出「最近幾天」就好，不用從頭匯。
     注意:策略王一次最多只匯出 100 筆，國內成交多的話請把日期切短(例如一次一週)。
  2. python import_statements.py

做的事:
  - 讀 沖銷明細_歷史.xlsx(若有) + 沖銷明細/*.xlsx + 根目錄舊的 F0200006398037_*沖銷明細*.xlsx
  - 去重:同一筆交易(同日期/時間/商品/價格/口數/損益)在「單一檔案」內出現幾次就是幾筆真實交易
         (同價同量的交易確實會有兩筆一模一樣)，跨檔案取「最多的那個檔案」的次數，不會重複計算
  - 寫回 沖銷明細_歷史.xlsx:國內明細 / 海外明細 / 每日彙總 / 總計
  - 呼叫 pl_calc 重算 docs/history.json

金額定義(跟群益畫面的「總計」一致):
  國內 平倉損益 = 平倉損益 + 原權利金收付，費用 = 手續費、交易稅
  海外 平倉損益 = 損益(台幣)，費用 = 手續費(台幣)、交易稅
       (群益海外總計的淨損益 = Σ損益(台幣) − Σ手續費(台幣)，不是逐筆「淨損益(台幣)」相加，兩者有匯率捨入差)
"""
import glob
import hashlib
import os
from collections import Counter

import pandas as pd

REPO_DIR = os.path.dirname(os.path.abspath(__file__))
EXPORT_DIR = os.path.join(REPO_DIR, "沖銷明細")
MASTER_PATH = os.path.join(REPO_DIR, "沖銷明細_歷史.xlsx")

TF_COLS = ["沖銷日期", "帳號", "商品", "名稱", "到期年月", "履約價", "成交日", "成交時間", "買賣", "成交價",
           "成交量", "平倉損益", "權利金", "原權利金收付", "淨損益(參考)", "交易稅", "手續費", "來源別"]
TF_KEY = ["沖銷日期", "成交日", "成交時間", "商品", "買賣", "成交價", "成交量", "平倉損益", "淨損益(參考)"]
OF_COLS = ["平倉類別", "平倉日期", "帳號", "交易所", "商品名稱", "商品年月", "履約價", "成交日期", "買賣別", "口數",
           "幣別", "成交價", "權利金", "損益(原幣)", "損益(台幣)", "匯率", "手續費(原幣)", "手續費(台幣)", "交易稅",
           "淨損益(原幣)", "淨損益(台幣)", "來源"]
OF_KEY = ["平倉日期", "成交日期", "商品名稱", "商品年月", "買賣別", "口數", "成交價", "損益(台幣)", "淨損益(台幣)"]


def num(v):
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return 0.0
    s = str(v).replace(",", "").strip()
    try:
        return float(s) if s not in ("", "nan", "-") else 0.0
    except ValueError:
        return 0.0


def _norm(v):
    """key 用:數字欄統一格式，避免 '8,960' 跟 '8960' 被當成不同"""
    s = "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v).strip()
    try:
        f = float(s.replace(",", ""))
        return f"{f:.4f}"
    except ValueError:
        return s


CHECKS = []   # 每個匯出檔的 (總計, 明細加總)


def check_completeness():
    """同一次查詢分頁匯出的檔案，總計列會一樣；同一組的明細加總 = 總計 才算完整"""
    groups, seen = {}, set()
    for c in CHECKS:
        if c["expect"] is None or c["hash"] in seen:   # 內容一模一樣的檔案只算一次
            continue
        seen.add(c["hash"])
        groups.setdefault((c["mk"], round(c["expect"])), []).append(c)
    ok = True
    for (mk, expect), cs in groups.items():
        got = sum(c["got"] for c in cs)
        names = "、".join(c["file"] for c in cs)
        if abs(got - expect) > 1:
            ok = False
            print(f"[!] 不完整：{names}\n    明細加總 {got:,.0f}，總計 {expect:,.0f}，"
                  f"還差 {expect - got:,.0f}(缺頁或被截斷，請補匯或把日期切短)")
        elif len(cs) > 1:
            print(f"[完整] {names} 合起來 = 總計 {expect:,.0f}")
    return ok


def read_file(path):
    """回傳 (market, DataFrame) ；無法辨識回傳 (None, None)"""
    try:
        df = pd.read_excel(path, header=0, dtype=str)
    except Exception as e:
        print(f"[!] 讀不了 {os.path.basename(path)}: {e}")
        return None, None
    if "沖銷日期" in df.columns:
        mk, date_col, cols = "TF", "沖銷日期", TF_COLS
    elif "平倉日期" in df.columns:
        mk, date_col, cols = "OF", "平倉日期", OF_COLS
    else:
        return None, None
    is_row = df[date_col].astype(str).str.strip().str.match(r"^\d{8}$", na=False)
    # 檔案自帶的「總計」列(整個查詢區間的總數)，用來檢查有沒有缺頁
    pl_col = "平倉損益" if mk == "TF" else "損益(台幣)"
    tot = df[~is_row & df[date_col].astype(str).str.contains("總", na=False)]
    CHECKS.append({
        "file": os.path.basename(path), "mk": mk,
        "expect": num(tot.iloc[0][pl_col]) if len(tot) else None,
        "got": df.loc[is_row, pl_col].map(num).sum(),
        "hash": hashlib.md5(open(path, "rb").read()).hexdigest(),
    })
    df = df[is_row].copy()
    for c in cols:
        if c not in df.columns:
            df[c] = None
    return mk, df[cols].reset_index(drop=True)


def row_key(mk, row):
    return "|".join(_norm(row[c]) for c in (TF_KEY if mk == "TF" else OF_KEY))


def merge(frames):
    """frames: list of DataFrame(同一市場)。每個 key 取「單一來源中出現最多次」的次數"""
    best = {}     # key -> (count, [rows])
    for df in frames:
        groups = {}
        for _, r in df.iterrows():
            groups.setdefault(row_key(MK, r), []).append(r)
        for k, rows in groups.items():
            if k not in best or len(rows) > len(best[k]):
                best[k] = rows
    rows = [r for rs in best.values() for r in rs]
    return pd.DataFrame(rows).reset_index(drop=True) if rows else pd.DataFrame()


def daily_summary(tf, of):
    out = []
    if len(tf):
        g = pd.DataFrame({
            "日期": tf["沖銷日期"].astype(str),
            "平倉損益": tf["平倉損益"].map(num) + tf["原權利金收付"].map(num),
            "手續費": tf["手續費"].map(num), "交易稅": tf["交易稅"].map(num),
        }).groupby("日期", as_index=False).sum()
        g.insert(1, "市場", "國內")
        out.append(g)
    if len(of):
        g = pd.DataFrame({
            "日期": of["平倉日期"].astype(str),
            "平倉損益": of["損益(台幣)"].map(num),
            "手續費": of["手續費(台幣)"].map(num), "交易稅": of["交易稅"].map(num),
        }).groupby("日期", as_index=False).sum()
        g.insert(1, "市場", "海外")
        out.append(g)
    if not out:
        return pd.DataFrame(columns=["日期", "市場", "平倉損益", "手續費", "交易稅", "淨損益"])
    s = pd.concat(out, ignore_index=True)
    s["日期"] = s["日期"].str.slice(0, 4) + "-" + s["日期"].str.slice(4, 6) + "-" + s["日期"].str.slice(6, 8)
    s["淨損益"] = s["平倉損益"] - s["手續費"] - s["交易稅"]
    return s.sort_values(["日期", "市場"]).reset_index(drop=True)


def main():
    global MK
    os.makedirs(EXPORT_DIR, exist_ok=True)
    sources = {"TF": [], "OF": []}

    if os.path.exists(MASTER_PATH):
        for sheet, mk in (("國內明細", "TF"), ("海外明細", "OF")):
            try:
                df = pd.read_excel(MASTER_PATH, sheet_name=sheet, dtype=str)
                if len(df):
                    sources[mk].append(df)
                    print(f"[歷史檔] {sheet} {len(df)} 筆")
            except ValueError:
                pass

    files = sorted(glob.glob(os.path.join(EXPORT_DIR, "*.xls*")))
    files += sorted(glob.glob(os.path.join(REPO_DIR, "F0200006398037_*沖銷明細*.xlsx")))
    for p in files:
        if os.path.basename(p).startswith("~$"):
            continue
        mk, df = read_file(p)
        if mk is None:
            print(f"[略過] {os.path.basename(p)}(不是沖銷明細)")
            continue
        sources[mk].append(df)
        print(f"[{'國內' if mk == 'TF' else '海外'}] {os.path.relpath(p, REPO_DIR)}  {len(df)} 筆"
              )

    check_completeness()

    merged = {}
    for mk in ("TF", "OF"):
        MK = mk
        merged[mk] = merge(sources[mk])
        date_col = "沖銷日期" if mk == "TF" else "平倉日期"
        if len(merged[mk]):
            merged[mk] = merged[mk].sort_values([date_col] + (["成交時間"] if mk == "TF" else ["成交日期"])) \
                                   .reset_index(drop=True)

    tf, of = merged["TF"], merged["OF"]
    summary = daily_summary(tf, of)
    totals = summary.groupby("市場", as_index=False)[["平倉損益", "手續費", "交易稅", "淨損益"]].sum()
    for mk, df, dc in (("國內", tf, "沖銷日期"), ("海外", of, "平倉日期")):
        if len(df):
            totals.loc[totals["市場"] == mk, "起"] = df[dc].min()
            totals.loc[totals["市場"] == mk, "迄"] = df[dc].max()
            totals.loc[totals["市場"] == mk, "筆數"] = len(df)

    with pd.ExcelWriter(MASTER_PATH, engine="openpyxl") as w:
        (tf if len(tf) else pd.DataFrame(columns=TF_COLS)).to_excel(w, sheet_name="國內明細", index=False)
        (of if len(of) else pd.DataFrame(columns=OF_COLS)).to_excel(w, sheet_name="海外明細", index=False)
        summary.to_excel(w, sheet_name="每日彙總", index=False)
        totals.to_excel(w, sheet_name="總計", index=False)

    print(f"[寫入] {os.path.basename(MASTER_PATH)}  國內 {len(tf)} 筆 / 海外 {len(of)} 筆")
    for _, r in totals.iterrows():
        print(f"    {r['市場']} {r.get('起','')}~{r.get('迄','')}  平倉 {r['平倉損益']:,.0f}  "
              f"手續費 {r['手續費']:,.2f}  交易稅 {r['交易稅']:,.0f}  淨損益 {r['淨損益']:,.2f}")

    import pl_calc
    pl_calc.recompute_history_file()
    git_push()


def git_push():
    """把重算後的 docs/history.json commit 並 push(沖銷明細本身在 .gitignore，不會上傳)"""
    import subprocess
    from datetime import datetime
    hist = os.path.join("docs", "history.json")
    try:
        subprocess.run(["git", "add", hist], cwd=REPO_DIR, check=True)
        r = subprocess.run(["git", "commit", "-m", f"import statements {datetime.now():%Y-%m-%d %H:%M}"],
                           cwd=REPO_DIR, capture_output=True, text=True)
        if r.returncode != 0:
            print(f"[Git] commit 跳過：{(r.stdout or r.stderr).strip()}")
        subprocess.run(["git", "push"], cwd=REPO_DIR, check=True)
        print("[Git] push 完成，GitHub Pages 將在數分鐘內更新")
    except subprocess.CalledProcessError as e:
        print(f"[Git] 失敗: {e}")


if __name__ == "__main__":
    main()
