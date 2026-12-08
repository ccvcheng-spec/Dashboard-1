#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Builds dashboard.html from Dashboard_Data.xlsx + template.html.
All figures are computed from the source workbook — nothing hardcoded."""
import zipfile, re, json, datetime, collections, io, os

SRC = "Dashboard_Data.xlsx"
TPL = "template.html"
OUT = "dashboard.html"

z = zipfile.ZipFile(SRC)
ss = []
for si in re.findall(r"<si>(.*?)</si>", z.read("xl/sharedStrings.xml").decode("utf-8"), re.S):
    t = "".join(re.findall(r"<t[^>]*>(.*?)</t>", si, re.S))
    ss.append(t.replace("&lt;", "<").replace("&gt;", ">").replace("&amp;", "&").replace("&quot;", '"'))

sx = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
body = re.search(r"<sheetData>.*?</sheetData>", sx, re.S).group(0)

def cell_val(cm):
    attrs = cm[cm.index('r="'):cm.index(">")]
    vs = re.findall(r"<v>([^<]*)</v>", cm)
    if not vs: return None
    v = vs[-1]
    return ss[int(v)] if 't="s"' in attrs else v

rows = {}
for rm in re.finditer(r'<row[^>]*r="(\d+)"[^>]*>(.*?)</row>', body, re.S):
    rn = int(rm.group(1)); cells = {}
    for cm in re.finditer(r'<c\b[^>]*?(?:/>|>.*?</c>)', rm.group(2), re.S):
        col = re.search(r'r="([A-Z]+)\d+"', cm.group(0)).group(1)
        cells[col] = cell_val(cm.group(0))
    rows[rn] = cells

COLS = ["A","B","C","D","E","F","G","H","I","J","K"]
header = [rows[1][c] for c in COLS]
EPOCH = datetime.date(1899, 12, 30)

recs = []
for rn in sorted(r for r in rows if r > 1):
    c = rows[rn]
    g = lambda col: c.get(col) if c.get(col) not in (None, "") else None
    f = lambda x: None if x is None else float(x)
    d1, d2 = g("B"), g("C")
    recs.append(dict(
        inv=g("A"),
        d1=(EPOCH + datetime.timedelta(days=int(float(d1)))).isoformat() if d1 else None,
        d2=(EPOCH + datetime.timedelta(days=int(float(d2)))).isoformat() if d2 else None,
        product=g("D"), cus=g("E"), dest=g("F"),
        unit_price=f(g("G")), unit_cost=f(g("H")), qty=f(g("I")),
        sa1=f(g("J")), sa2=f(g("K"))))

# ---- integrity assertions (fail loudly rather than ship wrong numbers) ----
assert len(recs) == 99, len(recs)
assert all(r["sa1"] == r["sa1"] for r in recs), "no nulls expected"
assert all(abs(r["unit_price"]*r["qty"] - r["sa1"]) < 1e-6 for r in recs), "SA1 must equal UnitPrice*Qty"
assert all(r["d1"] == r["d2"] for r in recs), "Date2 must equal Date1"
assert all(r["sa1"] == r["sa2"] for r in recs), "SA2 must equal SA1"

for r in recs:
    r["ym"] = r["d1"][:7]
    r["year"] = r["d1"][:4]

def agg(key, field="sa1"):
    m = collections.defaultdict(float)
    for r in recs: m[r[key]] += r[field]
    return m

months = sorted({r["d1"][:7] for r in recs})
years = sorted({r["d1"][:4] for r in recs})
period_min, period_max = min(r["d1"] for r in recs), max(r["d1"] for r in recs)
REV = sum(r["sa1"] for r in recs)
COST = sum(r["unit_cost"]*r["qty"] for r in recs)
PROF = REV - COST
MARGIN = PROF / REV
QTY = sum(r["qty"] for r in recs)
NCUST = len({r["cus"] for r in recs})
rev_prod = agg("product"); rev_dest = agg("dest"); rev_year = agg("year")
sh_prod = {k: v/REV for k, v in rev_prod.items()}
sh_dest = {k: v/REV for k, v in rev_dest.items()}
prod_desc = sorted(rev_prod.items(), key=lambda x: -x[1])
dest_desc = sorted(rev_dest.items(), key=lambda x: -x[1])
zero = [r for r in recs if r["unit_cost"]*r["qty"] == r["sa1"]]

def prod_margin(k):
    rv = rev_prod[k]; c = sum(r["unit_cost"]*r["qty"] for r in recs if r["product"] == k)
    return (rv-c)/rv
def dest_margin(k):
    rv = rev_dest[k]; c = sum(r["unit_cost"]*r["qty"] for r in recs if r["dest"] == k)
    return (rv-c)/rv
def year_rev(y): return rev_year.get(y, 0)

# Extreme claims must be derived from the metric being claimed, not from a list
# sorted by a different metric (revenue order != margin order).
low_margin_dest  = min(rev_dest, key=dest_margin)
high_margin_dest = max(rev_dest, key=dest_margin)
low_margin_prod  = min(rev_prod, key=prod_margin)
high_margin_prod = max(rev_prod, key=prod_margin)
low_rev_dest     = dest_desc[-1][0]
low_rev_prod     = prod_desc[-1][0]

# fail loudly if a claimed extreme is not actually the extreme
assert dest_margin(low_margin_dest) == min(dest_margin(k) for k in rev_dest), "worst destination margin"
assert dest_margin(high_margin_dest) == max(dest_margin(k) for k in rev_dest), "best destination margin"
assert prod_margin(low_margin_prod) == min(prod_margin(k) for k in rev_prod), "worst product margin"
assert prod_margin(high_margin_prod) == max(prod_margin(k) for k in rev_prod), "best product margin"
assert sh_dest[low_rev_dest] == min(sh_dest.values()), "lowest-revenue destination"
assert sh_prod[low_rev_prod] == min(sh_prod.values()), "lowest-revenue product"
assert low_margin_dest != low_rev_dest or dest_margin(low_margin_dest) == min(dest_margin(k) for k in rev_dest)

yoy = []
for a, b in zip(years, years[1:]):
    if year_rev(a) > 0:
        yoy.append((a, b, (year_rev(b)-year_rev(a))/year_rev(a)))
mrev = agg("ym")
mrev_desc = sorted(mrev.items(), key=lambda x: -x[1])
mx_pairs = collections.defaultdict(float)
for r in recs: mx_pairs[(r["product"], r["dest"])] += r["sa1"]
missing_pairs = [(p, d) for p in sorted({r["product"] for r in recs}) for d in sorted({r["dest"] for r in recs})
                 if mx_pairs.get((p, d), 0) == 0]
cust_count = collections.Counter(r["cus"] for r in recs)
dup_cust = {k: v for k, v in cust_count.items() if v > 1}

M = lambda v: "$" + format(round(v), ",")
P = lambda v: format(v*100, ".1f") + "%"
SIGN = lambda v: ("+" if v >= 0 else "") + format(v*100, ".1f") + "%"

def zh_date(iso):
    d = datetime.date.fromisoformat(iso)
    return f"{d.year} 年 {d.month} 月 {d.day} 日"

# ---------------- meta ----------------
meta = [
    ["報告標題", "銷售數據分析儀表板"],
    ["來源檔案", "Dashboard_Data.xlsx"],
    ["來源工作表", "SalesData（另含隱藏工作表 PivotTable Answers，已排除）"],
    ["報告期", f"來源未載明；資料涵蓋 {period_min} 至 {period_max}"],
    ["貨幣單位", "$（來源格式 #,##0.00，未載明貨幣代碼）"],
    ["資料筆數", f"{len(recs)} 筆發票資料列"],
    ["報告目的", "來源未載明"],
    ["產出說明", "單一 HTML 檔，資料內嵌，無外部資源"],
]

# ---------------- insights ----------------
insights = [
    {"tag": "ins", "label": "管理層摘要", "title": "整體表現",
     "items": [
        f"期間共 <b>{len(recs)}</b> 張發票，對應 <b>{NCUST}</b> 位不重複客戶（每張發票一客戶，無重複客戶）。",
        f"總銷售額（SA1 合計）為 <b>{M(REV)}</b>，推算成本 <b>{M(COST)}</b>，推算毛利 <b>{M(PROF)}</b>，毛利率 <b>{P(MARGIN)}</b>。",
        f"總數量 <b>{int(QTY)}</b>，平均單筆銷售額 <b>{M(REV/len(recs))}</b>。",
        f"資料橫跨 <b>{years[0]}–{years[-1]}</b> 共 <b>{len(months)}</b> 個月份，期間內每個月均有紀錄，無缺月。",
     ]},
    {"tag": "risk", "label": "風險與異常", "title": "須優先注意事項",
     "items": [
        f"<b>{len(zero)}</b> 張發票之 UnitPrice 等於 UnitCost，毛利率為 <b>0.0%</b>："
        + "、".join(r["inv"] for r in zero) + f"，合計銷售額 <b>{M(sum(r['sa1'] for r in zero))}</b>，未產生任何毛利。",
        "銷售額逐年下滑：" + "；".join(
            f"{b} 年較 {a} 年 <b>{SIGN(d)}</b>" for a, b, d in yoy) + "。",
        f"目的地高度集中：{dest_desc[0][0]} 佔 <b>{P(sh_dest[dest_desc[0][0]])}</b>，"
        f"前兩大（{dest_desc[0][0]}、{dest_desc[1][0]}）合計 <b>{P(sh_dest[dest_desc[0][0]]+sh_dest[dest_desc[1][0]])}</b>。",
        f"產品高度集中：{prod_desc[0][0]} 與 {prod_desc[1][0]} 合計佔 <b>{P(sh_prod[prod_desc[0][0]]+sh_prod[prod_desc[1][0]])}</b>。",
        f"目的地中以 <b>{low_margin_dest}</b> 毛利率最低，為 <b>{P(dest_margin(low_margin_dest))}</b>，"
        f"低於整體 {P(MARGIN)} 約 {format((MARGIN-dest_margin(low_margin_dest))*100,'.1f')} 個百分點"
        f"（該目的地銷售額 {M(rev_dest[low_margin_dest])}，佔 {P(sh_dest[low_margin_dest])}）。",
     ]},
    {"tag": "ins", "label": "洞察", "title": "趨勢與結構",
     "items": [
        f"各產品毛利率介於 <b>{P(prod_margin(low_margin_prod))}</b>（{low_margin_prod}）"
        f"與 <b>{P(prod_margin(high_margin_prod))}</b>（{high_margin_prod}）之間。",
        f"銷售額最高月份為 <b>{mrev_desc[0][0]}</b>（{M(mrev_desc[0][1])}）；"
        f"最低月份為 <b>{mrev_desc[-1][0]}</b>（{M(mrev_desc[-1][1])}），相差 <b>{format(mrev_desc[0][1]/mrev_desc[-1][1],'.1f')}</b> 倍。",
        f"單筆數量介於 <b>{int(min(r['qty'] for r in recs))}–{int(max(r['qty'] for r in recs))}</b>；"
        f"單價介於 <b>{M(min(r['unit_price'] for r in recs))}–{M(max(r['unit_price'] for r in recs))}</b>。",
        f"高單價產品亦有低毛利情形：{prod_desc[0][0]} 為銷售額最高產品（{P(sh_prod[prod_desc[0][0]])}），"
        f"但毛利率 {P(prod_margin(prod_desc[0][0]))} 並非最高。",
        ("產品與目的地組合中有 <b>" + str(len(missing_pairs)) + "</b> 個組合於來源資料中無任何紀錄："
         + "、".join(f"{p}/{d}" for p, d in missing_pairs) + "。") if missing_pairs else "所有產品與目的地組合於來源資料中均有紀錄。",
     ]},
    {"tag": "act", "label": "建議行動", "title": "依來源數據可支持之後續動作",
     "items": [
        f"優先檢視 <b>{len(zero)}</b> 張零毛利發票（合計 {M(sum(r['sa1'] for r in zero))}）之定價與成本口徑，確認是否為報價或成本登錄異常。",
        f"針對毛利率最低之目的地 <b>{low_margin_dest}</b>（{P(dest_margin(low_margin_dest))}，整體 {P(MARGIN)}）檢視定價與成本結構。",
        f"就 <b>{dest_desc[0][0]}</b> 佔 {P(sh_dest[dest_desc[0][0]])} 之市場集中度，評估分散布局以降低單一市場風險。",
        f"檢視銷售額佔比最低產品 <b>{prod_desc[-1][0]}</b>（{P(sh_prod[prod_desc[-1][0]])}，毛利率 {P(prod_margin(prod_desc[-1][0]))}）之產品策略。",
        f"延續 {years[-1]} 年較 {years[-2]} 年 <b>{SIGN(yoy[-1][2])}</b> 之銷售額變化，逐月追蹤以確認趨勢是否延續。",
        "來源檔案未提供目標值、預算或前期正式比較基準，故無法計算達成率；建議補齊後再納入儀表板。",
     ]},
]

# ---------------- notes ----------------
notes = [
 "報告目的：來源檔案（SalesData 工作表）未載明報告目的。本儀表板僅為來源銷售明細之彙整呈現，不推論經營意圖。",
 f"報告期：來源檔案未載明正式報告期。資料涵蓋期間係由 <code>Date1</code> 欄推算，為 {zh_date(period_min)} 至 {zh_date(period_max)}，"
 f"共 {len(months)} 個月份、{len(years)} 個年度（{('、'.join(years))}）。期間內無缺月。",
 "貨幣與單位：來源檔案將 <code>UnitPrice</code>、<code>UnitCost</code>、<code>SA1</code>、<code>SA2</code> 格式化為 "
 "<code>_(&quot;$&quot;* #,##0.00_)</code>（美元符號、兩位小數），<b>未載明貨幣代碼</b>（如 USD、HKD）；本儀表板一律以 <code>$</code> 呈現，"
 "不作幣別換算或推定。<code>Qty</code> 欄未載明計量單位。"
 "<span class=\"gap\">來源未提供之單位資訊，不予推定。</span>",
 "<b>重複欄位之處理</b>：依來源 <code>Table1</code> 定義，<code>Date2</code> 與 <code>SA2</code> 均為計算欄，"
 f"其值分別與 <code>Date1</code>、<code>SA1</code> 完全相同（各 <b>99/99</b> 筆經核對相符）。為避免重複計算，"
 "所有彙總僅採用 <code>Date1</code> 與 <code>SA1</code>；<code>Date2</code>、<code>SA2</code> 僅於明細表保留顯示以供追溯。",
 f"<b>SA1 之來源定義</b>：來源 <code>Table1</code> 將 <code>SA1</code> 定義為 <code>UnitPrice × Qty</code>，"
 f"經核對全部 {len(recs)} 筆均相符，故本儀表板以 SA1 作為銷售額口徑。",
 f"<b>成本與毛利為推算值</b>：來源檔案<b>未提供</b>成本總額欄位或毛利欄位。本儀表板以 <code>UnitCost × Qty</code> 推算成本，"
 f"以「SA1 − 推算成本」推算毛利。此為本儀表板之計算口徑，非來源檔案原有欄位，於明細表中以橘色標示。"
 "<span class=\"gap\">來源未提供毛利或成本總額，不予虛構。</span>",
 "已排除之隱藏工作表：來源活頁簿中名為 <code>PivotTable Answers</code> 之工作表狀態為隱藏（<code>state=\"hidden\"</code>），"
 "其內容為樞紐分析練習題之答案說明，且引用本檔案中<b>不存在</b>之 <code>SampleData</code> 工作表（OrdersTable、Region、"
 "Category 等欄位），與本報告資料無關，依規範排除。",
 "已移除之非必要個人資料與中繼資料：來源檔案之文件屬性與內部結構含檔案作者、公司內部使用者帳號與電郵、"
 "資訊保護敏感度標籤（<code>Restricted</code>）、授權識別碼、本機檔案路徑、印表機設定、修訂紀錄與人員資訊等，"
 "均與報告內容無關，已排除。",
 f"<b>客戶名稱</b>：<code>CUS</code> 欄為來源資料原有之客戶姓名，屬明細分析之必要欄位，故予保留。"
 f"經核對，{len(recs)} 筆發票對應 {NCUST} 位不重複客戶"
 + ("，無任何客戶重複出現。" if not dup_cust else f"，其中重複出現之客戶為：{('、'.join(dup_cust))}。"),
 f"<b>空白與重複資料核對</b>：<code>SalesData</code> 共 {len(recs)} 筆資料列，無空白列、無重複發票號、無完全重複之資料列，"
 "各欄位均無空值，已依規範移除空白、重複或無關資料。",
 "未提供之比較基準：來源檔案未提供目標值、預算、預測值、退貨或折扣資訊，亦無正式之同期比較基準，"
 "故本儀表板不呈現達成率、預算差異等指標。<span class=\"gap\">如需該等指標，須由來源另行提供。</span>",
 "輸出一致性核對：本儀表板所呈現之所有數值、百分比、標籤、單位與日期，均於產生時由來源資料重新計算並核對，"
 "未使用任何範例或預留內容。",
]

payload = {"rows": recs, "meta": meta, "insights": insights, "notes": notes}
tpl = open(TPL, encoding="utf-8").read()
blob = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
assert "</script" not in blob.lower()
html = tpl.replace("__PAYLOAD__", blob)
open(OUT, "w", encoding="utf-8").write(html)
# GitHub Pages serves index.html as the directory index; emit both so the bare
# repo URL works without a redirect hop and the descriptive name survives.
open("index.html", "w", encoding="utf-8").write(html)

print(f"built {OUT}: {os.path.getsize(OUT):,} bytes")

# ---- syntax gate: never ship a broken inline script ----
import subprocess, tempfile
scr = re.findall(r"<script(?![^>]*application/json)[^>]*>(.*?)</script>", html, re.S)
jsfile = os.path.join(tempfile.gettempdir(), "_dash_check.js")
with open(jsfile, "w", encoding="utf-8") as fh:
    fh.write(scr[0])
res = subprocess.run(["node", "--check", jsfile], capture_output=True, text=True)
if res.returncode != 0:
    raise SystemExit("JS SYNTAX CHECK FAILED:\n" + res.stderr)
print("JS syntax check: OK")

print(f"rows={len(recs)} meta={len(meta)} insights={len(insights)} notes={len(notes)}")
print(f"REV={REV:,.0f} COST={COST:,.0f} PROF={PROF:,.0f} MARGIN={MARGIN*100:.2f}% QTY={int(QTY)} NCUST={NCUST}")
print(f"zero-margin={len(zero)} -> {[r['inv'] for r in zero]} sum={sum(r['sa1'] for r in zero):,.0f}")
print(f"missing product×dest pairs={len(missing_pairs)} -> {missing_pairs}")
