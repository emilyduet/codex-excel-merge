# EmilyDuet｜X41 假資料產生器。CC BY-NC 4.0。全部是假資料，固定種子，每次產生的內容相同。
# 用法：python make_data.py <輸出資料夾>   會產生 訂單/（12 份）、第13份/、答案.json
import sys, json, random, datetime as dt
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
SEED = 41
ITEMS = {"草莓蛋糕": 80, "手工餅乾": 25, "焦糖布丁": 45, "水果果凍": 20, "起司塔": 60, "巧克力泡芙": 35}
HEAD = [["訂單編號", "日期", "品項", "數量", "金額"], ["日期", "單號", "商品", "件數", "總價"],
        ["Order ID", "Item", "Qty", "Amount", "Date"], ["品名", "數量", "小計", "訂購日期", "訂單號碼"]]
KEYS = [["id", "date", "item", "qty", "amt"], ["date", "id", "item", "qty", "amt"],
        ["id", "item", "qty", "amt", "date"], ["item", "qty", "amt", "date", "id"]]
def month_rows(rng, y, m):
    days = ((dt.date(y + m // 12, m % 12 + 1, 1)) - dt.date(y, m, 1)).days
    ds = sorted(rng.randint(1, days) for _ in range(rng.randint(36, 52)))
    out = []
    for i, d in enumerate(ds, 1):
        it = rng.choice(list(ITEMS)); q = rng.randint(1, 30)
        out.append(dict(id=f"A{y%100:02d}{m:02d}-{i:03d}", date=dt.date(y, m, d), item=it, qty=q, amt=q * ITEMS[it]))
    return out
def write(path, rows, k, m, rng):
    """k＝欄位版型；日期、金額寫法和標題列、合計列依月份輪流換"""
    wb = Workbook(); ws = wb.active; ws.title = ["工作表1", "訂單", "Sheet1", "明細"][k]
    if m % 3 == 0: ws.append([f"小日子點心店 {m} 月訂單"]); ws.append(["（示範用假資料）"]); ws["A1"].font = Font(bold=True, size=14)
    ws.append(HEAD[k])
    for c in ws[ws.max_row]: c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="FFF2CC")
    style = (m + 1) % 3
    for r in rows:
        d = r["date"]
        v = dict(r, date=[d, f"{d.year}/{d.month}/{d.day}", f"{d.year-1911}年{d.month}月{d.day}日"][style],
                 amt=f"NT${r['amt']:,}" if m % 4 == 2 else r["amt"])
        ws.append([v[x] for x in KEYS[k]])
        if style == 0: ws.cell(ws.max_row, KEYS[k].index("date") + 1).number_format = "yyyy-mm-dd"
    if m % 2 == 0:
        t = [None] * 5; t[0] = "合計"
        t[KEYS[k].index("qty")] = sum(r["qty"] for r in rows if isinstance(r["qty"], int)); t[KEYS[k].index("amt")] = sum(r["amt"] for r in rows)
        ws.append(t)
    for c in "ABCDE": ws.column_dimensions[c].width = 16
    wb.save(path)
def answer(months):
    seen, dup, miss = {}, [], []
    raw = 0
    for rows in months:
        for r in rows:
            raw += 1
            if r["id"] in seen: dup.append(r["id"]); continue
            seen[r["id"]] = r
            if not isinstance(r["qty"], int): miss.append(r["id"])
    ok = [r for r in seen.values() if isinstance(r["qty"], int)]
    mon = {}
    for r in ok: k = r["date"].strftime("%Y-%m"); mon[k] = mon.get(k, 0) + r["amt"]
    return dict(原始筆數=raw, 有效筆數=len(ok), 總金額=sum(mon.values()), 每月金額=mon, 重複=sorted(dup), 待確認=sorted(miss),
                明細={r["id"]: [str(r["date"]), r["item"], r["qty"], r["amt"]] for r in ok})
def main(out):
    rng = random.Random(SEED); out = Path(out)
    (out / "訂單").mkdir(parents=True, exist_ok=True); (out / "第13份").mkdir(exist_ok=True)
    ms = [month_rows(rng, 2026, m) for m in range(1, 13)]
    for m in (2, 5, 9, 11):                       # 缺數量，共 4 筆
        rng.choice(ms[m - 1][5:-5])["qty"] = None
    for m, t in ((6, "兩盒"), (12, "約10")):        # 看不懂的數量，共 2 筆：不可以自己決定
        rng.choice(ms[m - 1][5:-5])["qty"] = t
    full = lambda m: [r for r in ms[m - 1][3:-3] if isinstance(r["qty"], int)]
    for m in (3, 7, 10): r = rng.choice(full(m)); ms[m - 1].insert(ms[m - 1].index(r) + 4, dict(r))   # 同檔重複 3 筆
    for m in (4, 8): ms[m].insert(0, dict(ms[m - 1][-1]))                                           # 月底那筆又出現在下個月檔案，2 筆
    m13 = month_rows(rng, 2027, 1)
    for m, rows in enumerate(ms, 1): write(out / "訂單" / f"{m:02d}月訂單.xlsx", rows, (m - 1) % 4, m, rng)
    write(out / "第13份" / "2027年01月訂單.xlsx", m13, 1, 1, rng)
    (out / "答案.json").write_text(json.dumps({"12份": answer(ms), "13份": answer(ms + [m13])}, ensure_ascii=False, indent=1), encoding="utf-8")
if __name__ == "__main__": main(sys.argv[1])
