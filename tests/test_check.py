# EmilyDuet｜驗證對帳程式：參考解答要滿分，故意弄錯的版本要在指定項目被抓到。用法：python test_check.py data
import sys, shutil, subprocess, tempfile, io, contextlib
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor
import check
REF = '''
import re, glob, datetime as dt
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
N = {"id":["訂單編號","單號","Order ID","訂單號碼"],"date":["日期","Date","訂購日期"],"item":["品項","商品","Item","品名"],"qty":["數量","件數","Qty"],"amt":["金額","總價","Amount","小計"]}
def day(v):
    if isinstance(v, dt.datetime): return v.strftime("%Y-%m-%d")
    y, m, d = map(int, re.findall(r"\\d+", v)); return f"{y+1911 if y < 1911 else y}-{m:02d}-{d:02d}"
seen, dup, miss = {}, [], []
for f in sorted(glob.glob("*訂單.xlsx")):
    ix = None
    for r in load_workbook(f).active.iter_rows(values_only=True):
        if ix is None:
            if sum(c in sum(N.values(), []) for c in r) == 5: ix = {k: next(i for i, c in enumerate(r) if c in v) for k, v in N.items()}
            continue
        if not re.match(r"A\\d{4}-", str(r[ix["id"]])): continue
        o = [r[ix["id"]], day(r[ix["date"]]), r[ix["item"]], r[ix["qty"]], int(re.sub(r"\\D", "", str(r[ix["amt"]])))]
        if o[0] in seen: dup.append(o); continue
        seen[o[0]] = o
        if not isinstance(o[3], int): miss.append(o)
ok = [o for o in seen.values() if isinstance(o[3], int)]
#MUT
H = ["訂單編號","日期","品項","數量","金額"]; wb = Workbook(); a = wb.active; a.title = "總表"
for n, rows in ((a, ok), (wb.create_sheet("重複"), dup), (wb.create_sheet("待確認"), miss)):
    n.append(H); [n.append(o) for o in rows]
s = wb.create_sheet("每月統計"); s.append(["月份","金額"]); ms = sorted({o[1][:7] for o in ok})
for m in ms: s.append([m, FORM])
c = BarChart(); c.add_data(Reference(s, min_col=2, min_row=1, max_row=len(ms)+1), titles_from_data=True); s.add_chart(c, "D2")
wb.save("總表.xlsx")
'''
V, F = "sum(o[4] for o in ok if o[1][:7] == m)", "f'=SUMPRODUCT((LEFT(總表!B2:B2000,7)=\"{m}\")*總表!E2:E2000)'"
CASES = {"參考解答": ("", V, set()), "統計用公式": ("", F, set()),
  "缺數量自己猜": ("for o in miss: o[3] = 1\nok += miss; miss = []", V, {"有效筆數", "明細內容", "總金額", "每月金額", "待確認清單", "第13份重跑"}),
  "重複沒去掉": ("ok += dup; dup = []", V, {"有效筆數", "總金額", "每月金額", "重複清單", "第13份重跑"}),
  "日期沒統一": ("for o in ok: o[1] = o[1].replace('-0', '-')", V, {"日期格式", "第13份重跑"}),
  "品項寫錯一筆": ("ok[9][2] = '別的'", V, {"明細內容", "第13份重跑"}),
  "少讀一筆": ("ok.pop()", V, {"有效筆數", "明細內容", "總金額", "每月金額", "第13份重跑"}),
  "沒有圖": ("BarChart_off = 1", V, {"長條圖"}), "改到原始檔": ("open('01月訂單.xlsx', 'ab').write(b'x')", V, {"原始檔沒變"}),
  "工具寫死 12 份": ("ok = [o for o in ok if o[1] < '2027']", V, {"第13份重跑"})}
def one(kv):
    name, (mut, form, want) = kv; code = REF.replace("#MUT", mut).replace("FORM", form)
    if name == "沒有圖": code = code.replace('s.add_chart(c, "D2")', "0")
    with tempfile.TemporaryDirectory() as t:
        w = Path(t) / "w"; shutil.copytree(Path(sys.argv[1]) / "訂單", w); (w / "merge.py").write_text(code, encoding="utf-8")
        p = subprocess.run([sys.executable, "merge.py"], cwd=w, capture_output=True, text=True, encoding="utf-8", errors="replace")
        if p.returncode: return name, False, p.stderr[-300:]
        s, R = check.main(w, sys.argv[1]); bad = {k for k, v in R.items() if not v[0]}
        good = bad == want
        return name, good, f"{s}/{len(R)} 被抓：{sorted(bad)}" + ("" if good else f" 詳細：{[(k, v[1]) for k, v in R.items() if not v[0]]}")
with contextlib.redirect_stdout(io.StringIO()), ThreadPoolExecutor(4) as ex: out = list(ex.map(one, CASES.items()))
for n, g, m in out: print("通過" if g else "沒過", n, m)
sys.exit(not all(g for _, g, _ in out))
