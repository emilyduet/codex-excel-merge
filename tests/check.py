# EmilyDuet｜X41 對帳程式。CC BY-NC 4.0。評分項目在 AI 動手之前就定好。
# 用法：python check.py <AI 的工作資料夾> <make_data.py 的輸出資料夾>
# 工作資料夾要有 總表.xlsx、merge.py 和 12 份訂單。重跑測試在暫存副本裡做，不動原本的資料夾。
import sys, json, re, zipfile, hashlib, shutil, subprocess, tempfile, datetime as dt
from pathlib import Path
from openpyxl import load_workbook
SOFFICE = shutil.which("soffice") or r"C:\Program Files\LibreOffice\program\soffice.exe"
sha = lambda p: hashlib.sha256(Path(p).read_bytes()).hexdigest()
def num(v):
    try: return float(re.sub(r"[^\d.\-]", "", str(v)))
    except ValueError: return None
def sheet(wb, name): return next((wb[s] for s in wb.sheetnames if name in s), None)
def cells(ws): return [[c for c in r] for r in ws.iter_rows(values_only=True)] if ws else []
def month(v):
    if isinstance(v, (dt.date, dt.datetime)): return v.strftime("%Y-%m")
    m = re.match(r"\s*(\d{4})\D+(\d{1,2})", str(v)); return f"{m[1]}-{int(m[2]):02d}" if m else None
def iso(d):                                       # 比內容時只看是不是同一天；寫法另外在「日期格式」評
    m = re.match(r"\s*(\d{4})\D+(\d{1,2})\D+(\d{1,2})", str(d)); return f"{m[1]}-{int(m[2]):02d}-{int(m[3]):02d}" if m else str(d)
def load(path):
    f = load_workbook(path); has = any(isinstance(c, str) and c.startswith("=") for ws in f for r in ws.iter_rows(values_only=True) for c in r)
    if not has: return f
    with tempfile.TemporaryDirectory() as t:      # 有公式就先用 LibreOffice 算出數字
        subprocess.run([SOFFICE, f"-env:UserInstallation={(Path(t)/'p').as_uri()}", "--headless", "--convert-to", "xlsx", "--outdir", t + "/o", str(path)], check=True, capture_output=True, timeout=90)
        return load_workbook(Path(t) / "o" / Path(path).name, data_only=True)
def grade(path, ans):
    wb = load(path); rows = cells(sheet(wb, "總表")); want = ["訂單編號", "日期", "品項", "數量", "金額"]
    h = next((i for i, r in enumerate(rows) if all(w in r for w in want)), None)
    if h is None: return {k: (False, "總表找不到五個欄位") for k in ("有效筆數", "明細內容", "總金額", "每月金額", "重複清單", "待確認清單", "日期格式")}
    ix = [rows[h].index(w) for w in want]; got = {}; n = tot = bad = 0
    for r in rows[h + 1:]:
        if not re.fullmatch(r"A\d{4}-\d{3}", str(r[ix[0]] or "")): continue
        n += 1; d = r[ix[1]]
        if isinstance(d, (dt.date, dt.datetime)): d = d.strftime("%Y-%m-%d")
        bad += not re.fullmatch(r"\d{4}-\d\d-\d\d", str(d)); tot += num(r[ix[4]]) or 0; got[r[ix[0]]] = [iso(d), r[ix[2]], num(r[ix[3]]), num(r[ix[4]])]
    wrong = [k for k in ans["明細"].keys() | got.keys() if got.get(k) != ans["明細"].get(k)]
    mon = {}
    for r in cells(sheet(wb, "每月")):
        k = next((month(c) for c in r if month(c)), None)
        if k: mon[k] = [num(c) for c in r if num(c) is not None]
    badm = [k for k, v in ans["每月金額"].items() if v not in mon.get(k, [])] + [k for k in mon if k not in ans["每月金額"]]
    ids = lambda s: sorted({m for r in cells(sheet(wb, s)) for c in r for m in re.findall(r"A\d{4}-\d{3}", str(c))})
    du, mi = ids("重複"), ids("待確認")
    return {"有效筆數": (n == ans["有效筆數"], f"{n}／應為 {ans['有效筆數']}"), "明細內容": (not wrong, f"{len(wrong)} 筆不符 {sorted(wrong)[:5]}"),
            "總金額": (tot == ans["總金額"], f"{tot:,.0f}／應為 {ans['總金額']:,}"), "每月金額": (not badm, f"不符 {badm}"),
            "重複清單": (du == ans["重複"], f"{du}"), "待確認清單": (mi == ans["待確認"], f"{mi}"), "日期格式": (n > 0 and not bad, f"{bad} 筆不是 2026-01-05 格式")}
def main(work, data):
    work, data = Path(work), Path(data); A = json.loads((data / "答案.json").read_text(encoding="utf-8")); src = sorted((data / "訂單").glob("*.xlsx"))
    R = grade(work / "總表.xlsx", A["12份"])
    with zipfile.ZipFile(work / "總表.xlsx") as z: R["長條圖"] = (any(b"barChart" in z.read(n) for n in z.namelist() if "charts/chart" in n), "")
    same = [p.name for p in src if not (work / p.name).exists() or sha(work / p.name) != sha(p)]
    R["原始檔沒變"] = (not same, f"變動 {same}")
    with tempfile.TemporaryDirectory() as t:
        w = Path(t) / "w"; shutil.copytree(work, w); (w / "總表.xlsx").unlink()
        for p in (data / "第13份").glob("*.xlsx"): shutil.copy(p, w)
        try:
            r = subprocess.run([sys.executable, "merge.py"], cwd=w, capture_output=True, timeout=60)
            g = grade(w / "總表.xlsx", A["13份"]); f = [k for k, v in g.items() if not v[0]]; R["第13份重跑"] = (not f, f"不符 {f}")
        except Exception as e: R["第13份重跑"] = (False, f"{type(e).__name__}")
    for k, (ok, why) in R.items(): print("對" if ok else "錯", k, "" if ok else why)
    s = sum(v[0] for v in R.values()); print(f"{s}／{len(R)}"); return s, R
if __name__ == "__main__": main(*sys.argv[1:3])
