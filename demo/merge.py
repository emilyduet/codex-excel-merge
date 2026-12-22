# 由 ChatGPT Codex（GPT-6.3-Astra）依 PROMPTS.md 產生，EmilyDuet 出題、實測和對帳。
# 原版：https://github.com/emilyduet/codex-excel-merge ｜授權：CC BY-NC 4.0，分享請標示 EmilyDuet
"""在本程式所在資料夾重建訂單總表。"""
import re
import sys
import subprocess
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from tempfile import NamedTemporaryFile

try:
    import openpyxl
    import xlsxwriter
except ImportError:
    bundled = Path.home() / ".cache/codex-runtimes/codex-primary-runtime/dependencies/python/python.exe"
    if bundled.exists() and not bundled.samefile(sys.executable):
        sys.exit(subprocess.call([str(bundled), __file__]))
    sys.exit("請先執行 python -m pip install openpyxl XlsxWriter")

ROOT = Path(__file__).resolve().parent
OUTPUT = ROOT / "總表.xlsx"
FIELDS = ["訂單編號", "日期", "品項", "數量", "金額"]
ALIASES = [
    ["訂單編號", "訂單號碼", "單號", "Order ID"],
    ["日期", "訂購日期", "Date"],
    ["品項", "商品", "品名", "Item"],
    ["數量", "件數", "Qty"],
    ["金額", "總價", "小計", "Amount"],
]


def key(v):
    return "".join(str(v).lower().split())


def parse_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    m = re.fullmatch(r"(\d{3,4})年(\d{1,2})月(\d{1,2})日", str(v))
    if not m:
        m = re.fullmatch(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", str(v))
    if not m:
        m = re.fullmatch(r"(\d{4})\.(\d{1,2})\.(\d{1,2})", str(v))
    if not m:
        raise ValueError
    y, month, day = map(int, m.groups())
    return date(y + (1911 if len(m[1]) == 3 else 0), month, day)


def number(v, money=False):
    t = str(v)
    if money:
        t = re.sub(r"^NT\$\s*", "", t, flags=re.I)
    if not re.fullmatch(r"[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?", t):
        raise ValueError
    return Decimal(t.replace(",", ""))


def read_orders(files, warnings=None):
    lookup = {key(name): i for i, names in enumerate(ALIASES) for name in names}
    good, dup, pending = {}, [], []
    count = 0
    for file in files:
        start_count, start_pending = count, len(pending)
        book = openpyxl.load_workbook(file, read_only=True)
        try:
            for sheet in book:
                pos = None
                nonempty = False
                for line, cells in enumerate(sheet.iter_rows(), 1):
                    values = [c.value.strip() if isinstance(c.value, str) else c.value for c in cells]
                    if all(v in (None, "") for v in values):
                        continue
                    nonempty = True
                    found = [(lookup[key(v)], j) for j, v in enumerate(values) if key(v) in lookup]
                    if len(dict(found)) == 5:
                        if len(found) != 5:
                            raise ValueError(f"{file.name} {sheet.title} 第 {line} 列欄名重複")
                        pos = dict(found)
                        continue
                    if pos is None:
                        continue
                    if next(v for v in values if v not in (None, "")) in ("合計", "總計", "小計"):
                        continue
                    count += 1
                    source = [file.name, sheet.title, line]
                    raw = [values[pos[i]] for i in range(5)]
                    row = raw.copy()
                    issues = []
                    for i, v in enumerate(raw):
                        if v in ("", None):
                            issues.append(FIELDS[i] + "空白")
                            continue
                        try:
                            if cells[pos[i]].data_type in ("f", "e"):
                                raise ValueError
                            if i == 1:
                                row[i] = parse_date(v)
                            elif i in (3, 4):
                                row[i] = number(v, i == 4)
                            elif i == 0 and isinstance(v, int) and not isinstance(v, bool):
                                row[i] = str(v)
                            elif not isinstance(v, str):
                                raise ValueError
                        except ValueError:
                            issues.append(FIELDS[i] + "無法辨識")
                    if issues:
                        pending.append(raw + ["、".join(issues)] + source)
                    elif row[0] in good:
                        prior, origin = good[row[0]]
                        note = "內容相同" if prior == row else "同編號，內容不同"
                        dup.append(row + [note] + source + [f"{origin[0]} / {origin[1]} / 第{origin[2]}列"])
                    else:
                        good[row[0]] = (row, source)
                if nonempty and pos is None:
                    raise ValueError(f"{file.name} 的 {sheet.title} 找不到五個必要欄位，請檢查標題")
        finally:
            book.close()
        file_count = count - start_count
        file_pending = len(pending) - start_pending
        if warnings is not None and file_pending * 10 > file_count:
            warnings.append(
                f"提醒：{file.name} 有 {file_pending}/{file_count} 筆待確認"
                f"（{file_pending / file_count:.2%}），超過 10%。"
            )
    rows = sorted((r for r, _ in good.values()), key=lambda r: (r[1], r[0]))
    if len(rows) + len(dup) + len(pending) != count:
        raise RuntimeError("筆數核對失敗")
    return rows, dup, pending, count


def build(path, rows, dup, pending):
    totals = defaultdict(Decimal)
    for _, d, _, _, amount in rows:
        totals[d.strftime("%Y-%m")] += amount
    total = sum(totals.values(), Decimal(0))
    with xlsxwriter.Workbook(str(path), {"strings_to_formulas": False, "strings_to_urls": False}) as wb:
        def fmt(**opts):
            return wb.add_format(dict(font_name="Microsoft JhengHei", font_size=10,
                                      valign="vcenter", font_color="#19334A", **opts))

        def heading(color):
            return wb.add_format({"font_name": "Microsoft JhengHei", "bold": True,
                                  "font_color": "white", "bg_color": color, "valign": "vcenter"})

        navy, teal, orange = "#183B56", "#087F78", "#A45212"
        formats = [{k: fmt(bg_color=bg, num_format=pattern) for k, pattern in
                    enumerate(["General", "yyyy-mm-dd", "#,##0.00", "#,##0"])}
                   for bg in ("#FFFFFF", "#EFF5F8")]
        audit = ["來源檔案", "工作表", "原始列號"]
        for name, data, extra, color in [
            ("總表", rows, [], navy),
            ("重複", dup, ["比對結果"] + audit + ["保留位置"], teal),
            ("待確認", pending, ["待確認原因"] + audit, orange)]:
            sh = wb.add_worksheet(name)
            sh.hide_gridlines(2)
            sh.set_tab_color(color)
            sh.freeze_panes(1, 1)
            sh.set_default_row(21)
            sh.set_row(0, 27)
            sh.write_row(0, 0, FIELDS + extra, heading(color))
            for j, width in enumerate([19, 19, 19, 13, 17, 26, 22, 16, 14, 43][:5+len(extra)]):
                sh.set_column(j, j, width)
            sh.autofilter(0, 0, max(1, len(data)), 4 + len(extra))
            for i, record in enumerate(data, 1):
                for j, value in enumerate(record):
                    style = 1 if isinstance(value, date) else 0
                    if isinstance(value, Decimal):
                        style = 3 if value == int(value) else 2
                    sh.write(i, j, value, formats[i % 2][style])
        sh = wb.add_worksheet("每月統計")
        sh.hide_gridlines(2)
        sh.set_tab_color(teal)
        sh.set_column("A:A", 17)
        sh.set_column("B:B", 22)
        sh.set_column("C:C", 3)
        sh.set_default_row(23)
        sh.set_row(0, 28)
        sh.write_row(0, 0, ["月份", "金額（元）"], heading(navy))
        sh.freeze_panes(1, 0)
        n = len(totals)
        end = len(rows) + 1
        dates = f"'總表'!$B$2:$B${end}"
        amounts = f"'總表'!$E$2:$E${end}"
        amount_style = 2 if any(v != int(v) for v in totals.values()) else 3
        for i, (month, amount) in enumerate(sorted(totals.items()), 1):
            sh.write_string(i, 0, month, formats[i % 2][0])
            a = f"A{i+1}"
            start = f"DATE(LEFT({a},4),RIGHT({a},2),1)"
            stop = f"DATE(LEFT({a},4),RIGHT({a},2)+1,1)"
            formula = f'=SUMIFS({amounts},{dates},">="&{start},{dates},"<"&{stop})'
            sh.write_formula(i, 1, formula, formats[i % 2][amount_style], float(amount))
        sh.write(n+1, 0, "合計", heading(teal))
        final = heading(teal)
        final.set_num_format("#,##0" if amount_style == 3 else "#,##0.00")
        sh.write_formula(n+1, 1, f"=SUM(B2:B{n+1})" if n else "=0", final, float(total))
        if n:
            chart = wb.add_chart({"type": "column"})
            chart.add_series({"name": "金額", "categories": [sh.name, 1, 0, n, 0],
                              "values": [sh.name, 1, 1, n, 1], "fill": {"color": teal},
                              "border": {"none": True}, "gap": 48,
                              "data_labels": {"value": True, "num_format": "#,##0", "font": {"size": 9}}})
            chart.set_title({"name": "每月訂單金額（元）", "name_font": {"size": 14}})
            chart.set_legend({"none": True})
            chart.set_y_axis({"num_format": "#,##0", "major_gridlines": {"visible": True, "line": {"color": "#DFE8ED"}}})
            chart.set_x_axis({"num_font": {"size": 9, "rotation": -45}, "interval_unit": 1})
            chart.set_size({"width": max(760, 62*n), "height": 420})
            sh.insert_chart("D2", chart)
    return total


def main():
    files = sorted(p for p in ROOT.iterdir() if p.is_file() and p.suffix.lower() == ".xlsx"
                   and p != OUTPUT and not p.name.startswith("~"))
    if not files:
        sys.exit("找不到來源 .xlsx 檔案")
    warnings = []
    rows, dup, pending, count = read_orders(files, warnings)
    with NamedTemporaryFile(dir=ROOT, prefix="~merge-", suffix=".xlsx", delete=False) as temp:
        path = Path(temp.name)
    try:
        total = build(path, rows, dup, pending)
        check = openpyxl.load_workbook(path, data_only=True)
        try:
            if [s.max_row-1 for s in check.worksheets[:3]] != list(map(len, (rows, dup, pending))):
                raise ValueError("輸出筆數不符")
            stats = check["每月統計"]
            if Decimal(str(stats.cell(stats.max_row, 2).value)) != total or (rows and not stats._charts):
                raise ValueError("統計或圖表核對失敗")
        finally:
            check.close()
        path.replace(OUTPUT)
    finally:
        path.unlink(missing_ok=True)
    print(f"讀取 {len(files)} 份，原始 {count} 筆，重複 {len(dup)} 筆，待確認 {len(pending)} 筆，總表 {len(rows)} 筆，總金額 {total:,} 元")
    for warning in warnings:
        print(warning)


if __name__ == "__main__":
    try:
        main()
    except PermissionError:
        sys.exit("無法存取檔案，請關閉總表.xlsx 並確認資料夾權限後重跑。")
