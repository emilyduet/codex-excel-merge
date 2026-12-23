# 用 ChatGPT Codex 把 12 份格式不一的 Excel 合成一張總表

> Merge 12 messy Excel files (different headers, date formats and duplicates) into one clean workbook with ChatGPT Codex. Prompts, generated tool, fake data and a grader included. Written in Traditional Chinese.

每個月的訂單檔欄位名稱不同、日期寫法不同、還有重複和缺漏？這裡有我們用過的三段提示詞、Codex 做出來的工具，和檢查它有沒有算錯的對帳程式。

![每月統計](docs/monthly.png)

**影片教學：** [12 份 Excel 一次合併！ChatGPT Codex 實測教學（6 分 24 秒）](https://youtu.be/3kQ6BNWTED4)｜[42 秒短版：49 筆訂單沒算到](https://youtu.be/d4rkIHLE-LY)

## 三步驟使用
需要 Python 3.9 以上。**資料全部是假的**，可以放心玩。

1. 按綠色的 **Code → Download ZIP**，解壓縮。
2. 在 `demo` 資料夾開啟終端機，執行 `python -m pip install openpyxl XlsxWriter`
3. 執行 `python merge.py`，打開產生的 `總表.xlsx`。

應該會看到：`讀取 12 份，原始 523 筆，重複 5 筆，待確認 6 筆，總表 512 筆，總金額 347,110 元`

再把 `next-month` 裡的檔案放進 `demo` 重跑一次，會變成 13 份、561 筆、379,710 元。

**換成你自己的檔案：** 不要直接套這支 `merge.py`，它只認得示範檔的欄位名稱。先備份，再把 [PROMPTS.md](PROMPTS.md) 的提示詞改成你的欄位，請 Codex 重做一支。客戶資料先去掉個資。

## 實測結果（2026-12-22，只測一次）
Codex CLI 0.172.0、GPT-6.3-Astra、思考強度 medium、Windows 11。

| 輪次 | 做什麼 | 時間 |
|---|---|---|
| 1 | 只看不做，列出格式差異 | 1 分 52 秒 |
| 2 | 合併、統計、做成工具 | 2 分 42 秒 |
| 3 | 修正沒看過的日期寫法 | 1 分 08 秒 |

第二輪做完，用事先寫好的 10 項評分對帳，**10／10**。每週額度顯示從 66% 變成 67%（Business 方案，畫面只顯示整數）。

## 踩到的坑
- **工具說成功，不代表有算進去。** 新月份日期寫成 `2027.1.5`，第一版照樣跑完，但 49 筆全進了「待確認」，總金額沒有增加。每次都要看「待確認」有幾筆。第三段提示詞修好了，也加上提醒。
- **欄位換成沒看過的名稱會停下來。** 例如「總價」變成「應收金額」，會顯示找不到必要欄位，不會亂猜。
- **換一台電腦要先裝套件。** 沒裝會提示安裝指令。

## 自己對帳
```
cd tests
python make_data.py data
python test_check.py data
```
`check.py` 是評分程式；`test_check.py` 用 2 份正確解答和 8 種故意弄錯的版本，確認它抓得到錯。檔案裡有公式、但沒有存計算結果時，會用到 LibreOffice。

## 授權
[CC BY-NC 4.0](LICENSE)：可以分享和修改，請標示 EmilyDuet 並附上這個網址，不可以商業使用。
YouTube：[EmilyDuet](https://www.youtube.com/channel/UC3T-DiCgDp4_JdcTGE6ZIFQ)
