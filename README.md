# 成績表統計分析 · Student Grade Statistics

**語言 / Language**：**中文**（本檔上半）｜[English](#english)（下半）

用 pandas 把兩份模擬成績表（50 人高一簡體表 / 136 人香港中四繁體表）跑成全級與各班統計，並自動輸出圖表與 Excel 分析檔的完整案例。三個 Jupyter notebook 全部可直接執行，已附執行後的輸出。

> **版本分支**：`main` = 修正後的可執行整理版（本分支）；`master` = **原始未修改版**，直接來自 Google Drive 原目錄、一行未改（含 `out/` 原始產出）。想看實際改了哪些行：`git diff master main -- notebooks`

## 快速開始

```bash
git clone https://github.com/fifaba/hk-grade-statistics.git
cd hk-grade-statistics
pip install -r requirements.txt
jupyter lab notebooks/          # 互動執行
```

一鍵非互動執行（CI／排程可用）：

```bash
# macOS / Linux / Git Bash
SUBJECT_NO=3 jupyter nbconvert --to notebook --execute --inplace notebooks/*.ipynb
```

```powershell
# Windows PowerShell
$env:SUBJECT_NO=3; jupyter nbconvert --to notebook --execute --inplace notebooks/成绩表.ipynb
```

`SUBJECT_NO` 是「要查看哪一科」的序號（1–6）；直接開 Jupyter 執行時，程式會提示你輸入。

## 資料與 Notebook

| 資料 | 內容 |
| --- | --- |
| `data/st_scores.xlsx` | 高一 50 名學生、3 個班、6 科，簡體欄名（用來練欄名映射與總分／排名補算） |
| `data/mschool.xlsx` | 香港中四級模擬數據，4 班 136 人，4 個核心科目 + 3 個選修科目，繁體欄名，表頭在第 4 行 |

| Notebook | 單元格 | 主要產出 |
| --- | --- | --- |
| `notebooks/成绩表.ipynb` | 41 | `outputs/修改後成績表.xlsx`（含各科平均分／最高分／最低分行） |
| `notebooks/成绩表1+pic.ipynb` | 11 | `outputs/各科成績直方圖.png`、`outputs/各班各科成績柱狀圖.png`、`outputs/科目分析輸出/*.xlsx`（6 份） |
| `notebooks/成绩表2.ipynb` | 13 | `outputs/mschool_全級分析.xlsx`、`outputs/mschool_各班核心科目平均分.png`、`outputs/mschool_各科成績分佈.png` |

## 驗證結果

三份 notebook 以 `nbclient` 全量執行（非互動），**全部 0 錯誤**：

| Notebook | 執行結果 | 內嵌圖表 |
| --- | --- | --- |
| `成绩表.ipynb` | ✅ 0 錯誤 | — |
| `成绩表1+pic.ipynb` | ✅ 0 錯誤 | 4 張 |
| `成绩表2.ipynb` | ✅ 0 錯誤 | 2 張 |

執行環境：Python 3.14.0 / pandas 3.1.2 / numpy 2.5.5 / matplotlib 3.11.2 / openpyxl 3.1.5 / Windows 10。

算出來的關鍵數字（可自行核對）：

- **st_scores（50 人 / 3 班 / 6 科）**：總分與平均分按前 50 名學生逐行計算，末尾追加「各科平均分、最高分、最低分」三行，並以總分排名。
- **mschool（136 人 / 4 班）**：全級平均分 中國語文 69.26、英國語文 66.39、數學 68.45、公民與社會發展 73.51；中國語文各班平均分 4A 76.29 / 4B 70.50 / 4C 66.44 / 4D 63.42（4A 明顯領先）。

## 原始程式跑不通的地方（已修好）

| # | 問題 | 修正 |
| --- | --- | --- |
| 1 | 三份 notebook 第一行都 `import xlwings`，本機沒裝、且整份程式沒真正使用 → 後續 `pd`／`df` 全部 `NameError` | 移除未使用的匯入 |
| 2 | 輸出目錄硬編碼 `Path(r'D:\Python\Python+Excel练习')` → `PermissionError [WinError 21] 設備未就緒`（本機沒有 D 槽） | 改為專案內 `../outputs` |
| 3 | 用 `input()` 取科目序號 → 非互動執行 `StdinNotImplementedError`，無法自動化 | 改成「環境變數 `SUBJECT_NO` 優先，否則互動輸入」 |
| 4 | `成绩表2.ipynb` 讀 `mschool.xlsx` 卻套用簡體欄名與固定 50 行邏輯 → `KeyError` | 改寫為 `mschool.xlsx` 真實欄位（表頭 `header=3`、剔除 4 行統計行、丟棄全空欄、補算總分／平均分／班名次／全級名次） |
| 5 | 資料檔假設與 notebook 同目錄（`st_scores.xlsx` 實際在 `out/` 子目錄） | 統一為 `data/` 與 `outputs/` 相對路徑 |

詳細的錯誤訊息與逐格執行記錄見 [`docs/verification.zh.md`](docs/verification.zh.md)。原 Google Drive 目錄的檔案一件未刪，全部保留。

## 文檔導覽

| 文檔 | 中文 | English |
| --- | --- | --- |
| 首頁索引 | `README.md`（本檔） | [Section below](#english) |
| 完整說明 | [`README.zh.md`](README.zh.md) | [`README.en.md`](README.en.md) |
| 驗證與修正記錄 | [`docs/verification.zh.md`](docs/verification.zh.md) | [`docs/verification.en.md`](docs/verification.en.md) |

---

<a id="english"></a>

# Student Grade Statistics

**Language / 語言**：[中文](#)（above）｜**English**（this section）

A complete, runnable case study: two mock gradebooks (a 50-student Form-4 sheet with Simplified-Chinese headers, and a 136-student Hong Kong S4 sheet with Traditional-Chinese headers) analysed with pandas — whole-grade and per-class statistics, charts, and Excel reports, all produced automatically.

> **Branches**: `main` = the fixed, runnable edition (this branch); `master` = the **untouched original snapshot**, copied verbatim from the Google Drive folder (including the original `out/` artefacts). See the actual diff with `git diff master main -- notebooks`.

## Quick start

```bash
git clone https://github.com/fifaba/hk-grade-statistics.git
cd hk-grade-statistics
pip install -r requirements.txt
jupyter lab notebooks/
```

Headless run (CI / scheduling friendly):

```bash
# macOS / Linux / Git Bash
SUBJECT_NO=3 jupyter nbconvert --to notebook --execute --inplace notebooks/*.ipynb
```

```powershell
# Windows PowerShell
$env:SUBJECT_NO=3; jupyter nbconvert --to notebook --execute --inplace notebooks/成绩表.ipynb
```

`SUBJECT_NO` selects which subject (1–6) to profile; when you run the notebook interactively, it prompts instead.

## Data and notebooks

| Data | Contents |
| --- | --- |
| `data/st_scores.xlsx` | 50 Form-4 students, 3 classes, 6 subjects, Simplified-Chinese headers (column mapping, totals and ranking practice) |
| `data/mschool.xlsx` | Hong Kong S4 mock data: 4 classes, 136 students, 4 core + 3 elective subjects, Traditional-Chinese headers, header on row 4 |

| Notebook | Cells | Main output |
| --- | --- | --- |
| `notebooks/成绩表.ipynb` | 41 | `outputs/修改後成績表.xlsx` (adds per-subject mean / max / min rows) |
| `notebooks/成绩表1+pic.ipynb` | 11 | `outputs/各科成績直方圖.png`, `outputs/各班各科成績柱狀圖.png`, `outputs/科目分析輸出/*.xlsx` (6 files) |
| `notebooks/成绩表2.ipynb` | 13 | `outputs/mschool_全級分析.xlsx`, `outputs/mschool_各班核心科目平均分.png`, `outputs/mschool_各科成績分佈.png` |

## Verification

All three notebooks were executed end-to-end with `nbclient` (non-interactive) — **zero errors**:

| Notebook | Result | Embedded charts |
| --- | --- | --- |
| `成绩表.ipynb` | ✅ 0 errors | — |
| `成绩表1+pic.ipynb` | ✅ 0 errors | 4 |
| `成绩表2.ipynb` | ✅ 0 errors | 2 |

Environment: Python 3.14.0 / pandas 3.1.2 / numpy 2.5.5 / matplotlib 3.11.2 / openpyxl 3.1.5 / Windows 10.

Sample figures (independently checkable):

- **st_scores (50 students / 3 classes / 6 subjects)**: totals and averages computed per student, then per-subject mean / max / min rows appended, ranking by total score.
- **mschool (136 students / 4 classes)**: grade means — Chinese 69.26, English 66.39, Maths 68.45, Citizenship 73.51; Chinese per class — 4A 76.29, 4B 70.50, 4C 66.44, 4D 63.42.

## What was broken (and fixed)

| # | Problem | Fix |
| --- | --- | --- |
| 1 | Every notebook started with `import xlwings` — not installed, never used → cascading `NameError` on `pd` / `df` | Removed the unused import |
| 2 | Output folder hard-coded to `D:\Python\Python+Excel练习` → `PermissionError [WinError 21]` (no D: drive on this machine) | Relative `../outputs` inside the project |
| 3 | `input()` for the subject number → `StdinNotImplementedError` when run headless | `SUBJECT_NO` environment variable first, interactive prompt as fallback |
| 4 | `成绩表2.ipynb` read `mschool.xlsx` but used Simplified-Chinese column names and a fixed 50-row layout → `KeyError` | Rewritten against the real schema (`header=3`, dropped the 4 summary rows and empty columns, recomputed totals / averages / class & grade ranks) |
| 5 | Data files assumed to sit next to the notebook (`st_scores.xlsx` actually lived in `out/`) | Unified `data/` and `outputs/` relative paths |

Full error traces and cell-by-cell records: [`docs/verification.en.md`](docs/verification.en.md). Nothing in the original Google Drive folder was deleted.

## Documentation

| Document | 中文 | English |
| --- | --- | --- |
| Index | [`README.zh.md`](README.zh.md) | `README.en.md`（this section） |
| Full notes | [`README.zh.md`](README.zh.md) | [`README.en.md`](README.en.md) |
| Verification log | [`docs/verification.zh.md`](docs/verification.zh.md) | [`docs/verification.en.md`](docs/verification.en.md) |
