# 原始版本（未修改）· Original snapshot (unmodified)

**語言 / Language**：**中文**（本檔上半）｜[English](#english)（下半）

本分支 `master` 保存**原封不動的原始檔案**：直接從 `G:\我的云端硬盘\project\成績表統計案例` 複製過來，一行未改。

- 想看**修正後、可直接執行**的整理版（含中英雙語說明與驗證記錄）→ 切到 [`main`](../../tree/main) 分支。
- 兩分支對照，即可看到實際改了哪些行：`git diff master main -- notebooks`

## 本分支內容

| 檔案 | 說明 |
| --- | --- |
| `成绩表.ipynb` | 原始版：`import xlwings`、輸出硬編碼 `D:\Python\Python+Excel练习`、`input()` 取科目序號 |
| `成绩表1+pic.ipynb` | 原始版：全流程 + 圖表（資料路徑假設與 notebook 同目錄） |
| `成绩表2.ipynb` | 原始版：讀 `mschool.xlsx` 但沿用簡體欄名與固定 50 行邏輯（執行會 `KeyError: '語文'`） |
| `mschool.xlsx` | 香港中四模擬數據（4 班 136 人），未修改 |
| `out/` | 原始產出：`st_scores.xlsx`、`student_scores_50.xlsx`、`修改後成績表.xlsx`、3 張 PNG、`科目分析輸出/` 6 份 Excel |

原始版跑不通的 5 個問題與修正方式，詳見 `main` 分支的 [`docs/verification.zh.md`](../../blob/main/docs/verification.zh.md)。

---

<a id="english"></a>

# Original snapshot (unmodified)

**Language / 語言**：[中文](#)（above）｜**English**（this section）

Branch `master` keeps the **exact original files**, copied verbatim from `G:\我的云端硬盘\project\成績表統計案例` — not a single line changed.

- For the **fixed, runnable** edition (with bilingual docs and the verification log), switch to [`main`](../../tree/main).
- Compare both branches to see exactly what changed: `git diff master main -- notebooks`

## Contents

| File | Note |
| --- | --- |
| `成绩表.ipynb` | Original: `import xlwings`, hard-coded `D:\Python\Python+Excel练习` output path, `input()` for the subject number |
| `成绩表1+pic.ipynb` | Original: full pipeline + charts (assumes data sits beside the notebook) |
| `成绩表2.ipynb` | Original: reads `mschool.xlsx` with Simplified headers and a fixed 50-row layout (fails with `KeyError: '語文'`) |
| `mschool.xlsx` | Hong Kong S4 mock data (4 classes, 136 students), untouched |
| `out/` | Original artefacts: `st_scores.xlsx`, `student_scores_50.xlsx`, `修改後成績表.xlsx`, 3 PNGs, 6 workbooks in `科目分析輸出/` |

The five defects of the original code and their fixes are documented in `docs/verification.en.md` on the `main` branch.
