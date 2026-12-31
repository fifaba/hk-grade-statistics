# Verification & Fix Log (Grade Statistics Case)

> **Language / 語言**：[中文](verification.zh.md)｜**English**（this file）
>
> Date: 2027-01-01｜Machine: Windows 10 (19045)｜Python 3.14.0 / pandas 3.1.2 / numpy 2.5.5 / matplotlib 3.11.2 / openpyxl 3.1.5
>
> Source folder: `G:\我的云端硬盘\project\成績表統計案例` (nothing deleted there)

## 1. Method

1. Copied the original `.ipynb` files and data to a local scratch folder and ran a **baseline** without touching the originals.
2. Executed cell by cell with `nbclient` (`allow_errors=True`), collecting every traceback; `input()` was stubbed to emulate a **headless** run (nbconvert, scheduler, CI).
3. Fixed each failure and re-ran the full set until all three notebooks finished with zero errors.
4. Opened every output (Excel sheets, chart images) and checked the numbers.

## 2. Baseline: what the original code did

| Notebook | Failing cells | Error |
| --- | --- | --- |
| `成绩表.ipynb` | 4 | see below |
| `成绩表1+pic.ipynb` | 6 | see below |
| `成绩表2.ipynb` | 2 | see below |

```text
# 成绩表.ipynb (original)
cell[0]  ModuleNotFoundError: No module named 'xlwings'
cell[2]  NameError: name 'pd' is not defined
cell[32] StdinNotImplementedError: raw_input was called, but this frontend does not support input requests.
cell[38] PermissionError: [WinError 21] 设备未就绪。: 'D:\\Python\\Python+Excel练习'

# 成绩表1+pic.ipynb (original)
cell[0] ModuleNotFoundError: No module named 'xlwings'
cell[2] NameError: name 'df' is not defined
cell[5] NameError: name 'df' is not defined
cell[7] NameError: name 'df' is not defined
cell[8] NameError: name 'df' is not defined
cell[9] NameError: name 'grade_means' is not defined

# 成绩表2.ipynb (original)
cell[0] ModuleNotFoundError: No module named 'xlwings'
cell[3] NameError: name 'df' is not defined
```

Chain reaction: all three notebooks open with `import xlwings as xw` (plus `print(xw.__version__)`). `xlwings` is not installed here, so that first cell fails and neither `pd` nor `df` is ever defined — every later cell then raises `NameError`. **Removing that one line clears all the cascading errors.**

## 3. Five problems and their fixes

### Problem 1 — an unused `xlwings` import blocks everything

- Observed: cell 1 of each notebook imports `xlwings as xw`, but `xw` is never used (only pandas / numpy / matplotlib / openpyxl are).
- Fix: deleted the import (and the version print). No new dependency added.
- Result: all cascading `NameError`s disappear.

### Problem 2 — hard-coded `D:\Python\Python+Excel练习`

- Observed: `output_dir = Path(r'D:\Python\Python+Excel练习')`; on a machine without a D: drive, `mkdir` raises `PermissionError [WinError 21]`.
- Fix: `output_dir = OUT_DIR` (`../outputs` inside the project).
- Result: file writes succeed; `outputs/修改後成績表.xlsx` produced.

### Problem 3 — `input()` breaks headless runs

- Observed: `n = int(input('...'))`. Fine in interactive Jupyter, but nbconvert / scheduler / CI hits `StdinNotImplementedError`.
- Fix:

```python
import os
_n = os.environ.get('SUBJECT_NO')
n = int(_n) if _n else int(input('\n請輸入需要查看的科目序號（1-6）:'))
```

- Result: interactive use still prompts; automation passes `SUBJECT_NO=3`.

### Problem 4 — `成绩表2.ipynb` does not match `mschool.xlsx`

- Observed: the notebook reads `mschool.xlsx` but reuses the Simplified-column mapping (`班级` / `语文` …), a fixed "first 50 rows" and 6 fixed subject names. After removing only the xlwings line, the run still failed:

```text
cell[0] KeyError: "None of [Index(['語文', '數學', '英語', '音樂', '視藝', '體育'], dtype='str')] are in the [columns]"
cell[3] KeyError: '語文'
```

- Why: in `mschool.xlsx` the header sits on row 4 (`header=3`) and the columns are `學號 / 班別 / 班號 / 姓名 / 性別 / 中國語文 / 英國語文 / 數學 / 公民與社會發展 / 選修科一 / 選修一成績 …`, with 4 classes and 136 students; four summary rows (`全級平均分 / 最高分 / 最低分 / 及格率`) trail the data, and the `公民科等級` / `七科總分` columns are empty.
- Fix: rewrote the notebook against the real schema while keeping the original teaching function `analyze_subject_by_class()` and its output style:
  1. `pd.read_excel(..., sheet_name='全級成績總表', header=3)`;
  2. keep only student rows whose 學號 starts with four digits (drops summary and blank rows);
  3. `dropna(axis=1, how='all')` to drop empty columns;
  4. rename `班別` → `班級`;
  5. recompute the blank `七科總分 / 七科平均分 / 核心三科總分 / 班名次 / 全級名次` columns in Python;
  6. analyse 4 core subjects + 3 elective score columns, export a 9-sheet workbook and 2 charts.
- Result: 0 errors, all 136 students included (4A 35, 4B 34, 4C 34, 4D 33).

### Problem 5 — data files assumed to sit next to the notebook

- Observed: `pd.read_excel('st_scores.xlsx')` while the file actually lived in the `out/` subfolder.
- Fix: `DATA_FILE = '../data/st_scores.xlsx'`, `OUT_DIR = Path('../outputs')`; data collected under `data/`, everything generated under `outputs/`.
- Result: runs from `notebooks/` on any machine, no drive-letter dependency.

## 4. Full re-run after the fixes

| Notebook | Cells (code) | Errors | Embedded charts | Outputs |
| --- | --- | --- | --- | --- |
| `notebooks/成绩表.ipynb` | 41 (25) | **0** | — | `outputs/修改後成績表.xlsx` |
| `notebooks/成绩表1+pic.ipynb` | 11 (11) | **0** | 4 | 2 PNGs + 6 workbooks in `outputs/科目分析輸出/` |
| `notebooks/成绩表2.ipynb` | 13 (7) | **0** | 2 | `outputs/mschool_全級分析.xlsx` + 2 PNGs |

Reproduce:

```powershell
$env:SUBJECT_NO=3
jupyter nbconvert --to notebook --execute --inplace notebooks\成绩表.ipynb
jupyter nbconvert --to notebook --execute --inplace notebooks\成绩表1+pic.ipynb
jupyter nbconvert --to notebook --execute --inplace notebooks\成绩表2.ipynb
```

## 5. Number checks

mschool grade summary (`outputs/mschool_全級分析.xlsx` → sheet `各科全級概況`):

| Subject | Grade mean | Max | Min | Pass rate (≥50) |
| --- | --- | --- | --- | --- |
| 中國語文 | 69.26 | 98 | 32 | 95.6% |
| 英國語文 | 66.39 | 99 | 36 | 85.3% |
| 數學 | 68.45 | 100 | 19 | 87.5% |
| 公民與社會發展 | 73.51 | 98 | 47 | 99.3% |
| 選修一成績 | 65.29 | 99 | 35 | 89.7% |
| 選修二成績 | 66.07 | 97 | 34 | 88.2% |
| 選修三成績 | 69.23 | 98 | 34 | 91.2% |

Chinese per class (sheet `各班中國語文`):

| Class | Headcount | Mean | Max | Min | Above grade mean | Rate |
| --- | --- | --- | --- | --- | --- | --- |
| 4A | 35 | 76.29 | 98 | 44 | 26 | 74.3% |
| 4B | 34 | 70.50 | 88 | 42 | 21 | 61.8% |
| 4C | 34 | 66.44 | 88 | 50 | 13 | 38.2% |
| 4D | 33 | 63.42 | 98 | 32 | 10 | 30.3% |

35 + 34 + 34 + 33 = 136 students, matching the worksheet title ("4 classes, 136 students").

## 6. Notes

- The `班級與科目分析` sheet in `mschool.xlsx` is an Excel formula dashboard that was never recalculated, so pandas/openpyxl sees blank cells. This project recomputes everything in Python and does not depend on it.
- `input()` works fine in interactive Jupyter; only headless runs were broken. Both paths work after the fix.
- Two files in the original folder were **not** copied into the repo: `out/student_scores_50.xlsx` (same size and content as `st_scores.xlsx`) and `out/各科成績散點圖.png` (produced by an older script; none of the three notebooks generates it). Both remain on Google Drive.
