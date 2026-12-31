# 驗證與修正記錄（成績表統計案例）

> **語言 / Language**：**中文**（本檔）｜[English](verification.en.md)
>
> 驗證日期：2027-01-01｜驗證機器：Windows 10 (19045)｜Python 3.14.0 / pandas 3.1.2 / numpy 2.5.5 / matplotlib 3.11.2 / openpyxl 3.1.5
>
> 原始檔案位置：`G:\我的云端硬盘\project\成績表統計案例`（原檔一件未刪）

## 1. 驗證方法

1. 把原始 `.ipynb` 與資料檔複製到本機臨時目錄，**不修改原檔**先跑一次基準測試。
2. 用 `nbclient` 逐格執行（`allow_errors=True`），收集每個出錯格的 traceback；`input()` 以固定值代替，模擬「非互動執行」（如 nbconvert、排程、CI）。
3. 依報錯逐項修正，再全量重跑，直到三份 notebook 都是 0 錯誤。
4. 產出檔逐一開啟核對數值（Excel 工作表、圖表影像）。

## 2. 基準測試：原始程式的報錯

| Notebook | 出錯格數 | 報錯 |
| --- | --- | --- |
| `成绩表.ipynb` | 4 | 見下 |
| `成绩表1+pic.ipynb` | 6 | 見下 |
| `成绩表2.ipynb` | 2 | 見下 |

```text
# 成绩表.ipynb（原檔）
cell[0]  ModuleNotFoundError: No module named 'xlwings'
cell[2]  NameError: name 'pd' is not defined
cell[32] StdinNotImplementedError: raw_input was called, but this frontend does not support input requests.
cell[38] PermissionError: [WinError 21] 设备未就绪。: 'D:\\Python\\Python+Excel练习'

# 成绩表1+pic.ipynb（原檔）
cell[0] ModuleNotFoundError: No module named 'xlwings'
cell[2] NameError: name 'df' is not defined
cell[5] NameError: name 'df' is not defined
cell[7] NameError: name 'df' is not defined
cell[8] NameError: name 'df' is not defined
cell[9] NameError: name 'grade_means' is not defined

# 成绩表2.ipynb（原檔）
cell[0] ModuleNotFoundError: No module named 'xlwings'
cell[3] NameError: name 'df' is not defined
```

連鎖關係：三份 notebook 的第一格都是 `import xlwings as xw`（+ `print(xw.__version__)`），本機沒有安裝 `xlwings`（`ModuleNotFoundError`），這一格失敗後 `pd` / `df` 全部沒有被建立，於是後面每一格都 `NameError`。**只要移除這一行，其餘 NameError 全部消失。**

## 3. 五個問題與對應修正

### 問題 1：未使用的 `xlwings` 匯入擋住整份程式

- 現況：三份 notebook 第 1 格 `import xlwings as xw`，但全份程式沒有任何地方用到 `xw`（只用 pandas / numpy / matplotlib / openpyxl）。
- 修正：刪除該行（以及 `print(xw.__version__)`），不新增任何依賴。
- 結果：連鎖 `NameError` 全部消失。

### 問題 2：輸出目錄硬編碼 `D:\Python\Python+Excel练习`

- 現況：`成绩表.ipynb` 最後寫檔用 `output_dir = Path(r'D:\Python\Python+Excel练习')`，在沒有 D 槽的機器上 `mkdir` 直接 `PermissionError [WinError 21] 設備未就緒`。
- 修正：改成專案內 `output_dir = OUT_DIR`（即 `../outputs`）。
- 結果：寫檔成功，`outputs/修改後成績表.xlsx` 正常產出。

### 問題 3：`input()` 令非互動執行失敗

- 現況：三份 notebook 都用 `n = int(input('請輸入需要查看的科目序號（1-6）:'))`。在 Jupyter 手動執行時正常，但用 nbconvert / 排程 / CI 執行會 `StdinNotImplementedError`。
- 修正：

```python
import os
_n = os.environ.get('SUBJECT_NO')
n = int(_n) if _n else int(input('\n請輸入需要查看的科目序號（1-6）:'))
```

- 結果：互動時照樣提示輸入；自動化時 `SUBJECT_NO=3` 即可指定科目，行為與原本一致。

### 問題 4：`成绩表2.ipynb` 與 `mschool.xlsx` 欄位不符

- 現況：`成绩表2.ipynb` 讀的是 `mschool.xlsx`，但沿用 `st_scores.xlsx` 的簡體欄名對照表（`班级`／`语文`…）、固定「前 50 行學生」與 6 個固定科目。實測（僅移除 xlwings 那一行後重跑）：

```text
cell[0] KeyError: "None of [Index(['語文', '數學', '英語', '音樂', '視藝', '體育'], dtype='str')] are in the [columns]"
cell[3] KeyError: '語文'
```

- 差異原因：`mschool.xlsx` 的「全級成績總表」表頭在第 4 列（0 起計 `header=3`），欄名是「學號／班別／班號／姓名／性別／中國語文／英國語文／數學／公民與社會發展／選修科一／選修一成績…」，共 4 班 136 人，且表尾還有「全級平均分／最高分／最低分／及格率」四行；「公民科等級」「七科總分」等欄在原表中是空的。
- 修正：整份 notebook 依真實 schema 重寫（保留原本的 `analyze_subject_by_class()` 教學函數與輸出風格）：
  1. `pd.read_excel(..., sheet_name='全級成績總表', header=3)`；
  2. 只保留學號以 4 位數字開頭的學生列（剔除表尾統計行與空行）；
  3. `dropna(axis=1, how='all')` 丟棄全空欄；
  4. `班別` → `班級` 統一命名；
  5. 用 Python 補算原表空白的「七科總分／七科平均分／核心三科總分／班名次／全級名次」；
  6. 統計維度改為 4 個核心科目 + 3 個選修科成績，並匯出 9 個工作表的 Excel 與 2 張圖。
- 結果：0 錯誤，136 人全部納入統計（4A 35、4B 34、4C 34、4D 33）。

### 問題 5：資料檔假設與 notebook 同目錄

- 現況：`pd.read_excel('st_scores.xlsx')` 假設資料與 notebook 同目錄，但原始目錄中 `st_scores.xlsx` 其實在 `out/` 子目錄，notebook 放根目錄——換機器或移動 notebook 就找不到檔案。
- 修正：統一 `DATA_FILE = '../data/st_scores.xlsx'`、`OUT_DIR = Path('../outputs')`；`st_scores.xlsx`、`mschool.xlsx` 收進 `data/`，所有產出進 `outputs/`。
- 結果：在 `notebooks/` 目錄下執行即可，路徑不再依賴特定磁碟。

## 4. 修正後全量重跑結果

| Notebook | 單元格（程式格） | 錯誤數 | 內嵌圖表 | 產出 |
| --- | --- | --- | --- | --- |
| `notebooks/成绩表.ipynb` | 41（25） | **0** | — | `outputs/修改後成績表.xlsx` |
| `notebooks/成绩表1+pic.ipynb` | 11（11） | **0** | 4 | 2 張 PNG + `outputs/科目分析輸出/` 6 份 Excel |
| `notebooks/成绩表2.ipynb` | 13（7） | **0** | 2 | `outputs/mschool_全級分析.xlsx` + 2 張 PNG |

執行方式（可重現）：

```powershell
$env:SUBJECT_NO=3
jupyter nbconvert --to notebook --execute --inplace notebooks\成绩表.ipynb
jupyter nbconvert --to notebook --execute --inplace notebooks\成绩表1+pic.ipynb
jupyter nbconvert --to notebook --execute --inplace notebooks\成绩表2.ipynb
```

## 5. 數值核對

mschool 全級概況（`outputs/mschool_全級分析.xlsx` → 工作表「各科全級概況」）：

| 科目 | 全級平均分 | 最高 | 最低 | 及格率(≥50) |
| --- | --- | --- | --- | --- |
| 中國語文 | 69.26 | 98 | 32 | 95.6% |
| 英國語文 | 66.39 | 99 | 36 | 85.3% |
| 數學 | 68.45 | 100 | 19 | 87.5% |
| 公民與社會發展 | 73.51 | 98 | 47 | 99.3% |
| 選修一成績 | 65.29 | 99 | 35 | 89.7% |
| 選修二成績 | 66.07 | 97 | 34 | 88.2% |
| 選修三成績 | 69.23 | 98 | 34 | 91.2% |

中國語文各班（工作表「各班中國語文」）：

| 班級 | 人數 | 班平均 | 最高 | 最低 | 高於全級均分人數 | 超均分率 |
| --- | --- | --- | --- | --- | --- | --- |
| 4A | 35 | 76.29 | 98 | 44 | 26 | 74.3% |
| 4B | 34 | 70.50 | 88 | 42 | 21 | 61.8% |
| 4C | 34 | 66.44 | 88 | 50 | 13 | 38.2% |
| 4D | 33 | 63.42 | 98 | 32 | 10 | 30.3% |

學生總數 35+34+34+33 = 136，與原工作紙標題「共 4 班 136 人」一致。

## 6. 注意事項

- `mschool.xlsx` 的「班級與科目分析」工作表是 Excel 公式看板，檔案從未被 Excel 開啟重算，因此 pandas/openpyxl 讀到的快取值為空。本專案的統計全部在 Python 內重算，不依賴該工作表。
- `input()` 在互動 Jupyter 中本來就能用；問題只在「非互動執行」。修正後兩種情境都可用。
- 原目錄另有 `out/student_scores_50.xlsx`（與 `st_scores.xlsx` 同大小同內容的重複檔）與 `out/各科成績散點圖.png`（舊版腳本產物，現有三份 notebook 都不生成），未複製進倉庫，原檔仍留在 Google Drive。
