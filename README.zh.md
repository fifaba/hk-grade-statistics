# 成績表統計分析（繁體中文完整說明）

> **語言 / Language**：**中文**（本檔）｜[English](README.en.md)

## 1. 這個專案做什麼

把兩份模擬成績表用 pandas 做完整統計，並把結果寫成圖表與 Excel，全程可重複執行：

1. **資料清理**：欄名簡繁映射、表頭定位、剔除表尾統計行與全空欄、NaN 補值。
2. **全級統計**：各科平均分、最高分、最低分、及格率。
3. **班級對比**：各班人數、平均分、高低分、高於全級均分人數與超均分率。
4. **個人層面**：總分、平均分、排名（班名次／全級名次）。
5. **視覺化與匯出**：直方圖、分組柱狀圖、折線＋柱狀疊圖，匯出多工作表 Excel。

## 2. 目錄結構

```
hk-grade-statistics/
├── data/
│   ├── st_scores.xlsx          # 50 人高一表（簡體欄名）
│   └── mschool.xlsx            # 香港中四模擬數據（136 人，4 核心 + 3 選修）
├── notebooks/
│   ├── 成绩表.ipynb            # 基礎操作：讀取、欄名映射、describe、排名、寫回 Excel
│   ├── 成绩表1+pic.ipynb       # 全流程：統計函數 + 6 科逐一匯出 + 2 張圖
│   └── 成绩表2.ipynb           # mschool 版：清理 → 補算總分/名次 → 全級與各班 → 圖表
├── outputs/                    # 全部由 notebook 生成
├── docs/
│   ├── verification.zh.md / verification.en.md
├── requirements.txt
└── README.md / README.zh.md / README.en.md
```

## 3. 執行方式

```bash
pip install -r requirements.txt
jupyter lab notebooks/                     # 互動：會提示輸入科目序號 1–6
```

非互動／自動化：

```bash
SUBJECT_NO=3 jupyter nbconvert --to notebook --execute --inplace notebooks/成绩表.ipynb
```

Windows PowerShell：

```powershell
$env:SUBJECT_NO=3; jupyter nbconvert --to notebook --execute --inplace notebooks\成绩表.ipynb
```

`SUBJECT_NO` 對應 `{1: 語文, 2: 數學, 3: 英語, 4: 音樂, 5: 視藝, 6: 體育}`。

## 4. 驗證結果（2027-01-01）

三份 notebook 以 `nbclient` 從頭到尾執行，**0 錯誤**，執行後的輸出（含圖表）已內嵌在 notebook 中。

| Notebook | 單元格（程式格） | 結果 | 內嵌圖表 |
| --- | --- | --- | --- |
| `成绩表.ipynb` | 41（25） | ✅ 0 錯誤 | — |
| `成绩表1+pic.ipynb` | 11（11） | ✅ 0 錯誤 | 4 張 |
| `成绩表2.ipynb` | 13（7） | ✅ 0 錯誤 | 2 張 |

環境：Windows 10（19045）、Python 3.14.0、pandas 3.1.2、numpy 2.5.5、matplotlib 3.11.2、openpyxl 3.1.5。

### 產出檔案

| 檔案 | 說明 |
| --- | --- |
| `outputs/修改後成績表.xlsx` | st_scores 清洗後總表：個人總分、平均分、排名 + 各科平均／最高／最低分三行 |
| `outputs/科目分析輸出/語文|數學|英語|音樂|視藝|體育_成績分析.xlsx` | 每科一份，兩個工作表：全級概況、各班表現 |
| `outputs/各科成績直方圖.png` | 6 科分佈直方圖（含平均分與中位數參考線） |
| `outputs/各班各科成績柱狀圖.png` | 3 個班 × 6 科分組柱狀圖，柱頂標註分數 |
| `outputs/mschool_全級分析.xlsx` | 9 個工作表：清理後總表、各科全級概況、各班 × 7 科 |
| `outputs/mschool_各班核心科目平均分.png` | 4 班 × 4 核心科目分組柱狀圖 + 全級平均分折線 |
| `outputs/mschool_各科成績分佈.png` | 7 科分佈直方圖（含及格線 50 參考線） |

### 可核對的數字

- mschool 全級平均分：中國語文 69.26、英國語文 66.39、數學 68.45、公民與社會發展 73.51。
- mschool 中國語文各班平均分：4A 76.29（超均分率 74.3%）、4B 70.50（61.8%）、4C 66.44（38.2%）、4D 63.42（30.3%）。
- 學生總數 136 人（4A 35、4B 34、4C 34、4D 33），與原始工作紙標題「共 4 班 136 人」一致。

## 5. 修正清單

| # | 原始狀況 | 修正後 |
| --- | --- | --- |
| 1 | `import xlwings as xw` 未安裝、未使用，令整個初始化格失敗 | 移除該匯入（全份程式沒用到 xlwings） |
| 2 | 寫檔路徑硬編碼 `D:\Python\Python+Excel练习` | 專案內 `outputs/` 相對路徑 |
| 3 | `n = int(input(...))` 令非互動執行報 `StdinNotImplementedError` | 先讀環境變數 `SUBJECT_NO`，沒有才用 `input()` |
| 4 | `成绩表2.ipynb` 讀 `mschool.xlsx` 但用簡體欄名與固定 50 行 | 依真實 schema 重寫：`header=3`、只保留學號為 4 位數字的學生列、丟棄全空欄、補算七科總分／平均分／班名次／全級名次 |
| 5 | 資料檔假設與 notebook 同目錄 | `data/`、`outputs/` 相對路徑，notebook 在 `notebooks/` 下亦能跑 |

## 6. 未納入本倉庫的檔案

原始目錄（`G:\我的云端硬盘\project\成績表統計案例`）內另有兩件**未刪除、只是沒複製過來**：

- `out/student_scores_50.xlsx`：與 `out/st_scores.xlsx` 內容相同（同尺寸 13,007 bytes），屬重複檔。
- `out/各科成績散點圖.png`：舊版腳本產物，現有三份 notebook 都不生成這張圖。

另：`out/修改後成績表.xlsx`、`out/各科成績直方圖.png`、`out/各班各科成績柱狀圖.png`、`out/科目分析輸出/*` 已複製到本倉庫 `outputs/`，並由 notebook 重新生成覆蓋。

## 7. 備註：mschool.xlsx 的公式看板

`mschool.xlsx` 的「班級與科目分析」工作表是 Excel 公式看板，檔案未經 Excel 開檔計算，所以用 pandas/openpyxl 讀出來是空白（沒有快取值）。本專案不依賴那些公式，全部統計在 Python 內重算。
