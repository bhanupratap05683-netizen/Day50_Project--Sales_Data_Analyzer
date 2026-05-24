# Day 50 — Sales Data Analyzer

**Phase 3 Capstone | 84-Day Python & Excel Roadmap**

## What This Does

End-to-end data pipeline on a realistic, messy sales dataset:

```
Load → Clean → Analyze → Visualize → Export Report
```

## Files

| File | Purpose |
|---|---|
| `Day50_Sales_Raw.xlsx` | Raw input — intentionally dirty data |
| `Day50_Sales_Analyzer.py` | Full pipeline script |
| `Day50_Sales_Report.xlsx` | Output: 5-sheet clean analysis report |
| `Day50_Sales_Charts.png` | Dashboard: 5 charts |

## Pipeline Steps

| Step | What It Does |
|---|---|
| 1. Load | `pd.read_excel()` — detect missing values |
| 2. Clean | Remove duplicates, fix strings, fill missing Revenue, remove IQR outlier |
| 3. Analyze | GroupBy: Region, Product, Month, Salesperson |
| 4. Visualize | Bar, horizontal bar, line trend, pie, salesperson chart |
| 5. Export | Multi-sheet Excel report via `pd.ExcelWriter` |

## Data Issues Handled

- 2 exact duplicate rows → removed
- 4 missing Revenue values → recalculated (`Units_Sold × Unit_Price`)
- 1 missing Salesperson → filled with `"Unknown"`
- Dirty strings: `" South"`, `"south"`, `"ADITYA KUMAR"` → normalized with `.str.strip().str.title()`
- Outlier: `Units_Sold = 9999` → removed via IQR method

## Run

```bash
python Day50_Sales_Analyzer.py
```

## Skills Consolidated

`pandas` · `matplotlib` · `openpyxl` · data cleaning · outlier detection · GroupBy · `pd.ExcelWriter` · GridSpec subplots

---

*Day 50 of 84 | Phase 3 Complete*
