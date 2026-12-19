# 瓦斯用量分析 Dashboard — Claude Code 操作指南

## 專案說明
追蹤家用瓦斯每日用量（Excel Daily_Summary）及手動記錄的實際雙月帳單；未有帳單的期間費用為估算值。

## 檔案結構
```
./
├── index.html              ← GitHub Pages dashboard
├── update_dashboard.py     ← 同步腳本（從 Excel 更新 HTML 並 push）
├── CLAUDE.md               ← 本說明檔
└── .gitignore              ← 排除 .xlsm / .xlsx
```

> Excel 檔（Gas usage.xlsm）放在本機專案資料夾，不進 git repo。

## 常用指令

### 更新 dashboard
```bash
python update_dashboard.py
```
這個指令會：
1. 讀取 .xlsm 的 Daily_Summary sheet（每日用量）
2. 更新 index.html 的 DATA BLOCK 區塊
3. git commit + push 到 GitHub

### 只更新 HTML，不 push
```bash
python update_dashboard.py --dry-run
```

## 實際帳單記錄（KNOWN_BILLS）
無法從 Excel 自動讀取，需從 gas.e-letter.com.tw 歷史帳單手動抄錄後，
更新 `update_dashboard.py` 內的 `KNOWN_BILLS` 清單（deg / rate / base / total / 可選 period）。deg 是帳單計費氣量，不是瓦斯表讀數；period 例如 `2026/10-11`，未知期間留空。
最新一筆帳單的單價會被用作所有月份的估算費率。

## 資料來源差異（與電費 app 不同）
- Excel 僅有逐日用量記錄（Daily_Summary sheet）；另有 7 筆手動記錄的帳單
- 瓦斯為雙月計費，週期依 12-1、2-3、4-5、6-7、8-9、10-11 配對，每期基本費 $300
- 估算以小數用量計算；實際帳單以整數度計費，金額可能不同

## GitHub Pages 網址
- `https://dksbluesky.github.io/gas-bill-analysis/`
