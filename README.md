# 股票投資與個人財務盤點

用 Python 自動產生 Excel 財務報表，上傳 Google Sheets 後股價即時自動更新。

## 功能

- **股票投資組合追蹤**：只需填入代號、股數、均攤成本，名稱與現價全部自動帶入
- **個人財務盤點**：資產、負債、淨資產一覽
- **每月收支分析**：收入 vs 支出、儲蓄率、圓餅圖
- **總覽儀表板**：8 個 KPI 卡片

## 環境需求

```bash
pip install openpyxl yfinance
```

## 使用方式

1. 編輯 `finance_tracker.py` 頂端的設定區，填入你的持股與財務資料
2. 執行腳本產生 Excel：

```bash
python finance_tracker.py
```

3. 將產生的 `財務盤點.xlsx` 上傳至 [Google Sheets](https://sheets.google.com)
4. 股票名稱與現價自動更新（透過 `=GOOGLEFINANCE()` 函式）

## 股票代號格式

| 市場 | 格式 | 範例 |
|---|---|---|
| 台股 | `TPE:代號` | `TPE:2330` |
| 美股 (NASDAQ) | `NASDAQ:代號` | `NASDAQ:AAPL` |
| 美股 (NYSE) | `NYSE:代號` | `NYSE:TSLA` |
| 港股 | `HKG:代號` | `HKG:0700` |

## 設定範例

```python
PORTFOLIO = [
    {"name": "台積電", "ticker": "2330.TW", "gf_ticker": "TPE:2330", "shares": 200, "avg_cost": 1736.38},
    {"name": "聯發科", "ticker": "2454.TW", "gf_ticker": "TPE:2454", "shares": 100, "avg_cost": 1200.00},
]
```
