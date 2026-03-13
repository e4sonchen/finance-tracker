"""
股票投資與個人財務盤點 Excel 產生器
- 現價欄位寫入 =GOOGLEFINANCE() 公式，上傳 Google Sheets 後自動更新
- yfinance 僅用於產生時決定顏色與其他分頁的數字參考值
- 台積電代號：yfinance=2330.TW / Google Finance=TPE:2330
"""

import yfinance as yf
import openpyxl
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.series import DataPoint
from datetime import datetime
import os

# ── 設定區 ──────────────────────────────────────────────────────────────────
OUTPUT_FILE = os.path.join(os.path.dirname(__file__), "財務盤點.xlsx")

# 初始持股資料
# ticker    = yfinance 代號 (抓取參考價格用)
# gf_ticker = Google Finance 代號 (寫入公式用，上傳 Google Sheets 後自動更新)
# 台灣股票格式：TPE:股票代號  美股範例：NASDAQ:AAPL / NYSE:TSLA
PORTFOLIO = [
    {"name": "台積電", "ticker": "2330.TW", "gf_ticker": "TPE:2330", "shares": 200, "avg_cost": 1736.38},
]

# 個人財務資料（可自行修改）
ASSETS = [
    {"category": "現金與存款", "item": "活期存款",     "amount": 500_000},
    {"category": "現金與存款", "item": "定期存款",     "amount": 300_000},
    {"category": "股票投資",   "item": "股票市值",     "amount": 0},      # 自動填入
    {"category": "基金/ETF",   "item": "00878 ETF",   "amount": 80_000},
    {"category": "不動產",     "item": "自住房產估值", "amount": 8_000_000},
    {"category": "其他資產",   "item": "汽車殘值",     "amount": 200_000},
]

LIABILITIES = [
    {"category": "房貸",   "item": "房屋貸款餘額",  "amount": 4_500_000},
    {"category": "車貸",   "item": "汽車貸款餘額",  "amount": 80_000},
    {"category": "信用卡", "item": "信用卡未繳款",  "amount": 15_000},
]

MONTHLY_INCOME = [
    {"item": "薪資收入",   "amount": 80_000},
    {"item": "租金收入",   "amount": 0},
    {"item": "投資配息",   "amount": 3_000},
    {"item": "其他收入",   "amount": 2_000},
]

MONTHLY_EXPENSE = [
    {"item": "房貸/租金",  "amount": 25_000},
    {"item": "餐飲伙食",   "amount": 8_000},
    {"item": "交通費",     "amount": 3_000},
    {"item": "保險費",     "amount": 5_000},
    {"item": "娛樂/購物",  "amount": 6_000},
    {"item": "其他支出",   "amount": 3_000},
]
# ────────────────────────────────────────────────────────────────────────────


# ── 色彩定義 ─────────────────────────────────────────────────────────────────
C_DARK_BLUE  = "1F3864"
C_MID_BLUE   = "2F5496"
C_LIGHT_BLUE = "D6E4F7"
C_GREEN      = "375623"
C_LIGHT_GREEN= "E2EFDA"
C_RED        = "C00000"
C_LIGHT_RED  = "FFE0E0"
C_GOLD       = "C9A84C"
C_LIGHT_GOLD = "FFF2CC"
C_GRAY       = "F2F2F2"
C_WHITE      = "FFFFFF"

def fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def font(bold=False, size=11, color="000000", name="微軟正黑體"):
    return Font(bold=bold, size=size, color=color, name=name)

def border_thin():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def border_medium():
    s = Side(style="medium", color="000000")
    return Border(left=s, right=s, top=s, bottom=s)

def align(h="center", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def num_fmt(ws, cell_ref, fmt):
    ws[cell_ref].number_format = fmt

# ── 工具函式 ──────────────────────────────────────────────────────────────────
def set_col_width(ws, col, width):
    ws.column_dimensions[get_column_letter(col)].width = width

def set_row_height(ws, row, height):
    ws.row_dimensions[row].height = height

def title_cell(ws, cell_ref, text, bg=C_DARK_BLUE, fg="FFFFFF", size=12, bold=True):
    c = ws[cell_ref]
    c.value = text
    c.fill = fill(bg)
    c.font = font(bold=bold, size=size, color=fg)
    c.alignment = align()
    c.border = border_thin()

def header_cell(ws, cell_ref, text, bg=C_MID_BLUE, fg="FFFFFF"):
    c = ws[cell_ref]
    c.value = text
    c.fill = fill(bg)
    c.font = font(bold=True, color=fg)
    c.alignment = align()
    c.border = border_thin()

def data_cell(ws, cell_ref, value, bg=C_WHITE, fmt=None, h="right"):
    c = ws[cell_ref]
    c.value = value
    c.fill = fill(bg)
    c.font = font()
    c.alignment = align(h=h)
    c.border = border_thin()
    if fmt:
        c.number_format = fmt

def section_title(ws, cell_ref, text):
    c = ws[cell_ref]
    c.value = text
    c.fill = fill(C_GOLD)
    c.font = font(bold=True, size=11, color=C_DARK_BLUE)
    c.alignment = align(h="left")
    c.border = border_thin()


def fetch_price(ticker):
    """用 yfinance 取得最新收盤價"""
    try:
        tk = yf.Ticker(ticker)
        hist = tk.history(period="2d")
        if not hist.empty:
            return float(hist["Close"].iloc[-1])
    except Exception:
        pass
    return None


# ════════════════════════════════════════════════════════════════════════════
#  Sheet 1 ── 股票投資組合
#  欄位設計：
#    ✍️ 手填欄 (橘色標頭)：B名稱  C代號(GF格式)  D股數  E均攤成本
#    ⚡ 自動欄 (藍色標頭)：F現價  G成本總額  H市值  I損益  J報酬率
#  預留 MAX_DATA_ROWS 行，新增股票只需在空白列填 B~E 即可
# ════════════════════════════════════════════════════════════════════════════
MAX_DATA_ROWS = 20   # 預留幾行（含已有資料）可在此調整

def build_portfolio_sheet(wb, fetch_date):
    ws = wb.create_sheet("股票投資組合")
    ws.sheet_view.showGridLines = False

    DATA_START = 5          # 資料從第 5 列開始（前面多一行說明列）
    DATA_END   = DATA_START + MAX_DATA_ROWS - 1
    TOTAL_ROW  = DATA_END + 1

    # ── 欄寬 ────────────────────────────────────────────────────────────────
    # A  B(名稱)  C(代號)  D(股數)  E(均攤)  F(現價)  G(成本)  H(市值)  I(損益)  J(報酬率)  K
    widths = [3, 14, 13, 11, 13, 12, 14, 14, 14, 12, 3]
    for i, w in enumerate(widths, 1):
        set_col_width(ws, i, w)

    # ── 大標題 ───────────────────────────────────────────────────────────────
    ws.merge_cells("B1:J1")
    c = ws["B1"]
    c.value = "股票投資組合追蹤"
    c.fill  = fill(C_DARK_BLUE)
    c.font  = font(bold=True, size=16, color="FFFFFF")
    c.alignment = align()
    set_row_height(ws, 1, 38)

    ws.merge_cells("B2:J2")
    c = ws["B2"]
    c.value = f"資料更新時間：{fetch_date}   |   股價來源：Google Finance（上傳 Google Sheets 後自動更新）"
    c.fill  = fill(C_LIGHT_BLUE)
    c.font  = font(size=10, color=C_MID_BLUE)
    c.alignment = align(h="right")
    set_row_height(ws, 2, 18)

    # ── 圖例說明列 (第 3 列) ──────────────────────────────────────────────────
    set_row_height(ws, 3, 18)
    ws.merge_cells("B3:E3")
    c = ws["B3"]
    c.value = "✍️  橘色欄位 → 請手動填寫（僅需填代號、股數、均攤成本）"
    c.fill  = fill("FFF0D9")
    c.font  = font(size=9, bold=True, color="C55A11")
    c.alignment = align(h="left")
    for col in ["C", "D", "E"]:
        ws[f"{col}3"].fill = fill("FFF0D9")
        ws[f"{col}3"].border = border_thin()

    ws.merge_cells("F3:J3")
    c = ws["F3"]
    c.value = "⚡  藍色欄位 → 公式自動計算（含股票名稱、現價），請勿手動修改"
    c.fill  = fill(C_LIGHT_BLUE)
    c.font  = font(size=9, bold=True, color=C_MID_BLUE)
    c.alignment = align(h="left")
    for col in ["G", "H", "I", "J"]:
        ws[f"{col}3"].fill = fill(C_LIGHT_BLUE)
        ws[f"{col}3"].border = border_thin()

    # ── 欄標題 (第 4 列)，兩種顏色區分 ──────────────────────────────────────
    C_ORANGE_HDR = "C55A11"  # 手填欄標頭字色
    C_ORANGE_BG  = "FCE4D6"  # 手填欄標頭底色
    set_row_height(ws, 4, 22)

    # 手填欄：只剩 C(代號)、D(股數)、E(均攤成本)
    input_headers = [
        (3, "代號 (GF格式) ✍️"),
        (4, "持股股數(股) ✍️"),
        (5, "均攤成本(元) ✍️"),
    ]
    for ci, h in input_headers:
        c = ws[f"{get_column_letter(ci)}4"]
        c.value = h
        c.fill  = fill(C_ORANGE_BG)
        c.font  = font(bold=True, color=C_ORANGE_HDR)
        c.alignment = align()
        c.border = border_thin()

    # 自動欄：B(名稱)、F(現價)、G(成本)、H(市值)、I(損益)、J(報酬率)
    auto_headers = [
        (2,  "股票名稱 ⚡"),
        (6,  "現價(元) ⚡"),
        (7,  "成本總額(元) ⚡"),
        (8,  "市值總額(元) ⚡"),
        (9,  "未實現損益(元) ⚡"),
        (10, "報酬率(%) ⚡"),
    ]
    for ci, h in auto_headers:
        header_cell(ws, f"{get_column_letter(ci)}4", h, bg=C_MID_BLUE)

    # ── 資料列：先填已有持股，再補空白列（皆帶公式） ─────────────────────────
    total_cost   = 0
    total_market = 0

    # 從 PORTFOLIO 抓參考股價（決定初始底色）
    price_cache = {}
    for stock in PORTFOLIO:
        p = fetch_price(stock["ticker"])
        price_cache[stock["ticker"]] = p if p else stock["avg_cost"]

    for r in range(DATA_START, DATA_END + 1):
        set_row_height(ws, r, 20)
        idx = r - DATA_START   # 0-based
        has_data = idx < len(PORTFOLIO)

        if has_data:
            stock     = PORTFOLIO[idx]
            name      = stock["name"]
            gf_ticker = stock.get("gf_ticker", "")
            shares    = stock["shares"]
            avg_cost  = stock["avg_cost"]
            live      = price_cache[stock["ticker"]]
            pnl_ref   = shares * live - shares * avg_cost
            bg        = C_LIGHT_GREEN if pnl_ref >= 0 else C_LIGHT_RED
            total_cost   += shares * avg_cost
            total_market += shares * live
        else:
            name = gf_ticker = ""
            shares = avg_cost = None
            bg = C_WHITE

        # ── B: 股票名稱（自動 ── GOOGLEFINANCE 帶入）────────────────────
        # 代號空白則顯示空白；否則從 Google Finance 取公司名稱
        c = ws[f"B{r}"]
        c.value = f'=IF(C{r}="","",IFERROR(GOOGLEFINANCE(C{r},"name"),C{r}))'
        c.fill  = fill(bg)
        c.font  = font(bold=True, color=C_MID_BLUE)
        c.alignment = align(h="center")
        c.border = border_thin()

        # ── C: GF 代號（手填 ── 唯一需要輸入的識別欄）───────────────────
        c = ws[f"C{r}"]
        c.value = gf_ticker if has_data else None
        c.fill  = fill("FFF0D9")   # 橘底提醒手填
        c.font  = font(bold=True, color="C55A11")
        c.alignment = align(h="center")
        c.border = border_thin()

        # ── D: 股數（手填）───────────────────────────────────────────────
        c = ws[f"D{r}"]
        c.value  = shares if has_data else None
        c.fill   = fill(bg)
        c.font   = font()
        c.alignment = align(h="center")
        c.border = border_thin()
        c.number_format = "#,##0"

        # ── E: 均攤成本（手填）───────────────────────────────────────────
        c = ws[f"E{r}"]
        c.value  = avg_cost if has_data else None
        c.fill   = fill(bg)
        c.font   = font()
        c.alignment = align(h="right")
        c.border = border_thin()
        c.number_format = "#,##0.00"

        # ── F: 現價 = GOOGLEFINANCE(C欄,"price") ── 自動欄 ───────────────
        # IF(C="","",GOOGLEFINANCE(C,"price"))：代號空白時顯示空白
        c = ws[f"F{r}"]
        c.value  = f'=IF(C{r}="","",IFERROR(GOOGLEFINANCE(C{r},"price"),0))'
        c.fill   = fill(bg)
        c.font   = font(bold=True, color=C_MID_BLUE)
        c.alignment = align(h="right")
        c.border = border_thin()
        c.number_format = "#,##0.00"

        # ── G: 成本總額 = 股數 × 均攤成本 ── 自動欄 ─────────────────────
        c = ws[f"G{r}"]
        c.value  = f'=IF(D{r}="","",D{r}*E{r})'
        c.fill   = fill(bg)
        c.font   = font()
        c.alignment = align(h="right")
        c.border = border_thin()
        c.number_format = "#,##0.00"

        # ── H: 市值 = 股數 × 現價 ── 自動欄 ─────────────────────────────
        c = ws[f"H{r}"]
        c.value  = f'=IF(D{r}="","",IFERROR(D{r}*F{r},0))'
        c.fill   = fill(bg)
        c.font   = font()
        c.alignment = align(h="right")
        c.border = border_thin()
        c.number_format = "#,##0.00"

        # ── I: 未實現損益 = 市值 - 成本 ── 自動欄 ───────────────────────
        c = ws[f"I{r}"]
        c.value  = f'=IF(D{r}="","",H{r}-G{r})'
        c.fill   = fill(bg)
        c.font   = Font(bold=True, name="微軟正黑體",
                        color=("375623" if (has_data and pnl_ref >= 0) else C_RED if has_data else "000000"))
        c.alignment = align(h="right")
        c.border = border_thin()
        c.number_format = '+#,##0.00;-#,##0.00;"-"'

        # ── J: 報酬率 = 損益 / 成本 ── 自動欄 ───────────────────────────
        c = ws[f"J{r}"]
        c.value  = f'=IF(D{r}="","",IFERROR(I{r}/G{r},0))'
        c.fill   = fill(bg)
        c.font   = Font(bold=True, name="微軟正黑體",
                        color=("375623" if (has_data and pnl_ref >= 0) else C_RED if has_data else "000000"))
        c.alignment = align(h="right")
        c.border = border_thin()
        c.number_format = '+0.00%;-0.00%'

    # ── 合計列 ───────────────────────────────────────────────────────────────
    set_row_height(ws, TOTAL_ROW, 24)
    ws.merge_cells(f"B{TOTAL_ROW}:E{TOTAL_ROW}")
    c = ws[f"B{TOTAL_ROW}"]
    c.value = "投資組合合計"
    c.fill  = fill(C_DARK_BLUE)
    c.font  = font(bold=True, size=11, color="FFFFFF")
    c.alignment = align()
    c.border = border_thin()
    for col in ["C", "D", "E"]:
        ws[f"{col}{TOTAL_ROW}"].border = border_thin()
        ws[f"{col}{TOTAL_ROW}"].fill  = fill(C_DARK_BLUE)

    total_pnl = total_market - total_cost
    total_bg  = C_LIGHT_GREEN if total_pnl >= 0 else C_LIGHT_RED
    pnl_color = "375623"      if total_pnl >= 0 else C_RED

    for col, formula, fmt in [
        ("F", "",                                                    ""),
        ("G", f"=SUM(G{DATA_START}:G{DATA_END})",                   "#,##0.00"),
        ("H", f"=SUM(H{DATA_START}:H{DATA_END})",                   "#,##0.00"),
        ("I", f"=H{TOTAL_ROW}-G{TOTAL_ROW}",                        '+#,##0.00;-#,##0.00;"-"'),
        ("J", f"=IFERROR(I{TOTAL_ROW}/G{TOTAL_ROW},0)",             '+0.00%;-0.00%'),
    ]:
        c = ws[f"{col}{TOTAL_ROW}"]
        c.value  = formula if formula else None
        c.fill   = fill(total_bg)
        c.font   = Font(bold=True, size=11, color=pnl_color, name="微軟正黑體")
        c.alignment = align(h="right")
        c.border = border_thin()
        if fmt:
            c.number_format = fmt

    # ── 使用說明區 ───────────────────────────────────────────────────────────
    note_row = TOTAL_ROW + 2
    notes = [
        ("* 新增股票只需填 3 欄：C代號 / D股數 / E均攤成本，股票名稱與現價皆自動帶入。", C_MID_BLUE),
        ("* 代號格式：台股 TPE:股號（如 TPE:2330）、美股 NASDAQ:AAPL、港股 HKG:0700",  "808080"),
        ("* 上傳 Google Sheets 後，B欄名稱與F欄現價會自動從 Google Finance 抓取更新。",  "808080"),
        ("* 在 Excel 中開啟時，B欄/F欄會顯示 #NAME? 屬正常現象，不影響 Google Sheets。","AAAAAA"),
    ]
    for note, color in notes:
        ws.merge_cells(f"B{note_row}:J{note_row}")
        c = ws[f"B{note_row}"]
        c.value = note
        c.font  = font(size=9, color=color)
        c.alignment = align(h="left")
        note_row += 1

    return total_market   # 回傳 yfinance 參考市值供其他分頁使用


# ════════════════════════════════════════════════════════════════════════════
#  Sheet 2 ── 個人財務盤點
# ════════════════════════════════════════════════════════════════════════════
def build_finance_sheet(wb, stock_market_value):
    ws = wb.create_sheet("個人財務盤點")
    ws.sheet_view.showGridLines = False

    widths = [3, 16, 22, 16, 4]
    for i, w in enumerate(widths, 1):
        set_col_width(ws, i, w)

    # 把股票市值回填
    for a in ASSETS:
        if a["item"] == "股票市值":
            a["amount"] = stock_market_value

    # ── 大標題 ───────────────────────────────────────────────────────────────
    ws.merge_cells("B1:D1")
    c = ws["B1"]
    c.value = "個人財務資產負債盤點"
    c.fill = fill(C_DARK_BLUE)
    c.font = font(bold=True, size=16, color="FFFFFF")
    c.alignment = align()
    set_row_height(ws, 1, 36)

    row = 3

    # ── 資產區塊 ─────────────────────────────────────────────────────────────
    ws.merge_cells(f"B{row}:D{row}")
    section_title(ws, f"B{row}", "  資產 (Assets)")
    row += 1

    header_cell(ws, f"B{row}", "類別",    bg=C_MID_BLUE)
    header_cell(ws, f"C{row}", "項目",    bg=C_MID_BLUE)
    header_cell(ws, f"D{row}", "金額 (NT$)", bg=C_MID_BLUE)
    row += 1

    asset_start = row
    for a in ASSETS:
        data_cell(ws, f"B{row}", a["category"], h="left")
        data_cell(ws, f"C{row}", a["item"],     h="left")
        data_cell(ws, f"D{row}", a["amount"],   fmt="#,##0")
        row += 1

    # 資產合計
    ws.merge_cells(f"B{row}:C{row}")
    c = ws[f"B{row}"]
    c.value = "資產合計"
    c.fill = fill(C_LIGHT_GREEN)
    c.font = font(bold=True, color=C_GREEN)
    c.alignment = align(h="right")
    c.border = border_thin()
    ws[f"C{row}"].border = border_thin()
    ws[f"C{row}"].fill = fill(C_LIGHT_GREEN)

    total_assets = sum(a["amount"] for a in ASSETS)
    c = ws[f"D{row}"]
    c.value = total_assets
    c.fill = fill(C_LIGHT_GREEN)
    c.font = font(bold=True, color=C_GREEN)
    c.alignment = align(h="right")
    c.border = border_thin()
    c.number_format = "#,##0"
    row += 2

    # ── 負債區塊 ─────────────────────────────────────────────────────────────
    ws.merge_cells(f"B{row}:D{row}")
    section_title(ws, f"B{row}", "  負債 (Liabilities)")
    row += 1

    header_cell(ws, f"B{row}", "類別",    bg=C_MID_BLUE)
    header_cell(ws, f"C{row}", "項目",    bg=C_MID_BLUE)
    header_cell(ws, f"D{row}", "金額 (NT$)", bg=C_MID_BLUE)
    row += 1

    for lb in LIABILITIES:
        data_cell(ws, f"B{row}", lb["category"], h="left")
        data_cell(ws, f"C{row}", lb["item"],     h="left")
        data_cell(ws, f"D{row}", lb["amount"],   fmt="#,##0")
        row += 1

    # 負債合計
    ws.merge_cells(f"B{row}:C{row}")
    c = ws[f"B{row}"]
    c.value = "負債合計"
    c.fill = fill(C_LIGHT_RED)
    c.font = font(bold=True, color=C_RED)
    c.alignment = align(h="right")
    c.border = border_thin()
    ws[f"C{row}"].border = border_thin()
    ws[f"C{row}"].fill = fill(C_LIGHT_RED)

    total_liabilities = sum(lb["amount"] for lb in LIABILITIES)
    c = ws[f"D{row}"]
    c.value = total_liabilities
    c.fill = fill(C_LIGHT_RED)
    c.font = font(bold=True, color=C_RED)
    c.alignment = align(h="right")
    c.border = border_thin()
    c.number_format = "#,##0"
    row += 2

    # ── 淨資產 (Net Worth) ────────────────────────────────────────────────────
    net_worth = total_assets - total_liabilities
    nw_bg     = C_LIGHT_GREEN if net_worth >= 0 else C_LIGHT_RED
    nw_color  = C_GREEN if net_worth >= 0 else C_RED

    ws.merge_cells(f"B{row}:C{row}")
    c = ws[f"B{row}"]
    c.value = "淨資產 (Net Worth)"
    c.fill = fill(nw_bg)
    c.font = font(bold=True, size=12, color=nw_color)
    c.alignment = align(h="right")
    c.border = border_medium()
    ws[f"C{row}"].border = border_medium()
    ws[f"C{row}"].fill = fill(nw_bg)

    c = ws[f"D{row}"]
    c.value = net_worth
    c.fill = fill(nw_bg)
    c.font = font(bold=True, size=12, color=nw_color)
    c.alignment = align(h="right")
    c.border = border_medium()
    c.number_format = "#,##0"
    row += 2

    # ── 負債比率 ─────────────────────────────────────────────────────────────
    debt_ratio = total_liabilities / total_assets if total_assets else 0
    ws.merge_cells(f"B{row}:C{row}")
    data_cell(ws, f"B{row}", "負債比率 (Debt Ratio)", h="right")
    ws[f"B{row}"].font = font(bold=True)
    ws[f"B{row}"].fill = fill(C_GRAY)
    ws[f"C{row}"].border = border_thin()
    ws[f"C{row}"].fill = fill(C_GRAY)
    c = ws[f"D{row}"]
    c.value = debt_ratio
    c.fill = fill(C_LIGHT_GOLD)
    c.font = font(bold=True, color=C_DARK_BLUE)
    c.alignment = align(h="right")
    c.border = border_thin()
    c.number_format = "0.00%"

    return total_assets, total_liabilities, net_worth


# ════════════════════════════════════════════════════════════════════════════
#  Sheet 3 ── 每月收支分析
# ════════════════════════════════════════════════════════════════════════════
def build_cashflow_sheet(wb):
    ws = wb.create_sheet("每月收支分析")
    ws.sheet_view.showGridLines = False

    widths = [3, 20, 16, 4, 20, 16, 4]
    for i, w in enumerate(widths, 1):
        set_col_width(ws, i, w)

    ws.merge_cells("B1:F1")
    c = ws["B1"]
    c.value = "每月收支分析"
    c.fill = fill(C_DARK_BLUE)
    c.font = font(bold=True, size=16, color="FFFFFF")
    c.alignment = align()
    set_row_height(ws, 1, 36)

    row = 3

    # 收入區
    ws.merge_cells(f"B{row}:C{row}")
    section_title(ws, f"B{row}", "  每月收入")
    ws[f"C{row}"].fill = fill(C_GOLD)
    ws[f"C{row}"].border = border_thin()

    # 支出區
    ws.merge_cells(f"E{row}:F{row}")
    section_title(ws, f"E{row}", "  每月支出")
    ws[f"F{row}"].fill = fill(C_GOLD)
    ws[f"F{row}"].border = border_thin()
    row += 1

    header_cell(ws, f"B{row}", "項目", bg=C_MID_BLUE)
    header_cell(ws, f"C{row}", "金額 (NT$)", bg=C_MID_BLUE)
    header_cell(ws, f"E{row}", "項目", bg=C_MID_BLUE)
    header_cell(ws, f"F{row}", "金額 (NT$)", bg=C_MID_BLUE)
    row += 1

    max_len = max(len(MONTHLY_INCOME), len(MONTHLY_EXPENSE))
    income_rows = []
    expense_rows = []

    for i in range(max_len):
        if i < len(MONTHLY_INCOME):
            it = MONTHLY_INCOME[i]
            data_cell(ws, f"B{row}", it["item"],   h="left")
            data_cell(ws, f"C{row}", it["amount"], fmt="#,##0")
            income_rows.append(row)
        if i < len(MONTHLY_EXPENSE):
            ex = MONTHLY_EXPENSE[i]
            data_cell(ws, f"E{row}", ex["item"],   h="left")
            data_cell(ws, f"F{row}", ex["amount"], fmt="#,##0")
            expense_rows.append(row)
        row += 1

    # 合計
    total_income  = sum(i["amount"] for i in MONTHLY_INCOME)
    total_expense = sum(e["amount"] for e in MONTHLY_EXPENSE)
    net_cashflow  = total_income - total_expense
    cf_bg    = C_LIGHT_GREEN if net_cashflow >= 0 else C_LIGHT_RED
    cf_color = C_GREEN if net_cashflow >= 0 else C_RED

    data_cell(ws, f"B{row}", "月收入合計", h="right")
    ws[f"B{row}"].font = font(bold=True)
    ws[f"B{row}"].fill = fill(C_LIGHT_GREEN)
    c = ws[f"C{row}"]
    c.value = total_income
    c.fill = fill(C_LIGHT_GREEN)
    c.font = font(bold=True, color=C_GREEN)
    c.alignment = align(h="right")
    c.border = border_thin()
    c.number_format = "#,##0"

    data_cell(ws, f"E{row}", "月支出合計", h="right")
    ws[f"E{row}"].font = font(bold=True)
    ws[f"E{row}"].fill = fill(C_LIGHT_RED)
    c = ws[f"F{row}"]
    c.value = total_expense
    c.fill = fill(C_LIGHT_RED)
    c.font = font(bold=True, color=C_RED)
    c.alignment = align(h="right")
    c.border = border_thin()
    c.number_format = "#,##0"
    row += 2

    # 月淨現金流
    ws.merge_cells(f"B{row}:C{row}")
    c = ws[f"B{row}"]
    c.value = f"月淨現金流：NT$ {net_cashflow:+,.0f}"
    c.fill = fill(cf_bg)
    c.font = font(bold=True, size=13, color=cf_color)
    c.alignment = align()
    c.border = border_medium()
    ws[f"C{row}"].border = border_medium()
    ws[f"C{row}"].fill = fill(cf_bg)

    # 儲蓄率
    savings_rate = net_cashflow / total_income if total_income else 0
    row += 1
    ws.merge_cells(f"B{row}:C{row}")
    c = ws[f"B{row}"]
    c.value = f"月儲蓄率：{savings_rate:.1%}"
    c.fill = fill(C_LIGHT_GOLD)
    c.font = font(bold=True, size=12, color=C_DARK_BLUE)
    c.alignment = align()
    c.border = border_thin()
    ws[f"C{row}"].border = border_thin()
    ws[f"C{row}"].fill = fill(C_LIGHT_GOLD)

    # ── 圓餅圖：支出結構 ──────────────────────────────────────────────────────
    pie = PieChart()
    pie.title = "每月支出結構"
    pie.style = 10

    # 將支出資料寫入暫存欄位 H/I
    ws["H2"] = "支出項目"
    ws["I2"] = "金額"
    for i, ex in enumerate(MONTHLY_EXPENSE, 3):
        ws[f"H{i}"] = ex["item"]
        ws[f"I{i}"] = ex["amount"]

    data_ref   = Reference(ws, min_col=9, min_row=3,
                           max_row=2 + len(MONTHLY_EXPENSE))
    labels_ref = Reference(ws, min_col=8, min_row=3,
                           max_row=2 + len(MONTHLY_EXPENSE))
    pie.add_data(data_ref)
    pie.set_categories(labels_ref)
    pie.width  = 14
    pie.height = 14
    ws.add_chart(pie, "E5")

    # 隱藏暫存欄
    ws.column_dimensions["H"].hidden = True
    ws.column_dimensions["I"].hidden = True

    return total_income, total_expense, net_cashflow, savings_rate


# ════════════════════════════════════════════════════════════════════════════
#  Sheet 4 ── 總覽儀表板 (放最前面)
# ════════════════════════════════════════════════════════════════════════════
def build_dashboard_sheet(wb, data: dict):
    ws = wb.create_sheet("總覽儀表板", 0)
    ws.sheet_view.showGridLines = False

    widths = [3, 18, 18, 18, 18, 3]
    for i, w in enumerate(widths, 1):
        set_col_width(ws, i, w)

    # ── 大標題 ───────────────────────────────────────────────────────────────
    ws.merge_cells("B1:E1")
    c = ws["B1"]
    c.value = "個人財務投資總覽"
    c.fill = fill(C_DARK_BLUE)
    c.font = font(bold=True, size=18, color="FFFFFF")
    c.alignment = align()
    set_row_height(ws, 1, 42)

    ws.merge_cells("B2:E2")
    c = ws["B2"]
    c.value = f"資料日期：{data['fetch_date']}"
    c.fill = fill(C_LIGHT_BLUE)
    c.font = font(size=10, color=C_MID_BLUE)
    c.alignment = align(h="right")

    # ── KPI 卡片 ─────────────────────────────────────────────────────────────
    kpis = [
        ("總資產",       data["total_assets"],      "#,##0",    C_LIGHT_BLUE,  C_MID_BLUE),
        ("總負債",       data["total_liabilities"],  "#,##0",    C_LIGHT_RED,   C_RED),
        ("淨資產",       data["net_worth"],           "#,##0",    C_LIGHT_GREEN, C_GREEN),
        ("負債比率",     data["debt_ratio"],          "0.00%",    C_LIGHT_GOLD,  C_DARK_BLUE),
        ("股票市值",     data["stock_market_value"],  "#,##0",    C_LIGHT_BLUE,  C_MID_BLUE),
        ("持股損益",     data["stock_pnl"],           '+#,##0;-#,##0', C_LIGHT_GREEN if data["stock_pnl"] >= 0 else C_LIGHT_RED,
                                                                   C_GREEN if data["stock_pnl"] >= 0 else C_RED),
        ("月淨現金流",   data["net_cashflow"],        '+#,##0;-#,##0', C_LIGHT_GREEN if data["net_cashflow"] >= 0 else C_LIGHT_RED,
                                                                   C_GREEN if data["net_cashflow"] >= 0 else C_RED),
        ("月儲蓄率",     data["savings_rate"],        "0.0%",     C_LIGHT_GOLD,  C_DARK_BLUE),
    ]

    row = 4
    cols = ["B", "C", "D", "E"]
    for idx, (label, val, fmt, bg, fg) in enumerate(kpis):
        col = cols[idx % 4]
        if idx % 4 == 0 and idx > 0:
            row += 5

        set_row_height(ws, row,     14)
        set_row_height(ws, row + 1, 28)
        set_row_height(ws, row + 2, 14)

        # 標籤行
        c = ws[f"{col}{row}"]
        c.value = label
        c.fill = fill(bg)
        c.font = font(size=9, color=fg, bold=True)
        c.alignment = align(h="center", v="bottom")
        c.border = border_thin()

        # 數值行
        c = ws[f"{col}{row+1}"]
        c.value = val
        c.fill = fill(bg)
        c.font = Font(bold=True, size=14, color=fg, name="微軟正黑體")
        c.alignment = align()
        c.border = border_thin()
        c.number_format = fmt

        # 底色行 (裝飾)
        c = ws[f"{col}{row+2}"]
        c.fill = fill(bg)
        c.border = border_thin()

    # ── 快速提示 ──────────────────────────────────────────────────────────────
    tip_row = row + 8
    ws.merge_cells(f"B{tip_row}:E{tip_row}")
    c = ws[f"B{tip_row}"]
    c.value = "各分頁說明：「股票投資組合」→「個人財務盤點」→「每月收支分析」"
    c.font = font(size=9, color="808080")
    c.alignment = align(h="left")

    tip_row += 1
    ws.merge_cells(f"B{tip_row}:E{tip_row}")
    c = ws[f"B{tip_row}"]
    c.value = "* 股價來源：Yahoo Finance (yfinance)，台積電代號 2330.TW"
    c.font = font(size=9, color="808080")
    c.alignment = align(h="left")


# ════════════════════════════════════════════════════════════════════════════
#  主程式
# ════════════════════════════════════════════════════════════════════════════
def main():
    fetch_date = datetime.now().strftime("%Y/%m/%d %H:%M")
    print(f"[1/4] 建立 Excel 活頁簿...")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)   # 移除預設空白頁

    print(f"[2/4] 抓取股價並建立「股票投資組合」...")
    stock_market_value = build_portfolio_sheet(wb, fetch_date)

    # 計算持股損益
    stock_cost  = sum(s["shares"] * s["avg_cost"] for s in PORTFOLIO)
    stock_pnl   = stock_market_value - stock_cost

    print(f"[3/4] 建立「個人財務盤點」...")
    total_assets, total_liabilities, net_worth = build_finance_sheet(wb, stock_market_value)

    print(f"[4/4] 建立「每月收支分析」及「總覽儀表板」...")
    total_income, total_expense, net_cashflow, savings_rate = build_cashflow_sheet(wb)

    build_dashboard_sheet(wb, {
        "fetch_date":          fetch_date,
        "total_assets":        total_assets,
        "total_liabilities":   total_liabilities,
        "net_worth":           net_worth,
        "debt_ratio":          total_liabilities / total_assets if total_assets else 0,
        "stock_market_value":  stock_market_value,
        "stock_pnl":           stock_pnl,
        "net_cashflow":        net_cashflow,
        "savings_rate":        savings_rate,
    })

    wb.save(OUTPUT_FILE)
    print(f"\n完成！檔案已儲存至：{OUTPUT_FILE}")
    print(f"  台積電  現價約 NT${stock_market_value/200:,.2f}  市值 NT${stock_market_value:,.0f}")
    print(f"  未實現損益：NT${stock_pnl:+,.0f}  ({stock_pnl/stock_cost:+.2%})")
    print(f"  淨資產：NT${net_worth:,.0f}  |  月淨現金流：NT${net_cashflow:+,.0f}")


if __name__ == "__main__":
    main()
