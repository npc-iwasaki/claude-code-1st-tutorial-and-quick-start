import os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side, numbers
from openpyxl.utils import get_column_letter

OUTPUT_PATH = "data/output/20260420-1/【HPE】御見積書_NQ09726158-01_13台_20251225v2.xlsx"
os.makedirs(os.path.dirname(OUTPUT_PATH), exist_ok=True)

wb = openpyxl.Workbook()

# ---- スタイル定義 ----
def thin_border(top=True, bottom=True, left=True, right=True):
    s = Side(style="thin")
    n = Side(style=None)
    return Border(
        top=s if top else n,
        bottom=s if bottom else n,
        left=s if left else n,
        right=s if right else n,
    )

HEADER_FILL  = PatternFill("solid", fgColor="1C7C54")  # HPE green
HEADER2_FILL = PatternFill("solid", fgColor="D9EAD3")
SUBGRP_FILL  = PatternFill("solid", fgColor="EAF4EA")
TOTAL_FILL   = PatternFill("solid", fgColor="002F6C")   # HPE dark blue
BOLD         = Font(bold=True)
WHITE_BOLD   = Font(bold=True, color="FFFFFF")
NUM_FMT      = '#,##0'

def hdr(ws, row, col, value, bold=True, fill=None, align="center", border=None, font=None):
    c = ws.cell(row=row, column=col, value=value)
    if bold:
        c.font = font or Font(bold=True)
    if fill:
        c.fill = fill
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    if border:
        c.border = border
    return c

def num(ws, row, col, value, fmt=NUM_FMT, fill=None, border=None, bold=False):
    c = ws.cell(row=row, column=col, value=value)
    c.number_format = fmt
    c.alignment = Alignment(horizontal="right", vertical="center")
    if fill:
        c.fill = fill
    if border:
        c.border = border
    if bold:
        c.font = Font(bold=True)
    return c

def txt(ws, row, col, value, align="left", fill=None, border=None, bold=False, wrap=False):
    c = ws.cell(row=row, column=col, value=value)
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if fill:
        c.fill = fill
    if border:
        c.border = border
    if bold:
        c.font = Font(bold=True)
    return c

# ===========================================================
# Sheet 1: 御見積書（概要）
# ===========================================================
ws1 = wb.active
ws1.title = "御見積書"

ws1.column_dimensions["A"].width = 22
ws1.column_dimensions["B"].width = 35
ws1.column_dimensions["C"].width = 22
ws1.column_dimensions["D"].width = 35

# タイトル行
ws1.merge_cells("A1:D1")
c = ws1["A1"]
c.value = "御見積書"
c.font = Font(bold=True, size=16, color="FFFFFF")
c.fill = HEADER_FILL
c.alignment = Alignment(horizontal="center", vertical="center")
ws1.row_dimensions[1].height = 30

# 発行元
ws1.merge_cells("A2:D2")
c = ws1["A2"]
c.value = "日本ヒューレット・パッカード合同会社　〒136-8711 東京都江東区大島2丁目2番1号"
c.alignment = Alignment(horizontal="center", vertical="center")
c.font = Font(size=10)
ws1.row_dimensions[2].height = 18

ws1.row_dimensions[3].height = 8  # spacer

# ヘッダー情報
fields_left = [
    ("見積番号", "NQ09726158-01"),
    ("御見積年月日", "2025年12月25日"),
    ("御見積有効期限", "2026年1月22日"),
    ("御支払条件", "納入後45日以内振込み"),
    ("HPE営業担当者", "Tanaka Ryoka"),
    ("電話番号", "+81 50 31888246"),
    ("メールアドレス", "ryoka.tanaka@hpe.com"),
]
fields_right = [
    ("御契約先（宛名）", "ＮＴＴＰＣコミュニケーションズ（株）"),
    ("〒", "105-0003"),
    ("住所", "Tokyo港区西新橋２－１４－１\n興和西新橋ビルＢ棟６Ｆ"),
    ("御納入予定場所", "同上"),
]

row = 4
for label, value in fields_left:
    ws1.row_dimensions[row].height = 18
    txt(ws1, row, 1, label, bold=True, fill=HEADER2_FILL, border=thin_border())
    txt(ws1, row, 2, value, border=thin_border())
    row += 1

row = 4
for label, value in fields_right:
    txt(ws1, row, 3, label, bold=True, fill=HEADER2_FILL, border=thin_border())
    txt(ws1, row, 4, value, border=thin_border(), wrap=True)
    ws1.row_dimensions[row].height = 18
    row += 1

# スペーサー
ws1.row_dimensions[row].height = 10
row += 1

# 金額サマリー
sum_row = row
ws1.merge_cells(f"A{row}:B{row}")
c = ws1[f"A{row}"]
c.value = "御見積金額サマリー"
c.font = WHITE_BOLD
c.fill = HEADER_FILL
c.alignment = Alignment(horizontal="center", vertical="center")
ws1.row_dimensions[row].height = 22
row += 1

for label, value, is_total in [
    ("御見積合計金額（税抜き）", 46328220, False),
    ("消費税（10%）",            4632822,  False),
    ("御見積合計金額（税込み）", 50961042, True),
]:
    ws1.row_dimensions[row].height = 20
    fill = TOTAL_FILL if is_total else None
    font_lbl = Font(bold=True, color="FFFFFF") if is_total else Font(bold=True)
    font_val = Font(bold=True, color="FFFFFF") if is_total else Font(bold=True)
    c_lbl = ws1.cell(row=row, column=1, value=label)
    c_lbl.font = font_lbl
    c_lbl.alignment = Alignment(horizontal="left", vertical="center")
    c_lbl.border = thin_border()
    if is_total:
        c_lbl.fill = TOTAL_FILL
    c_val = ws1.cell(row=row, column=2, value=value)
    c_val.number_format = '¥#,##0'
    c_val.font = font_val
    c_val.alignment = Alignment(horizontal="right", vertical="center")
    c_val.border = thin_border()
    if is_total:
        c_val.fill = TOTAL_FILL
    row += 1

# ===========================================================
# Sheet 2: 御見積詳細
# ===========================================================
ws2 = wb.create_sheet("御見積詳細")

col_widths = [7, 42, 22, 8, 14, 14, 16, 8]
col_names  = ["No.", "製品名", "製品番号", "数量", "単価", "定価（円）", "値引後金額（円）", "値引%"]
for i, (w, name) in enumerate(zip(col_widths, col_names), 1):
    ws2.column_dimensions[get_column_letter(i)].width = w

# タイトル
ws2.merge_cells("A1:H1")
c = ws2["A1"]
c.value = "御見積詳細　NQ09726158-01"
c.font = Font(bold=True, size=14, color="FFFFFF")
c.fill = HEADER_FILL
c.alignment = Alignment(horizontal="center", vertical="center")
ws2.row_dimensions[1].height = 26

ws2.merge_cells("A2:H2")
ws2["A2"].value = "※表示価格はすべて税抜価格です。"
ws2["A2"].font = Font(size=9, italic=True)
ws2["A2"].alignment = Alignment(horizontal="left", vertical="center")
ws2.row_dimensions[2].height = 16

# 列ヘッダー
hdr_row = 3
ws2.row_dimensions[hdr_row].height = 22
for col, name in enumerate(col_names, 1):
    c = ws2.cell(row=hdr_row, column=col, value=name)
    c.font = WHITE_BOLD
    c.fill = HEADER_FILL
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = thin_border()

# ---- 明細データ ----
# グループヘッダー行: (group_label, 定価合計, 値引後合計, 値引%)
# 明細行: (no, 製品名, 製品番号, 数量, 単価, 定価, 値引後金額, 値引%)
# None行 = グループ区切り空行

ITEMS = [
    # --- グループ: VM_Gen12 11台 ---
    ("GROUP", "VM_Gen12 11台", "", "", "", 200478960, 42315020, 79),
    ("0100", "HPE DL360 Gen12 8SFF NC CTO Svr", "P72175-B21", 11, 743000, 8173000, 2789710, 66),
    ("",     "HPE DL360 Gen12 8SFF NC CTO Svr", "P72175-B21#ABJ", 11, 0, 0, 0, 0),
    ("0101", "Xeon 6527P 3.0GHz 24-core 255W CPU", "P74570-B21", 22, 1159000, 25498000, 11219120, 56),
    ("0102", "32GB 2Rx8 PC5-6400B-R Smart Memory Kit", "P69727-B21", 264, 490000, 129360000, 21991200, 83),
    ("0103", "DL360 Gen11 1U 1x16 LP セカンドライザー", "P48903-B21", 11, 62000, 682000, 81840, 88),
    ("0104", "INT E810 10/25GbE 2p SFP28 Adptr", "P08443-B21", 22, 152000, 3344000, 668800, 80),
    ("0105", "SN1610Q 32Gb 2p FC HBA", "R2E09A", 11, 493000, 5423000, 1084600, 80),
    ("0106", "INT E810 10/25GbE 2p SFP28 OCP3 Adptr", "P10106-B21", 11, 152000, 1672000, 334400, 80),
    ("0107", "Intel E610-IT4 1Gb 4p BASE-T OCP3 Adptr", "P79833-B21", 11, 206000, 2266000, 362560, 84),
    ("0108", "25Gb SFP28 SR 100m LCトランシーバー", "845398-B21", 66, 241000, 15906000, 1113420, 93),
    ("0109", "DL3X0 Gen11 1U ハイパフォーマンスファン", "P48908-B21", 11, 106000, 1166000, 314820, 73),
    ("0110", "1000W FS Titanium パワーサプライ", "P03178-B21", 22, 123000, 2706000, 568260, 79),
    ("0111", "HPE C13 - C14 250V 10A 2m FIO Pwr Cord", "P78145-B21", 22, 2000, 44000, 7480, 83),
    ("0112", "iLO Advanced 3yr TS U 1-Srv Lic", "BD505A", 11, 65000, 715000, 429000, 40),
    ("0113", "HPE Cmp Cloud Mgmt Srv FIO Enablement", "S1A05A", 11, 1000, 11000, 6600, 40),
    ("0114", "DL3XX/ML350 G12 CPU2/OCP SlotB x16 Cable", "P72207-B21", 11, 28000, 308000, 89320, 71),
    ("0115", "DL360 G12 8SFF System Insight Display", "P72231-B21", 11, 8000, 88000, 45760, 48),
    ("0116", "メモリブランクキット", "P07818-B21", 11, 13000, 143000, 12870, 91),
    ("0117", "DL3XX G11 Rail3 Easy Install Rail Kit", "P52341-B21", 11, 23000, 253000, 73370, 71),
    ("0118", "Cable Management Arm 4 for Friction Rail", "P70741-B21", 11, 29000, 319000, 66990, 79),
    ("0119", "HPE Localization FIO Kit", "P73325-B21", 11, 1000, 11000, 770, 93),
    ("0120", "DL3XX G12 High Performance Heat Sink Kit", "P74787-B21", 22, 50000, 1100000, 297000, 73),
    ("0121", "HPE DL3XX G12 No Drive Ctrl FIO Trig Set", "P78963-B21", 11, 1000, 11000, 770, 93),
    ("0122", "HPE 30C Sys Inlet Op Temp Config Trk", "P79552-B21", 11, 1000, 11000, 770, 93),
    ("0123", "HPE AOC Cbl Op Config Trk", "P79630-B21", 11, 1000, 11000, 770, 93),
    ("0200", "HPE COM Std 5yr Up ProLiant SaaS", "R7A12AAE", 11, 114360, 1257960, 754820, 40),
    # --- グループ: バックアップ_Gen12_Memory32GB ---
    ("GROUP", "バックアップ_Gen12_Memory32GB", "5149781898-01", 1, 16212720, 16212720, 3667920, 77),
    # --- グループ: バックアップサーバー 2台 ---
    ("GROUP", "バックアップサーバー 2台", "", "", "", "", "", ""),
    ("0300", "HPE DL360 Gen12 8SFF NC CTO Svr", "P72175-B21", 2, 743000, 1486000, 507220, 66),
    ("",     "HPE DL360 Gen12 8SFF NC CTO Svr", "P72175-B21#ABJ", 2, 0, 0, 0, 0),
    ("0301", "Xeon 6505P 2.2GHz 12-core 150W CPU", "P74503-B21", 4, 234000, 936000, 439920, 53),
    ("0302", "32GB 2Rx8 PC5-6400B-R Smart Memory Kit", "P69727-B21", 16, 490000, 7840000, 1332800, 83),
    ("0303", "DL3XX G12 1U 8SFF x1 TM L BP Kit", "P75084-B21", 2, 74000, 148000, 25160, 83),
    ("0304", "HPE 480GB SATA RI SFF BC MV SSD", "P40497-B21", 6, 66000, 396000, 233640, 41),
    ("0305", "DL360 Gen11 1U 1x16 LP セカンドライザー", "P48903-B21", 2, 62000, 124000, 14880, 88),
    ("0306", "INT E810 10/25GbE 2p SFP28 Adptr", "P08443-B21", 2, 152000, 304000, 60800, 80),
    ("0307", "SN1610Q 32Gb 2p FC HBA", "R2E09A", 4, 493000, 1972000, 394400, 80),
    ("0308", "Broadcom MR216i-o Gen11 12G Controller", "P47789-B21", 2, 265000, 530000, 127200, 76),
    ("0309", "Intel E610-IT4 1Gb 4p BASE-T OCP3 Adptr", "P79833-B21", 2, 206000, 412000, 65920, 84),
    ("0310", "25Gb SFP28 SR 100m LCトランシーバー", "845398-B21", 4, 241000, 964000, 67480, 93),
    ("0311", "DL3X0 Gen11 スタンダードファンキット", "P48907-B21", 2, 67000, 134000, 30820, 77),
    ("0312", "DL3X0 Gen11 2Pスタンダードファンキット", "P54697-B21", 2, 26000, 52000, 12580, 76),
    ("0313", "HPE 800W II FS Plat HtPlg Pwr Supply Kit", "P38995-B21", 4, 58000, 232000, 53360, 77),
    ("",     "HPE 800W II FS Plat HtPlg Pwr Supply Kit", "P38995-B21#0D1", 4, 0, 0, 0, 0),
    ("0314", "HPE C13 - C14 250V 10A 2m FIO Pwr Cord", "P78145-B21", 4, 2000, 8000, 1360, 83),
    ("0315", "iLO Advanced 3yr TS U 1-Srv Lic", "BD505A", 2, 65000, 130000, 78000, 40),
    ("0316", "HPE Cmp Cloud Mgmt Srv FIO Enablement", "S1A05A", 2, 1000, 2000, 1200, 40),
    ("0317", "DL3XX/ML350 G12 CPU2/OCP SlotB x16 Cable", "P72207-B21", 2, 28000, 56000, 16240, 71),
    ("0318", "DL360 G12 8SFF x1 OCPA Cntrl Cable Kit", "P76513-B21", 2, 16000, 32000, 8640, 73),
    ("0319", "DL360 G12 8SFF System Insight Display", "P72231-B21", 2, 8000, 16000, 8320, 48),
    ("0320", "メモリブランクキット", "P07818-B21", 2, 13000, 26000, 2340, 91),
    ("0321", "No CE Mark Trigger FIO Enable Kit", "P35876-B21", 2, 1000, 2000, 140, 93),
    ("0322", "DL3X0 Gen11 1U スタンダードヒートシンク", "P48904-B21", 4, 18000, 72000, 22320, 69),
    ("0323", "DL3XX G11 Rail3 Easy Install Rail Kit", "P52341-B21", 2, 23000, 46000, 13340, 71),
    ("0324", "Cable Management Arm 4 for Friction Rail", "P70741-B21", 2, 29000, 58000, 12180, 79),
    ("0325", "HPE Localization FIO Kit", "P73325-B21", 2, 1000, 2000, 140, 93),
    ("0326", "HPE 30C Sys Inlet Op Temp Config Trk", "P79552-B21", 2, 1000, 2000, 140, 93),
    ("0327", "HPE AOC Cbl Op Config Trk", "P79630-B21", 2, 1000, 2000, 140, 93),
    ("0400", "HPE COM Std 5yr Up ProLiant SaaS", "R7A12AAE", 2, 114360, 228720, 137240, 40),
    # --- グループ: 予備 ---
    ("GROUP", "予備", "", "", "", 3952000, 345280, 91),
    ("0500", "HPE 480GB SATA RI SFF BC MV SSD", "P40497-B21", 2, 66000, 132000, 77880, 41),
    ("0600", "25Gb SFP28 SR 100m LCトランシーバー", "845398-B21", 10, 241000, 2410000, 168700, 93),
    ("0700", "32Gb SFP+ SW XCVR 1 Pack", "P9H30A", 10, 141000, 1410000, 98700, 93),
]

row = hdr_row + 1
discount_col_rows = []  # for % format

for item in ITEMS:
    ws2.row_dimensions[row].height = 18
    no = item[0]
    if no == "GROUP":
        # グループヘッダー行
        ws2.merge_cells(f"A{row}:B{row}")
        c = ws2.cell(row=row, column=1, value=item[1])
        c.font = Font(bold=True)
        c.fill = SUBGRP_FILL
        c.alignment = Alignment(horizontal="left", vertical="center")
        c.border = thin_border()
        txt(ws2, row, 3, item[2], fill=SUBGRP_FILL, border=thin_border())  # 製品番号
        txt(ws2, row, 4, item[3] if item[3] != "" else "", fill=SUBGRP_FILL, border=thin_border())
        txt(ws2, row, 5, "", fill=SUBGRP_FILL, border=thin_border())
        # 定価
        if isinstance(item[5], int) and item[5]:
            num(ws2, row, 6, item[5], fill=SUBGRP_FILL, border=thin_border(), bold=True)
        else:
            txt(ws2, row, 6, "", fill=SUBGRP_FILL, border=thin_border())
        # 値引後金額
        if isinstance(item[6], int) and item[6]:
            num(ws2, row, 7, item[6], fill=SUBGRP_FILL, border=thin_border(), bold=True)
        else:
            txt(ws2, row, 7, "", fill=SUBGRP_FILL, border=thin_border())
        # 値引%
        if isinstance(item[7], int) and item[7]:
            c8 = ws2.cell(row=row, column=8, value=item[7])
            c8.number_format = '0"%"'
            c8.alignment = Alignment(horizontal="center", vertical="center")
            c8.fill = SUBGRP_FILL
            c8.border = thin_border()
            c8.font = Font(bold=True)
        else:
            txt(ws2, row, 8, "", fill=SUBGRP_FILL, border=thin_border())
        row += 1
        continue

    # 通常明細行
    txt(ws2, row, 1, no, align="center", border=thin_border())
    txt(ws2, row, 2, item[1], border=thin_border())
    txt(ws2, row, 3, item[2], border=thin_border())
    # 数量
    if isinstance(item[3], int):
        c4 = ws2.cell(row=row, column=4, value=item[3])
        c4.number_format = NUM_FMT
        c4.alignment = Alignment(horizontal="right", vertical="center")
        c4.border = thin_border()
    else:
        txt(ws2, row, 4, item[3], border=thin_border())
    # 単価
    if isinstance(item[4], int):
        num(ws2, row, 5, item[4], border=thin_border())
    else:
        txt(ws2, row, 5, item[4], border=thin_border())
    # 定価
    if isinstance(item[5], int):
        num(ws2, row, 6, item[5], border=thin_border())
    else:
        txt(ws2, row, 6, item[5], border=thin_border())
    # 値引後金額
    if isinstance(item[6], int):
        num(ws2, row, 7, item[6], border=thin_border())
    else:
        txt(ws2, row, 7, item[6], border=thin_border())
    # 値引%
    c8 = ws2.cell(row=row, column=8, value=item[7])
    c8.number_format = '0"%"'
    c8.alignment = Alignment(horizontal="center", vertical="center")
    c8.border = thin_border()
    row += 1

# 小計行
ws2.row_dimensions[row].height = 22
ws2.merge_cells(f"A{row}:F{row}")
c = ws2.cell(row=row, column=1, value="小計")
c.font = Font(bold=True, size=11)
c.fill = HEADER2_FILL
c.alignment = Alignment(horizontal="right", vertical="center")
c.border = thin_border()
num(ws2, row, 7, 46328220, fill=HEADER2_FILL, border=thin_border(), bold=True)
txt(ws2, row, 8, "", fill=HEADER2_FILL, border=thin_border())
row += 1

# 消費税行
ws2.row_dimensions[row].height = 20
ws2.merge_cells(f"A{row}:F{row}")
c = ws2.cell(row=row, column=1, value="消費税（10%）")
c.font = Font(bold=True)
c.fill = HEADER2_FILL
c.alignment = Alignment(horizontal="right", vertical="center")
c.border = thin_border()
num(ws2, row, 7, 4632822, fill=HEADER2_FILL, border=thin_border(), bold=True)
txt(ws2, row, 8, "", fill=HEADER2_FILL, border=thin_border())
row += 1

# 合計行
ws2.row_dimensions[row].height = 24
ws2.merge_cells(f"A{row}:F{row}")
c = ws2.cell(row=row, column=1, value="御見積合計金額")
c.font = Font(bold=True, size=12, color="FFFFFF")
c.fill = TOTAL_FILL
c.alignment = Alignment(horizontal="right", vertical="center")
c.border = thin_border()
c7 = ws2.cell(row=row, column=7, value=50961042)
c7.number_format = NUM_FMT
c7.font = Font(bold=True, size=12, color="FFFFFF")
c7.fill = TOTAL_FILL
c7.alignment = Alignment(horizontal="right", vertical="center")
c7.border = thin_border()
ws2.cell(row=row, column=8, value="").fill = TOTAL_FILL

# ===========================================================
# Sheet 3: 整合性チェック
# ===========================================================
ws3 = wb.create_sheet("整合性チェック")
ws3.column_dimensions["A"].width = 30
ws3.column_dimensions["B"].width = 20
ws3.column_dimensions["C"].width = 20
ws3.column_dimensions["D"].width = 30

ws3.merge_cells("A1:D1")
c = ws3["A1"]
c.value = "整合性チェック結果"
c.font = Font(bold=True, size=14, color="FFFFFF")
c.fill = HEADER_FILL
c.alignment = Alignment(horizontal="center", vertical="center")
ws3.row_dimensions[1].height = 24

for col, label in enumerate(["チェック項目", "PDF記載値", "計算値", "結果"], 1):
    c = ws3.cell(row=2, column=col, value=label)
    c.font = WHITE_BOLD
    c.fill = PatternFill("solid", fgColor="404040")
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border = thin_border()
ws3.row_dimensions[2].height = 18

OK_FILL   = PatternFill("solid", fgColor="C6EFCE")
NG_FILL   = PatternFill("solid", fgColor="FFC7CE")
WARN_FILL = PatternFill("solid", fgColor="FFEB9C")

def check_row(ws, row, label, pdf_val, calc_val, ok_label="OK", ng_label="不一致"):
    ok = abs(pdf_val - calc_val) < 1
    fill = OK_FILL if ok else NG_FILL
    result = ok_label if ok else ng_label
    ws.cell(row=row, column=1, value=label).border = thin_border()
    c2 = ws.cell(row=row, column=2, value=pdf_val)
    c2.number_format = NUM_FMT
    c2.alignment = Alignment(horizontal="right")
    c2.border = thin_border()
    c3 = ws.cell(row=row, column=3, value=calc_val)
    c3.number_format = NUM_FMT
    c3.alignment = Alignment(horizontal="right")
    c3.border = thin_border()
    c4 = ws.cell(row=row, column=4, value=result)
    c4.fill = fill
    c4.alignment = Alignment(horizontal="center")
    c4.border = thin_border()
    c4.font = Font(bold=True)
    ws.row_dimensions[row].height = 18
    return ok

# 各明細の 数量×単価=定価 チェック
detail_items = [i for i in ITEMS if i[0] not in ("GROUP", "")]
row_c = 3

# 定価整合性（単価×数量）
all_ok = True
for item in detail_items:
    if isinstance(item[3], int) and isinstance(item[4], int):
        calc_teika = item[3] * item[4]
        if calc_teika != item[5]:
            ok = check_row(ws3, row_c, f"[{item[0]}] {item[1][:25]} 定価整合", item[5], calc_teika, "OK", "不一致")
            all_ok = all_ok and ok
            row_c += 1

# 小計（値引後金額の合計）
all_discounted = [i[6] for i in ITEMS
                  if i[0] not in ("GROUP",) and isinstance(i[6], int)]
# CNFGグループを除いた通常明細のみ合計
# 実際はPDFの小計 = 全値引後金額の合計
calc_subtotal = sum(i[6] for i in ITEMS if isinstance(i[6], int) and i[0] != "GROUP")
ok_sub = check_row(ws3, row_c, "小計（値引後金額の合計）", 46328220, calc_subtotal)
all_ok = all_ok and ok_sub
row_c += 1

# 消費税チェック（小計 × 10%）
calc_tax = round(46328220 * 0.1)
ok_tax = check_row(ws3, row_c, "消費税（小計×10%）", 4632822, calc_tax)
all_ok = all_ok and ok_tax
row_c += 1

# 合計金額チェック
calc_total = 46328220 + 4632822
ok_total = check_row(ws3, row_c, "合計金額（小計+消費税）", 50961042, calc_total)
all_ok = all_ok and ok_total
row_c += 1

# 総合結果
row_c += 1
ws3.merge_cells(f"A{row_c}:D{row_c}")
c = ws3.cell(row=row_c, column=1, value="総合結果：" + ("すべての整合性チェックが一致しました。" if all_ok else "不一致項目があります。上記を確認してください。"))
c.font = Font(bold=True, size=11)
c.fill = OK_FILL if all_ok else NG_FILL
c.alignment = Alignment(horizontal="center", vertical="center")
c.border = thin_border()
ws3.row_dimensions[row_c].height = 22

# 保存
wb.save(OUTPUT_PATH)
print(f"保存完了: {OUTPUT_PATH}")
