"""
生成家庭财务Excel模板 - 最终版
  Sheet 1: 资产负债表
  Sheet 2: 收支利润表
  Sheet 3: 现金流量表
  Sheet 4: 股票投资台账 (XIRR)
  Sheet 5: 总资产投资台账 (XIRR)  ← 新增
  Sheet 6: 资产月度跟踪 (纵向/跨年)
  Sheet 7: 使用说明
"""
import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter
from datetime import date, timedelta
import calendar

# ============================================================
# 样式
# ============================================================
TITLE_FONT = Font(name="微软雅黑", size=16, bold=True, color="1F4E79")
SUBTITLE_FONT = Font(name="微软雅黑", size=10, color="666666")
HEADER_FONT = Font(name="微软雅黑", size=11, bold=True, color="FFFFFF")
SECTION_FONT = Font(name="微软雅黑", size=11, bold=True, color="1F4E79")
NORMAL_FONT = Font(name="微软雅黑", size=10)
BOLD_FONT = Font(name="微软雅黑", size=10, bold=True)

HEADER_FILL = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
SECTION_FILL = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")
TOTAL_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
WARN_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
XIRR_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
POS_FILL = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
NEG_FILL = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
YEAR_FILL = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid")

THIN_BORDER = Border(
    left=Side(style="thin", color="B0B0B0"),
    right=Side(style="thin", color="B0B0B0"),
    top=Side(style="thin", color="B0B0B0"),
    bottom=Side(style="thin", color="B0B0B0"),
)
NO_BORDER = Border()

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT_A = Alignment(horizontal="left", vertical="center", wrap_text=True)
RIGHT_A = Alignment(horizontal="right", vertical="center")

AMOUNT_FMT = '#,##0.00'
PCT_FMT = '0.00%'
DATE_FMT = 'YYYY-MM-DD'
YEAR_MONTH_FMT = 'YYYY-MM'


def apply_cell(ws, row, col, value, font=NORMAL_FONT, fill=None, alignment=LEFT_A,
               number_format=None, border=THIN_BORDER):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font
    if fill:
        c.fill = fill
    c.alignment = alignment
    c.border = border
    if number_format:
        c.number_format = number_format
    return c


def write_sec(ws, row, col_s, col_e, text, ncols=None):
    """分区标题，自动适应列数"""
    if ncols is None:
        ncols = col_e
    ws.merge_cells(start_row=row, start_column=col_s, end_row=row, end_column=ncols)
    apply_cell(ws, row, col_s, text, font=SECTION_FONT, fill=SECTION_FILL, alignment=LEFT_A)
    for c2 in range(col_s + 1, ncols + 1):
        apply_cell(ws, row, c2, None, fill=SECTION_FILL)


def write_data_row(ws, row, category, item, amount, is_total=False):
    apply_cell(ws, row, 1, category, font=NORMAL_FONT)
    apply_cell(ws, row, 2, "    " + item, font=NORMAL_FONT)
    if is_total:
        apply_cell(ws, row, 3, amount, font=BOLD_FONT, fill=TOTAL_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        ws.cell(row=row, column=3).border = Border(
            top=Side(style="medium", color="1F4E79"),
            bottom=Side(style="double", color="1F4E79"),
            left=Side(style="thin", color="B0B0B0"),
            right=Side(style="thin", color="B0B0B0"),
        )
    else:
        apply_cell(ws, row, 3, amount, font=NORMAL_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)


def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def freeze(ws, cell):
    ws.freeze_panes = cell


def write_title(ws, title, subtitle, ncols=3):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    apply_cell(ws, 1, 1, title, font=TITLE_FONT, alignment=CENTER, border=NO_BORDER)
    for c2 in range(2, ncols + 1):
        apply_cell(ws, 1, c2, None, border=NO_BORDER)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    apply_cell(ws, 2, 1, subtitle, font=SUBTITLE_FONT, alignment=CENTER, border=NO_BORDER)
    for c2 in range(2, ncols + 1):
        apply_cell(ws, 2, c2, None, border=NO_BORDER)


def write_table_header(ws, row, headers):
    for i, h in enumerate(headers, 1):
        apply_cell(ws, row, i, h, font=HEADER_FONT, fill=HEADER_FILL, alignment=CENTER)


def thick_bottom_border(ws, row, col_s, col_e):
    for cc in range(col_s, col_e + 1):
        existing = ws.cell(row=row, column=cc).border
        ws.cell(row=row, column=cc).border = Border(
            top=Side(style="thin", color="B0B0B0"),
            bottom=Side(style="medium", color="1F4E79"),
            left=existing.left, right=existing.right,
        )


# ============================================================
# Sheet 1: 资产负债表
# ============================================================
def create_balance_sheet(wb):
    ws = wb.active
    ws.title = "资产负债表"
    set_col_widths(ws, [18, 36, 18])

    write_title(ws, "家庭资产负债表", "截止日期：2026年5月31日")
    write_table_header(ws, 3, ["分类", "项目", "金额（元）"])

    row = 4
    write_sec(ws, row, 1, 3, "一、资产")

    assets = [
        ("流动资产", [("现金及活期存款", 0 if is_blank() else 150000), ("定期存款", 0 if is_blank() else 500000),
                       ("货币基金（余额宝等）", 0 if is_blank() else 200000), ("股票持仓市值", 0 if is_blank() else 395500)]),
        ("固定资产", [("自住房产（市值）", 0 if is_blank() else 5200000), ("投资房产（市值）", 0 if is_blank() else 2800000),
                       ("家用汽车（现值）", 0 if is_blank() else 220000)]),
        ("其他资产", [("住房公积金账户", 0 if is_blank() else 320000), ("养老金账户", 0 if is_blank() else 180000),
                       ("应收借款", 0), ("贵重物品（珠宝/黄金等）", 0 if is_blank() else 80000)]),
    ]
    for sec, items in assets:
        row += 1
        write_sec(ws, row, 1, 3, sec)
        for n, v in items:
            row += 1
            write_data_row(ws, row, "", n, v)
    row += 1
    ta = row
    write_data_row(ws, row, "资产总计", "", f"=SUM(C5:C{row - 1})", is_total=True)

    row += 1
    write_sec(ws, row, 1, 3, "二、负债")

    liab = [
        ("流动负债", [("信用卡待还", 0 if is_blank() else 25000), ("消费贷", 0), ("应付账单", 0 if is_blank() else 5000)]),
        ("长期负债", [("自住房房贷余额", 0 if is_blank() else 2800000), ("投资房房贷余额", 0 if is_blank() else 1600000), ("车贷余额", 0 if is_blank() else 80000)]),
    ]
    ls = row + 1
    for sec, items in liab:
        row += 1
        write_sec(ws, row, 1, 3, sec)
        for n, v in items:
            row += 1
            write_data_row(ws, row, "", n, v)
    row += 1
    tl = row
    write_data_row(ws, row, "负债总计", "", f"=SUM(C{ls}:C{row - 1})", is_total=True)

    row += 2
    apply_cell(ws, row, 1, "三、净资产", font=SECTION_FONT, fill=SECTION_FILL)
    apply_cell(ws, row, 2, "资产总计 - 负债总计", font=SECTION_FONT, fill=SECTION_FILL)
    apply_cell(ws, row, 3, f"=C{ta}-C{tl}", font=BOLD_FONT, fill=TOTAL_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    ws.cell(row=row, column=3).border = Border(
        top=Side(style="medium", color="1F4E79"),
        bottom=Side(style="double", color="1F4E79"),
        left=Side(style="thin", color="B0B0B0"),
        right=Side(style="thin", color="B0B0B0"),
    )

    row += 2
    write_sec(ws, row, 1, 3, "财务健康指标")
    for label, formula in [
        ("资产负债率（<50%健康）", f"=C{tl}/C{ta}"),
    ]:
        row += 1
        apply_cell(ws, row, 1, "", font=NORMAL_FONT)
        apply_cell(ws, row, 2, label, font=NORMAL_FONT)
        apply_cell(ws, row, 3, formula, font=BOLD_FONT, alignment=RIGHT_A, number_format=PCT_FMT)

    freeze(ws, "A4")


# ============================================================
# Sheet 2: 收支利润表（纵向月度结构）
# ============================================================
def create_income_statement(wb):
    """
    纵向结构，每月一行，跨年持续追加。
    列: A=年月 | B=本人工资 | C=配偶工资 | D=房租 | E=股票分红 | F=理财收益 | G=其他收入 |
        H=收入合计 | I=房贷 | J=物业水电 | K=食品餐饮 | L=日用服装 | M=车贷 | N=加油保养 |
        O=交通其他 | P=子女学费 | Q=医疗 | R=娱乐旅游 | S=人情往来 |
        T=通讯 | U=培训 | V=杂项 | W=支出合计 | X=月度结余 | Y=储蓄率
    """
    ws = wb.create_sheet("收支利润表")
    # 6收入 + 1合计 + 14支出 + 1合计 + 1结余 + 1储蓄率
    ncols = 25  # A(1) + 收入6 + 合计1 + 支出14 + 合计1 + 结余1 + 储蓄率1 = 25
    inc_count = 6    # B-G 6项收入
    inc_cols = inc_count + 2     # H列(8) = 收入合计
    exp_start_col = inc_cols + 1 # I列(9) = 第一项支出
    exp_count = 14
    exp_total_col = exp_start_col + exp_count  # W列(23) = 支出合计
    surplus_col = exp_total_col + 1  # X列(24) = 月度结余
    rate_col = exp_total_col + 2     # Y列(25) = 储蓄率
    widths = [16] + [14]*inc_count + [14] + [14]*exp_count + [14, 14, 12]
    set_col_widths(ws, widths)

    write_title(ws, "家庭收支利润表", "纵向结构 · 每月一行 · 跨年持续记录", ncols=ncols)
    inc_headers = ["年月",
                   "本人工资", "配偶工资",
                   "房租收入", "股票分红", "理财收益", "其他收入",
                   "收入合计"]
    exp_headers = ["房贷月供", "物业水电", "食品餐饮", "日用服装",
                   "车贷月供", "加油保养", "交通其他",
                   "子女学费",
                   "医疗", "娱乐旅游", "人情往来", "通讯", "培训", "杂项",
                   "支出合计"]
    tail_headers = ["月度结余", "储蓄率"]
    all_headers = inc_headers + exp_headers + tail_headers
    write_table_header(ws, 3, all_headers)

    # 示例数据: 年月, [收入6项], [支出14项]
    if is_blank():
        sample = []
    else:
        sample = [
        (date(2026, 1, 31),
         [35000, 28000, 8000, 0, 2000, 5000],
         [18500, 1200, 5000, 3000, 3500, 1800, 500, 2500, 1200, 2500, 800, 300, 1500, 800]),
        (date(2026, 2, 28),
         [35000, 28000, 8000, 0, 1800, 3000],
         [18500, 1100, 5500, 2500, 3500, 1600, 400, 2500, 1500, 2000, 700, 300, 1500, 700]),
        (date(2026, 3, 31),
         [35000, 28000, 8000, 1000, 2100, 4000],
         [18500, 1300, 4800, 3500, 3500, 2000, 600, 2500, 800, 1500, 900, 300, 1500, 900]),
        (date(2026, 4, 30),
         [35000, 28000, 8000, 0, 1900, 3000],
         [18500, 1200, 5200, 2800, 3500, 1700, 450, 2500, 2500, 3000, 1000, 300, 1500, 600]),
        (date(2026, 5, 31),
         [35000, 28000, 8000, 2000, 2200, 3500],
         [18500, 1000, 5000, 3000, 3500, 1800, 350, 2500, 1000, 2200, 800, 300, 1500, 750]),
    ]
    # 空模板：不生成示例数据行，直接跳到空白行

    inc_last_col = get_column_letter(inc_count + 1)  # G
    inc_total_col_letter = get_column_letter(inc_cols)  # H
    exp_last_col_letter = get_column_letter(exp_total_col - 1)  # V
    exp_total_col_letter = get_column_letter(exp_total_col)  # W
    surplus_letter = get_column_letter(surplus_col)  # X
    rate_letter = get_column_letter(rate_col)  # Y

    r = 4
    for dt, incs, exps in sample:
        apply_cell(ws, r, 1, dt, alignment=CENTER, number_format=DATE_FMT)
        for j, v in enumerate(incs):
            apply_cell(ws, r, 2 + j, v, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, inc_cols, f"=SUM(B{r}:{inc_last_col}{r})", font=BOLD_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        for j, v in enumerate(exps):
            apply_cell(ws, r, exp_start_col + j, v, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, exp_total_col, f"=SUM({get_column_letter(exp_start_col)}{r}:{exp_last_col_letter}{r})",
                   font=BOLD_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, surplus_col, f"={inc_total_col_letter}{r}-{exp_total_col_letter}{r}",
                   font=BOLD_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, rate_col, f"=IF({inc_total_col_letter}{r}=0,\"\",{surplus_letter}{r}/{inc_total_col_letter}{r})",
                   font=NORMAL_FONT, alignment=RIGHT_A, number_format=PCT_FMT)
        r += 1

    # 2026年6-12月预留空白行 (空模板则是1-12月)
    start_month = 1 if is_blank() else 6
    for month in range(start_month, 13):
        dt = date(2026, month, calendar.monthrange(2026, month)[1])
        apply_cell(ws, r, 1, dt, alignment=CENTER, number_format=DATE_FMT)
        for c in range(2, inc_cols):
            apply_cell(ws, r, c, "", alignment=RIGHT_A)
        apply_cell(ws, r, inc_cols, f"=IF(SUM(B{r}:{inc_last_col}{r})=0,\"\",SUM(B{r}:{inc_last_col}{r}))",
                   font=BOLD_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        for c in range(exp_start_col, exp_total_col):
            apply_cell(ws, r, c, "", alignment=RIGHT_A)
        apply_cell(ws, r, exp_total_col,
                   f"=IF(SUM({get_column_letter(exp_start_col)}{r}:{exp_last_col_letter}{r})=0,\"\",SUM({get_column_letter(exp_start_col)}{r}:{exp_last_col_letter}{r}))",
                   font=BOLD_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, surplus_col,
                   f"=IF(AND({inc_total_col_letter}{r}=\"\",{exp_total_col_letter}{r}=\"\"),\"\",{inc_total_col_letter}{r}-{exp_total_col_letter}{r})",
                   font=BOLD_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, rate_col,
                   f"=IF(OR({inc_total_col_letter}{r}=0,{inc_total_col_letter}{r}=\"\"),\"\",{surplus_letter}{r}/{inc_total_col_letter}{r})",
                   font=NORMAL_FONT, alignment=RIGHT_A, number_format=PCT_FMT)
        r += 1

    # 年度小计
    r += 1
    data_s, data_e = 4, r - 2
    apply_cell(ws, r, 1, "2026年合计", font=BOLD_FONT, fill=YEAR_FILL, alignment=CENTER)
    for c in range(2, exp_total_col):
        apply_cell(ws, r, c, f"=SUM({get_column_letter(c)}{data_s}:{get_column_letter(c)}{data_e})",
                   font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, surplus_col,
               f"=SUM({surplus_letter}{data_s}:{surplus_letter}{data_e})",
               font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, rate_col,
               f"=IF({inc_total_col_letter}{r}=0,\"\",{surplus_letter}{r}/{inc_total_col_letter}{r})",
               font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=PCT_FMT)

    # 说明
    r += 2
    apply_cell(ws, r, 1, "📌 使用说明", font=BOLD_FONT, border=NO_BORDER)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
    r += 1
    for t in [
        "每月记录一行，手动填写收入6列+支出14列，合计/结余/储蓄率全自动计算",
        "收入：本人工资、配偶工资、房租、股票分红、理财收益、其他（公积金等汇总于此）",
        "支出：房贷、物业水电、餐饮、日用服装、车贷、加油保养、交通其他、学费、医疗、娱乐、人情、通讯、培训、杂项",
        "跨年继续往下追加，每年底部复制一条年度合计行",
    ]:
        apply_cell(ws, r, 1, t, font=NORMAL_FONT, border=NO_BORDER)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        r += 1

    # 分组折叠：收入和支出明细可折叠，只露出合计列
    ws.column_dimensions.group('B', 'G', outline_level=1, hidden=False)
    ws.column_dimensions.group('I', 'V', outline_level=1, hidden=False)
    ws.sheet_properties.outlinePr.summaryRight = False
    freeze(ws, "A4")


# ============================================================
# Sheet 3: 现金流量表（纵向月度结构）
# ============================================================
def create_cashflow_statement(wb):
    """
    纵向结构，每月一行，跨年持续追加。
    列: A=年月 | B=经营流入 | C=投资流入 | D=流入合计 |
        E=经营流出 | F=投资流出 | G=流出合计 | H=净现金流
    """
    ws = wb.create_sheet("现金流量表")
    ncols = 8
    set_col_widths(ws, [16] + [16]*7)

    write_title(ws, "家庭现金流量表", "纵向结构 · 每月一行 · 跨年持续记录", ncols=ncols)
    headers = ["年月",
               "经营流入", "投资流入", "流入合计",
               "经营流出", "投资流出", "流出合计",
               "净现金流"]
    # 经营流入 = 工资+房租+公积金提取等
    # 投资流入 = 股票卖出+分红+理财赎回+定存到期
    # 经营流出 = 生活消费+子女教育+医疗+房贷利息+车贷利息
    # 投资流出 = 股票买入+定存存入+理财买入
    write_table_header(ws, 3, headers)

    # 示例: 年月, 经营入, 投资入, 经营出, 投资出
    if is_blank():
        sample = []
    else:
        sample = [
        (date(2026, 1, 31), 63000, 2000,   45500, 5000),
        (date(2026, 2, 28), 65000, 1800,   44800, 0),
        (date(2026, 3, 31), 62000, 3100,   45700, 15000),
        (date(2026, 4, 30), 63000, 1900,   48000, 0),
        (date(2026, 5, 31), 64000, 4200,   46500, 10000),
    ]

    r = 4
    for dt, op_in, inv_in, op_out, inv_out in sample:
        apply_cell(ws, r, 1, dt, alignment=CENTER, number_format=DATE_FMT)
        apply_cell(ws, r, 2, op_in, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 3, inv_in, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 4, f"=SUM(B{r}:C{r})", font=BOLD_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 5, op_out, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 6, inv_out, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 7, f"=SUM(E{r}:F{r})", font=BOLD_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 8, f"=D{r}-G{r}", font=BOLD_FONT,
                   fill=TOTAL_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        r += 1

    # 2026年6-12月预留空白 (空模板则是1-12月)
    start_month_cf = 1 if is_blank() else 6
    for month in range(start_month_cf, 13):
        dt = date(2026, month, calendar.monthrange(2026, month)[1])
        apply_cell(ws, r, 1, dt, alignment=CENTER, number_format=DATE_FMT)
        for c in [2, 3, 5, 6]:
            apply_cell(ws, r, c, "", alignment=RIGHT_A)
        apply_cell(ws, r, 4, f"=IF(SUM(B{r}:C{r})=0,\"\",SUM(B{r}:C{r}))",
                   font=BOLD_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 7, f"=IF(SUM(E{r}:F{r})=0,\"\",SUM(E{r}:F{r}))",
                   font=BOLD_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 8, f"=IF(AND(D{r}=\"\",G{r}=\"\"),\"\",D{r}-G{r})",
                   font=BOLD_FONT, fill=TOTAL_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        r += 1

    # 年度小计
    r += 1
    data_s, data_e = 4, r - 2
    apply_cell(ws, r, 1, "2026年合计", font=BOLD_FONT, fill=YEAR_FILL, alignment=CENTER)
    for c in [2, 3, 5, 6]:
        apply_cell(ws, r, c, f"=SUM({get_column_letter(c)}{data_s}:{get_column_letter(c)}{data_e})",
                   font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 4, f"=SUM(D{data_s}:D{data_e})", font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 7, f"=SUM(G{data_s}:G{data_e})", font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 8, f"=D{r}-G{r}", font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)

    # 说明
    r += 2
    apply_cell(ws, r, 1, "📌 使用说明", font=BOLD_FONT, border=NO_BORDER)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
    r += 1
    for t in [
        "每月记录一行，手工填经营和投资两类活动的流入/流出，合计和净现金流自动计算",
        "经营流入 = 工资+副业+房租+公积金提取等",
        "投资流入 = 股票卖出+分红+理财赎回+定存到期",
        "经营流出 = 生活消费+子女教育+医疗+房贷利息",
        "投资流出 = 股票买入+定存存入+理财买入",
        "筹资活动（还房贷本金、车贷、信用卡等）无需在此记录",
        "跨年继续往下追加，底部加年度合计行",
    ]:
        apply_cell(ws, r, 1, t, font=NORMAL_FONT, border=NO_BORDER)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        r += 1

    freeze(ws, "A4")


# ============================================================
# Sheet 4: 股票投资台账
# ============================================================
def create_stock_ledger(wb):
    ws = wb.create_sheet("股票投资台账")
    ncols = 8
    set_col_widths(ws, [14, 20, 18, 12, 14, 16, 18, 20])

    write_title(ws, "股票投资台账（按品种 XIRR）", "现金流约定：买入→负数 / 卖出、分红、持仓市值→正数", ncols=ncols)
    write_table_header(ws, 3, ["日期", "股票代码/名称", "操作", "数量（股）", "成交价（元）", "金额（元）", "累计投入", "备注"])

    # 示例数据（空模板跳过）
    if not is_blank():
        stock_a = [
            (date(2024, 3, 15), "600519 贵州茅台", "买入", 100, 1680.00, -168000.00, "建仓"),
            (date(2024, 7, 10), "600519 贵州茅台", "分红", 0, 0, 3000.00, "每股分红30元"),
            (date(2024, 10, 20), "600519 贵州茅台", "买入", 100, 1550.00, -155000.00, "加仓"),
            (date(2025, 3, 15), "600519 贵州茅台", "卖出", 50, 1720.00, 86000.00, "减仓锁定利润"),
            (date(2025, 6, 20), "600519 贵州茅台", "卖出", 50, 1680.00, 84000.00, "继续减仓"),
            (date(2025, 7, 10), "600519 贵州茅台", "分红", 0, 0, 3000.00, "每股分红30元"),
            (date(2026, 5, 31), "600519 贵州茅台", "持仓市值", 100, 1680.00, 168000.00, "计算日"),
        ]
        stock_b = [
            (date(2025, 5, 20), "300750 宁德时代", "买入", 500, 195.00, -97500.00, "建仓"),
            (date(2025, 10, 15), "300750 宁德时代", "买入", 300, 180.00, -54000.00, "加仓"),
            (date(2026, 4, 10), "300750 宁德时代", "分红", 0, 0, 2400.00, "每股分红3元"),
            (date(2026, 5, 31), "300750 宁德时代", "持仓市值", 800, 195.00, 156000.00, "计算日"),
        ]
        stock_c = [
            (date(2025, 8, 1), "000858 五粮液", "买入", 200, 142.00, -28400.00, "建仓"),
            (date(2026, 1, 15), "000858 五粮液", "买入", 300, 135.00, -40500.00, "加仓"),
            (date(2026, 5, 31), "000858 五粮液", "持仓市值", 500, 143.00, 71500.00, "计算日"),
        ]

    r = 4
    stocks_info = []
    if not is_blank():
        for sdata, sname in [(stock_a, "600519 贵州茅台"), (stock_b, "300750 宁德时代"), (stock_c, "000858 五粮液")]:
            write_sec(ws, r, 1, ncols, f"▎{sname}", ncols)
            r += 1
            ds = r
            for d, code, op, qty, price, amt, note in sdata:
                apply_cell(ws, r, 1, d, alignment=CENTER, number_format=DATE_FMT)
                apply_cell(ws, r, 2, code or sname)
                apply_cell(ws, r, 3, op, alignment=CENTER)
                apply_cell(ws, r, 4, qty if qty else "", alignment=CENTER, number_format='#,##0')
                apply_cell(ws, r, 5, price if price else "", alignment=CENTER, number_format='#,##0.00')
                f = POS_FILL if amt > 0 else NEG_FILL
                apply_cell(ws, r, 6, amt, font=BOLD_FONT, fill=f, alignment=RIGHT_A, number_format=AMOUNT_FMT)
                apply_cell(ws, r, 7, "", alignment=RIGHT_A, number_format=AMOUNT_FMT)
                apply_cell(ws, r, 8, note)
                r += 1
            de = r - 1
            stocks_info.append((sname, ds, de))

            # XIRR 行
            apply_cell(ws, r, 1, "", border=NO_BORDER)
            apply_cell(ws, r, 2, "→ XIRR 年化收益率", font=BOLD_FONT, fill=XIRR_FILL, alignment=RIGHT_A)
            ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
            apply_cell(ws, r, 3, f"=XIRR(F{ds}:F{de},A{ds}:A{de})", font=BOLD_FONT, fill=XIRR_FILL, alignment=CENTER, number_format=PCT_FMT)
            apply_cell(ws, r, 4, None, fill=XIRR_FILL)
            apply_cell(ws, r, 5, None, fill=XIRR_FILL)
            apply_cell(ws, r, 6, f"=SUM(F{ds}:F{de})", font=BOLD_FONT, fill=XIRR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
            apply_cell(ws, r, 7, "", fill=XIRR_FILL)
            apply_cell(ws, r, 8, "净现金流合计", fill=XIRR_FILL)
            r += 2

        # 汇总区
        write_sec(ws, r, 1, ncols, "▎股票组合汇总", ncols)
        r += 1
        sum_h = ["品种", "累计投入", "累计收回", "持仓市值", "总盈亏", "XIRR", "", ""]
        for i, h in enumerate(sum_h, 1):
            if h:
                apply_cell(ws, r, i, h, font=HEADER_FONT, fill=HEADER_FILL, alignment=CENTER)
            else:
                apply_cell(ws, r, i, "", fill=HEADER_FILL)
        r += 1
        ss = r
        for sn, ds, de in stocks_info:
            apply_cell(ws, r, 1, sn)
            apply_cell(ws, r, 2, f"=-SUMIF(F{ds}:F{de - 1},\"<0\",F{ds}:F{de - 1})", font=NORMAL_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
            apply_cell(ws, r, 3, f"=SUMIF(F{ds}:F{de - 1},\">0\",F{ds}:F{de - 1})", font=NORMAL_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
            apply_cell(ws, r, 4, f"=F{de}", font=NORMAL_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
            apply_cell(ws, r, 5, f"=C{r}+D{r}-B{r}", font=BOLD_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
            apply_cell(ws, r, 6, f"=XIRR(F{ds}:F{de},A{ds}:A{de})", font=BOLD_FONT, fill=XIRR_FILL, alignment=RIGHT_A, number_format=PCT_FMT)
            r += 1
        # 合计
        apply_cell(ws, r, 1, "合计", font=BOLD_FONT, fill=TOTAL_FILL)
        for c in [2, 3, 4, 5]:
            apply_cell(ws, r, c, f"=SUM({get_column_letter(c)}{ss}:{get_column_letter(c)}{r - 1})", font=BOLD_FONT, fill=TOTAL_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 6, "↘ 见总台账", font=NORMAL_FONT, fill=TOTAL_FILL, alignment=CENTER)
        apply_cell(ws, r, 7, "", fill=TOTAL_FILL)
        apply_cell(ws, r, 8, "", fill=TOTAL_FILL)
    else:
        # 空模板：仅留提示
        write_sec(ws, r, 1, ncols, "▎在此添加股票品种", ncols)
        r += 1
        apply_cell(ws, r, 1, "💡 空白模板：请在此区域添加你的股票交易记录", font=NORMAL_FONT, border=NO_BORDER)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        r += 1
        apply_cell(ws, r, 1, "   每个品种：先写▎品种名称作为分区标题，然后按行记录买卖/分红/持仓市值", font=NORMAL_FONT, border=NO_BORDER)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        r += 1

    # 说明
    r += 2
    apply_cell(ws, r, 1, "📌 提示", font=BOLD_FONT, border=NO_BORDER)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
    r += 1
    for t in [
        "买入→负数 / 卖出→正数 / 分红→正数 / 最后一行持仓市值→正数（视为虚拟卖出）",
        "新增交易：在对应品种「持仓市值」行上方插入新行，XIRR 范围自动扩展",
    ]:
        apply_cell(ws, r, 1, t, font=NORMAL_FONT, border=NO_BORDER)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        r += 1

    freeze(ws, "A4")


# ============================================================
# Sheet 5: 总资产投资台账 (全局 XIRR)
# ============================================================
def create_total_investment_ledger(wb):
    """
    从家庭全局视角，仅汇总权益类投资现金流（股票/基金），
    不含固收产品（定存/理财）。计算投资组合的年化收益率 (XIRR)。
    """
    ws = wb.create_sheet("总资产投资台账")
    ncols = 7
    set_col_widths(ws, [14, 22, 16, 18, 14, 16, 22])

    write_title(ws, "总资产投资台账（家庭整体 XIRR）",
                "仅含权益类投资（股票/基金），固收品种（定存/理财）不参与 XIRR 计算", ncols=ncols)
    write_table_header(ws, 3, ["日期", "投资品种", "操作", "金额（元）", "当前总市值（元）", "累计投入", "备注"])

    r = 4
    # 仅汇总权益类投资现金流（股票、基金等），不含定存/理财等固收品种
    if not is_blank():
        all_tx = [
            (date(2024, 3, 15),  "股票·贵州茅台", "买入", -168000.00, "茅台建仓"),
            (date(2024, 7, 10),  "股票·贵州茅台", "分红", 3000.00, "茅台分红"),
            (date(2024, 10, 20), "股票·贵州茅台", "加仓", -155000.00, "茅台加仓"),
            (date(2025, 3, 15),  "股票·贵州茅台", "卖出", 86000.00, "茅台减仓"),
            (date(2025, 5, 20),  "股票·宁德时代", "买入", -97500.00, "宁德建仓"),
            (date(2025, 6, 20),  "股票·贵州茅台", "卖出", 84000.00, "茅台继续减仓"),
            (date(2025, 7, 10),  "股票·贵州茅台", "分红", 3000.00, "茅台分红"),
            (date(2025, 8, 1),   "股票·五粮液", "买入", -28400.00, "五粮液建仓"),
            (date(2025, 10, 15), "股票·宁德时代", "加仓", -54000.00, "宁德加仓"),
            (date(2026, 1, 15),  "股票·五粮液", "加仓", -40500.00, "五粮液加仓"),
            (date(2026, 4, 10),  "股票·宁德时代", "分红", 2400.00, "宁德分红"),
        ]

        for d, variety, op, amt, note in all_tx:
            f = POS_FILL if amt > 0 else NEG_FILL
            apply_cell(ws, r, 1, d, alignment=CENTER, number_format=DATE_FMT)
            apply_cell(ws, r, 2, variety)
            apply_cell(ws, r, 3, op, alignment=CENTER)
            apply_cell(ws, r, 4, amt, font=BOLD_FONT, fill=f, alignment=RIGHT_A, number_format=AMOUNT_FMT)
            apply_cell(ws, r, 5, "", alignment=RIGHT_A, number_format=AMOUNT_FMT)
            apply_cell(ws, r, 6, "", alignment=RIGHT_A, number_format=AMOUNT_FMT)
            apply_cell(ws, r, 7, note)
            r += 1

        tx_end = r - 1

        # 当前总市值行
        apply_cell(ws, r, 1, date(2026, 5, 31), alignment=CENTER, number_format=DATE_FMT)
        apply_cell(ws, r, 2, "全部持仓", font=BOLD_FONT)
        apply_cell(ws, r, 3, "当前总市值", font=BOLD_FONT, alignment=CENTER)
        apply_cell(ws, r, 4, 395500.00, font=BOLD_FONT, fill=POS_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 5, 395500.00, font=BOLD_FONT, fill=POS_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 6, "", font=BOLD_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 7, "三只股票合计市值")
        mv_row = r

        # XIRR 行
        r += 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        apply_cell(ws, r, 1, "→ 家庭整体投资组合 XIRR 年化收益率", font=Font(name="微软雅黑", size=12, bold=True, color="C55A11"),
                   fill=XIRR_FILL, alignment=RIGHT_A)
        apply_cell(ws, r, 2, None, fill=XIRR_FILL)
        apply_cell(ws, r, 3, None, fill=XIRR_FILL)
        apply_cell(ws, r, 4, f"=XIRR(D4:D{mv_row},A4:A{mv_row})",
                   font=Font(name="微软雅黑", size=14, bold=True, color="C55A11"),
                   fill=XIRR_FILL, alignment=CENTER, number_format=PCT_FMT)
        apply_cell(ws, r, 5, f"=SUM(D4:D{mv_row})", font=BOLD_FONT, fill=XIRR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 6, "", fill=XIRR_FILL)
        apply_cell(ws, r, 7, "全周期净现金流合计", fill=XIRR_FILL)

        # 汇总统计
        r += 2
        write_sec(ws, r, 1, ncols, "▎投资汇总统计", ncols)
        r += 1
        sum_stat_start = r
        stats_data = [
            ("累计投入资金", f"=-SUMIF(D4:D{mv_row - 1},\"<0\",D4:D{mv_row - 1})"),
            ("累计收回资金", f"=SUMIF(D4:D{mv_row - 1},\">0\",D4:D{mv_row - 1})"),
            ("当前持仓总市值", f"=E{mv_row}"),
        ]
        for label, formula in stats_data:
            apply_cell(ws, r, 1, "", font=NORMAL_FONT)
            ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
            apply_cell(ws, r, 2, label, font=NORMAL_FONT, alignment=RIGHT_A)
            apply_cell(ws, r, 3, None)
            apply_cell(ws, r, 4, formula, font=BOLD_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
            r += 1
        # 累计总盈亏 = 累计收回 + 当前市值 - 累计投入
        apply_cell(ws, r, 1, "", font=NORMAL_FONT)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        apply_cell(ws, r, 2, "累计总盈亏", font=NORMAL_FONT, alignment=RIGHT_A)
        apply_cell(ws, r, 3, None)
        apply_cell(ws, r, 4, f"=D{r - 1}+D{r - 2}-D{r - 3}",
                   font=BOLD_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        r += 1
    else:
        # 空模板：仅留提示
        write_sec(ws, r, 1, ncols, "▎在此添加投资记录", ncols)
        r += 1
        apply_cell(ws, r, 1, "💡 空白模板：请在此区域添加你的权益类投资现金流记录", font=NORMAL_FONT, border=NO_BORDER)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        r += 1
        apply_cell(ws, r, 1, "   买入→负数 / 卖出/分红→正数 / 最后一行填当前持仓总市值（正数）", font=NORMAL_FONT, border=NO_BORDER)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        r += 1

    # 说明
    r += 1
    apply_cell(ws, r, 1, "📌 说明", font=BOLD_FONT, border=NO_BORDER)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
    r += 1
    notes = [
        "此表仅汇总家庭权益类投资的现金流（股票、基金等），固收产品（定存、理财）不参与 XIRR 计算",
        "买入→负数 / 卖出/分红→正数 / 最后一行填当前持仓总市值（正数，视为虚拟全部卖出）",
        "XIRR 计算的是权益投资组合的年化收益率，反映主动投资的真实回报水平",
        "新增交易：在「当前总市值」行上方插入，XIRR 公式范围会自动扩展",
        "固收品种（定存、理财等）收益确定，利率已知，无需 XIRR 衡量",
    ]
    for t in notes:
        apply_cell(ws, r, 1, t, font=NORMAL_FONT, border=NO_BORDER)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        r += 1

    freeze(ws, "A4")


# ============================================================
# Sheet 6: 资产月度跟踪（纵向结构，跨年）
# ============================================================
def create_monthly_tracker(wb):
    """
    纵向结构：每月一行，纯资产仪表盘，不重复收支数据。
    A: 年月
    B: 总资产
    C: 总负债
    D: 净资产 (自动)
    E: 股票持仓市值
    F: 房产总市值
    G: 资产负债率 (自动)
    """
    ws = wb.create_sheet("资产月度跟踪")
    ncols = 7
    set_col_widths(ws, [16, 16, 16, 16, 16, 16, 14])

    write_title(ws, "资产月度跟踪表", "纯资产仪表盘 · 每月一行 · 跨年持续记录", ncols=ncols)
    headers = ["年月", "总资产", "总负债", "净资产", "股票市值", "房产总市值", "资产负债率"]
    write_table_header(ws, 3, headers)

    # 示例数据：2026年1-5月
    if is_blank():
        sample = []
    else:
        sample = [
        (date(2026, 1, 31), 10030000, 4550000, 480000, 8000000),
        (date(2026, 2, 28), 10040000, 4530000, 510000, 8000000),
        (date(2026, 3, 31), 10020000, 4510000, 525000, 8000000),
        (date(2026, 4, 30), 10050000, 4495000, 500000, 8000000),
        (date(2026, 5, 31), 10045500, 4510000, 395500, 8000000),
    ]
    # 空模板跳过示例

    r = 4
    for dt, ta, tl, sm, house in sample:
        apply_cell(ws, r, 1, dt, alignment=CENTER, number_format=DATE_FMT)
        apply_cell(ws, r, 2, ta, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 3, tl, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 4, f"=B{r}-C{r}", font=NORMAL_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 5, sm, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 6, house, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 7, f"=C{r}/B{r}", font=NORMAL_FONT, alignment=RIGHT_A, number_format=PCT_FMT)
        r += 1

    # 2026年6-12月预留空白 (空模板则是1-12月)
    start_month_mt = 1 if is_blank() else 6
    for month in range(start_month_mt, 13):
        dt = date(2026, month, calendar.monthrange(2026, month)[1])
        apply_cell(ws, r, 1, dt, alignment=CENTER, number_format=DATE_FMT)
        for c in [2, 3, 5, 6]:
            apply_cell(ws, r, c, "", alignment=RIGHT_A)
        apply_cell(ws, r, 4, f"=IF(OR(B{r}=\"\",B{r}=0),\"\",B{r}-C{r})", font=NORMAL_FONT, alignment=RIGHT_A, number_format=AMOUNT_FMT)
        apply_cell(ws, r, 7, f"=IF(OR(B{r}=\"\",B{r}=0),\"\",C{r}/B{r})", font=NORMAL_FONT, alignment=RIGHT_A, number_format=PCT_FMT)
        r += 1

    # 年度对比
    r += 1
    data_s, data_e = 4, r - 2
    apply_cell(ws, r, 1, "年初（1月）", font=BOLD_FONT, fill=YEAR_FILL, alignment=CENTER)
    apply_cell(ws, r, 2, f"=B{data_s}", font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 3, f"=C{data_s}", font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 4, f"=D{data_s}", font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 5, f"=E{data_s}", font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 6, f"=F{data_s}", font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 7, f"=G{data_s}", font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=PCT_FMT)
    r += 1
    apply_cell(ws, r, 1, "当前（最新）", font=BOLD_FONT, fill=YEAR_FILL, alignment=CENTER)
    apply_cell(ws, r, 2, f"=LOOKUP(9E+307,B{data_s}:B{data_e})", font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 3, f"=LOOKUP(9E+307,C{data_s}:C{data_e})", font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 4, f"=B{r}-C{r}", font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 5, f"=LOOKUP(9E+307,E{data_s}:E{data_e})", font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 6, f"=LOOKUP(9E+307,F{data_s}:F{data_e})", font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 7, f"=C{r}/B{r}", font=BOLD_FONT, fill=YEAR_FILL, alignment=RIGHT_A, number_format=PCT_FMT)
    r += 1
    apply_cell(ws, r, 1, "年内变化", font=BOLD_FONT, fill=TOTAL_FILL, alignment=CENTER)
    apply_cell(ws, r, 2, f"=B{r - 1}-B{r - 2}", font=BOLD_FONT, fill=TOTAL_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 3, f"=C{r - 1}-C{r - 2}", font=BOLD_FONT, fill=TOTAL_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 4, f"=B{r}-C{r}", font=BOLD_FONT, fill=TOTAL_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 5, f"=E{r - 1}-E{r - 2}", font=BOLD_FONT, fill=TOTAL_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 6, f"=F{r - 1}-F{r - 2}", font=BOLD_FONT, fill=TOTAL_FILL, alignment=RIGHT_A, number_format=AMOUNT_FMT)
    apply_cell(ws, r, 7, f"=G{r - 1}-G{r - 2}", font=BOLD_FONT, fill=TOTAL_FILL, alignment=RIGHT_A, number_format=PCT_FMT)

    # 使用说明
    r += 2
    apply_cell(ws, r, 1, "📌 使用说明", font=BOLD_FONT, border=NO_BORDER)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
    r += 1
    notes = [
        "纯资产仪表盘，每月手动填 B总资产 / C总负债 / E股票市值 / F房产市值，D净资产/G负债率自动算",
        "月收支数据在「收支利润表」中记录，不在此表重复维护",
        "年初/当前/变化 对比区自动取第一个和最后一个有数据的月份",
        "跨年直接往下追加，对比区公式会自动适配",
    ]
    for t in notes:
        apply_cell(ws, r, 1, t, font=NORMAL_FONT, border=NO_BORDER)
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncols)
        r += 1

    freeze(ws, "A4")


# ============================================================
# Sheet 7: 使用说明
# ============================================================
def create_instructions(wb):
    ws = wb.create_sheet("使用说明")
    set_col_widths(ws, [5, 60])

    row = 1
    ws.merge_cells("A1:B1")
    apply_cell(ws, 1, 1, "使用说明", font=TITLE_FONT, alignment=CENTER, border=NO_BORDER)
    apply_cell(ws, 1, 2, None, border=NO_BORDER)

    items = [
        ("", ""),
        ("七大核心报表：", ""),
        ("1. 资产负债表", "反映家庭在某一时点的财务状况。资产=负债+净资产。单月快照，每月更新。"),
        ("2. 收支利润表", "纵向月度结构。收入6列+支出14列，每月一行，跨年追加。合计/结余/储蓄率自动算。明细列可折叠。"),
        ("3. 现金流量表", "纵向月度结构。经营/投资两类活动各一列入/出，每月一行，净现金流自动算。"),
        ("4. 股票投资台账", "记录每笔股票买卖和分红，按品种分别计算 XIRR 年化收益率。"),
        ("5. 总资产投资台账", "汇总权益类投资（股票、基金）现金流，计算家庭投资组合 XIRR。固收品种不参与。"),
        ("6. 资产月度跟踪", "纵向结构，每月一行：总资产/总负债/股票市值/房产市值手动填，净资产/资产负债率自动算。跨年追加。"),
        ("", ""),
        ("XIRR 现金流约定（两张投资台账通用）：", ""),
        ("", "买入 → 金额填负数（资金流出）。卖出、赎回、分红、到期 → 金额填正数（资金流入）。"),
        ("", "每个品种/总台账最后一行：填当前持仓总市值（正数），视为虚拟全部卖出。"),
        ("", "新增交易：在「持仓市值/当前总市值」行上方插入新行，XIRR 公式范围会自动扩展。"),
        ("", "股票台账看单品种收益率，总台账看家庭整体投资回报率。"),
        ("", ""),
        ("各表使用要点：", ""),
        ("资产负债表", "每月底更新资产明细（房产按市值估算，股票按收盘价），负债项有变动时更新。"),
        ("收支利润表", "每月记录6项收入+14项支出明细。年终奖、公积金提取等非月度常规收入可并入「其他收入」。"),
        ("现金流量表", "仅记录实际现金进出，分经营和投资两类。还房贷本金、车贷月供等筹资活动不在此表记录。"),
        ("资产月度跟踪", "每月底填一行：总资产、总负债、股票市值、房产总市值（4项手动填写）。净资产和资产负债率自动计算。跨年直接往下追加。底部有年初/当前/变化对比。"),
        ("", ""),
        ("财务健康参考：", ""),
        ("", "资产负债率 < 50% → 健康；> 60% → 关注。"),
        ("", "储蓄率 > 30% → 良好；< 10% → 入不敷出风险。"),
        ("", "整体 XIRR > 3%（跑赢无风险利率）→ 投资有效。"),
        ("", ""),
        ("数据说明：", ""),
        ("", "所有数据为示例数据，请根据实际情况修改。"),
        ("", "资产按市场公允价值填写（房产按市值，股票按收盘价）。"),
        ("", "收入均为税后实际到手金额。"),
    ]

    for t1, t2 in items:
        row += 1
        f = BOLD_FONT if t1 and t2 == "" else NORMAL_FONT
        apply_cell(ws, row, 1, t1, font=f, border=NO_BORDER)
        apply_cell(ws, row, 2, t2, font=f, border=NO_BORDER)

    ws.freeze_panes = None


# ============================================================
# main
# ============================================================
import argparse
import os
import sys

# 全局模式：example=示例数据，blank=空模板
_MODE = "example"


def is_blank():
    return _MODE == "blank"


def main():
    global _MODE
    parser = argparse.ArgumentParser(description="生成家庭财务Excel模板")
    parser.add_argument("--mode", choices=["example", "blank"], default="example",
                       help="example=含示例数据 / blank=空模板")
    parser.add_argument("--output", "-o", default="家庭财务记账表.xlsx",
                       help="输出路径 (默认: 当前目录/家庭财务记账表.xlsx)")
    args = parser.parse_args()
    _MODE = args.mode

    wb = openpyxl.Workbook()

    create_balance_sheet(wb)
    create_income_statement(wb)
    create_cashflow_statement(wb)
    create_stock_ledger(wb)
    create_total_investment_ledger(wb)
    create_monthly_tracker(wb)
    create_instructions(wb)

    wb.save(args.output)
    print(f"已生成：{os.path.abspath(args.output)}")


if __name__ == "__main__":
    main()
