#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
营业收入及成本审计底稿生成脚本（增强版）
根据 references/ 中的格式规范和 Sheet 结构规范，生成包含 8 个 Sheet 的完整审计底稿 Excel 工作簿。
新增 Sheet 6 同业毛利率对比 和 Sheet 7 客户变动分析 两个专项分析模块。
"""

import argparse
import sys
from pathlib import Path

# fmt: off
# 开头无包依赖，在 main() 中统一导入
# fmt: on


# ============================================================
# 常量 — openpyxl 样式定义（对齐 references/format_rules.md）
# ============================================================

HEADER_FILL_HEX = "1F4E79"       # 暗板岩蓝 深色50%
SUBTOTAL_FILL_HEX = "BFBFBF"     # 白色 深色25%

def _build_styles():
    """返回样式字典，延迟初始化避免 import 时开销"""
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side, numbers
    from openpyxl.styles.numbers import FORMAT_NUMBER_COMMA_SEPARATED2

    thick = Side(style="medium")
    thin  = Side(style="thin")

    return {
        # ---- 字体 ----
        "title_font": Font(name="宋体", bold=True, size=14, color="000000"),
        "label_font": Font(name="宋体", bold=True, italic=True, size=12, color="FF0000"),
        "col_header_font": Font(name="宋体", bold=True, size=11, color="FFFFFF"),
        "normal_font": Font(name="宋体", size=11, color="000000"),
        "total_font": Font(name="宋体", bold=True, size=11, color="000000"),
        "info_font": Font(name="宋体", size=11, color="000000"),
        "link_font": Font(name="宋体", size=12, color="0066CC", underline="single"),

        # ---- 对齐 ----
        "center_align": Alignment(horizontal="center", vertical="center"),
        "left_align": Alignment(horizontal="left", vertical="center", wrap_text=True),
        "right_align": Alignment(horizontal="right", vertical="center"),
        "left_wrap_align": Alignment(horizontal="left", vertical="center", wrap_text=True),

        # ---- 填充 ----
        "header_fill": PatternFill("solid", fgColor=HEADER_FILL_HEX),
        "subtotal_fill": PatternFill("solid", fgColor=SUBTOTAL_FILL_HEX),

        # ---- 边框 ----
        "outer_border": Border(left=thick, right=thick, top=thick, bottom=thick),
        "inner_border": Border(left=thin, right=thin, top=thin, bottom=thin),

        # ---- 数字格式 ----
        "amount_fmt": '#,##0.00;[Red]-#,##0.00',
        "pct_fmt": "0.00%",
        # ---- 加粗普通字体（科目大类标题） ----
        "bold_font": Font(name="宋体", bold=True, size=11, color="000000"),
    }


# ============================================================
# 通用工具函数
# ============================================================

def set_col_widths(ws, widths_dict):
    """按列字母设置列宽"""
    for col_letter, width in widths_dict.items():
        ws.column_dimensions[col_letter].width = width


def apply_data_cell(ws, row, col, value, is_amount=False, is_pct=False, styles=None):
    """写入一个数据单元格并应用格式"""
    from openpyxl.utils import get_column_letter
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = styles["normal_font"]
    cell.border = styles["inner_border"]
    if is_amount:
        cell.number_format = styles["amount_fmt"]
        cell.alignment = styles["right_align"]
    elif is_pct:
        cell.number_format = styles["pct_fmt"]
        cell.alignment = styles["right_align"]
    else:
        cell.alignment = styles["left_align"]
    return cell


def apply_header_row(ws, row, headers, styles):
    """写入并格式化列标题行"""
    for col_idx, header_text in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=col_idx, value=header_text)
        cell.font = styles["col_header_font"]
        cell.fill = styles["header_fill"]
        cell.alignment = styles["left_align"]
        cell.border = styles["inner_border"]


def apply_total_row(ws, row, col_count, has_formulas=True, styles=None):
    """格式化合计行"""
    for col in range(1, col_count + 1):
        cell = ws.cell(row=row, column=col)
        cell.font = styles["total_font"]
        cell.fill = styles["subtotal_fill"]
        cell.border = styles["inner_border"]


def apply_outer_border_range(ws, min_row, max_row, min_col, max_col, styles):
    """给矩形区域加外粗内细边框"""
    from openpyxl.styles import Border, Side
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cell = ws.cell(row=r, column=c)
            # 内框
            cell.border = Border(
                left=Side(style="thin") if c > min_col else Side(style="medium"),
                right=Side(style="thin") if c < max_col else Side(style="medium"),
                top=Side(style="thin") if r > min_row else Side(style="medium"),
                bottom=Side(style="thin") if r < max_row else Side(style="medium"),
            )


def write_section_header(ws, row, label, styles):
    """写标签行（审计目标/审计过程/审计说明/审计结论）"""
    from openpyxl.utils import get_column_letter
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
    cell = ws.cell(row=row, column=1, value=label)
    cell.font = styles["label_font"]
    cell.alignment = styles["left_align"]
    return row + 1


def write_section_content(ws, row, text, styles):
    """写审计目标/说明/结论内容区"""
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = styles["info_font"]
    cell.alignment = styles["left_wrap_align"]
    ws.row_dimensions[row].height = None  # 自动
    return row + 1


def write_workbook_header(ws, sheet_title, entity_name, audit_period,
                          preparer, prep_date, reviewer, rev_date, styles,
                          max_col=9):
    """写入底稿固定行（第1-4行）
    max_col: 合并单元格的列数，审定表为9列，明细表可根据需要调整。
    """
    from openpyxl.utils import get_column_letter
    end_col_letter = get_column_letter(max_col)
    merge_range = f"A1:{end_col_letter}1"
    # Row 1: 标题
    ws.merge_cells(merge_range)
    cell = ws.cell(row=1, column=1, value=sheet_title)
    cell.font = styles["title_font"]
    cell.alignment = styles["center_align"]
    ws.row_dimensions[1].height = 30

    # Row 2: 单位 + 期间
    ws.cell(row=2, column=1, value=f"被审计单位（全称）：{entity_name}").font = styles["info_font"]
    ws.cell(row=2, column=max_col - 3, value=f"审计期间：{audit_period}").font = styles["info_font"]

    # Row 3: 编制/复核
    ws.cell(row=3, column=1, value=f"编制人：{preparer}").font = styles["info_font"]
    ws.cell(row=3, column=3, value=f"编制日期：{prep_date}").font = styles["info_font"]
    ws.cell(row=3, column=max_col - 3, value=f"复核人：{reviewer}").font = styles["info_font"]
    ws.cell(row=3, column=max_col - 1, value=f"复核日期：{rev_date}").font = styles["info_font"]

    # Row 4: 空行
    return 5


# ============================================================
# Sheet 1: 底稿封面
# ============================================================

def build_cover_sheet(wb, styles):
    ws = wb.active
    ws.title = "底稿封面"
    set_col_widths(ws, {"A": 60, "B": 20, "C": 20, "D": 20, "E": 20,
                        "F": 20, "G": 20, "H": 20, "I": 20})

    row = write_workbook_header(ws, "营业收入及成本审计底稿", "", "",
                                 "", "", "", "", styles)
    row += 1  # 空行

    # 目录标题
    row = write_section_header(ws, row, "目  录", styles)
    sheet_list = [
        "一、底稿封面",
        "二、审定表",
        "三、明细表",
        "四、月度波动分析",
        "五、毛利率分析",
        "六、同业毛利率对比",
        "七、客户变动分析",
        "八、披露表",
    ]
    for item in sheet_list:
        ws.cell(row=row, column=1, value=item).font = styles["info_font"]
        ws.cell(row=row, column=1).alignment = styles["left_align"]
        row += 1

    return ws


# ============================================================
# Sheet 2: 审定表（严格按参考图片设计）
# 列结构（17列）：项目名称 | 期末账面数 | 期末账表调整数 | 期末未审数
#   | 账项调整-借方 | 账项调整-贷方 | 重分类调整-借方 | 重分类调整-贷方
#   | 期末审定数 | 上期期末未审数 | 上期期末调整数 | 上期期末审定数
#   | 本期未审与上期审定比较-变动额 | -变动率
#   | 本期审定与上期审定比较-变动额 | -变动率 | 备注
# 行结构：按主营业务收入/其他业务收入/主营业务成本/其他业务成本分段，含明细行及小计行
# ============================================================

def build_checking_sheet(wb, styles):
    from openpyxl.utils import get_column_letter
    MAX_COL = 17  # A~Q
    ws = wb.create_sheet("审定表")

    # 列宽定义
    col_widths = {
        "A": 22, "B": 16, "C": 14, "D": 16,
        "E": 14, "F": 14, "G": 14, "H": 14,
        "I": 16, "J": 16, "K": 14, "L": 16,
        "M": 18, "N": 14, "O": 18, "P": 14, "Q": 20,
    }
    set_col_widths(ws, col_widths)
    row = write_workbook_header(ws, "营业收入及成本审定表", "", "",
                                 "", "", "", "", styles, max_col=MAX_COL)

    # 审计目标
    row = write_section_header(ws, row, "审计目标：", styles)
    row = write_section_content(ws, row,
        "1. 确定记录的营业收入/成本是否已发生，且与被审计单位有关；\n"
        "2. 确定营业收入/成本记录是否完整；\n"
        "3. 确定与营业收入/成本有关的金额及其他数据是否已恰当记录；\n"
        "4. 确定营业收入/成本是否已记录于正确的会计期间；\n"
        "5. 确定营业收入/成本的内容是否已包括在财务报表中的适当分类和描述中；\n"
        "6. 确定营业收入/成本的确认是否符合企业会计准则规定的确认条件。",
        styles)
    row += 1

    # 审计过程
    row = write_section_header(ws, row, "审计过程：", styles)
    header_row = row

    # ----- 第1行表头（大合并标题）-----
    # A: 项目名称
    cell_a1 = ws.cell(row=row, column=1, value="项目名称")
    cell_a1.font = styles["col_header_font"]
    cell_a1.fill = styles["header_fill"]
    cell_a1.alignment = styles["center_align"]
    cell_a1.border = styles["inner_border"]

    # 期末：B~D → "期末数"
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)
    cell_period = ws.cell(row=row, column=2, value="期末数")
    cell_period.font = styles["col_header_font"]
    cell_period.fill = styles["header_fill"]
    cell_period.alignment = styles["center_align"]
    cell_period.border = styles["inner_border"]

    # 调整：E~H → "审计调整"
    ws.merge_cells(start_row=row, start_column=5, end_row=row, end_column=8)
    cell_adj = ws.cell(row=row, column=5, value="审计调整")
    cell_adj.font = styles["col_header_font"]
    cell_adj.fill = styles["header_fill"]
    cell_adj.alignment = styles["center_align"]
    cell_adj.border = styles["inner_border"]

    # I: 期末审定数
    cell_i = ws.cell(row=row, column=9, value="期末审定数")
    cell_i.font = styles["col_header_font"]
    cell_i.fill = styles["header_fill"]
    cell_i.alignment = styles["center_align"]
    cell_i.border = styles["inner_border"]

    # 上期：J~L → "上期数"
    ws.merge_cells(start_row=row, start_column=10, end_row=row, end_column=12)
    cell_prev = ws.cell(row=row, column=10, value="上期数")
    cell_prev.font = styles["col_header_font"]
    cell_prev.fill = styles["header_fill"]
    cell_prev.alignment = styles["center_align"]
    cell_prev.border = styles["inner_border"]

    # 比较：M~P → "比较分析"
    ws.merge_cells(start_row=row, start_column=13, end_row=row, end_column=16)
    cell_cmp = ws.cell(row=row, column=13, value="比较分析")
    cell_cmp.font = styles["col_header_font"]
    cell_cmp.fill = styles["header_fill"]
    cell_cmp.alignment = styles["center_align"]
    cell_cmp.border = styles["inner_border"]

    # Q: 备注
    cell_q = ws.cell(row=row, column=17, value="备注")
    cell_q.font = styles["col_header_font"]
    cell_q.fill = styles["header_fill"]
    cell_q.alignment = styles["center_align"]
    cell_q.border = styles["inner_border"]

    ws.row_dimensions[row].height = 25
    row += 1

    # ----- 第2行表头（子列标题）-----
    sub_headers = {
        1: "项目名称",
        2: "期末账面数",
        3: "期末账表调整数",
        4: "期末未审数",
        5: "账项调整\n（借方）",
        6: "账项调整\n（贷方）",
        7: "重分类调整\n（借方）",
        8: "重分类调整\n（贷方）",
        9: "期末审定数",
        10: "上期期末未审数",
        11: "上期期末调整数",
        12: "上期期末审定数",
        13: "未审与上期审\n比较-变动额",
        14: "未审与上期审\n比较-变动率",
        15: "审定与上期审\n比较-变动额",
        16: "审定与上期审\n比较-变动率",
        17: "备注",
    }
    for ci, txt in sub_headers.items():
        c = ws.cell(row=row, column=ci, value=txt)
        c.font = styles["col_header_font"]
        c.fill = styles["header_fill"]
        c.alignment = styles["center_align"]
        c.border = styles["inner_border"]
    ws.row_dimensions[row].height = 40
    row += 1

    # ========== 定义分段数据行 ==========
    sections = [
        ("一、主营业务收入", True, False),
        ("  （明细行1）", False, False),
        ("  （明细行2）", False, False),
        ("  主营业务收入小计", True, True),
        ("二、其他业务收入", True, False),
        ("  （明细行1）", False, False),
        ("  其他业务收入小计", True, True),
        ("营业收入合计", True, True),
        ("", False, False),
        ("一、主营业务成本", True, False),
        ("  （明细行1）", False, False),
        ("  （明细行2）", False, False),
        ("  主营业务成本小计", True, True),
        ("二、其他业务成本", True, False),
        ("  （明细行1）", False, False),
        ("  其他业务成本小计", True, True),
        ("营业成本合计", True, True),
    ]

    subtotal_rows = {}
    data_start = row
    for label, is_bold, is_total in sections:
        r = row
        if label:
            ws.cell(row=r, column=1, value=label).font = styles["bold_font"] if is_bold else styles["normal_font"]
            ws.cell(row=r, column=1).alignment = styles["left_align"]
        # 应用公式到金额列（B~P共15列金额列）
        _apply_checking_row_formulas(ws, r, styles, is_total=is_total)
        # 备注列
        ws.cell(row=r, column=17, value="").font = styles["normal_font"]
        ws.cell(row=r, column=17).alignment = styles["left_align"]
        if "小计" in label or "合计" in label:
            subtotal_rows[label] = r
        row += 1

    data_end = row - 1

    # 给全面表区域加外粗内细边框
    apply_outer_border_range(ws, header_row, data_end, 1, MAX_COL, styles)

    # 给小计/合计行设置合计行样式
    for label, r in subtotal_rows.items():
        apply_total_row(ws, r, MAX_COL, styles=styles)

    # === 审计说明 ===
    row = data_end + 1
    row = write_section_header(ws, row, "审计说明：", styles)
    row = write_section_content(ws, row,
        "（审计人员根据审计实施情况填写，包括但不限于：审计程序执行情况、"
        "重大事项说明、调整事项说明等。）", styles)
    row += 1
    row = write_section_header(ws, row, "审计结论：", styles)
    row = write_section_content(ws, row,
        "（审计人员根据审计结果填写，包括但不限于：审定结论、保留意见说明等。）", styles)

    return ws


def _apply_checking_row_formulas(ws, r, styles, is_total=False):
    """审定表数据行公式（17列详细版）：
    B=期末账面数, C=期末账表调整数, D=期末未审数(=B+C)
    E=账项调整(借), F=账项调整(贷), G=重分类调整(借), H=重分类调整(贷)
    I=期末审定数(=D+E-F+G-H)
    J=上期未审数, K=上期调整数, L=上期审定数(=J+K)
    M=未审与上期审变动额(=D-L), N=变动率(=M/|L|)
    O=审定与上期审变动额(=I-L), P=变动率(=O/|L|)
    """
    amount_cols = list(range(2, 17))  # B~P
    for c in amount_cols:
        cell = ws.cell(row=r, column=c)
        cell.number_format = styles["amount_fmt"]
        cell.alignment = styles["right_align"]
        cell.font = styles["total_font"] if is_total else styles["normal_font"]
        cell.border = styles["inner_border"]

    # D=期末未审数 = B(期末账面数) + C(期末账表调整数)
    ws.cell(row=r, column=4).value = f"=B{r}+C{r}"
    # I=期末审定数 = D+E-F+G-H
    ws.cell(row=r, column=9).value = f"=D{r}+E{r}-F{r}+G{r}-H{r}"
    # L=上期期末审定数 = J(上期未审数) + K(上期调整数)
    ws.cell(row=r, column=12).value = f"=J{r}+K{r}"
    # M=未审与上期审变动额 = D - L
    ws.cell(row=r, column=13).value = f"=D{r}-L{r}"
    # N=变动率 = M/|L|
    ws.cell(row=r, column=14).value = f'=IF(L{r}=0,"—",M{r}/ABS(L{r}))'
    ws.cell(row=r, column=14).number_format = styles["pct_fmt"]
    # O=审定与上期审变动额 = I - L
    ws.cell(row=r, column=15).value = f"=I{r}-L{r}"
    # P=变动率 = O/|L|
    ws.cell(row=r, column=16).value = f'=IF(L{r}=0,"—",O{r}/ABS(L{r}))'
    ws.cell(row=r, column=16).number_format = styles["pct_fmt"]

    # A列和Q列
    ws.cell(row=r, column=1).border = styles["inner_border"]
    ws.cell(row=r, column=1).font = styles["total_font"] if is_total else styles["normal_font"]
    ws.cell(row=r, column=17).border = styles["inner_border"]


# ============================================================
# Sheet 3: 明细表
# 列结构（9列）：项目 | 本期数(调整前) | 审计调整金额(借方) | 审计调整金额(贷方)
#          | 本期数(调整后) | 上期数 | 调整前变动比例 | 调整后变动比例 | 索引号
# 行结构：主营业务收入/其他业务收入/营业收入合计
#         主营业务成本/其他业务成本/营业成本合计
# ============================================================

def build_detail_sheet(wb, styles):
    from openpyxl.utils import get_column_letter
    MAX_COL = 9  # A~I
    ws = wb.create_sheet("明细表")
    set_col_widths(ws, {"A": 32, "B": 18, "C": 18, "D": 18, "E": 18,
                        "F": 16, "G": 14, "H": 14, "I": 12})

    row = write_workbook_header(ws, "营业收入/成本明细表", "", "",
                                 "", "", "", "", styles, max_col=MAX_COL)

    # === 审计目标 ===
    row = write_section_header(ws, row, "审计目标：", styles)
    row = write_section_content(ws, row,
        "1. 核实各明细项目的分类是否与科目余额表一致；\n"
        "2. 核实各项目发生额的准确性；\n"
        "3. 分析各项目本期与上期变动的合理性。",
        styles)
    row += 1

    # === 审计过程 ===
    row = write_section_header(ws, row, "审计过程：", styles)

    # ----- 表头（两行结构）-----
    # 第1行表头: 合并 "本期数" 跨 B~E
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)
    cell_period = ws.cell(row=row, column=2, value="本期数")
    cell_period.font = styles["col_header_font"]
    cell_period.fill = styles["header_fill"]
    cell_period.alignment = styles["center_align"]
    cell_period.border = styles["inner_border"]

    # A列：项目
    cell_a = ws.cell(row=row, column=1, value="项目")
    cell_a.font = styles["col_header_font"]
    cell_a.fill = styles["header_fill"]
    cell_a.alignment = styles["center_align"]
    cell_a.border = styles["inner_border"]

    # F~I单独设置
    for ci, txt in zip([6, 7, 8, 9], ["上期数", "调整前变动比例", "调整后变动比例", "索引号"]):
        c = ws.cell(row=row, column=ci, value=txt)
        c.font = styles["col_header_font"]
        c.fill = styles["header_fill"]
        c.alignment = styles["center_align"]
        c.border = styles["inner_border"]

    header_row = row
    row += 1

    # 第2行表头: "调整前" / "审计调整金额(借)" / "审计调整金额(贷)" / "调整后"
    sub_headers = ["调整前", "审计调整金额\n（借方）", "审计调整金额\n（贷方）", "调整后"]
    for ci, txt in zip(range(2, 6), sub_headers):
        c = ws.cell(row=row, column=ci, value=txt)
        c.font = styles["col_header_font"]
        c.fill = styles["header_fill"]
        c.alignment = styles["center_align"]
        c.border = styles["inner_border"]
        ws.row_dimensions[row].height = 30

    # F-I第2行空位保持样式
    for ci in range(6, 10):
        c = ws.cell(row=row, column=ci)
        c.font = styles["col_header_font"]
        c.fill = styles["header_fill"]
        c.border = styles["inner_border"]

    row += 1

    # ========== 定义数据行 ==========
    rev_items = [("一、主营业务收入", False)]
    rev_sub_rows = 3
    rev_other = [("二、其他业务收入", False)]
    rev_other_sub_rows = 2
    cost_main = [("一、主营业务成本", False)]
    cost_sub_rows = 3
    cost_other = [("二、其他业务成本", False)]
    cost_other_sub_rows = 2

    data_start = row

    # 收入段
    for label, _ in rev_items:
        r = row
        ws.cell(row=r, column=1, value=label).font = styles["bold_font"]
        ws.cell(row=r, column=1).alignment = styles["left_align"]
        _apply_detail_row_formulas(ws, r, styles)
        row += 1
    row += rev_sub_rows
    for label, _ in rev_other:
        r = row
        ws.cell(row=r, column=1, value=label).font = styles["bold_font"]
        ws.cell(row=r, column=1).alignment = styles["left_align"]
        _apply_detail_row_formulas(ws, r, styles)
        row += 1
    row += rev_other_sub_rows

    rev_total_row = row
    ws.cell(row=rev_total_row, column=1, value="营业收入合计")
    _apply_detail_row_formulas(ws, rev_total_row, styles)
    row += 2

    # 成本段
    for label, _ in cost_main:
        r = row
        ws.cell(row=r, column=1, value=label).font = styles["bold_font"]
        ws.cell(row=r, column=1).alignment = styles["left_align"]
        _apply_detail_row_formulas(ws, r, styles)
        row += 1
    row += cost_sub_rows
    for label, _ in cost_other:
        r = row
        ws.cell(row=r, column=1, value=label).font = styles["bold_font"]
        ws.cell(row=r, column=1).alignment = styles["left_align"]
        _apply_detail_row_formulas(ws, r, styles)
        row += 1
    row += cost_other_sub_rows

    cost_total_row = row
    ws.cell(row=cost_total_row, column=1, value="营业成本合计")
    _apply_detail_row_formulas(ws, cost_total_row, styles)
    data_end = row
    row += 1

    # 净额合计行
    grand_total_row = row
    ws.cell(row=grand_total_row, column=1, value="营业收入/成本净额合计")
    ws.cell(row=grand_total_row, column=1).font = styles["total_font"]
    ws.cell(row=grand_total_row, column=1).alignment = styles["left_align"]
    for c in [2, 3, 4, 5, 6]:
        cl = get_column_letter(c)
        ws.cell(row=grand_total_row, column=c).value = f"={cl}{rev_total_row}-{cl}{cost_total_row}"
        ws.cell(row=grand_total_row, column=c).number_format = styles["amount_fmt"]
        ws.cell(row=grand_total_row, column=c).alignment = styles["right_align"]
    for c in [7, 8, 9]:
        ws.cell(row=grand_total_row, column=c, value="—")
        ws.cell(row=grand_total_row, column=c).alignment = styles["left_align"]
    apply_total_row(ws, grand_total_row, MAX_COL, styles=styles)

    for tr in [rev_total_row, cost_total_row]:
        apply_total_row(ws, tr, MAX_COL, styles=styles)

    apply_outer_border_range(ws, header_row, grand_total_row, 1, MAX_COL, styles)

    for r in range(data_start, grand_total_row + 1):
        for c in range(1, MAX_COL + 1):
            cell = ws.cell(row=r, column=c)
            if cell.border is None:
                cell.border = styles["inner_border"]

    row = grand_total_row + 1

    # === 审计说明 ===
    row = write_section_header(ws, row, "审计说明：", styles)
    row = write_section_content(ws, row,
        "（审计人员根据审计实施情况填写。）", styles)
    row += 1
    row = write_section_header(ws, row, "审计结论：", styles)
    row = write_section_content(ws, row,
        "（审计人员根据审计结果填写。）", styles)

    return ws


def _apply_detail_row_formulas(ws, r, styles):
    """明细表数据行公式（9列简要版）：
    B=调整前, C=审计调整(借), D=审计调整(贷), E=调整后(=B+C-D)
    F=上期数, G=调整前变动率(=(E-B)/|B|), H=调整后变动率(=(E-F)/|F|), I=索引号
    """
    for c in [2, 3, 4, 5, 6]:
        cell = ws.cell(row=r, column=c)
        cell.number_format = styles["amount_fmt"]
        cell.alignment = styles["right_align"]
        cell.font = styles["normal_font"]
    ws.cell(row=r, column=5).value = f"=B{r}+C{r}-D{r}"
    ws.cell(row=r, column=7).value = f'=IF(B{r}=0,"—",(E{r}-B{r})/ABS(B{r}))'
    ws.cell(row=r, column=7).number_format = styles["pct_fmt"]
    ws.cell(row=r, column=7).alignment = styles["right_align"]
    ws.cell(row=r, column=7).font = styles["normal_font"]
    ws.cell(row=r, column=8).value = f'=IF(F{r}=0,"—",(E{r}-F{r})/ABS(F{r}))'
    ws.cell(row=r, column=8).number_format = styles["pct_fmt"]
    ws.cell(row=r, column=8).alignment = styles["right_align"]
    ws.cell(row=r, column=8).font = styles["normal_font"]
    ws.cell(row=r, column=9, value="").font = styles["normal_font"]
    ws.cell(row=r, column=9).alignment = styles["left_align"]


# ============================================================
# Sheet 4: 月度波动分析
# ============================================================

def build_monthly_analysis_sheet(wb, styles):
    from openpyxl.utils import get_column_letter
    ws = wb.create_sheet("月度波动分析")
    set_col_widths(ws, {"A": 10, "B": 18, "C": 18, "D": 18, "E": 14,
                        "F": 14, "G": 30})

    row = write_workbook_header(ws, "营业收入/成本月度波动分析", "", "",
                                 "", "", "", "", styles)

    row = write_section_header(ws, row, "审计目标：", styles)
    row = write_section_content(ws, row,
        "1. 分析各月营业收入/成本的趋势变化；\n"
        "2. 识别异常波动月份并进行原因分析；\n"
        "3. 对比上年同期数据评估波动合理性。",
        styles)
    row += 1

    row = write_section_header(ws, row, "审计过程：", styles)
    headers = ["月份", "本期金额", "上年同期金额", "变动额", "变动比例",
               "环比变动比例", "异常分析说明"]
    col_count = len(headers)
    apply_header_row(ws, row, headers, styles)
    header_row = row
    row += 1

    months = [f"{i}月" for i in range(1, 13)]
    data_start = row
    for idx, month in enumerate(months):
        r = row
        ws.cell(row=r, column=1, value=month)
        # 金额列 B(2), C(3), D(4)
        for c in [2, 3, 4]:
            ws.cell(row=r, column=c).number_format = styles["amount_fmt"]
            ws.cell(row=r, column=c).alignment = styles["right_align"]
        # D = B - C
        ws.cell(row=r, column=4).value = f"=B{r}-C{r}"
        # E = D / |C|
        ws.cell(row=r, column=5).value = f'=IF(C{r}=0,"—",D{r}/ABS(C{r}))'
        ws.cell(row=r, column=5).number_format = styles["pct_fmt"]
        ws.cell(row=r, column=5).alignment = styles["right_align"]
        # F = 环比
        if idx == 0:
            ws.cell(row=r, column=6, value="—")
        else:
            ws.cell(row=r, column=6).value = f'=IF(B{r-1}=0,"—",(B{r}-B{r-1})/ABS(B{r-1}))'
            ws.cell(row=r, column=6).number_format = styles["pct_fmt"]
        ws.cell(row=r, column=6).alignment = styles["right_align"]

        for c in range(1, col_count + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = styles["normal_font"]
            cell.border = styles["inner_border"]
            if c in (1, 7):
                cell.alignment = styles["left_align"]
        row += 1

    # 合计行
    total_row = row
    ws.cell(row=total_row, column=1, value="合  计")
    for c in [2, 3, 4]:
        cl = get_column_letter(c)
        ws.cell(row=total_row, column=c).value = f"=SUM({cl}{data_start}:{cl}{total_row - 1})"
        ws.cell(row=total_row, column=c).number_format = styles["amount_fmt"]
        ws.cell(row=total_row, column=c).alignment = styles["right_align"]
    for c in [5, 6, 7]:
        ws.cell(row=total_row, column=c, value="—")
        ws.cell(row=total_row, column=c).alignment = styles["left_align"]
    apply_total_row(ws, total_row, col_count, styles=styles)

    apply_outer_border_range(ws, header_row, total_row, 1, col_count, styles)

    row = total_row + 1
    row = write_section_header(ws, row, "审计说明：", styles)
    row = write_section_content(ws, row,
        "（审计人员根据审计实施情况填写，重点关注：季节性波动、重大交易月份、异常偏离原因等。）",
        styles)
    row += 1
    row = write_section_header(ws, row, "审计结论：", styles)
    row = write_section_content(ws, row,
        "（审计人员根据审计结果填写。）", styles)

    return ws


# ============================================================
# Sheet 5: 毛利率分析
# ============================================================

def build_margin_analysis_sheet(wb, styles):
    from openpyxl.utils import get_column_letter
    ws = wb.create_sheet("毛利率分析")
    set_col_widths(ws, {"A": 10, "B": 18, "C": 18, "D": 18, "E": 14,
                        "F": 14, "G": 14, "H": 14, "I": 30})

    row = write_workbook_header(ws, "毛利率分析", "", "",
                                 "", "", "", "", styles)

    row = write_section_header(ws, row, "审计目标：", styles)
    row = write_section_content(ws, row,
        "1. 分析收入与成本的匹配关系；\n"
        "2. 识别毛利率异常波动；\n"
        "3. 对比分项目/产品毛利率合理性。",
        styles)
    row += 1

    # ---- 5a 月度毛利分析 ----
    row = write_section_header(ws, row, "审计过程：", styles)
    sub_title_row = row
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
    ws.cell(row=row, column=1, value="一、月度毛利率分析").font = styles["normal_font"]
    ws.cell(row=row, column=1).alignment = styles["left_align"]
    row += 1

    headers_a = ["月份", "营业收入", "营业成本", "毛利额", "毛利率",
                 "上年毛利率", "毛利率变动", "", ""]
    headers_a = headers_a[:8]  # 取8列
    col_count = 8
    apply_header_row(ws, row, headers_a, styles)
    header_row_a = row
    row += 1

    months = [f"{i}月" for i in range(1, 13)]
    data_start_a = row
    for month in months:
        r = row
        ws.cell(row=r, column=1, value=month)
        for c in [2, 3, 4]:
            ws.cell(row=r, column=c).number_format = styles["amount_fmt"]
            ws.cell(row=r, column=c).alignment = styles["right_align"]
        # D = B - C
        ws.cell(row=r, column=4).value = f"=B{r}-C{r}"
        # E = D / B
        ws.cell(row=r, column=5).value = f'=IF(B{r}=0,"—",D{r}/B{r})'
        ws.cell(row=r, column=5).number_format = styles["pct_fmt"]
        ws.cell(row=r, column=5).alignment = styles["right_align"]
        # G = E - F（毛利率变动百分点）
        ws.cell(row=r, column=7).value = f'=IF(OR(E{r}="—",F{r}="—"),"—",E{r}-F{r})'
        ws.cell(row=r, column=7).number_format = "0.00%"
        ws.cell(row=r, column=7).alignment = styles["right_align"]

        for c in range(1, col_count + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = styles["normal_font"]
            cell.border = styles["inner_border"]
            if c in (1, 8):
                cell.alignment = styles["left_align"]
            elif c in (5, 6, 7):
                pass  # 已设
        row += 1

    total_row_a = row
    ws.cell(row=total_row_a, column=1, value="合  计")
    for c in [2, 3, 4]:
        cl = get_column_letter(c)
        ws.cell(row=total_row_a, column=c).value = f"=SUM({cl}{data_start_a}:{cl}{total_row_a - 1})"
        ws.cell(row=total_row_a, column=c).number_format = styles["amount_fmt"]
        ws.cell(row=total_row_a, column=c).alignment = styles["right_align"]
    ws.cell(row=total_row_a, column=5).value = f'=IF(B{total_row_a}=0,"—",D{total_row_a}/B{total_row_a})'
    ws.cell(row=total_row_a, column=5).number_format = styles["pct_fmt"]
    for c in [6, 7, 8]:
        ws.cell(row=total_row_a, column=c, value="—")
        ws.cell(row=total_row_a, column=c).alignment = styles["left_align"]
    apply_total_row(ws, total_row_a, col_count, styles=styles)
    apply_outer_border_range(ws, header_row_a, total_row_a, 1, col_count, styles)

    row = total_row_a + 2

    # ---- 5b 项目毛利分析 ----
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
    ws.cell(row=row, column=1, value="二、项目/产品毛利率分析").font = styles["normal_font"]
    ws.cell(row=row, column=1).alignment = styles["left_align"]
    row += 1

    headers_b = ["序号", "项目/产品名称", "营业收入", "营业成本", "毛利额",
                 "毛利率", "上年毛利率", "毛利率变动", "异常说明"]
    col_count_b = 9
    apply_header_row(ws, row, headers_b, styles)
    header_row_b = row
    row += 1

    data_start_b = row
    for idx in range(1, 11):
        r = row
        ws.cell(row=r, column=1, value=idx)
        for c in [3, 4, 5]:
            ws.cell(row=r, column=c).number_format = styles["amount_fmt"]
            ws.cell(row=r, column=c).alignment = styles["right_align"]
        ws.cell(row=r, column=5).value = f"=C{r}-D{r}"
        ws.cell(row=r, column=6).value = f'=IF(C{r}=0,"—",E{r}/C{r})'
        ws.cell(row=r, column=6).number_format = styles["pct_fmt"]
        ws.cell(row=r, column=6).alignment = styles["right_align"]
        ws.cell(row=r, column=8).value = f'=IF(OR(F{r}="—",G{r}="—"),"—",F{r}-G{r})'
        ws.cell(row=r, column=8).number_format = "0.00%"
        ws.cell(row=r, column=8).alignment = styles["right_align"]

        for c in range(1, col_count_b + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = styles["normal_font"]
            cell.border = styles["inner_border"]
            if c in (1, 2, 9):
                cell.alignment = styles["left_align"]
        row += 1

    total_row_b = row
    ws.cell(row=total_row_b, column=1, value="")
    ws.cell(row=total_row_b, column=2, value="合  计")
    for c in [3, 4, 5]:
        cl = get_column_letter(c)
        ws.cell(row=total_row_b, column=c).value = f"=SUM({cl}{data_start_b}:{cl}{total_row_b - 1})"
        ws.cell(row=total_row_b, column=c).number_format = styles["amount_fmt"]
        ws.cell(row=total_row_b, column=c).alignment = styles["right_align"]
    ws.cell(row=total_row_b, column=6).value = f'=IF(C{total_row_b}=0,"—",E{total_row_b}/C{total_row_b})'
    ws.cell(row=total_row_b, column=6).number_format = styles["pct_fmt"]
    for c in [7, 8, 9]:
        ws.cell(row=total_row_b, column=c, value="—")
        ws.cell(row=total_row_b, column=c).alignment = styles["left_align"]
    apply_total_row(ws, total_row_b, col_count_b, styles=styles)
    apply_outer_border_range(ws, header_row_b, total_row_b, 1, col_count_b, styles)

    row = total_row_b + 1
    row = write_section_header(ws, row, "审计说明：", styles)
    row = write_section_content(ws, row,
        "（审计人员根据审计实施情况填写，重点关注：毛利率异常波动原因、"
        "成本结构变化、与同行业对比情况等。）", styles)
    row += 1
    row = write_section_header(ws, row, "审计结论：", styles)
    row = write_section_content(ws, row,
        "（审计人员根据审计结果填写。）", styles)

    return ws


# ============================================================
# Sheet 6: 披露表
# ============================================================

def build_disclosure_sheet(wb, styles):
    from openpyxl.utils import get_column_letter
    ws = wb.create_sheet("披露表")
    set_col_widths(ws, {"A": 30, "B": 18, "C": 18, "D": 18, "E": 18,
                        "F": 18, "G": 18, "H": 18, "I": 18})

    row = write_workbook_header(ws, "营业收入及成本披露表", "", "",
                                 "", "", "", "", styles)

    row = write_section_header(ws, row, "审计目标：", styles)
    row = write_section_content(ws, row,
        "按照上市公司标准的审计报告披露模板，完整、准确地披露营业收入及成本相关信息。",
        styles)
    row += 1

    row = write_section_header(ws, row, "审计过程：", styles)

    # --- 营业收入披露 ---
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
    ws.cell(row=row, column=1, value="一、营业收入").font = styles["normal_font"]
    row += 1

    headers_rev = ["项目", "本期金额", "上期金额"]
    col_count = 3
    apply_header_row(ws, row, headers_rev, styles)
    hr1 = row
    row += 1
    ds1 = row

    rev_items = ["主营业务收入", "其他业务收入"]
    for item in rev_items:
        r = row
        ws.cell(row=r, column=1, value=item)
        for c in [2, 3]:
            ws.cell(row=r, column=c).number_format = styles["amount_fmt"]
            ws.cell(row=r, column=c).alignment = styles["right_align"]
        for c in range(1, col_count + 1):
            ws.cell(row=r, column=c).font = styles["normal_font"]
            ws.cell(row=r, column=c).border = styles["inner_border"]
            if c == 1:
                ws.cell(row=r, column=c).alignment = styles["left_align"]
        row += 1

    tr1 = row
    ws.cell(row=tr1, column=1, value="营业收入合计")
    for c in [2, 3]:
        cl = get_column_letter(c)
        ws.cell(row=tr1, column=c).value = f"=SUM({cl}{ds1}:{cl}{tr1 - 1})"
        ws.cell(row=tr1, column=c).number_format = styles["amount_fmt"]
        ws.cell(row=tr1, column=c).alignment = styles["right_align"]
    apply_total_row(ws, tr1, col_count, styles=styles)
    apply_outer_border_range(ws, hr1, tr1, 1, col_count, styles)
    row = tr1 + 2

    # --- 营业成本披露 ---
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
    ws.cell(row=row, column=1, value="二、营业成本").font = styles["normal_font"]
    row += 1

    apply_header_row(ws, row, headers_rev, styles)
    hr2 = row
    row += 1
    ds2 = row

    cost_items = ["主营业务成本", "其他业务成本"]
    for item in cost_items:
        r = row
        ws.cell(row=r, column=1, value=item)
        for c in [2, 3]:
            ws.cell(row=r, column=c).number_format = styles["amount_fmt"]
            ws.cell(row=r, column=c).alignment = styles["right_align"]
        for c in range(1, col_count + 1):
            ws.cell(row=r, column=c).font = styles["normal_font"]
            ws.cell(row=r, column=c).border = styles["inner_border"]
            if c == 1:
                ws.cell(row=r, column=c).alignment = styles["left_align"]
        row += 1

    tr2 = row
    ws.cell(row=tr2, column=1, value="营业成本合计")
    for c in [2, 3]:
        cl = get_column_letter(c)
        ws.cell(row=tr2, column=c).value = f"=SUM({cl}{ds2}:{cl}{tr2 - 1})"
        ws.cell(row=tr2, column=c).number_format = styles["amount_fmt"]
        ws.cell(row=tr2, column=c).alignment = styles["right_align"]
    apply_total_row(ws, tr2, col_count, styles=styles)
    apply_outer_border_range(ws, hr2, tr2, 1, col_count, styles)
    row = tr2 + 2

    # --- 综合毛利率 ---
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
    ws.cell(row=row, column=1, value="三、综合毛利率").font = styles["normal_font"]
    row += 1
    apply_header_row(ws, row, ["指标", "本期", "上期", "变动"], styles)
    hr3 = row
    row += 1
    r = row
    ws.cell(row=r, column=1, value="综合毛利率")
    ws.cell(row=r, column=2).value = f"=IF(B{tr1}=0,0,(B{tr1}-B{tr2})/B{tr1})"
    ws.cell(row=r, column=2).number_format = styles["pct_fmt"]
    ws.cell(row=r, column=2).alignment = styles["right_align"]
    ws.cell(row=r, column=3).value = f"=IF(C{tr1}=0,0,(C{tr1}-C{tr2})/C{tr1})"
    ws.cell(row=r, column=3).number_format = styles["pct_fmt"]
    ws.cell(row=r, column=3).alignment = styles["right_align"]
    ws.cell(row=r, column=4).value = f"=B{r}-C{r}"
    ws.cell(row=r, column=4).number_format = styles["pct_fmt"]
    ws.cell(row=r, column=4).alignment = styles["right_align"]
    for c in range(1, 5):
        ws.cell(row=r, column=c).font = styles["normal_font"]
        ws.cell(row=r, column=c).border = styles["inner_border"]
        if c == 1:
            ws.cell(row=r, column=c).alignment = styles["left_align"]
    row += 2

    row = write_section_header(ws, row, "审计说明：", styles)
    row = write_section_content(ws, row,
        "（审计人员根据审计实施情况填写，关注披露数据的完整性、准确性及与审定表的一致性。）",
        styles)
    row += 1
    row = write_section_header(ws, row, "审计结论：", styles)
    row = write_section_content(ws, row,
        "（审计人员根据审计结果填写。）", styles)

    return ws


# ============================================================
# Sheet 6: 同业毛利率对比
# ============================================================

def build_peer_margin_sheet(wb, styles):
    """构建 Sheet 6：同业毛利率对比
    包含 6a 毛利率汇总表 和 6b 可比公司明细
    """
    from openpyxl.utils import get_column_letter
    ws = wb.create_sheet("同业毛利率对比")
    set_col_widths(ws, {"A": 24, "B": 18, "C": 18, "D": 14, "E": 14,
                        "F": 14, "G": 14, "H": 14, "I": 16, "J": 24})

    row = write_workbook_header(ws, "同业毛利率对比分析", "", "",
                                 "", "", "", "", styles)

    row = write_section_header(ws, row, "审计目标：", styles)
    row = write_section_content(ws, row,
        "1. 将被审计单位各业务/产品毛利率与同行业可比公司进行对比；\n"
        "2. 识别显著偏离行业水平的业务线或产品；\n"
        "3. 评估毛利率变动趋势的合理性，关注行业整体趋势是否一致。",
        styles)
    row += 1

    # ---- 6a 毛利率汇总表 ----
    row = write_section_header(ws, row, "审计过程：", styles)
    sub_title_row = row
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=10)
    ws.cell(row=row, column=1, value="一、毛利率汇总表（被审计单位 vs 行业平均）").font = styles["normal_font"]
    ws.cell(row=row, column=1).alignment = styles["left_align"]
    row += 1

    headers_a = ["业务线/产品名称", "本期营业收入", "本期营业成本", "本期毛利率",
                 "上期毛利率", "毛利率变动", "行业平均毛利率", "与行业差异",
                 "趋势评价", "审计说明"]
    col_count_a = 10
    apply_header_row(ws, row, headers_a, styles)
    header_row_a = row
    row += 1

    # 预留 8 行数据（可根据实际数据量扩展）
    data_start_a = row
    for idx in range(1, 9):
        r = row
        # B、C 列金额格式
        for c in [2, 3]:
            ws.cell(row=r, column=c).number_format = styles["amount_fmt"]
            ws.cell(row=r, column=c).alignment = styles["right_align"]
        # D = (B-C)/B
        ws.cell(row=r, column=4).value = f'=IF(B{r}=0,0,(B{r}-C{r})/B{r})'
        ws.cell(row=r, column=4).number_format = styles["pct_fmt"]
        ws.cell(row=r, column=4).alignment = styles["right_align"]
        # F = D - E
        ws.cell(row=r, column=6).value = f'=IF(OR(D{r}="—",E{r}="—"),"—",D{r}-E{r})'
        ws.cell(row=r, column=6).number_format = "0.00%"
        ws.cell(row=r, column=6).alignment = styles["right_align"]
        # H = D - G
        ws.cell(row=r, column=8).value = f'=IF(OR(D{r}="—",G{r}="—"),"—",D{r}-G{r})'
        ws.cell(row=r, column=8).number_format = "0.00%"
        ws.cell(row=r, column=8).alignment = styles["right_align"]

        for c in range(1, col_count_a + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = styles["normal_font"]
            cell.border = styles["inner_border"]
            if c in (1, 9, 10):
                cell.alignment = styles["left_align"]
        row += 1

    total_row_a = row
    ws.cell(row=total_row_a, column=1, value="合  计")
    for c in [2, 3]:
        cl = get_column_letter(c)
        ws.cell(row=total_row_a, column=c).value = f"=SUM({cl}{data_start_a}:{cl}{total_row_a - 1})"
        ws.cell(row=total_row_a, column=c).number_format = styles["amount_fmt"]
        ws.cell(row=total_row_a, column=c).alignment = styles["right_align"]
    ws.cell(row=total_row_a, column=4).value = f'=IF(B{total_row_a}=0,0,(B{total_row_a}-C{total_row_a})/B{total_row_a})'
    ws.cell(row=total_row_a, column=4).number_format = styles["pct_fmt"]
    for c in [5, 6, 7, 8, 9, 10]:
        ws.cell(row=total_row_a, column=c, value="—")
        ws.cell(row=total_row_a, column=c).alignment = styles["left_align"]
    apply_total_row(ws, total_row_a, col_count_a, styles=styles)
    apply_outer_border_range(ws, header_row_a, total_row_a, 1, col_count_a, styles)

    row = total_row_a + 2

    # ---- 6b 可比公司明细 ----
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=10)
    ws.cell(row=row, column=1, value="二、可比公司毛利率明细").font = styles["normal_font"]
    ws.cell(row=row, column=1).alignment = styles["left_align"]
    row += 1

    headers_b = ["公司名称", "期间", "业务板块/产品", "营业收入", "营业成本",
                 "毛利率", "", "", "", ""]
    headers_b = headers_b[:6]
    col_count_b = 6
    apply_header_row(ws, row, headers_b, styles)
    header_row_b = row
    row += 1

    data_start_b = row
    for idx in range(1, 11):  # 预留 10 行
        r = row
        # D、E 列金额
        for c in [4, 5]:
            ws.cell(row=r, column=c).number_format = styles["amount_fmt"]
            ws.cell(row=r, column=c).alignment = styles["right_align"]
        # F = (D-E)/D
        ws.cell(row=r, column=6).value = f'=IF(D{r}=0,0,(D{r}-E{r})/D{r})'
        ws.cell(row=r, column=6).number_format = styles["pct_fmt"]
        ws.cell(row=r, column=6).alignment = styles["right_align"]

        for c in range(1, col_count_b + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = styles["normal_font"]
            cell.border = styles["inner_border"]
            if c in (1, 2, 3):
                cell.alignment = styles["left_align"]
        row += 1

    apply_outer_border_range(ws, header_row_b, row - 1, 1, col_count_b, styles)

    row = row + 1
    row = write_section_header(ws, row, "审计说明：", styles)
    row = write_section_content(ws, row,
        "（审计人员根据审计实施情况填写，重点关注：显著偏离行业水平的业务线、"
        "趋势一致性、可比公司数据来源及局限性等。）", styles)
    row += 1
    row = write_section_header(ws, row, "审计结论：", styles)
    row = write_section_content(ws, row,
        "（审计人员根据审计结果填写。）", styles)

    return ws


# ============================================================
# Sheet 7: 客户变动分析
# ============================================================

def build_customer_change_sheet(wb, styles):
    """构建 Sheet 7：客户变动分析
    包含 7a 客户变动汇总、7b 客户变动明细表、7c 重大变动注释
    """
    from openpyxl.utils import get_column_letter
    ws = wb.create_sheet("客户变动分析")
    set_col_widths(ws, {"A": 10, "B": 24, "C": 18, "D": 18, "E": 18,
                        "F": 14, "G": 10, "H": 14, "I": 24})

    row = write_workbook_header(ws, "营业收入客户变动分析底稿", "", "",
                                 "", "", "", "", styles)

    row = write_section_header(ws, row, "审计目标：", styles)
    row = write_section_content(ws, row,
        "1. 分析本期营业收入在客户层面的变动情况；\n"
        "2. 识别新增、流失及连续客户的收入贡献；\n"
        "3. 标注重大变动的客户，为后续核查提供线索。",
        styles)
    row += 1

    # ---- 7a 客户变动汇总 ----
    row = write_section_header(ws, row, "审计过程：", styles)
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
    ws.cell(row=row, column=1, value="一、客户变动汇总").font = styles["normal_font"]
    ws.cell(row=row, column=1).alignment = styles["left_align"]
    row += 1

    headers_a = ["客户类型", "客户户数", "本期收入", "上期收入", "收入变动额",
                 "收入占比", "", "", ""]
    headers_a = headers_a[:6]
    col_count_a = 6
    apply_header_row(ws, row, headers_a, styles)
    header_row_a = row
    row += 1

    categories = ["新增客户", "流失客户", "连续客户"]
    data_start_a = row
    for cat in categories:
        r = row
        ws.cell(row=r, column=1, value=cat)
        # B 列整型
        ws.cell(row=r, column=2).number_format = '#,##0'
        for c in [3, 4, 5]:
            ws.cell(row=r, column=c).number_format = styles["amount_fmt"]
            ws.cell(row=r, column=c).alignment = styles["right_align"]
        # E = C - D
        ws.cell(row=r, column=5).value = f"=C{r}-D{r}"
        # F = C / 合计C（公式，填写时替换具体行号）
        ws.cell(row=r, column=6).value = f'=IF(ABS(C{row+3})=0,"—",C{r}/ABS(C{row+3}))'
        ws.cell(row=r, column=6).number_format = styles["pct_fmt"]
        ws.cell(row=r, column=6).alignment = styles["right_align"]

        for c in range(1, col_count_a + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = styles["normal_font"]
            cell.border = styles["inner_border"]
            if c == 1:
                cell.alignment = styles["left_align"]
        row += 1

    total_row_a = row
    ws.cell(row=total_row_a, column=1, value="合  计")
    for c in [2, 3, 4, 5]:
        cl = get_column_letter(c)
        ws.cell(row=total_row_a, column=c).value = f"=SUM({cl}{data_start_a}:{cl}{total_row_a - 1})"
        ws.cell(row=total_row_a, column=c).number_format = styles["amount_fmt"] if c != 2 else '#,##0'
        ws.cell(row=total_row_a, column=c).alignment = styles["right_align"]
    for c in [6]:
        ws.cell(row=total_row_a, column=c, value="100.00%")
        ws.cell(row=total_row_a, column=c).alignment = styles["right_align"]
    apply_total_row(ws, total_row_a, col_count_a, styles=styles)
    apply_outer_border_range(ws, header_row_a, total_row_a, 1, col_count_a, styles)

    row = total_row_a + 2

    # ---- 7b 客户变动明细表 ----
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
    ws.cell(row=row, column=1, value="二、客户变动明细表").font = styles["normal_font"]
    ws.cell(row=row, column=1).alignment = styles["left_align"]
    row += 1

    headers_b = ["序号", "客户名称", "本期收入", "上期收入", "变动额",
                 "变动率", "类型", "重大标注", "审计说明"]
    col_count_b = 9
    apply_header_row(ws, row, headers_b, styles)
    header_row_b = row
    row += 1

    # 预留 15 行数据
    data_start_b = row
    for idx in range(1, 16):
        r = row
        ws.cell(row=r, column=1, value=idx)
        for c in [3, 4, 5]:
            ws.cell(row=r, column=c).number_format = styles["amount_fmt"]
            ws.cell(row=r, column=c).alignment = styles["right_align"]
        # E = C - D
        ws.cell(row=r, column=5).value = f"=C{r}-D{r}"
        # F = IF(D=0,"—",E/|D|)
        ws.cell(row=r, column=6).value = f'=IF(D{r}=0,"—",E{r}/ABS(D{r}))'
        ws.cell(row=r, column=6).number_format = styles["pct_fmt"]
        ws.cell(row=r, column=6).alignment = styles["right_align"]

        for c in range(1, col_count_b + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = styles["normal_font"]
            cell.border = styles["inner_border"]
            if c in (2, 8, 9):
                cell.alignment = styles["left_align"]
        row += 1

    total_row_b = row
    ws.cell(row=total_row_b, column=1, value="")
    ws.cell(row=total_row_b, column=2, value="合  计")
    for c in [3, 4, 5]:
        cl = get_column_letter(c)
        ws.cell(row=total_row_b, column=c).value = f"=SUM({cl}{data_start_b}:{cl}{total_row_b - 1})"
        ws.cell(row=total_row_b, column=c).number_format = styles["amount_fmt"]
        ws.cell(row=total_row_b, column=c).alignment = styles["right_align"]
    for c in [6, 7, 8, 9]:
        ws.cell(row=total_row_b, column=c, value="—")
        ws.cell(row=total_row_b, column=c).alignment = styles["left_align"]
    apply_total_row(ws, total_row_b, col_count_b, styles=styles)
    apply_outer_border_range(ws, header_row_b, total_row_b, 1, col_count_b, styles)

    row = total_row_b + 2

    # ---- 7c 重大变动客户注释 ----
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
    ws.cell(row=row, column=1, value="三、重大变动客户注释（★需核查）").font = styles["normal_font"]
    ws.cell(row=row, column=1).alignment = styles["left_align"]
    row += 1

    headers_c = ["序号", "客户名称", "本期收入", "上期收入", "变动额",
                 "变动率", "变动类型", "核查结论", "审计人员说明"]
    col_count_c = 9
    apply_header_row(ws, row, headers_c, styles)
    header_row_c = row
    row += 1

    for idx in range(1, 6):  # 预留 5 行注释区
        r = row
        ws.cell(row=r, column=1, value=idx)
        for c in range(1, col_count_c + 1):
            cell = ws.cell(row=r, column=c)
            cell.font = styles["normal_font"]
            cell.border = styles["inner_border"]
            if c == 1:
                cell.alignment = styles["center_align"]
            elif c in (2, 7, 8, 9):
                cell.alignment = styles["left_align"]
            else:
                cell.alignment = styles["right_align"]
            if c in (3, 4, 5):
                cell.number_format = styles["amount_fmt"]
            if c == 6:
                cell.number_format = styles["pct_fmt"]
        row += 1

    apply_outer_border_range(ws, header_row_c, row - 1, 1, col_count_c, styles)

    row = row + 1
    row = write_section_header(ws, row, "审计说明：", styles)
    row = write_section_content(ws, row,
        "（审计人员根据审计实施情况填写，重点关注：新增/流失大客户对收入的影响、"
        "重大变动客户的背景核查结果等。）", styles)
    row += 1
    row = write_section_header(ws, row, "审计结论：", styles)
    row = write_section_content(ws, row,
        "（审计人员根据审计结果填写。）", styles)

    return ws


# ============================================================
# 主入口
# ============================================================

def main():
    from openpyxl import Workbook

    parser = argparse.ArgumentParser(description="营业收入及成本审计底稿生成工具")
    parser.add_argument("-o", "--output", default="./营业收入及成本审计底稿.xlsx",
                        help="输出文件路径 (默认: ./营业收入及成本审计底稿.xlsx)")
    parser.add_argument("--entity", default="（被审计单位名称）",
                        help="被审计单位全称")
    parser.add_argument("--period", default="（审计期间）",
                        help="审计期间，如 2025年度")
    parser.add_argument("--preparer", default="",
                        help="编制人姓名")
    parser.add_argument("--prep-date", default="",
                        help="编制日期")
    parser.add_argument("--reviewer", default="",
                        help="复核人姓名")
    parser.add_argument("--rev-date", default="",
                        help="复核日期")
    args = parser.parse_args()

    styles = _build_styles()
    wb = Workbook()

    # 按顺序构建各 Sheet
    build_cover_sheet(wb, styles)
    build_checking_sheet(wb, styles)
    build_detail_sheet(wb, styles)
    build_monthly_analysis_sheet(wb, styles)
    build_margin_analysis_sheet(wb, styles)
    build_peer_margin_sheet(wb, styles)
    build_customer_change_sheet(wb, styles)
    build_disclosure_sheet(wb, styles)

    # 如果传入了单位/期间等信息，回填到各 Sheet
    for ws in wb.worksheets:
        for row_cells in ws.iter_rows(min_row=1, max_row=3, max_col=9):
            for cell in row_cells:
                if cell.value and isinstance(cell.value, str):
                    if "（被审计单位名称）" in cell.value:
                        cell.value = cell.value.replace("（被审计单位名称）", args.entity)
                    if "（审计期间）" in cell.value:
                        cell.value = cell.value.replace("（审计期间）", args.period)

    output_path = Path(args.output)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(output_path))
    print(f"底稿已生成: {output_path.resolve()}")


if __name__ == "__main__":
    main()
