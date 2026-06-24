#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
客户变动分析脚本 - 审计营业收入客户变动工作底稿生成器
参照审计底稿格式规范，生成符合审计准则的工作底稿。

格式规范（参照审计底稿格式.xlsx）：
- 第一行：表头（底稿名称），宋体加粗14号黑色，居中，合并A1:I1
- 第二行：被审计单位（A2），审计期间（F2）
- 第三行：编制人（A3），编制日期（C3），复核人（F3），复核日期（H3）
- 第四行：空行
- 后续顺序：审计目标、审计过程、审计说明、审计结论
- 表格列头：宋体加粗11号白色，暗板岩蓝深色50%填充
- 合计行：宋体加粗11号黑色，白色深色25%填充
- 金额：千分位、保留2位小数、负数红字
- 边框：内框细线，外框粗线
- 冻结：表头和第一列

使用方法:
  python customer_change_analysis.py \
    --input 营业收入明细表.xlsx \
    --current_period "2026年1-6月" \
    --prior_period "2025年1-6月" \
    [--entity "XX有限公司"] \
    [--preparer "张三"] \
    [--reviewer "李四"] \
    [--period_col "期间"] \
    [--customer_col "客户名称"] \
    [--amount_col "收入金额"] \
    [--threshold_abs 100000] \
    [--threshold_pct 0.20] \
    [--output_dir ./] \
    [--log_file ./audit_log.txt]
"""

import argparse
import sys
import os
import logging
import datetime
import time
import traceback
import math

# ---------------------------------------------------------------------------
# 依赖检测
# ---------------------------------------------------------------------------
try:
    import pandas as pd
except ImportError:
    print("ERROR: pandas未安装。请运行: pip install pandas openpyxl numpy")
    sys.exit(1)

try:
    import numpy as np
    _HAS_NUMPY = True
except ImportError:
    _HAS_NUMPY = False

try:
    import openpyxl
    from openpyxl.styles import (
        Font, PatternFill, Alignment, Border, Side, GradientFill
    )
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.page import PageMargins
    from openpyxl.styles.numbers import FORMAT_NUMBER_COMMA_SEPARATED1
except ImportError:
    print("ERROR: openpyxl未安装。请运行: pip install openpyxl")
    sys.exit(1)

# ---------------------------------------------------------------------------
# 颜色常量（参照审计底稿格式规范）
# ---------------------------------------------------------------------------
# 审计底稿规范颜色
COL_HEADER_FILL    = "4472C4"   # 暗板岩蓝 深色50%（近似 SlateBlue dark 50%）
COL_TOTAL_FILL     = "BFBFBF"   # 白色 深色25% -> 浅灰（25%灰）
COL_HEADER_FONT    = "FFFFFF"   # 白色字体（列头）
COL_BLACK          = "000000"   # 黑色
COL_RED            = "FF0000"   # 红色（负数）
COL_RED_DARK       = "C00000"   # 深红（重大标注字体）
COL_NEW_BG         = "E2EFDA"   # 浅绿（新增客户行辅助色）
COL_LOST_BG        = "FCE4D6"   # 浅橙（流失客户行辅助色）
COL_FLAG_BG        = "FFEB9C"   # 黄色（重大变动）
COL_SECTION_FONT   = "FF0000"   # 红色加粗（审计目标/过程/说明/结论标签）
COL_TITLE_FILL     = "FFFFFF"   # 底稿标题行无填充

# 数字格式
FMT_AMOUNT     = '#,##0.00;[Red]-#,##0.00'    # 金额：千分位2位小数，负数红字
FMT_AMOUNT_POS = '#,##0.00'                    # 正金额（用于占比列等不需要负数红字处）
FMT_PCT        = '0.00%'                       # 百分比
FMT_INT        = '#,##0'                       # 整数千分位
FMT_GENERAL    = 'General'

# ---------------------------------------------------------------------------
# 样式辅助
# ---------------------------------------------------------------------------

def _font(name="宋体", bold=False, size=11, color=COL_BLACK, italic=False):
    return Font(name=name, bold=bold, size=size, color=color, italic=italic)

def _fill(color):
    if color is None or color == "NONE":
        return PatternFill(fill_type=None)
    return PatternFill("solid", fgColor=color)

def _align(h="left", v="center", wrap=False, indent=0):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap, indent=indent)

def _thin():
    s = Side(style="thin", color="000000")
    return Border(left=s, right=s, top=s, bottom=s)

def _thick_outer(cell, ws_cell=None):
    """外框粗线、内框细线 - 用于整个表格区块后处理。此处返回粗线边框用于单元格。"""
    thick = Side(style="medium", color="000000")
    thin  = Side(style="thin",   color="000000")
    return Border(left=thick, right=thick, top=thick, bottom=thick)

def _border_for_table_region(ws, row_start, row_end, col_start, col_end):
    """为矩形区域应用边框：内框细线，外框粗线。"""
    thick = Side(style="medium", color="000000")
    thin  = Side(style="thin",   color="000000")

    for r in range(row_start, row_end + 1):
        for c in range(col_start, col_end + 1):
            left   = thick if c == col_start else thin
            right  = thick if c == col_end   else thin
            top    = thick if r == row_start  else thin
            bottom = thick if r == row_end    else thin
            ws.cell(row=r, column=c).border = Border(
                left=left, right=right, top=top, bottom=bottom
            )


def _set(ws, row, col, value,
         font=None, fill=None, align=None, border=None, number_format=None):
    cell = ws.cell(row=row, column=col, value=value)
    if font:          cell.font   = font
    if fill:          cell.fill   = fill
    if align:         cell.alignment = align
    if border:        cell.border = border
    if number_format: cell.number_format = number_format
    return cell


def _merge(ws, row, col_s, col_e, value,
           font=None, fill=None, align=None, border=None):
    ws.merge_cells(start_row=row, start_column=col_s,
                   end_row=row, end_column=col_e)
    cell = ws.cell(row=row, column=col_s, value=value)
    if font:  cell.font  = font
    if fill:  cell.fill  = fill
    if align: cell.alignment = align
    if border: cell.border = border
    return cell


# ---------------------------------------------------------------------------
# 工具函数
# ---------------------------------------------------------------------------

def setup_logging(log_path=None):
    handlers = [logging.StreamHandler(sys.stdout)]
    # Fix GBK console encoding on Windows
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass
    if log_path:
        handlers.append(logging.FileHandler(log_path, encoding="utf-8"))
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
        handlers=handlers
    )
    return logging.getLogger(__name__)


def load_data(input_file, period_col, customer_col, amount_col, logger):
    """读取营业收入明细表，支持 Excel / CSV，客户数量>1000时分块读取并记录日志。"""
    ext = os.path.splitext(input_file)[1].lower()
    logger.info(f"读取数据文件: {input_file}")
    start = time.time()

    if ext in (".xlsx", ".xls", ".xlsm"):
        try:
            wb_tmp = openpyxl.load_workbook(input_file, read_only=True, data_only=True)
            ws_tmp = wb_tmp.active
            total_rows = ws_tmp.max_row or 0
            wb_tmp.close()
        except Exception:
            total_rows = 0

        if total_rows > 1001:
            logger.info(f"数据量较大（估计约 {total_rows} 行），采用分块读取（chunk_size=5000）")
            chunks = pd.read_excel(input_file, chunksize=5000)
            df = pd.concat(chunks, ignore_index=True)
        else:
            df = pd.read_excel(input_file)
    elif ext == ".csv":
        with open(input_file, encoding="utf-8-sig", errors="replace") as f:
            line_count = sum(1 for _ in f)
        if line_count > 1001:
            logger.info(f"CSV 数据量较大（约 {line_count} 行），采用分块读取（chunk_size=5000）")
            chunks = pd.read_csv(input_file, encoding="utf-8-sig", chunksize=5000)
            df = pd.concat(chunks, ignore_index=True)
        else:
            df = pd.read_csv(input_file, encoding="utf-8-sig")
    else:
        raise ValueError(f"不支持的文件格式: {ext}，仅支持 .xlsx/.xls/.csv")

    elapsed = time.time() - start
    logger.info(f"数据读取完成，耗时 {elapsed:.2f}s，共 {len(df)} 行")

    missing = [c for c in [period_col, customer_col, amount_col] if c not in df.columns]
    if missing:
        raise ValueError(f"缺少必要字段: {missing}。现有字段: {list(df.columns)}")

    df[amount_col] = pd.to_numeric(df[amount_col], errors="coerce").fillna(0)
    return df


def classify_customers(df, period_col, customer_col, amount_col,
                        current_period, prior_period):
    df_cur = df[df[period_col] == current_period].copy()
    df_pri = df[df[period_col] == prior_period].copy()

    if df_cur.empty:
        raise ValueError(f"未找到本期数据（期间={current_period}）")
    if df_pri.empty:
        raise ValueError(f"未找到上期数据（期间={prior_period}）")

    cur_summary = (df_cur.groupby(customer_col)[amount_col]
                   .sum().reset_index()
                   .rename(columns={amount_col: "本期收入"}))
    pri_summary = (df_pri.groupby(customer_col)[amount_col]
                   .sum().reset_index()
                   .rename(columns={amount_col: "上期收入"}))

    cur_set = set(cur_summary[customer_col])
    pri_set = set(pri_summary[customer_col])
    new_cust  = cur_set - pri_set
    lost_cust = pri_set - cur_set
    cont_cust = cur_set & pri_set

    return cur_summary, pri_summary, new_cust, lost_cust, cont_cust


def build_detail(cur_summary, pri_summary,
                 new_cust, lost_cust, cont_cust,
                 customer_col, threshold_abs, threshold_pct):
    rows = []

    for _, row in cur_summary[cur_summary[customer_col].isin(cont_cust)].iterrows():
        cname   = row[customer_col]
        cur_rev = float(row["本期收入"])
        pri_rev = float(pri_summary.loc[
            pri_summary[customer_col] == cname, "上期收入"].values[0])
        chg_abs = cur_rev - pri_rev
        chg_pct = chg_abs / pri_rev if pri_rev != 0 else (1.0 if cur_rev > 0 else 0.0)
        is_major = (abs(chg_abs) >= threshold_abs or abs(chg_pct) >= threshold_pct)
        rows.append({"客户名称": cname, "上期收入": pri_rev, "本期收入": cur_rev,
                     "变动额": chg_abs, "变动率": chg_pct,
                     "变动类型": "连续客户", "是否重大": "★需核查" if is_major else ""})

    for _, row in cur_summary[cur_summary[customer_col].isin(new_cust)].iterrows():
        cname   = row[customer_col]
        cur_rev = float(row["本期收入"])
        is_major = (cur_rev >= threshold_abs)
        rows.append({"客户名称": cname, "上期收入": 0.0, "本期收入": cur_rev,
                     "变动额": cur_rev, "变动率": None,
                     "变动类型": "新增客户", "是否重大": "★需核查" if is_major else ""})

    for _, row in pri_summary[pri_summary[customer_col].isin(lost_cust)].iterrows():
        cname   = row[customer_col]
        pri_rev = float(row["上期收入"])
        is_major = (pri_rev >= threshold_abs)
        rows.append({"客户名称": cname, "上期收入": pri_rev, "本期收入": 0.0,
                     "变动额": -pri_rev, "变动率": -1.0,
                     "变动类型": "流失客户", "是否重大": "★需核查" if is_major else ""})

    df_det = pd.DataFrame(rows, columns=[
        "客户名称", "上期收入", "本期收入", "变动额", "变动率", "变动类型", "是否重大"])
    type_order = {"连续客户": 0, "新增客户": 1, "流失客户": 2}
    df_det["_ord"] = df_det["变动类型"].map(type_order)
    df_det["_abs"] = df_det["变动额"].abs()
    df_det = df_det.sort_values(["_ord", "_abs"], ascending=[True, False]).drop(
        columns=["_ord", "_abs"]).reset_index(drop=True)
    return df_det


def build_summary(detail_df, cur_total, pri_total):
    rows = []
    for vtype in ["连续客户", "新增客户", "流失客户"]:
        sub     = detail_df[detail_df["变动类型"] == vtype]
        cnt     = len(sub)
        cur_rev = float(sub["本期收入"].sum())
        pri_rev = float(sub["上期收入"].sum())
        rows.append({"变动类型": vtype, "客户户数": cnt,
                     "上期收入合计": pri_rev,
                     "上期收入占比": pri_rev / pri_total if pri_total else 0,
                     "本期收入合计": cur_rev,
                     "本期收入占比": cur_rev / cur_total if cur_total else 0})
    rows.append({"变动类型": "合计",
                 "客户户数": sum(r["客户户数"] for r in rows),
                 "上期收入合计": float(pri_total),
                 "上期收入占比": 1.0 if pri_total else 0.0,
                 "本期收入合计": float(cur_total),
                 "本期收入占比": 1.0 if cur_total else 0.0})
    return pd.DataFrame(rows)


# ---------------------------------------------------------------------------
# Excel 工作底稿写入
# ---------------------------------------------------------------------------

def write_workpaper(output_path, detail_df, summary_df,
                    current_period, prior_period,
                    threshold_abs, threshold_pct,
                    entity_name, preparer, reviewer, logger):

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "客户变动分析"

    today_str = datetime.date.today().strftime("%Y年%m月%d日")
    now_str   = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    # 底稿使用的主要列数（A-I = 9列，审计底稿规范合并A1:I1）
    NCOLS = 9

    cur_row = 1   # 当前写入行（全程递增）

    # =======================================================================
    # 第一行：底稿标题（合并A1:I1，宋体加粗14号黑色，居中）
    # =======================================================================
    _merge(ws, cur_row, 1, NCOLS,
           "营业收入客户变动分析底稿",
           font=_font(bold=True, size=14),
           fill=_fill(None),
           align=_align("center", "center", wrap=True))
    ws.row_dimensions[cur_row].height = 28
    cur_row += 1

    # =======================================================================
    # 第二行：被审计单位（A2），审计期间（F2）
    # =======================================================================
    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=5)
    _set(ws, cur_row, 1, f"被审计单位（全称）：{entity_name}",
         font=_font(bold=False, size=11), align=_align("left", "center"))
    ws.merge_cells(start_row=cur_row, start_column=6, end_row=cur_row, end_column=NCOLS)
    _set(ws, cur_row, 6, f"审计期间：{current_period}",
         font=_font(bold=False, size=11), align=_align("left", "center"))
    ws.row_dimensions[cur_row].height = 18
    cur_row += 1

    # =======================================================================
    # 第三行：编制人（A3），编制日期（C3），复核人（F3），复核日期（H3）
    # =======================================================================
    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=2)
    _set(ws, cur_row, 1, f"编制人：{preparer}",
         font=_font(size=11), align=_align("left", "center"))
    ws.merge_cells(start_row=cur_row, start_column=3, end_row=cur_row, end_column=5)
    _set(ws, cur_row, 3, f"编制日期：{today_str}",
         font=_font(size=11), align=_align("left", "center"))
    ws.merge_cells(start_row=cur_row, start_column=6, end_row=cur_row, end_column=7)
    _set(ws, cur_row, 6, f"复核人：{reviewer}",
         font=_font(size=11), align=_align("left", "center"))
    ws.merge_cells(start_row=cur_row, start_column=8, end_row=cur_row, end_column=NCOLS)
    _set(ws, cur_row, 8, "复核日期：",
         font=_font(size=11), align=_align("left", "center"))
    ws.row_dimensions[cur_row].height = 18
    cur_row += 1

    # =======================================================================
    # 第四行：空行
    # =======================================================================
    ws.row_dimensions[cur_row].height = 8
    cur_row += 1

    # =======================================================================
    # 审计目标（红色加粗倾斜11号）
    # =======================================================================
    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=NCOLS)
    _set(ws, cur_row, 1, "审计目标：",
         font=_font(bold=True, size=12, color=COL_SECTION_FONT, italic=True),
         align=_align("left", "center"))
    ws.row_dimensions[cur_row].height = 18
    cur_row += 1

    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=NCOLS)
    _set(ws, cur_row, 1,
         "确认营业收入的真实性、完整性和准确性；分析客户变动情况，识别异常收入变动，"
         "关注新增/流失客户的业务实质及连续客户收入重大波动的合理性。",
         font=_font(size=11), align=_align("left", "center", wrap=True))
    ws.row_dimensions[cur_row].height = 36
    cur_row += 1

    # =======================================================================
    # 审计过程标签
    # =======================================================================
    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=NCOLS)
    _set(ws, cur_row, 1, "审计过程：",
         font=_font(bold=True, size=12, color=COL_SECTION_FONT, italic=True),
         align=_align("left", "center"))
    ws.row_dimensions[cur_row].height = 18
    cur_row += 1

    # =======================================================================
    # 一、客户变动汇总（审计过程内）
    # =======================================================================
    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=NCOLS)
    _set(ws, cur_row, 1, "一、客户变动汇总",
         font=_font(bold=True, size=11), align=_align("left", "center"))
    ws.row_dimensions[cur_row].height = 18
    cur_row += 1

    # --- 汇总表 ---
    SUM_COLS = 6   # 汇总表列数（A-F）
    sum_headers = [
        "变动类型", "客户户数",
        f"上期收入合计（{prior_period}）",
        "上期收入占比",
        f"本期收入合计（{current_period}）",
        "本期收入占比"
    ]
    sum_header_row = cur_row
    for ci, hdr in enumerate(sum_headers, start=1):
        _set(ws, cur_row, ci, hdr,
             font=_font(bold=True, size=11, color=COL_HEADER_FONT),
             fill=_fill(COL_HEADER_FILL),
             align=_align("center", "center", wrap=True),
             border=_thin())
    ws.row_dimensions[cur_row].height = 32
    cur_row += 1

    sum_data_start = cur_row  # 汇总表第一行数据（连续客户）
    sum_total_row = sum_data_start + 3  # 合计行（3类+合计=第4行）
    for _, row in summary_df.iterrows():
        is_total = (row["变动类型"] == "合计")
        if is_total:
            rf = _fill(COL_TOTAL_FILL)
            ft = _font(bold=True, size=11)
        else:
            rf = _fill(None)
            ft = _font(size=11)

        _set(ws, cur_row, 1, row["变动类型"],  font=ft, fill=rf,
             align=_align("center"), border=_thin())

        if is_total:
            # 合计行：户数/收入使用 SUM 公式
            _set(ws, cur_row, 2,
                 f"=SUM(B{sum_data_start}:B{sum_data_start+2})",
                 font=ft, fill=rf, align=_align("center"), border=_thin(),
                 number_format=FMT_INT)
            _set(ws, cur_row, 3,
                 f"=SUM(C{sum_data_start}:C{sum_data_start+2})",
                 font=ft, fill=rf, align=_align("right"), border=_thin(),
                 number_format=FMT_AMOUNT)
            _set(ws, cur_row, 4, 1,  # 合计占比 = 100%
                 font=ft, fill=rf, align=_align("center"), border=_thin(),
                 number_format=FMT_PCT)
            _set(ws, cur_row, 5,
                 f"=SUM(E{sum_data_start}:E{sum_data_start+2})",
                 font=ft, fill=rf, align=_align("right"), border=_thin(),
                 number_format=FMT_AMOUNT)
            _set(ws, cur_row, 6, 1,  # 合计占比 = 100%
                 font=ft, fill=rf, align=_align("center"), border=_thin(),
                 number_format=FMT_PCT)
        else:
            # 分类行：户数和收入合计写硬编码值（来自聚合），占比写公式
            _set(ws, cur_row, 2, int(row["客户户数"]), font=ft, fill=rf,
                 align=_align("center"), border=_thin(), number_format=FMT_INT)
            _set(ws, cur_row, 3, row["上期收入合计"], font=ft, fill=rf,
                 align=_align("right"), border=_thin(), number_format=FMT_AMOUNT)
            _set(ws, cur_row, 4,
                 f"=C{cur_row}/C{sum_total_row}",  # 上期收入占比公式
                 font=ft, fill=rf, align=_align("center"), border=_thin(),
                 number_format=FMT_PCT)
            _set(ws, cur_row, 5, row["本期收入合计"], font=ft, fill=rf,
                 align=_align("right"), border=_thin(), number_format=FMT_AMOUNT)
            _set(ws, cur_row, 6,
                 f"=E{cur_row}/E{sum_total_row}",  # 本期收入占比公式
                 font=ft, fill=rf, align=_align("center"), border=_thin(),
                 number_format=FMT_PCT)
        ws.row_dimensions[cur_row].height = 18
        cur_row += 1

    _border_for_table_region(ws, sum_header_row, cur_row - 1, 1, SUM_COLS)
    cur_row += 1  # 空行

    # =======================================================================
    # 二、客户变动明细表
    # =======================================================================
    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=NCOLS)
    _set(ws, cur_row, 1, "二、客户变动明细表",
         font=_font(bold=True, size=11), align=_align("left", "center"))
    ws.row_dimensions[cur_row].height = 18
    cur_row += 1

    # 参数说明行
    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=NCOLS)
    param_text = (f"分析参数：重要性阈值-绝对额 ¥{threshold_abs:,.2f}；"
                  f"重要性阈值-相对比例 {threshold_pct*100:.0f}%。"
                  "变动额公式：=本期收入-上期收入；变动率公式：=变动额÷上期收入（上期为0时显示\u201c\u2014\u201d）。"
                  "变动额/变动率/合计行/占比均以Excel公式保留，可追踪审计轨迹。")
    _set(ws, cur_row, 1, param_text,
         font=_font(size=11, italic=True, color="595959"),
         align=_align("left", "center", wrap=True))
    ws.row_dimensions[cur_row].height = 30
    cur_row += 1

    # 明细表列头
    DET_COLS = 9
    det_headers = [
        "序号", "客户名称",
        f"上期收入（{prior_period}）",
        f"本期收入（{current_period}）",
        "变动额", "变动率", "变动类型", "是否重大变动",
        "核查备注（审计人员填写）"
    ]
    det_header_row = cur_row
    for ci, hdr in enumerate(det_headers, start=1):
        _set(ws, cur_row, ci, hdr,
             font=_font(bold=True, size=11, color=COL_HEADER_FONT),
             fill=_fill(COL_HEADER_FILL),
             align=_align("center", "center", wrap=True),
             border=_thin())
    ws.row_dimensions[cur_row].height = 32
    cur_row += 1

    det_data_start = cur_row
    major_row_map = {}  # 客户名称 → Excel行号，供重大变动注释区引用公式
    for idx, row in detail_df.iterrows():
        is_flag  = bool(row["是否重大"])

        # 不设辅助色，遵循审计底稿规范"其他：无填充色"
        row_fill = _fill(None)
        flag_fill = _fill(COL_FLAG_BG) if is_flag else _fill(None)
        flag_font = _font(bold=True, color=COL_RED_DARK) if is_flag else _font()

        _set(ws, cur_row, 1, idx + 1,
             font=_font(), fill=row_fill, align=_align("center"), border=_thin())
        _set(ws, cur_row, 2, row["客户名称"],
             font=_font(), fill=row_fill, align=_align("left"), border=_thin())

        # 上期收入列 — 写数值0替代"—"，保证公式可运算
        _set(ws, cur_row, 3, row["上期收入"],
             font=_font(), fill=row_fill, align=_align("right"),
             border=_thin(), number_format=FMT_AMOUNT)
        # 本期收入列 — 写数值0替代"—"
        _set(ws, cur_row, 4, row["本期收入"],
             font=_font(), fill=row_fill, align=_align("right"),
             border=_thin(), number_format=FMT_AMOUNT)
        # 变动额 = 本期收入 - 上期收入（Excel公式保留，实现可追踪）
        _set(ws, cur_row, 5, f"=D{cur_row}-C{cur_row}",
             font=_font(), fill=row_fill, align=_align("right"), border=_thin(),
             number_format=FMT_AMOUNT)
        # 变动率 = 变动额 / 上期收入（Excel公式保留，上期为0时显示"—"）
        _set(ws, cur_row, 6, f'=IF(C{cur_row}=0,"—",E{cur_row}/C{cur_row})',
             font=_font(), fill=row_fill, align=_align("right"), border=_thin(),
             number_format=FMT_PCT)
        # 变动类型
        _set(ws, cur_row, 7, row["变动类型"],
             font=_font(), fill=row_fill, align=_align("center"), border=_thin())
        # 是否重大
        _set(ws, cur_row, 8, row["是否重大"] if row["是否重大"] else "—",
             font=flag_font, fill=flag_fill, align=_align("center"), border=_thin())
        # 核查备注（审计人员填写，留空）
        _set(ws, cur_row, 9, "",
             font=_font(), fill=_fill(None), align=_align("left", wrap=True),
             border=_thin())

        # 记录重大变动客户所在行号（供注释区公式引用）
        if is_flag:
            major_row_map[row["客户名称"]] = cur_row

        ws.row_dimensions[cur_row].height = 18
        cur_row += 1

    det_data_end = cur_row - 1
    det_total_row = cur_row  # 明细表合计行行号
    # 明细表合计行 — 使用 SUM 公式保留可追踪性
    _set(ws, cur_row, 1, "合计",
         font=_font(bold=True), fill=_fill(COL_TOTAL_FILL),
         align=_align("center"), border=_thin())
    _set(ws, cur_row, 2, "—",
         font=_font(bold=True), fill=_fill(COL_TOTAL_FILL),
         align=_align("center"), border=_thin())
    # 上期收入合计 = SUM(C)
    _set(ws, cur_row, 3, f"=SUM(C{det_data_start}:C{det_data_end})",
         font=_font(bold=True), fill=_fill(COL_TOTAL_FILL),
         align=_align("right"), border=_thin(), number_format=FMT_AMOUNT)
    # 本期收入合计 = SUM(D)
    _set(ws, cur_row, 4, f"=SUM(D{det_data_start}:D{det_data_end})",
         font=_font(bold=True), fill=_fill(COL_TOTAL_FILL),
         align=_align("right"), border=_thin(), number_format=FMT_AMOUNT)
    # 变动额合计 = SUM(E)
    _set(ws, cur_row, 5, f"=SUM(E{det_data_start}:E{det_data_end})",
         font=_font(bold=True), fill=_fill(COL_TOTAL_FILL),
         align=_align("right"), border=_thin(), number_format=FMT_AMOUNT)
    for c in [6, 7, 8, 9]:
        _set(ws, cur_row, c, "—",
             font=_font(bold=True), fill=_fill(COL_TOTAL_FILL),
             align=_align("center"), border=_thin())
    ws.row_dimensions[cur_row].height = 20
    _border_for_table_region(ws, det_header_row, cur_row, 1, DET_COLS)
    cur_row += 1
    cur_row += 1  # 空行

    # =======================================================================
    # 三、重大变动客户注释
    # =======================================================================
    major_df = detail_df[detail_df["是否重大"] != ""].reset_index(drop=True)
    if not major_df.empty:
        ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=NCOLS)
        _set(ws, cur_row, 1, "三、重大变动客户注释（审计人员填写）",
             font=_font(bold=True, size=11), align=_align("left", "center"))
        ws.row_dimensions[cur_row].height = 18
        cur_row += 1

        note_headers = [
            "序号", "客户名称", "变动类型",
            f"上期收入（{prior_period}）",
            f"本期收入（{current_period}）",
            "变动额", "变动率", "重大性判断依据",
            "原因说明及审计证据（审计人员填写）"
        ]
        NOTE_COLS = len(note_headers)
        note_header_row = cur_row
        for ci, hdr in enumerate(note_headers, start=1):
            _set(ws, cur_row, ci, hdr,
                 font=_font(bold=True, size=11, color=COL_HEADER_FONT),
                 fill=_fill(COL_HEADER_FILL),
                 align=_align("center", "center", wrap=True),
                 border=_thin())
        ws.row_dimensions[cur_row].height = 32
        cur_row += 1

        for seq, (_, row) in enumerate(major_df.iterrows(), start=1):
            cname = row["客户名称"]
            det_ref_row = major_row_map.get(cname)  # 明细表中该客户的行号

            pct       = row["变动率"]
            pct_valid = (pct is not None and not
                         (isinstance(pct, float) and math.isnan(pct)))
            abs_flag = abs(row["变动额"]) >= threshold_abs
            pct_flag = pct_valid and abs(pct) >= threshold_pct
            judge_parts = []
            if abs_flag:
                judge_parts.append(f"变动额|{row['变动额']:,.2f}|≥{threshold_abs:,.0f}")
            if pct_flag:
                judge_parts.append(f"变动率|{pct*100:.1f}%|≥{threshold_pct*100:.0f}%")
            if not judge_parts:
                judge_parts.append(f"收入≥{threshold_abs:,.0f}")
            judge_str = "；".join(judge_parts)

            _set(ws, cur_row, 1, seq, font=_font(), fill=_fill(COL_FLAG_BG),
                 align=_align("center"), border=_thin())
            _set(ws, cur_row, 2, cname, font=_font(),
                 fill=_fill(COL_FLAG_BG), align=_align("left"), border=_thin())
            _set(ws, cur_row, 3, row["变动类型"], font=_font(),
                 fill=_fill(COL_FLAG_BG), align=_align("center"), border=_thin())
            # 上期收入：引用明细表C列对应行（保证可追踪）
            if det_ref_row:
                _set(ws, cur_row, 4, f"=C{det_ref_row}",
                     font=_font(), fill=_fill(COL_FLAG_BG),
                     align=_align("right"), border=_thin(), number_format=FMT_AMOUNT)
            else:
                _set(ws, cur_row, 4, row["上期收入"],
                     font=_font(), fill=_fill(COL_FLAG_BG),
                     align=_align("right"), border=_thin(), number_format=FMT_AMOUNT)
            # 本期收入：引用明细表D列对应行
            if det_ref_row:
                _set(ws, cur_row, 5, f"=D{det_ref_row}",
                     font=_font(), fill=_fill(COL_FLAG_BG),
                     align=_align("right"), border=_thin(), number_format=FMT_AMOUNT)
            else:
                _set(ws, cur_row, 5, row["本期收入"],
                     font=_font(), fill=_fill(COL_FLAG_BG),
                     align=_align("right"), border=_thin(), number_format=FMT_AMOUNT)
            # 变动额：引用明细表E列对应行（公式引用公式，完全可追踪）
            if det_ref_row:
                _set(ws, cur_row, 6, f"=E{det_ref_row}",
                     font=_font(), fill=_fill(COL_FLAG_BG),
                     align=_align("right"), border=_thin(), number_format=FMT_AMOUNT)
            else:
                _set(ws, cur_row, 6, row["变动额"], font=_font(),
                     fill=_fill(COL_FLAG_BG), align=_align("right"), border=_thin(),
                     number_format=FMT_AMOUNT)
            # 变动率：引用明细表F列对应行
            if det_ref_row:
                _set(ws, cur_row, 7, f"=F{det_ref_row}",
                     font=_font(), fill=_fill(COL_FLAG_BG),
                     align=_align("right"), border=_thin(), number_format=FMT_PCT)
            else:
                _set(ws, cur_row, 7, pct if pct_valid else "—",
                     font=_font(), fill=_fill(COL_FLAG_BG),
                     align=_align("center" if not pct_valid else "right"),
                     border=_thin(),
                     number_format=FMT_PCT if pct_valid else FMT_GENERAL)
            _set(ws, cur_row, 8, judge_str, font=_font(size=10, italic=True),
                 fill=_fill(COL_FLAG_BG),
                 align=_align("left", wrap=True), border=_thin())
            _set(ws, cur_row, 9, "",  # 留空供审计人员填写
                 font=_font(), fill=_fill(None),
                 align=_align("left", wrap=True), border=_thin())
            ws.row_dimensions[cur_row].height = 30
            cur_row += 1

        _border_for_table_region(ws, note_header_row, cur_row - 1, 1, NOTE_COLS)
        cur_row += 1  # 空行

    # =======================================================================
    # 审计说明（红色加粗倾斜）
    # =======================================================================
    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=NCOLS)
    _set(ws, cur_row, 1, "审计说明：",
         font=_font(bold=True, size=12, color=COL_SECTION_FONT, italic=True),
         align=_align("left", "center"))
    ws.row_dimensions[cur_row].height = 18
    cur_row += 1

    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=NCOLS)
    _set(ws, cur_row, 1,
         f"本底稿分析期间：{current_period}（本期）与{prior_period}（上期）的营业收入客户变动情况。"
         f"重要性阈值：绝对额¥{threshold_abs:,.2f}，相对比例{threshold_pct*100:.0f}%。"
         "数据来源：被审计单位提供的营业收入明细表。",
         font=_font(size=11), align=_align("left", "center", wrap=True))
    ws.row_dimensions[cur_row].height = 36
    cur_row += 1

    # =======================================================================
    # 审计结论（红色加粗倾斜）
    # =======================================================================
    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=NCOLS)
    _set(ws, cur_row, 1, "审计结论：",
         font=_font(bold=True, size=12, color=COL_SECTION_FONT, italic=True),
         align=_align("left", "center"))
    ws.row_dimensions[cur_row].height = 18
    cur_row += 1

    ws.merge_cells(start_row=cur_row, start_column=1, end_row=cur_row, end_column=NCOLS)
    _set(ws, cur_row, 1,
         "（审计人员根据上述分析过程及获取的审计证据，在此填写审计结论。）",
         font=_font(size=11, color="595959"),
         align=_align("left", "center", wrap=True))
    ws.row_dimensions[cur_row].height = 60
    cur_row += 1

    # =======================================================================
    # 列宽设置（表格部分金额列最适合，非金额列≤30字符自动换行）
    # =======================================================================
    col_widths = {
        1: 6,    # 序号
        2: 28,   # 客户名称（≤30字符）
        3: 18,   # 上期收入（金额列）
        4: 18,   # 本期收入（金额列）
        5: 16,   # 变动额（金额列）
        6: 10,   # 变动率
        7: 10,   # 变动类型
        8: 12,   # 是否重大
        9: 32,   # 核查备注
    }
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    # =======================================================================
    # 冻结窗口：表头和第一列（规范：第一张表冻结表头和第一列）
    # 冻结行：明细表列头行+1；冻结列：B列
    # =======================================================================
    ws.freeze_panes = ws.cell(row=det_header_row + 1, column=2)

    # 筛选器（加在明细表列头行）
    ws.auto_filter.ref = (
        f"A{det_header_row}:{get_column_letter(DET_COLS)}{det_data_end}"
    )

    # =======================================================================
    # 打印设置
    # =======================================================================
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize   = ws.PAPERSIZE_A4
    ws.page_setup.fitToPage   = True
    ws.page_setup.fitToWidth  = 1
    ws.page_margins = PageMargins(left=0.5, right=0.5, top=0.75, bottom=0.75,
                                   header=0.3, footer=0.3)
    ws.print_title_rows = f"1:{det_header_row}"  # 打印时重复表头行

    wb.save(output_path)
    logger.info(f"底稿已保存: {output_path}")

    # 记录格式规范到日志
    logger.info("格式规范记录：")
    logger.info(f"  底稿结构: 标题行+基本信息+审计目标→过程→说明→结论（单sheet）")
    logger.info(f"  表格列头: 宋体加粗11号白色，暗板岩蓝(#{COL_HEADER_FILL})填充")
    logger.info(f"  合计行: 宋体加粗11号黑色，白色深色25%(#{COL_TOTAL_FILL})填充")
    logger.info(f"  金额格式: {FMT_AMOUNT}（千分位保留2位小数，负数红字）")
    logger.info(f"  边框: 内框细线，外框粗线")
    logger.info(f"  冻结: 明细表列头行+第一列（B列）")
    logger.info(f"  重大变动: 黄色底纹(#{COL_FLAG_BG})，深红色加粗字体")
    logger.info(f"  公式保留: 变动额/变动率/合计行SUM/占比/注释区引用均为Excel公式，可追踪审计轨迹")
    logger.info(f"  重要性阈值（绝对额）: ¥{threshold_abs:,.2f}")
    logger.info(f"  重要性阈值（相对比例）: {threshold_pct*100:.0f}%")
    logger.info(f"  生成时间: {now_str}")


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="营业收入客户变动分析底稿生成器")
    parser.add_argument("--input",           required=True,  help="营业收入明细表路径（Excel/CSV）")
    parser.add_argument("--current_period",  required=True,  help="本期审计期间，如 '2026年1-6月'")
    parser.add_argument("--prior_period",    required=True,  help="上期比较期间，如 '2025年1-6月'")
    parser.add_argument("--entity",          default="",     help="被审计单位全称")
    parser.add_argument("--preparer",        default="",     help="编制人姓名")
    parser.add_argument("--reviewer",        default="",     help="复核人姓名")
    parser.add_argument("--period_col",      default="期间",  help="期间列名（默认：期间）")
    parser.add_argument("--customer_col",    default="客户名称", help="客户名称列名")
    parser.add_argument("--amount_col",      default="收入金额", help="收入金额列名")
    parser.add_argument("--threshold_abs",   type=float, default=100000,
                        help="重要性阈值-绝对额（默认：100000元）")
    parser.add_argument("--threshold_pct",   type=float, default=0.20,
                        help="重要性阈值-相对比例（默认：0.20）")
    parser.add_argument("--output_dir",      default="./",   help="输出目录（默认：当前目录）")
    parser.add_argument("--log_file",        default=None,   help="日志文件路径（可选）")
    args = parser.parse_args()

    logger = setup_logging(args.log_file)
    logger.info("=" * 60)
    logger.info("营业收入客户变动分析底稿 - 开始运行")
    logger.info(f"本期期间: {args.current_period}")
    logger.info(f"上期期间: {args.prior_period}")
    logger.info(f"重要性阈值（绝对额）: ¥{args.threshold_abs:,.2f}")
    logger.info(f"重要性阈值（相对比例）: {args.threshold_pct*100:.0f}%")

    try:
        df = load_data(args.input, args.period_col, args.customer_col,
                       args.amount_col, logger)

        cur_summary, pri_summary, new_cust, lost_cust, cont_cust = \
            classify_customers(df, args.period_col, args.customer_col, args.amount_col,
                               args.current_period, args.prior_period)

        logger.info(f"客户分类: 连续={len(cont_cust)}, 新增={len(new_cust)}, "
                    f"流失={len(lost_cust)}")

        detail_df = build_detail(cur_summary, pri_summary, new_cust, lost_cust, cont_cust,
                                  args.customer_col, args.threshold_abs, args.threshold_pct)

        cur_total   = float(cur_summary["本期收入"].sum())
        pri_total   = float(pri_summary["上期收入"].sum())
        major_count = int((detail_df["是否重大"] != "").sum())
        total_cust  = len(new_cust) + len(lost_cust) + len(cont_cust)

        logger.info(f"本期收入合计: ¥{cur_total:,.2f}，上期收入合计: ¥{pri_total:,.2f}")
        logger.info(f"重大变动客户: {major_count} 户")

        if total_cust > 1000:
            logger.warning(f"客户数量较大（共 {total_cust} 户），"
                           f"数据读取已采用分块处理（chunk_size=5000）")

        summary_df = build_summary(detail_df, cur_total, pri_total)

        today_str   = datetime.date.today().strftime("%Y%m%d")
        safe_period = (args.current_period.replace("/", "-").replace(" ", "")
                       .replace("\\", "-"))
        filename    = f"营业收入客户变动分析底稿_{safe_period}_{today_str}.xlsx"
        output_path = os.path.join(args.output_dir, filename)
        os.makedirs(args.output_dir, exist_ok=True)

        write_workpaper(output_path, detail_df, summary_df,
                        args.current_period, args.prior_period,
                        args.threshold_abs, args.threshold_pct,
                        args.entity, args.preparer, args.reviewer, logger)

        logger.info("=" * 60)
        logger.info(f"底稿生成成功: {output_path}")
        logger.info("=" * 60)
        print(f"\n✅ 底稿已生成: {output_path}")

    except Exception as e:
        logger.error(f"运行失败: {e}")
        logger.error(traceback.format_exc())
        sys.exit(1)


if __name__ == "__main__":
    main()
