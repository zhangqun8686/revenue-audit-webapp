#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
主底稿生成包装器 — 基于 generate_workpapers.py 的样式和结构，
将实际业务数据填入各 Sheet 中，生成含 8 个 Sheet 的完整审计底稿。
"""

import sys
import os
import json
import io
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

# 导入技能脚本（云端部署使用本地副本，本地开发回退到系统路径）
SCRIPT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
_SKILLS_LOCAL = os.path.join(SCRIPT_DIR, "skills")
_SKILLS_SYSTEM = r"C:\Users\New\.workbuddy\skills\revenue-cost-audit\scripts"
if os.path.isdir(_SKILLS_LOCAL):
    sys.path.insert(0, _SKILLS_LOCAL)
else:
    sys.path.insert(0, _SKILLS_SYSTEM)

from generate_workpapers import (
    _build_styles, build_cover_sheet, build_checking_sheet,
    build_detail_sheet, build_monthly_analysis_sheet,
    build_margin_analysis_sheet, build_disclosure_sheet,
    build_peer_margin_sheet, build_customer_change_sheet,
    apply_header_row, apply_total_row, apply_outer_border_range,
    set_col_widths, apply_data_cell, write_section_header,
    write_section_content, write_workbook_header,
)


# Sheet ID → (build_function, sheet_name_in_workbook) 映射
SHEET_REGISTRY = {
    "cover":       (build_cover_sheet,         "底稿封面"),
    "checking":    (build_checking_sheet,      "审定表"),
    "detail":      (build_detail_sheet,        "明细表"),
    "monthly":     (build_monthly_analysis_sheet, "月度波动分析"),
    "margin":      (build_margin_analysis_sheet,  "毛利率分析"),
    "peer_margin": (build_peer_margin_sheet,   "同业毛利率对比"),
    "customer":    (build_customer_change_sheet,  "客户变动分析"),
    "disclosure":  (build_disclosure_sheet,    "披露表"),
}

DEFAULT_SHEETS = list(SHEET_REGISTRY.keys())


def generate_full_workpaper(output_path, entity_name, audit_period,
                              preparer, prep_date, reviewer, rev_date,
                              data=None, sheets=None):
    """
    使用原脚本的模板生成完整底稿，然后填入实际数据。

    Args:
        output_path: 输出 Excel 文件路径
        entity_name: 被审计单位
        audit_period: 审计期间
        preparer: 编制人
        prep_date: 编制日期
        reviewer: 复核人
        rev_date: 复核日期
        data: dict, 包含:
            - balance_sheet: list of dicts (科目余额表)
            - revenue_detail: list of dicts (营业收入明细表)
            - peer_data: list of dicts (可比公司数据)
        sheets: list of str, 选中的 Sheet ID，如 ["cover", "checking"]
                默认全部 8 个
    """
    if not sheets:
        sheets = DEFAULT_SHEETS

    styles = _build_styles()
    wb = Workbook()

    # Step 1: 只构建用户选中的 Sheet
    for sid in sheets:
        if sid in SHEET_REGISTRY:
            build_func, sheet_name = SHEET_REGISTRY[sid]
            try:
                build_func(wb, styles)
            except Exception as e:
                print(f"构建 Sheet [{sheet_name}] 时出错: {e}")

    # Step 2: 回填基本元信息到各 Sheet
    for ws in wb.worksheets:
        _fill_meta_info(ws, entity_name, audit_period, preparer,
                        prep_date, reviewer, rev_date, styles)

    # Step 3: 如果提供了数据，填入实际数据（仅用户选中的 Sheet）
    if data:
        # 填入审定表数据
        if "checking" in sheets and "审定表" in [ws.title for ws in wb.worksheets]:
            _fill_checking_sheet_data(wb["审定表"], data.get("balance_sheet"), styles)
        # 填入同业毛利率对比数据
        if "peer_margin" in sheets and "同业毛利率对比" in [ws.title for ws in wb.worksheets]:
            _fill_peer_margin_data(wb["同业毛利率对比"], data.get("peer_data"), styles)

    # Step 4: 保存
    output_dir = os.path.dirname(output_path)
    if output_dir:
        os.makedirs(output_dir, exist_ok=True)
    wb.save(output_path)
    return output_path


def _fill_meta_info(ws, entity, period, preparer, prep_date, reviewer, rev_date, styles):
    """回填基本元信息：将被审计单位、期间等填入占位位置"""
    for row in ws.iter_rows(min_row=1, max_row=5):
        for cell in row:
            if cell.value and isinstance(cell.value, str):
                if "（被审计单位名称）" in cell.value:
                    cell.value = cell.value.replace("（被审计单位名称）", entity or "")
                if "（审计期间）" in cell.value:
                    cell.value = cell.value.replace("（审计期间）", period or "")
                # 也处理可能为空字符串的情况
                if entity and cell.value and '被审计单位（全称）：' in cell.value and entity not in cell.value:
                    # replace empty after colon
                    pass
    # 更新编制人/复核人信息
    try:
        for row in ws.iter_rows(min_row=1, max_row=5):
            for cell in row:
                if cell.value and isinstance(cell.value, str):
                    if "编制人：" in cell.value and preparer:
                        if cell.value.strip().endswith("编制人："):
                            cell.value = f"编制人：{preparer}"
                    if "复核人：" in cell.value and reviewer:
                        if cell.value.strip().endswith("复核人："):
                            cell.value = f"复核人：{reviewer}"
    except Exception:
        pass


def _fill_checking_sheet_data(ws, balance_data, styles):
    """将科目余额表数据填入审定表"""
    if not balance_data:
        return

    # 筛选主营业务收入/成本科目
    rev_items = [item for item in balance_data
                 if "收入" in str(item.get("科目名称", ""))]
    cost_items = [item for item in balance_data
                  if "成本" in str(item.get("科目名称", ""))]

    # 查找数据区域
    _fill_sheet_data_rows(ws, rev_items, cost_items, styles)


def _fill_sheet_data_rows(ws, rev_items, cost_items, styles):
    """在审定表中填入实际数据：搜索占位行并替换"""
    from openpyxl.utils import get_column_letter

    # 找到工作表中有数据的行范围
    data_rows = []
    for row in ws.iter_rows(min_row=5, max_row=ws.max_row):
        a_val = row[0].value
        if a_val and isinstance(a_val, str):
            data_rows.append((row[0].row, a_val))

    # 找到收入段和成本段的起始行
    rev_start = None
    cost_start = None
    rev_end = None
    cost_end = None

    for ridx, label in data_rows:
        if "一、主营业务收入" in str(label):
            rev_start = ridx
        elif "一、主营业务成本" in str(label):
            cost_start = ridx
        elif "营业成本合计" in str(label):
            cost_end = ridx
        elif "营业收入合计" in str(label):
            rev_end = ridx

    # 填充收入数据
    if rev_start and rev_items:
        row_idx = rev_start + 1
        for item in rev_items:
            name = item.get("科目名称", "")
            amount_cur = item.get("本期发生额", 0) or 0
            amount_pri = item.get("上期发生额", 0) or 0
            if row_idx < (rev_end or ws.max_row) and "小计" not in str(
                ws.cell(row=row_idx, column=1).value or ""
            ):
                ws.cell(row=row_idx, column=1, value=name)
                ws.cell(row=row_idx, column=1).font = styles["normal_font"]
                ws.cell(row=row_idx, column=1).alignment = styles["left_align"]
                ws.cell(row=row_idx, column=2, value=round(amount_cur, 2))
                ws.cell(row=row_idx, column=10, value=round(amount_pri, 2))
                row_idx += 1

    # 填充成本数据
    if cost_start and cost_items:
        row_idx = cost_start + 1
        for item in cost_items:
            name = item.get("科目名称", "")
            amount_cur = item.get("本期发生额", 0) or 0
            amount_pri = item.get("上期发生额", 0) or 0
            if row_idx < (cost_end or ws.max_row) and "小计" not in str(
                ws.cell(row=row_idx, column=1).value or ""
            ):
                ws.cell(row=row_idx, column=1, value=name)
                ws.cell(row=row_idx, column=1).font = styles["normal_font"]
                ws.cell(row=row_idx, column=1).alignment = styles["left_align"]
                ws.cell(row=row_idx, column=2, value=round(amount_cur, 2))
                ws.cell(row=row_idx, column=10, value=round(amount_pri, 2))
                row_idx += 1


def _fill_peer_margin_data(ws, peer_data, styles):
    """将可比公司数据填入同业毛利率对比 Sheet"""
    if not peer_data:
        return

    # 找到 6b 可比公司明细的区域
    detail_found = False
    detail_start = None
    for row_idx in range(1, ws.max_row + 1):
        for col_idx in range(1, 11):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val and "可比公司毛利率明细" in str(val):
                detail_found = True
                detail_start = row_idx + 2  # 跳过标题行和表头行
                break
        if detail_found:
            break

    if not detail_start:
        return

    row_idx = detail_start
    for peer in peer_data:
        ws.cell(row=row_idx, column=1, value=peer.get("公司名称", ""))
        ws.cell(row=row_idx, column=2, value=peer.get("期间", ""))
        ws.cell(row=row_idx, column=3, value=peer.get("业务板块/产品", ""))
        ws.cell(row=row_idx, column=4, value=round(peer.get("营业收入", 0), 2))
        ws.cell(row=row_idx, column=5, value=round(peer.get("营业成本", 0), 2))
        row_idx += 1

    # 找到 6a 汇总表并填入行业平均毛利率
    for row_idx in range(1, ws.max_row + 1):
        val = ws.cell(row=row_idx, column=1).value
        if val and "毛利率汇总表" in str(val):
            # 汇总表表头行在标题行下一行
            summary_header = row_idx + 1
            summary_data_start = summary_header + 1
            # 计算行业平均毛利率
            if peer_data:
                avg_margin = sum(p.get("毛利率", 0) for p in peer_data) / len(peer_data)
                for dr in range(summary_data_start, summary_data_start + 8):
                    ws.cell(row=dr, column=7, value=round(avg_margin, 4))
            break
