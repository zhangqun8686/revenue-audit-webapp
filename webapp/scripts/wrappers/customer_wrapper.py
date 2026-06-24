#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
客户变动分析包装器 — 调用 customer_change_analysis.py 的核心函数，
支持从 Web 传入数据（而非命令行文件路径）。
"""

import sys
import os
import pandas as pd
from pathlib import Path

SCRIPT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
_SKILLS_LOCAL = os.path.join(SCRIPT_DIR, "skills")
_SKILLS_SYSTEM = r"C:\Users\New\.workbuddy\skills\revenue-cost-audit\scripts"
if os.path.isdir(_SKILLS_LOCAL):
    sys.path.insert(0, _SKILLS_LOCAL)
else:
    sys.path.insert(0, _SKILLS_SYSTEM)

from customer_change_analysis import (
    classify_customers, build_detail, build_summary, write_workpaper
)
import logging
import datetime


def generate_customer_change_workpaper(output_path, data_list,
                                         current_period, prior_period,
                                         entity_name, preparer, reviewer,
                                         threshold_abs=100000, threshold_pct=0.20):
    """
    生成客户变动分析底稿

    Args:
        output_path: 输出 Excel 路径
        data_list: 营业收入明细数据 list of dicts
            [{"期间": "2025年度", "客户名称": "客户A", "收入金额": 500000}, ...]
        current_period: 本期期间，如 "2025年度"
        prior_period: 上期期间，如 "2024年度"
        entity_name: 被审计单位
        preparer: 编制人
        reviewer: 复核人
        threshold_abs: 重要性阈值-绝对额
        threshold_pct: 重要性阈值-相对比例

    Returns:
        output_path 或 raises Exception
    """
    logger = logging.getLogger("customer_wrapper")
    logger.setLevel(logging.INFO)
    if not logger.handlers:
        handler = logging.StreamHandler()
        handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
        logger.addHandler(handler)

    # 将 dict list 转为 DataFrame
    df = pd.DataFrame(data_list)

    # 映射列名到脚本期望的列
    period_col = "期间"
    customer_col = "客户名称"
    amount_col = "收入金额"

    # 确保列存在
    for col in [period_col, customer_col, amount_col]:
        if col not in df.columns:
            raise ValueError(f"数据缺少必要列: {col}，现有列: {list(df.columns)}")

    df[amount_col] = pd.to_numeric(df[amount_col], errors="coerce").fillna(0)

    # 调用原脚本函数
    cur_summary, pri_summary, new_cust, lost_cust, cont_cust = classify_customers(
        df, period_col, customer_col, amount_col, current_period, prior_period
    )

    detail_df = build_detail(
        cur_summary, pri_summary, new_cust, lost_cust, cont_cust,
        customer_col, threshold_abs, threshold_pct
    )

    cur_total = float(cur_summary["本期收入"].sum())
    pri_total = float(pri_summary["上期收入"].sum())

    summary_df = build_summary(detail_df, cur_total, pri_total)

    # 输出目录
    out_dir = os.path.dirname(output_path)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    else:
        out_dir = "."

    write_workpaper(output_path, detail_df, summary_df,
                    current_period, prior_period,
                    threshold_abs, threshold_pct,
                    entity_name, preparer, reviewer, logger)

    return output_path
