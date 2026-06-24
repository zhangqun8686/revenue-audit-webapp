#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
同业毛利率分析包装器 — 调用 peer_gross_margin_analysis.py 的核心类，
支持从 Web 传入可比公司数据（跳过交互式 input()）。
"""

import sys
import os
import pandas as pd
import logging
from pathlib import Path
from datetime import datetime

SCRIPT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
_SKILLS_LOCAL = os.path.join(SCRIPT_DIR, "skills")
_SKILLS_SYSTEM = r"C:\Users\New\.workbuddy\skills\revenue-cost-audit\scripts"
if os.path.isdir(_SKILLS_LOCAL):
    sys.path.insert(0, _SKILLS_LOCAL)
else:
    sys.path.insert(0, _SKILLS_SYSTEM)

from peer_gross_margin_analysis import PeerGrossMarginAnalyzer


def generate_peer_margin_workpaper(output_path, audit_data_list, peer_data_list,
                                     current_period, previous_period,
                                     threshold=10):
    """
    生成同业毛利率分析底稿

    Args:
        output_path: 输出 Excel 路径
        audit_data_list: 被审计单位业务线数据
            [{"期间": "2025年度", "业务线/产品名称": "产品A",
              "营业收入": 1000000, "营业成本": 700000}, ...]
        peer_data_list: 可比公司数据
            [{"公司名称": "公司B", "期间": "2025年度", "业务板块/产品": "产品A",
              "营业收入": 800000, "营业成本": 600000, "毛利率": 0.25}, ...]
        current_period: 本期期间
        previous_period: 上期期间
        threshold: 显著差异阈值（百分点）

    Returns:
        output_path
    """
    logger = logging.getLogger("peer_margin_wrapper")
    logger.setLevel(logging.INFO)
    if not logger.handlers:
        handler = logging.StreamHandler()
        handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(message)s"))
        logger.addHandler(handler)

    analyzer = PeerGrossMarginAnalyzer(threshold=threshold)
    analyzer.logger = logger

    # 转为 DataFrame
    audit_df = pd.DataFrame(audit_data_list)
    peer_df = pd.DataFrame(peer_data_list) if peer_data_list else pd.DataFrame(
        columns=["公司名称", "期间", "业务板块/产品", "营业收入", "营业成本", "毛利率"]
    )

    # 标准化审计数据列名
    for col in ["期间", "业务线/产品名称", "营业收入", "营业成本"]:
        if col not in audit_df.columns:
            raise ValueError(f"审计数据缺少必要列: {col}")

    # 执行分析（直接调用 analyzer.analyze 方法，跳过 input()）
    analysis_result = analyzer.analyze(audit_df, peer_df, current_period, previous_period)

    # 生成底稿
    output_dir = os.path.dirname(output_path)
    if output_dir:
        os.makedirs(output_dir, exist_ok=True)

    analyzer.generate_workbook(analysis_result, output_path)
    return output_path
