#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
文件解析工具 — 将用户上传的 Excel/CSV 文件解析为标准化数据结构
"""

import os
import json
import pandas as pd
from pathlib import Path


def parse_balance_sheet(file_path):
    """
    解析科目余额表
    期望列: 科目编码、科目名称、本期发生额（借方）、本期发生额（贷方）、上期发生额（借方）、上期发生额（贷方）
    支持模糊匹配列名
    Returns: list of dicts
    """
    df = _read_file(file_path)
    if df is None:
        return None

    # 标准化列名
    col_map = _find_columns(df, {
        "科目编码": ["科目编码", "科目代码", "account_code"],
        "科目名称": ["科目名称", "account_name", "科目"],
        "本期发生额_借": ["本期发生额", "本期借方", "本期发生额(借方)", "debit_amount"],
        "本期发生额_贷": ["本期贷方", "本期发生额(贷方)", "credit_amount", "贷方金额"],
        "上期发生额_借": ["上期借方", "上期发生额(借方)", "上年借方", "prior_debit"],
        "上期发生额_贷": ["上期贷方", "上期发生额(贷方)", "上年贷方", "prior_credit"],
    })

    result = []
    for _, row in df.iterrows():
        item = {
            "科目编码": _safe_str(row, col_map.get("科目编码")),
            "科目名称": _safe_str(row, col_map.get("科目名称")),
            "本期发生额": _safe_float(row, col_map.get("本期发生额_借"), default=0),
            "上期发生额": _safe_float(row, col_map.get("上期发生额_借"), default=0),
        }
        # 如果有单独的贷方列，从借方中减去
        if col_map.get("本期发生额_贷"):
            credit = _safe_float(row, col_map["本期发生额_贷"], default=0)
            item["本期发生额"] -= credit
        if col_map.get("上期发生额_贷"):
            prior_credit = _safe_float(row, col_map["上期发生额_贷"], default=0)
            item["上期发生额"] -= prior_credit
        result.append(item)

    return result


def parse_journal(file_path):
    """
    解析序时账
    期望列: 期间、凭证号、科目编码、科目名称、借方发生额、贷方发生额、摘要、项目段
    Returns: list of dicts
    """
    df = _read_file(file_path)
    if df is None:
        return None

    col_map = _find_columns(df, {
        "期间": ["期间", "会计期间", "period", "月份", "期间"],
        "凭证号": ["凭证号", "凭证编号", "voucher_no"],
        "科目编码": ["科目编码", "科目代码", "account_code"],
        "科目名称": ["科目名称", "account_name"],
        "借方发生额": ["借方发生额", "借方金额", "debit_amount", "借方"],
        "贷方发生额": ["贷方发生额", "贷方金额", "credit_amount", "贷方"],
        "摘要": ["摘要", "description", "备注"],
        "项目段": ["项目段", "项目", "业务线", "产品名称", "product"],
    })

    result = []
    for _, row in df.iterrows():
        item = {
            "期间": _safe_str(row, col_map.get("期间")),
            "凭证号": _safe_str(row, col_map.get("凭证号")),
            "科目编码": _safe_str(row, col_map.get("科目编码")),
            "科目名称": _safe_str(row, col_map.get("科目名称")),
            "借方发生额": _safe_float(row, col_map.get("借方发生额"), default=0),
            "贷方发生额": _safe_float(row, col_map.get("贷方发生额"), default=0),
            "摘要": _safe_str(row, col_map.get("摘要")),
            "项目段": _safe_str(row, col_map.get("项目段")),
        }
        result.append(item)

    return result


def parse_revenue_detail(file_path):
    """
    解析营业收入明细表
    期望列: 期间、客户名称、收入金额、业务线
    支持模糊匹配，兼容客户变动分析脚本的数据格式
    Returns: list of dicts
    """
    df = _read_file(file_path)
    if df is None:
        return None

    col_map = _find_columns(df, {
        "期间": ["期间", "会计期间", "period", "年度"],
        "客户名称": ["客户名称", "客户", "customer", "客户全称"],
        "收入金额": ["收入金额", "营业收入", "金额", "amount", "revenue", "收入"],
        "业务线": ["业务线", "产品名称", "项目名称", "product", "业务板块"],
    })

    result = []
    for _, row in df.iterrows():
        item = {
            "期间": _safe_str(row, col_map.get("期间")),
            "客户名称": _safe_str(row, col_map.get("客户名称")),
            "收入金额": _safe_float(row, col_map.get("收入金额"), default=0),
            "业务线": _safe_str(row, col_map.get("业务线")),
        }
        result.append(item)

    return result


def parse_peer_data(file_path):
    """
    解析可比公司数据
    期望列: 公司名称、期间、业务板块/产品、营业收入、营业成本
    兼容 peer_gross_margin_analysis.py 的数据格式
    Returns: list of dicts
    """
    df = _read_file(file_path)
    if df is None:
        return None

    col_map = _find_columns(df, {
        "公司名称": ["公司名称", "公司", "company", "可比公司"],
        "期间": ["期间", "period", "年度"],
        "业务板块/产品": ["业务板块/产品", "业务板块", "产品", "product", "业务"],
        "营业收入": ["营业收入", "收入", "revenue", "营收"],
        "营业成本": ["营业成本", "成本", "cost", "营业总成本"],
    })

    result = []
    for _, row in df.iterrows():
        revenue = _safe_float(row, col_map.get("营业收入"), default=0)
        cost = _safe_float(row, col_map.get("营业成本"), default=0)
        gross_margin = (revenue - cost) / revenue if revenue != 0 else 0
        item = {
            "公司名称": _safe_str(row, col_map.get("公司名称")),
            "期间": _safe_str(row, col_map.get("期间")),
            "业务板块/产品": _safe_str(row, col_map.get("业务板块/产品")),
            "营业收入": revenue,
            "营业成本": cost,
            "毛利率": round(gross_margin, 4),
        }
        result.append(item)

    return result


# ============================================================
# 内部工具函数
# ============================================================

def _read_file(file_path):
    """读取 Excel 或 CSV 文件，返回 DataFrame"""
    if not os.path.exists(file_path):
        return None

    ext = Path(file_path).suffix.lower()
    try:
        if ext in (".xlsx", ".xls"):
            return pd.read_excel(file_path)
        elif ext == ".csv":
            try:
                return pd.read_csv(file_path, encoding="utf-8-sig")
            except UnicodeDecodeError:
                return pd.read_csv(file_path, encoding="gbk")
        else:
            return None
    except Exception as e:
        print(f"文件读取失败: {file_path}, 错误: {e}")
        return None


def _find_columns(df, candidates):
    """
    模糊匹配列名: candidates = {目标key: [候选列名列表]}
    返回 {key: 匹配到的实际列名 or None}
    """
    df_cols = [str(c).strip() for c in df.columns]
    result = {}
    for key, names in candidates.items():
        result[key] = None
        for name in names:
            for col in df_cols:
                if name.lower() in col.lower():
                    result[key] = col
                    break
            if result[key]:
                break
    return result


def _safe_str(row, col):
    """安全获取字符串值"""
    if col is None or col not in row.index:
        return ""
    val = row[col]
    if pd.isna(val):
        return ""
    return str(val).strip()


def _safe_float(row, col, default=0.0):
    """安全获取浮点数值"""
    if col is None or col not in row.index:
        return default
    try:
        val = row[col]
        if pd.isna(val):
            return default
        return float(str(val).replace(",", "").replace("¥", "").strip())
    except (ValueError, TypeError):
        return default
