#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
同业毛利率分析工具
用于审计营业收入科目，将被审计单位的分业务/分产品毛利率与同行业可比公司进行对比
"""

import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill, numbers
from openpyxl.chart import BarChart, Reference
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.utils import get_column_letter
import os
from datetime import datetime
import logging
from pathlib import Path
import requests
from bs4 import BeautifulSoup
import json

class PeerGrossMarginAnalyzer:
    """同业毛利率分析器"""
    
    def __init__(self, threshold=10):
        """
        初始化分析器
        
        Args:
            threshold: 显著差异阈值（百分点），默认10
        """
        self.threshold = threshold
        self.workbook = None
        self.logger = self._setup_logger()
        
    def _setup_logger(self):
        """设置日志记录器"""
        logger = logging.getLogger('gross_margin_analysis')
        logger.setLevel(logging.INFO)
        
        # 创建格式化器
        formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s')
        
        # 避免重复添加handler
        if not logger.handlers:
            # 文件handler会在生成底稿时添加
            pass
            
        return logger
    
    def load_audit_data(self, file_path):
        """
        加载被审计单位数据
        
        Args:
            file_path: Excel或CSV文件路径
            
        Returns:
            DataFrame: 包含期间、业务线、营业收入、营业成本的数据
        """
        file_path = Path(file_path)
        
        if file_path.suffix.lower() == '.csv':
            df = pd.read_csv(file_path, encoding='utf-8')
        elif file_path.suffix.lower() in ['.xlsx', '.xls']:
            df = pd.read_excel(file_path)
        else:
            raise ValueError(f"不支持的文件格式: {file_path.suffix}")
            
        # 标准化列名
        df.columns = df.columns.str.strip()
        
        # 检查必需列
        required_cols = ['期间', '业务线/产品名称', '营业收入', '营业成本']
        for col in required_cols:
            if col not in df.columns:
                # 尝试模糊匹配
                matches = [c for c in df.columns if col in c]
                if matches:
                    df = df.rename(columns={matches[0]: col})
                else:
                    raise ValueError(f"缺少必需列: {col}")
        
        self.logger.info(f"成功加载被审计单位数据: {len(df)} 行")
        return df
    
    def search_peer_companies(self, company_name, industry=None):
        """
        搜索同行业可比公司数据
        
        Args:
            company_name: 被审计单位名称
            industry: 行业分类（可选）
            
        Returns:
            DataFrame: 可比公司毛利率数据
        """
        self.logger.info(f"开始搜索同行业可比公司数据: {company_name}")
        
        # 尝试从用户输入读取数据
        # 这里提供交互式输入功能
        
        print("\n" + "="*80)
        print("请提供同行业可比公司数据：")
        print("1. 输入Excel/CSV文件路径")
        print("2. 手动输入数据")
        print("3. 跳过（将在日志中标注数据局限性）")
        print("="*80)
        
        choice = input("请选择 (1/2/3): ").strip()
        
        if choice == '1':
            # 从文件读取
            file_path = input("请输入文件路径: ").strip()
            if os.path.exists(file_path):
                return self.load_audit_data(file_path)
            else:
                print(f"文件不存在: {file_path}")
                return self._create_empty_peer_df()
                
        elif choice == '2':
            # 手动输入
            return self._manual_input_peer_data()
                
        else:
            # 跳过
            self.logger.warning("用户选择跳过可比公司数据输入")
            return self._create_empty_peer_df()
    
    def _create_empty_peer_df(self):
        """创建空的比较公司DataFrame"""
        columns = ['公司名称', '期间', '业务板块/产品', '营业收入', '营业成本', '毛利率']
        return pd.DataFrame(columns=columns)
    
    def _manual_input_peer_data(self):
        """手动输入可比公司数据"""
        data = []
        
        print("\n手动输入可比公司数据（输入空行结束）：")
        
        while True:
            print("\n" + "-"*40)
            company = input("公司名称（空行结束）: ").strip()
            if not company:
                break
                
            period = input("期间: ").strip()
            business_line = input("业务板块/产品: ").strip()
            
            try:
                revenue = float(input("营业收入: ").strip())
                cost = float(input("营业成本: ").strip())
                margin = self.calculate_gross_margin(revenue, cost)
                
                data.append({
                    '公司名称': company,
                    '期间': period,
                    '业务板块/产品': business_line,
                    '营业收入': revenue,
                    '营业成本': cost,
                    '毛利率': margin
                })
                
                print(f"毛利率: {margin:.2f}%")
                
            except ValueError as e:
                print(f"输入错误: {e}")
                continue
        
        return pd.DataFrame(data)
    
    def calculate_gross_margin(self, revenue, cost):
        """
        计算毛利率
        
        Args:
            revenue: 营业收入
            cost: 营业成本
            
        Returns:
            float: 毛利率（百分比）
        """
        if revenue == 0:
            return 0
        return (revenue - cost) / revenue * 100
    
    def analyze(self, audit_df, peer_df, current_period, previous_period):
        """
        执行毛利率对比分析
        
        Args:
            audit_df: 被审计单位数据DataFrame
            peer_df: 可比公司数据DataFrame
            current_period: 本期期间
            previous_period: 上期期间
            
        Returns:
            dict: 分析结果
        """
        self.logger.info("开始毛利率对比分析")
        
        # 1. 计算被审计单位毛利率
        audit_df['毛利率'] = audit_df.apply(
            lambda row: self.calculate_gross_margin(row['营业收入'], row['营业成本']), 
            axis=1
        )
        
        # 2. 分离本期和上期数据
        current_df = audit_df[audit_df['期间'] == current_period].copy()
        previous_df = audit_df[audit_df['期间'] == previous_period].copy()
        
        # 3. 合并本期和上期数据
        if not previous_df.empty:
            merged_df = pd.merge(
                current_df, 
                previous_df[['业务线/产品名称', '毛利率']], 
                on='业务线/产品名称',
                how='left',
                suffixes=('_本期', '_上期')
            )
            merged_df['毛利率变动'] = merged_df['毛利率_本期'] - merged_df['毛利率_上期']
        else:
            merged_df = current_df.copy()
            merged_df['毛利率上期'] = np.nan
            merged_df['毛利率变动'] = np.nan
        
        # 4. 计算行业平均毛利率
        if not peer_df.empty:
            # 按业务板块分组计算平均毛利率
            peer_avg = peer_df.groupby('业务板块/产品')['毛利率'].mean().reset_index()
            peer_avg = peer_avg.rename(columns={'毛利率': '行业平均毛利率'})
            
            # 合并行业平均数据
            merged_df = pd.merge(
                merged_df,
                peer_avg,
                left_on='业务线/产品名称',
                right_on='业务板块/产品',
                how='left'
            )
            
            # 计算与行业差异
            merged_df['与行业差异'] = merged_df['毛利率_本期'] - merged_df['行业平均毛利率']
            
            # 标记显著偏离
            merged_df['趋势评价'] = merged_df['与行业差异'].apply(
                lambda x: '显著偏离' if abs(x) > self.threshold else '正常'
            )
        else:
            merged_df['行业平均毛利率'] = np.nan
            merged_df['与行业差异'] = np.nan
            merged_df['趋势评价'] = '无行业数据'
        
        # 5. 添加审计说明列
        merged_df['审计说明'] = ''
        
        self.logger.info(f"分析完成，共处理 {len(merged_df)} 个业务线/产品")
        
        return {
            'summary': merged_df,
            'peer_detail': peer_df
        }
    
    def generate_workbook(self, analysis_result, output_path):
        """
        生成Excel工作底稿
        
        Args:
            analysis_result: 分析结果dict
            output_path: 输出文件路径
        """
        self.logger.info(f"开始生成工作底稿: {output_path}")
        
        wb = Workbook()
        ws = wb.active
        ws.title = "毛利率分析"
        
        # 设置样式
        header_font = Font(name='宋体', size=12, bold=True)
        data_font = Font(name='仿宋', size=14)
        percentage_format = '0.00%'
        currency_format = '#,##0.00'
        
        # 1. 写入毛利率汇总表
        row_offset = 1
        ws[f'A{row_offset}'] = "同业毛利率对比分析底稿"
        ws[f'A{row_offset}'].font = Font(name='宋体', size=14, bold=True)
        row_offset += 2
        
        # 写入表头
        headers = [
            '业务线/产品名称', '本期营业收入', '本期营业成本', '本期毛利率',
            '上期毛利率', '毛利率变动', '行业平均毛利率', '与行业差异',
            '趋势评价', '审计说明'
        ]
        
        for col_idx, header in enumerate(headers, start=1):
            cell = ws.cell(row=row_offset, column=col_idx, value=header)
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        row_offset += 1
        
        # 写入数据（保留公式）
        summary_df = analysis_result['summary']
        
        for idx, row in summary_df.iterrows():
            ws.cell(row=row_offset, column=1, value=row['业务线/产品名称'])
            
            # 本期营业收入
            cell_revenue = ws.cell(row=row_offset, column=2, value=row['营业收入'])
            cell_revenue.number_format = currency_format
            
            # 本期营业成本
            cell_cost = ws.cell(row=row_offset, column=3, value=row['营业成本'])
            cell_cost.number_format = currency_format
            
            # 本期毛利率（公式）
            cell_margin = ws.cell(row=row_offset, column=4)
            cell_margin.value = f'=IF(B{row_offset}=0,0,(B{row_offset}-C{row_offset})/B{row_offset})'
            cell_margin.number_format = percentage_format
            
            # 上期毛利率
            ws.cell(row=row_offset, column=5, value=row.get('毛利率_上期', ''))
            
            # 毛利率变动（公式）
            cell_change = ws.cell(row=row_offset, column=6)
            cell_change.value = f'=D{row_offset}-E{row_offset}'
            cell_change.number_format = percentage_format
            
            # 行业平均毛利率
            ws.cell(row=row_offset, column=7, value=row.get('行业平均毛利率', ''))
            
            # 与行业差异（公式）
            cell_diff = ws.cell(row=row_offset, column=8)
            cell_diff.value = f'=D{row_offset}-G{row_offset}'
            cell_diff.number_format = percentage_format
            
            # 趋势评价
            ws.cell(row=row_offset, column=9, value=row.get('趋势评价', ''))
            
            # 审计说明
            ws.cell(row=row_offset, column=10, value=row.get('审计说明', ''))
            
            row_offset += 1
        
        # 2. 写入可比公司明细
        row_offset += 2
        ws[f'A{row_offset}'] = "可比公司明细"
        ws[f'A{row_offset}'].font = header_font
        row_offset += 1
        
        peer_headers = [
            '公司名称', '期间', '业务板块/产品', '营业收入', '营业成本', '毛利率'
        ]
        
        for col_idx, header in enumerate(peer_headers, start=1):
            cell = ws.cell(row=row_offset, column=col_idx, value=header)
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center')
        
        row_offset += 1
        
        peer_df = analysis_result.get('peer_detail', pd.DataFrame())
        
        if not peer_df.empty:
            for idx, row in peer_df.iterrows():
                ws.cell(row=row_offset, column=1, value=row['公司名称'])
                ws.cell(row=row_offset, column=2, value=row['期间'])
                ws.cell(row=row_offset, column=3, value=row['业务板块/产品'])
                ws.cell(row=row_offset, column=4, value=row['营业收入']).number_format = currency_format
                ws.cell(row=row_offset, column=5, value=row['营业成本']).number_format = currency_format
                
                # 毛利率（公式）
                cell_peer_margin = ws.cell(row=row_offset, column=6)
                cell_peer_margin.value = f'=IF(D{row_offset}=0,0,(D{row_offset}-E{row_offset})/D{row_offset})'
                cell_peer_margin.number_format = percentage_format
                
                row_offset += 1
        
        # 3. 添加边框和格式
        self._apply_styles(ws)
        
        # 4. 保存工作簿
        wb.save(output_path)
        self.logger.info(f"工作底稿已生成: {output_path}")
        
        return output_path
    
    def _apply_styles(self, ws):
        """应用单元格样式"""
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        for row in ws.iter_rows():
            for cell in row:
                cell.border = thin_border
                if cell.value and isinstance(cell.value, str):
                    cell.alignment = Alignment(horizontal='left', vertical='center')
    
    def generate_log(self, analysis_result, output_path, **kwargs):
        """
        生成日志文件
        
        Args:
            analysis_result: 分析结果
            output_path: 日志文件路径
            **kwargs: 其他参数（如数据来源等）
        """
        self.logger.info(f"开始生成日志文件: {output_path}")
        
        log_content = []
        log_content.append("=" * 80)
        log_content.append("同业毛利率对比底稿格式日志")
        log_content.append("=" * 80)
        log_content.append("")
        
        # 1. 基本信息
        log_content.append("【基本信息】")
        log_content.append(f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
        log_content.append(f"底稿文件路径: {kwargs.get('workbook_path', 'N/A')}")
        log_content.append(f"被审计单位: {kwargs.get('company_name', 'N/A')}")
        log_content.append(f"审计期间: {kwargs.get('current_period', 'N/A')}")
        log_content.append(f"比较期间: {kwargs.get('previous_period', 'N/A')}")
        log_content.append("")
        
        # 2. 参数设置
        log_content.append("【参数设置】")
        log_content.append(f"显著差异阈值: {self.threshold} 个百分点")
        log_content.append("")
        
        # 3. 数据格式说明
        log_content.append("【数据格式说明】")
        log_content.append("毛利率汇总表:")
        log_content.append("  - 业务线/产品名称: 文本类型")
        log_content.append("  - 本期营业收入: 数值类型，保留2位小数，货币格式")
        log_content.append("  - 本期营业成本: 数值类型，保留2位小数，货币格式")
        log_content.append("  - 本期毛利率: 百分比类型，保留2位小数，公式计算")
        log_content.append("  - 上期毛利率: 百分比类型，保留2位小数")
        log_content.append("  - 毛利率变动: 百分比类型，保留2位小数，公式计算")
        log_content.append("  - 行业平均毛利率: 百分比类型，保留2位小数")
        log_content.append("  - 与行业差异: 百分比类型，保留2位小数，公式计算")
        log_content.append("  - 趋势评价: 文本类型")
        log_content.append("  - 审计说明: 文本类型（空白，供审计人员填写）")
        log_content.append("")
        
        # 4. 计算公式
        log_content.append("【计算公式】")
        log_content.append("毛利率 = (营业收入 - 营业成本) / 营业收入")
        log_content.append("毛利率变动 = 本期毛利率 - 上期毛利率")
        log_content.append("与行业差异 = 本期毛利率 - 行业平均毛利率")
        log_content.append("")
        
        # 5. 数据来源
        log_content.append("【数据来源】")
        source = kwargs.get('data_source', '未指定')
        log_content.append(f"可比公司数据来源: {source}")
        log_content.append("")
        
        # 6. 异常标注
        summary_df = analysis_result.get('summary', pd.DataFrame())
        if not summary_df.empty and '趋势评价' in summary_df.columns:
            abnormal = summary_df[summary_df['趋势评价'] == '显著偏离']
            if not abnormal.empty:
                log_content.append("【异常标注】")
                log_content.append(f"发现 {len(abnormal)} 个显著偏离的业务线:")
                for _, row in abnormal.iterrows():
                    log_content.append(f"  - {row['业务线/产品名称']}: 与行业差异 {row.get('与行业差异', 'N/A')} 个百分点")
                log_content.append("")
        
        # 7. 数据局限性说明
        log_content.append("【数据局限性】")
        if kwargs.get('data_limitation'):
            log_content.append(kwargs.get('data_limitation'))
        else:
            log_content.append("无特殊局限性说明")
        log_content.append("")
        
        log_content.append("=" * 80)
        log_content.append("日志结束")
        log_content.append("=" * 80)
        
        # 写入文件
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write('\n'.join(log_content))
        
        self.logger.info(f"日志文件已生成: {output_path}")
        
        return output_path


def main():
    """主函数 - 示例用法"""
    print("="*80)
    print("同业毛利率分析工具")
    print("="*80)
    
    # 创建示例数据
    print("\n正在创建示例数据...")
    
    # 示例：被审计单位数据
    audit_data = {
        '期间': ['2026年1-6月', '2026年1-6月', '2026年1-6月', 
                '2025年1-6月', '2025年1-6月', '2025年1-6月'],
        '业务线/产品名称': ['云计算服务', '系统集成', '技术服务',
                          '云计算服务', '系统集成', '技术服务'],
        '营业收入': [5000, 3000, 2000, 4500, 2800, 1800],
        '营业成本': [3500, 2400, 1200, 3200, 2200, 1100]
    }
    
    audit_df = pd.DataFrame(audit_data)
    
    # 保存到Excel
    example_file = 'example_audit_data.xlsx'
    audit_df.to_excel(example_file, index=False)
    print(f"示例数据已保存: {example_file}")
    
    # 初始化分析器
    analyzer = PeerGrossMarginAnalyzer(threshold=10)
    
    # 加载数据
    print("\n正在加载数据...")
    loaded_df = analyzer.load_audit_data(example_file)
    
    # 输入可比公司数据
    print("\n" + "="*80)
    print("示例：请输入2-3家可比公司的数据（或输入空行跳过）")
    print("="*80)
    
    peer_df = analyzer._manual_input_peer_data()
    
    # 执行分析
    print("\n正在执行毛利率对比分析...")
    result = analyzer.analyze(
        loaded_df, 
        peer_df, 
        '2026年1-6月', 
        '2025年1-6月'
    )
    
    # 生成输出文件名
    timestamp = datetime.now().strftime('%Y%m%d')
    output_excel = f'同行业毛利率对比底稿_示例公司_2026H1_{timestamp}.xlsx'
    output_log = f'毛利率底稿格式日志_{timestamp}.log'
    
    # 生成工作底稿
    print(f"\n正在生成工作底稿: {output_excel}")
    analyzer.generate_workbook(result, output_excel)
    
    # 生成日志
    print(f"正在生成日志文件: {output_log}")
    analyzer.generate_log(
        result, 
        output_log,
        company_name='示例公司',
        current_period='2026年1-6月',
        previous_period='2025年1-6月',
        workbook_path=output_excel,
        data_source='手动输入' if peer_df.empty else '用户提供的可比公司数据',
        data_limitation='由于缺少同行业细分产品数据，本次分析按公司整体毛利率进行近似对比' if peer_df.empty else None
    )
    
    print("\n" + "="*80)
    print("分析完成！")
    print(f"工作底稿: {output_excel}")
    print(f"日志文件: {output_log}")
    print("="*80)
    
    return output_excel, output_log


if __name__ == "__main__":
    main()
