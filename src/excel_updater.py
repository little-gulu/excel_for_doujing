"""
Excel 更新器 - 更新目标 Excel 文件，应用条件格式
"""
import os
from pathlib import Path
from typing import List, Optional, Dict, Any

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter


class ExcelUpdater:
    """Excel 更新器 - 负责将处理后的数据写入目标 Excel"""
    
    # 列字母映射
    COLUMN_LETTERS = {
        "分区": "A", "任务 id": "B", "渠道": "C", "代理名称": "D", "广告 id": "E",
        "类目 id": "F", "链接 id": "G", "uv": "H", "发布 uv": "I", "发布率": "J",
        "购买 uv": "K", "购买率": "L", "留存 uv": "M", "留存率": "N", "质量分": "O",
        "结算单价": "P", "结算比例": "Q",
        "结算金额": "R", "消耗金额": "S", "回传": "T", "结算认可率": "U",
        "盈亏金额": "V", "实际 cpa": "W"
    }
    
    # 条件格式颜色
    RED_FILL = PatternFill(start_color="FFFFC7CE", fill_type="solid")  # 亏损
    GREEN_FILL = PatternFill(start_color="FFC6EFCE", fill_type="solid")  # 盈利
    
    # 表头样式
    HEADER_FONT = Font(bold=True, color="FFFFFF")
    HEADER_FILL = PatternFill(start_color="FF7F7F7F", fill_type="solid")
    HEADER_ALIGNMENT = Alignment(horizontal="center", vertical="center")
    
    def __init__(self, target_path: str, unique_keys: Optional[List[str]] = None):
        """
        初始化 Excel 更新器
        
        Args:
            target_path: 目标 Excel 文件路径
            unique_keys: 唯一键列名列表（用于覆盖更新），默认 ["分区", "链接 id"]
        """
        self.target_path = Path(target_path)
        self.unique_keys = unique_keys or ["分区", "链接 id"]
        self.wb = None
    
    def _create_header_style(self):
        """创建表头样式"""
        return {
            "font": self.HEADER_FONT,
            "fill": self.HEADER_FILL,
            "alignment": self.HEADER_ALIGNMENT
        }
    
    def _apply_conditional_formatting(self, ws, df: pd.DataFrame, data_start_row: int = 2):
        """
        应用条件格式（盈亏金额列红绿）
        
        Args:
            ws: Worksheet 对象
            df: DataFrame
            data_start_row: 数据起始行号
        """
        # 找到盈亏金额列（V 列）
        profit_col = "V"
        
        for row_idx in range(data_start_row, data_start_row + len(df)):
            cell = ws[f"{profit_col}{row_idx}"]
            value = cell.value
            
            if value is not None:
                if value < 0:
                    cell.fill = self.RED_FILL
                elif value > 0:
                    cell.fill = self.GREEN_FILL
    
    def _write_data(self, ws, df: pd.DataFrame, data_start_row: int = 2):
        """
        写入数据到 Worksheet
        
        Args:
            ws: Worksheet 对象
            df: DataFrame
            data_start_row: 数据起始行号
        """
        for row_idx, row in enumerate(df.values, start=data_start_row):
            for col_idx, value in enumerate(row, start=1):
                cell = ws.cell(row=row_idx, column=col_idx, value=value)
    
    def update(self, df: pd.DataFrame, sheet_name: str = "结算认可率", data_start_row: int = 2):
        """
        更新目标 Excel
        
        逻辑：
        1. 读取现有数据
        2. 找出需要覆盖的行（唯一键匹配）
        3. 保留不冲突的行
        4. 合并新数据
        5. 写入 Excel 并应用条件格式
        
        Args:
            df: 要写入的 DataFrame
            sheet_name: Sheet 名称
            data_start_row: 数据起始行号
        """
        # 创建唯一键
        def make_unique_key(row):
            return "-".join(str(row[key]) for key in self.unique_keys)
        
        df = df.copy()
        df["_unique_key"] = df.apply(make_unique_key, axis=1)
        
        # 读取现有数据
        existing_df = None
        if self.target_path.exists():
            try:
                existing_df = pd.read_excel(self.target_path, sheet_name=sheet_name)
                existing_df["_unique_key"] = existing_df.apply(make_unique_key, axis=1)
            except Exception:
                existing_df = None
        
        if existing_df is not None and len(existing_df) > 0:
            # 找出需要覆盖的行
            existing_keys = set(existing_df["_unique_key"])
            new_keys = set(df["_unique_key"])
            
            # 保留不冲突的行
            to_keep = existing_df[~existing_df["_unique_key"].isin(new_keys)]
            
            # 合并
            final_df = pd.concat([to_keep, df], ignore_index=True)
        else:
            final_df = df
        
        # 删除唯一键列
        final_df = final_df.drop(columns=["_unique_key"])
        
        # 写入 Excel
        self._write_to_excel(final_df, sheet_name, data_start_row)
    
    def _write_to_excel(self, df: pd.DataFrame, sheet_name: str, data_start_row: int = 2):
        """
        写入 Excel 文件
        
        Args:
            df: DataFrame
            sheet_name: Sheet 名称
            data_start_row: 数据起始行号
        """
        # 创建或加载 Workbook
        if self.target_path.exists():
            self.wb = load_workbook(self.target_path)
        else:
            from openpyxl import Workbook
            self.wb = Workbook()
        
        # 获取或创建 Sheet
        if sheet_name in self.wb.sheetnames:
            ws = self.wb[sheet_name]
            # 清空现有数据（保留表头）
            for row in ws.iter_rows(min_row=data_start_row, values_only=False):
                for cell in row:
                    cell.value = None
        else:
            ws = self.wb.create_sheet(sheet_name)
        
        # 写入表头（如果不存在）
        header_row = ws.iter_rows(min_row=1, max_row=1, values_only=True)
        headers_exist = any(cell is not None for row in header_row for cell in row)
        
        if not headers_exist:
            columns = [col for col in df.columns if col != "_unique_key"]
            for col_idx, col_name in enumerate(columns, start=1):
                cell = ws.cell(row=1, column=col_idx, value=col_name)
                cell.font = self.HEADER_FONT
                cell.fill = self.HEADER_FILL
                cell.alignment = self.HEADER_ALIGNMENT
        
        # 写入数据
        self._write_data(ws, df, data_start_row)
        
        # 应用条件格式
        self._apply_conditional_formatting(ws, df, data_start_row)
        
        # 调整列宽
        self._auto_adjust_column_width(ws, df)
        
        # 保存
        self.wb.save(self.target_path)
        self.wb.close()
        self.wb = None
    
    def _auto_adjust_column_width(self, ws, df: pd.DataFrame):
        """
        自动调整列宽
        
        Args:
            ws: Worksheet 对象
            df: DataFrame
        """
        column_widths = {}
        
        # 计算表头宽度
        for col in df.columns:
            column_widths[col] = len(str(col))
        
        # 计算数据宽度
        for col in df.columns:
            max_width = df[col].astype(str).str.len().max()
            if max_width > column_widths.get(col, 0):
                column_widths[col] = max_width
        
        # 应用列宽（限制最大最小宽度）
        for col_idx, col in enumerate(df.columns, start=1):
            width = min(max(column_widths.get(col, 10), 8), 50)
            ws.column_dimensions[get_column_letter(col_idx)].width = width


class TemplateGenerator:
    """Excel 模板生成器"""
    
    # 表头列名
    HEADERS = [
        "分区", "任务 id", "渠道", "代理名称", "广告 id", "类目 id", "链接 id",
        "uv", "发布 uv", "发布率", "购买 uv", "购买率", "留存 uv", "留存率",
        "质量分", "结算单价", "结算比例",
        "结算金额", "消耗金额", "回传", "结算认可率", "盈亏金额", "实际 cpa"
    ]
    
    def generate(self, output_path: str, sheet_name: str = "结算认可率"):
        """
        生成空白模板
        
        Args:
            output_path: 输出文件路径
            sheet_name: Sheet 名称
        """
        from openpyxl import Workbook
        
        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name
        
        # 写入表头
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="FF7F7F7F", fill_type="solid")
        header_alignment = Alignment(horizontal="center", vertical="center")
        
        for col_idx, header in enumerate(self.HEADERS, start=1):
            cell = ws.cell(row=1, column=col_idx, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
        
        # 调整列宽
        for col_idx, header in enumerate(self.HEADERS, start=1):
            width = max(len(header), 10)
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        
        # 保存
        wb.save(output_path)
        wb.close()
