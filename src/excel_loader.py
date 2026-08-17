"""
Excel 解析器 - 读取广告主提供的 Excel 文件，提取基础信息列
"""
import pandas as pd
from pathlib import Path
from typing import List, Optional, Dict, Any


class ExcelLoader:
    """广告主 Excel 加载器"""
    
    # 基础信息列（A-Q 列）
    BASE_COLUMNS = [
        "分区", "任务 id", "渠道", "代理名称", "广告 id", "类目 id", "链接 id",
        "uv", "发布 uv", "发布率", "购买 uv", "购买率", "留存 uv", "留存率",
        "质量分", "结算单价", "结算比例"
    ]
    
    def __init__(self, file_path: str):
        """
        初始化 Excel 加载器
        
        Args:
            file_path: 广告主 Excel 文件路径
        """
        self.file_path = Path(file_path)
        if not self.file_path.exists():
            raise FileNotFoundError(f"Excel 文件不存在：{file_path}")
        
        self.wb = None
        self.sheet_names: List[str] = []
    
    def list_sheets(self) -> List[str]:
        """列出所有 Sheet 名称"""
        import openpyxl
        self.wb = openpyxl.load_workbook(self.file_path, read_only=True)
        self.sheet_names = self.wb.sheetnames
        self.wb.close()
        self.wb = None
        return self.sheet_names
    
    def load_sheet(self, sheet_name: str) -> pd.DataFrame:
        """
        加载指定 Sheet 的数据
        
        Args:
            sheet_name: Sheet 名称
            
        Returns:
            DataFrame 包含所有列的原始数据
        """
        import openpyxl
        self.wb = openpyxl.load_workbook(self.file_path, read_only=True)
        ws = self.wb[sheet_name]
        
        # 读取所有行
        data = []
        headers = None
        for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if row_idx == 1:
                headers = row
            else:
                data.append(row)
        
        self.wb.close()
        self.wb = None
        
        if not headers:
            return pd.DataFrame()
        
        df = pd.DataFrame(data, columns=headers)
        return df
    
    def extract_base_columns(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        提取基础信息列（A-Q 列）
        
        Args:
            df: 原始 DataFrame
            
        Returns:
            只包含基础信息列的 DataFrame
        """
        # 检查列是否存在
        available_cols = [col for col in self.BASE_COLUMNS if col in df.columns]
        
        if not available_cols:
            # 如果列名不匹配，尝试按位置获取前 17 列（A-Q）
            if len(df.columns) >= 17:
                return df.iloc[:, :17]
            return df
        
        return df[available_cols].copy()
    
    def filter_link_ids(self, df: pd.DataFrame, link_ids: List[int]) -> pd.DataFrame:
        """
        筛选指定的链接 ID
        
        Args:
            df: DataFrame
            link_ids: 需要保留的链接 ID 列表
            
        Returns:
            筛选后的 DataFrame
        """
        if "链接 id" not in df.columns:
            # 尝试按位置获取（G 列，索引 6）
            if len(df.columns) > 6:
                return df[df.iloc[:, 6].isin(link_ids)]
            return df
        
        return df[df["链接 id"].isin(link_ids)].copy()
    
    def aggregate_by_partition_link(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        按分区 + 链接 id 聚合数据
        
        同一分区 + 链接 id 的多行合并，uv 求和，其他列取第一行
        
        Args:
            df: DataFrame
            
        Returns:
            聚合后的 DataFrame
        """
        # 确定分区和链接 id 列
        partition_col = "分区" if "分区" in df.columns else df.columns[0]
        link_id_col = "链接 id" if "链接 id" in df.columns else df.columns[6]
        
        # 数值列求和，其他列取第一行
        numeric_cols = df.select_dtypes(include=['number']).columns.tolist()
        
        # 构建聚合字典
        agg_dict = {}
        for col in df.columns:
            if col in [partition_col, link_id_col]:
                agg_dict[col] = 'first'
            elif col in numeric_cols:
                agg_dict[col] = 'sum'
            else:
                agg_dict[col] = 'first'
        
        aggregated = df.groupby([partition_col, link_id_col], as_index=False).agg(agg_dict)
        return aggregated
    
    def load_and_process(self, sheet_name: str, link_ids: Optional[List[int]] = None) -> pd.DataFrame:
        """
        加载并处理 Excel 数据
        
        Args:
            sheet_name: Sheet 名称
            link_ids: 需要筛选的链接 ID 列表（None 表示不筛选）
            
        Returns:
            处理后的 DataFrame（已按分区 + 链接 id 聚合）
        """
        # 加载 Sheet
        df = self.load_sheet(sheet_name)
        
        # 提取基础信息列
        df = self.extract_base_columns(df)
        
        # 筛选链接 ID
        if link_ids:
            df = self.filter_link_ids(df, link_ids)
        
        # 聚合
        df = self.aggregate_by_partition_link(df)
        
        return df
