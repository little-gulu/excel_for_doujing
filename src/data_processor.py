"""
数据合并与计算器 - 合并 Excel 和数仓数据，计算核心指标
"""
import numpy as np
import pandas as pd
from typing import Dict, Any, Optional

from .link_id_mapper import LinkIdMapper


class DataProcessor:
    """数据合并与计算器"""
    
    def __init__(self, link_id_mapper: Optional[LinkIdMapper] = None):
        """
        初始化数据处理器
        
        Args:
            link_id_mapper: 链接 ID 映射器（None 则使用默认）
        """
        self.link_id_mapper = link_id_mapper or LinkIdMapper()
    
    def add_package_name_column(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        添加广告包名列（根据链接 ID 和分区日期）
        
        Args:
            df: DataFrame（必须包含"分区"和"链接 id"列）
            
        Returns:
            添加了"ad_package_name"列的 DataFrame
        """
        def get_package(row):
            partition_date = int(row["分区"])
            link_id = int(row["链接 id"])
            return self.link_id_mapper.get_package_name(link_id, partition_date)
        
        df = df.copy()
        df["ad_package_name"] = df.apply(get_package, axis=1)
        return df
    
    def merge_with_starrocks(
        self,
        excel_df: pd.DataFrame,
        starrocks_df: pd.DataFrame,
    ) -> pd.DataFrame:
        """
        合并 Excel 数据和数仓数据
        
        Args:
            excel_df: Excel 数据（包含"分区"、"链接 id"、"ad_package_name"、"uv"等列）
            starrocks_df: 数仓数据（包含"timed"、"ad_package_name"、"cost"、"conv2"列）
            
        Returns:
            合并后的 DataFrame
        """
        # 准备 Excel 数据：按 分区 + 广告包名 分组聚合
        excel_df = excel_df.copy()
        excel_df["timed"] = excel_df["分区"].astype(str)  # 用于合并的键
        
        # 按 分区 + 广告包名 聚合
        excel_agg = excel_df.groupby(["timed", "ad_package_name"], as_index=False).agg({
            "链接 id": "first",  # 保留一个链接 ID 用于标识
            "uv": "sum",
            "结算单价": "first",
            "结算比例": "first",
            # 其他基础信息列取第一行
            "任务 id": "first",
            "渠道": "first",
            "代理名称": "first",
            "广告 id": "first",
            "类目 id": "first",
            "发布 uv": "sum",
            "购买 uv": "sum",
            "留存 uv": "sum",
            "质量分": "first",
        })
        
        # 准备数仓数据
        starrocks_df = starrocks_df.copy()
        starrocks_df["timed"] = starrocks_df["timed"].astype(str)
        
        # 合并（左连接，以 Excel 数据为准）
        merged = excel_agg.merge(
            starrocks_df[["timed", "ad_package_name", "cost", "conv2"]],
            on=["timed", "ad_package_name"],
            how="left"
        )
        
        # 填充空值
        merged["cost"] = merged["cost"].fillna(0.0)
        merged["conv2"] = merged["conv2"].fillna(0)
        
        return merged
    
    def calculate_metrics(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        计算核心指标
        
        计算公式：
        - 结算金额 = 结算单价 × uv
        - 消耗金额 = cost（来自数仓）
        - 回传 = conv2（来自数仓）
        - 结算认可率 = uv / conv2
        - 盈亏金额 = 结算金额 - 消耗金额
        - 实际 cpa = 消耗金额 / conv2
        
        Args:
            df: DataFrame（包含 uv、结算单价、cost、conv2 列）
            
        Returns:
            添加了计算列的 DataFrame
        """
        df = df.copy()
        
        # 结算金额 = 结算单价 × uv
        df["结算金额"] = df["结算单价"] * df["uv"]
        
        # 消耗金额 = cost
        df["消耗金额"] = df["cost"]
        
        # 回传 = conv2
        df["回传"] = df["conv2"]
        
        # 结算认可率 = uv / conv2
        df["结算认可率"] = df.apply(
            lambda row: row["uv"] / row["conv2"] if row["conv2"] > 0 else 0.0,
            axis=1
        )
        
        # 盈亏金额 = 结算金额 - 消耗金额
        df["盈亏金额"] = df["结算金额"] - df["消耗金额"]
        
        # 实际 cpa = 消耗金额 / conv2
        df["实际 cpa"] = df.apply(
            lambda row: row["消耗金额"] / row["conv2"] if row["conv2"] > 0 else 0.0,
            axis=1
        )
        
        # 四舍五入
        df["结算金额"] = df["结算金额"].round(6)
        df["消耗金额"] = df["消耗金额"].round(6)
        df["结算认可率"] = df["结算认可率"].round(6)
        df["盈亏金额"] = df["盈亏金额"].round(6)
        df["实际 cpa"] = df["实际 cpa"].round(6)
        
        return df
    
    def process(
        self,
        excel_df: pd.DataFrame,
        starrocks_df: pd.DataFrame,
    ) -> pd.DataFrame:
        """
        完整处理流程
        
        Args:
            excel_df: Excel 数据
            starrocks_df: 数仓数据
            
        Returns:
            处理后的 DataFrame（包含所有计算列）
        """
        # 1. 添加广告包名列
        df = self.add_package_name_column(excel_df)
        
        # 2. 合并数仓数据
        df = self.merge_with_starrocks(df, starrocks_df)
        
        # 3. 计算核心指标
        df = self.calculate_metrics(df)
        
        return df
    
    def prepare_for_export(self, df: pd.DataFrame) -> pd.DataFrame:
        """
        准备导出到 Excel 的数据格式
        
        调整列顺序，使其与目标 Excel 的列顺序一致
        
        Args:
            df: 处理后的 DataFrame
            
        Returns:
            调整列顺序后的 DataFrame
        """
        # 目标列顺序（A-W）
        target_columns = [
            "分区", "任务 id", "渠道", "代理名称", "广告 id", "类目 id", "链接 id",
            "uv", "发布 uv", "发布率", "购买 uv", "购买率", "留存 uv", "留存率",
            "质量分", "结算单价", "结算比例",
            "结算金额", "消耗金额", "回传", "结算认可率", "盈亏金额", "实际 cpa"
        ]
        
        # 从 timed 恢复分区（如果需要）
        df = df.copy()
        if "timed" in df.columns and "分区" not in df.columns:
            df["分区"] = df["timed"]
        
        # 选择存在的列
        available_columns = [col for col in target_columns if col in df.columns]
        
        return df[available_columns]
