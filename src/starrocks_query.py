"""
StarRocks 数仓查询器 - 查询 cost 和 conv2 数据
"""
import os
import re
import json
from pathlib import Path
from typing import List, Dict, Any, Optional, Tuple
from datetime import datetime, timedelta

import pandas as pd
from sqlalchemy import create_engine


def get_starrocks_dsn() -> str:
    """
    获取 StarRocks 连接串
    
    优先级：
    1. 环境变量 STARROCKS_DSN
    2. 环境变量 STARROCKS_DSN_FILE 指向的文件
    3. 默认文件 /home/dev_fz/dsp-ai/local_dev/starrocks_dsn
    4. 从已有 notebook 中提取
    
    Returns:
        StarRocks MySQL 连接串
    """
    # 1. 环境变量
    dsn = os.environ.get("STARROCKS_DSN")
    if dsn:
        return dsn
    
    # 2. 环境变量指向的文件
    dsn_file = os.environ.get("STARROCKS_DSN_FILE")
    if dsn_file and Path(dsn_file).exists():
        text = Path(dsn_file).read_text(encoding="utf-8").strip()
        if text:
            return text
    
    # 3. 默认文件
    default_dsn_file = Path("/home/dev_fz/dsp-ai/local_dev/starrocks_dsn")
    if default_dsn_file.exists():
        text = default_dsn_file.read_text(encoding="utf-8").strip()
        if text:
            return text
    
    # 4. 从已有 notebook 中提取
    source_notebooks = [
        "/home/dev_fz/dsp-ai/account_ad_package_revenue.ipynb",
        "/home/dev_fz/fixed_package_roi_20260801_20260809.ipynb",
        "/home/dev_fz/固定广告 + 媒体分析转化.ipynb",
        "/home/dev_fz/开屏_imp_vs_code0 排查_10001350_20260806.ipynb",
    ]
    pattern = re.compile(r"mysql\+pymysql://[^\s\"]+")
    for notebook_path in source_notebooks:
        p = Path(notebook_path)
        if not p.exists():
            continue
        text = json.dumps(json.loads(p.read_text(encoding="utf-8")), ensure_ascii=False)
        match = pattern.search(text)
        if match:
            return match.group(0)
    
    raise RuntimeError("未找到 StarRocks 连接串。请设置 STARROCKS_DSN 或 STARROCKS_DSN_FILE。")


class StarRocksQuery:
    """StarRocks 数仓查询器"""
    
    def __init__(self, dsn: Optional[str] = None):
        """
        初始化查询器
        
        Args:
            dsn: StarRocks 连接串（None 则自动获取）
        """
        self.dsn = dsn or get_starrocks_dsn()
        self.engine = create_engine(self.dsn)
    
    def read_sql(self, sql: str) -> pd.DataFrame:
        """
        执行 SQL 查询
        
        Args:
            sql: SQL 语句
            
        Returns:
            查询结果 DataFrame
        """
        with self.engine.connect() as conn:
            return pd.read_sql(sql, conn)
    
    def query_cost_conv2(
        self,
        account_id: int,
        ad_package_names: List[str],
        date_start: str,
        date_end: str,
    ) -> pd.DataFrame:
        """
        查询指定日期范围内的 cost 和 conv2 数据
        
        按 日期 + 广告包名 分组聚合
        
        Args:
            account_id: 账户 ID（如 10001390）
            ad_package_names: 广告包名列表（如 ["com.taobao.fleamarket", "com.taobao.idlefish"]）
            date_start: 开始日期（格式 YYYY-MM-DD）
            date_end: 结束日期（格式 YYYY-MM-DD）
            
        Returns:
            DataFrame 包含 timed, ad_package_name, cost, conv2 列
        """
        # 构建广告包名列表 SQL
        package_list = ", ".join(f"'{pkg}'" for pkg in ad_package_names)
        
        # 查询 conv2（从转化表）
        conv_sql = f"""
        SELECT
            DATE(conv_timedt) AS timed,
            ad_package_name,
            COUNT(1) AS conv2
        FROM dwd.dwd_10m_dsp_convert_attr_detail
        WHERE account_id = {account_id}
          AND ad_package_name IN ({package_list})
          AND conv_timedt >= CAST('{date_start}' AS DATETIME)
          AND conv_timedt < DATE_ADD(CAST('{date_end}' AS DATETIME), INTERVAL 1 DAY)
        GROUP BY DATE(conv_timedt), ad_package_name
        """
        
        # 查询 cost（从曝光表）
        cost_sql = f"""
        SELECT
            DATE(imp_timedt) AS timed,
            ad_package_name,
            SUM(IFNULL(dsp_cost, 0)) AS cost
        FROM dwd.dwd_10m_dsp_imp_detail
        WHERE account_id = {account_id}
          AND ad_package_name IN ({package_list})
          AND imp_timedt >= CAST('{date_start}' AS DATETIME)
          AND imp_timedt < DATE_ADD(CAST('{date_end}' AS DATETIME), INTERVAL 1 DAY)
        GROUP BY DATE(imp_timedt), ad_package_name
        """
        
        # 执行查询
        conv_df = self.read_sql(conv_sql)
        cost_df = self.read_sql(cost_sql)
        
        # 合并（外连接）
        if conv_df.empty and cost_df.empty:
            return pd.DataFrame(columns=["timed", "ad_package_name", "cost", "conv2"])
        
        # 以 cost_df 为基准左连接（因为消耗数据更稳定）
        if cost_df.empty:
            merged = conv_df.copy()
            merged["cost"] = 0.0
        else:
            merged = cost_df.copy()
            if not conv_df.empty:
                merged = merged.merge(conv_df, on=["timed", "ad_package_name"], how="left")
            else:
                merged["conv2"] = 0
        
        # 填充空值
        merged["cost"] = merged["cost"].fillna(0.0)
        merged["conv2"] = merged["conv2"].fillna(0.0)
        
        # 转换类型
        merged["cost"] = merged["cost"].round(6)
        merged["conv2"] = merged["conv2"].astype(int)
        
        return merged
    
    def get_date_range(self, days_before_start: int = 1, days_before_end: int = 8) -> Tuple[str, str]:
        """
        获取查询日期范围（相对于运行日期）
        
        Args:
            days_before_start: 开始日期是运行日期前几天
            days_before_end: 结束日期是运行日期前几天
            
        Returns:
            (date_start, date_end) 元组，格式 YYYY-MM-DD
        """
        today = datetime.now()
        date_end = today - timedelta(days=days_before_start)
        date_start = today - timedelta(days=days_before_end)
        
        return date_start.strftime("%Y-%m-%d"), date_end.strftime("%Y-%m-%d")
