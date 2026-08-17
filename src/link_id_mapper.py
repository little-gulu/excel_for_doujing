"""
链接 ID → 广告包名映射逻辑

规则：
- 20260803 及之前：链接 ID 2048/2049/2050/2051 → 全部是 iOS (com.taobao.fleamarket)
- 20260804 开始：
  - 2048 → iOS (com.taobao.fleamarket)
  - 2049 → 安卓 (com.taobao.idlefish)
  - 2050/2051 → iOS (com.taobao.fleamarket)（历史兼容）
"""
from typing import Dict, Optional


class LinkIdMapper:
    """链接 ID 到广告包名的映射器"""
    
    # 分界日期
    SPLIT_DATE = 20260803
    
    # 20260804 开始的映射规则
    AFTER_0804_MAPPING: Dict[int, str] = {
        2048: "com.taobao.fleamarket",  # iOS
        2049: "com.taobao.idlefish",     # 安卓
        2050: "com.taobao.fleamarket",   # 历史兼容
        2051: "com.taobao.fleamarket",   # 历史兼容
    }
    
    # 默认广告包名（20260803 及之前，或未知链接 ID）
    DEFAULT_PACKAGE = "com.taobao.fleamarket"
    
    def __init__(self, split_date: int = SPLIT_DATE):
        """
        初始化映射器
        
        Args:
            split_date: 分界日期，格式 YYYYMMDD
        """
        self.split_date = split_date
    
    def get_package_name(self, link_id: int, partition_date: int) -> str:
        """
        根据链接 ID 和分区日期获取广告包名
        
        Args:
            link_id: 链接 ID（如 2048, 2049 等）
            partition_date: 分区日期（格式 YYYYMMDD，如 20260804）
            
        Returns:
            广告包名（如 com.taobao.fleamarket 或 com.taobao.idlefish）
        """
        # 20260803 及之前：全部是 iOS
        if partition_date <= self.split_date:
            return self.DEFAULT_PACKAGE
        
        # 20260804 开始：按映射规则
        return self.AFTER_0804_MAPPING.get(link_id, self.DEFAULT_PACKAGE)
    
    def get_link_ids_for_package(self, package_name: str, partition_date: int) -> list:
        """
        根据广告包名和日期获取对应的链接 ID 列表
        
        Args:
            package_name: 广告包名
            partition_date: 分区日期（格式 YYYYMMDD）
            
        Returns:
            链接 ID 列表
        """
        if partition_date <= self.split_date:
            # 20260803 及之前：所有链接 ID 都映射到 iOS
            if package_name == "com.taobao.fleamarket":
                return [2048, 2049, 2050, 2051]
            return []
        
        # 20260804 开始：反向查找
        result = []
        for link_id, pkg in self.AFTER_0804_MAPPING.items():
            if pkg == package_name:
                result.append(link_id)
        return result
    
    def add_link_id_mapping(self, link_id: int, package_name: str, after_date: int = None):
        """
        添加或更新链接 ID 映射（用于扩展新项目）
        
        Args:
            link_id: 链接 ID
            package_name: 广告包名
            after_date: 生效日期（格式 YYYYMMDD），None 表示使用默认分界日期
        """
        if after_date is None:
            after_date = self.split_date
        
        # 更新映射规则
        self.AFTER_0804_MAPPING[link_id] = package_name


# 便捷函数
def link_id_to_package(link_id: int, partition_date: int) -> str:
    """
    便捷函数：链接 ID 转广告包名
    
    Args:
        link_id: 链接 ID
        partition_date: 分区日期（格式 YYYYMMDD）
        
    Returns:
        广告包名
    """
    mapper = LinkIdMapper()
    return mapper.get_package_name(link_id, partition_date)
