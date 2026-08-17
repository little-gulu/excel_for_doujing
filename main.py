#!/usr/bin/env python3
"""
结算认可率自动化服务 - 主入口（纯 CLI 版本）

功能：
1. 读取广告主提供的 Excel 文件
2. 筛选指定链接 ID 的数据
3. 查询 StarRocks 数仓获取 cost 和 conv2
4. 计算结算金额、结算认可率、盈亏金额等指标
5. 更新目标 Excel 文件（覆盖更新）

用法：
    python main.py              # 交互式 CLI 模式
    python main.py --help       # 显示帮助
"""
import sys
import argparse
import logging
from pathlib import Path
from datetime import datetime
from typing import Dict, Any, Optional

# 添加项目路径
project_root = Path(__file__).parent
sys.path.insert(0, str(project_root))

from src.excel_loader import ExcelLoader
from src.link_id_mapper import LinkIdMapper
from src.starrocks_query import StarRocksQuery
from src.data_processor import DataProcessor
from src.excel_updater import ExcelUpdater, TemplateGenerator


# 配置日志
log_dir = project_root / "logs"
log_dir.mkdir(exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    handlers=[
        logging.FileHandler(log_dir / "service.log", encoding="utf-8"),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


class SettlementService:
    """结算认可率自动化服务"""
    
    def __init__(self, config: Dict[str, Any]):
        """
        初始化服务
        
        Args:
            config: 配置字典
        """
        self.config = config
        self.link_id_mapper = LinkIdMapper()
        self.starrocks_query = StarRocksQuery()
        self.data_processor = DataProcessor(self.link_id_mapper)
        
        # 广告包名列表（固定）
        self.ad_package_names = ["com.taobao.fleamarket", "com.taobao.idlefish"]
    
    def run(self) -> bool:
        """
        运行服务
        
        Returns:
            是否成功
        """
        try:
            logger.info("=" * 60)
            logger.info("结算认可率自动化服务启动")
            logger.info("=" * 60)
            
            # 1. 加载配置
            excel_path = self.config["excel_path"]
            target_path = self.config["target_path"]
            sheet_name = self.config.get("sheet_name", "Sheet1")
            link_ids = self.config["link_ids"]
            account_id = self.config.get("account_id", 10001390)
            days_before_start = self.config.get("days_before_start", 1)
            days_before_end = self.config.get("days_before_end", 8)
            
            logger.info(f"广告主 Excel: {excel_path}")
            logger.info(f"目标 Excel: {target_path}")
            logger.info(f"Sheet 名称：{sheet_name}")
            logger.info(f"链接 ID: {link_ids}")
            logger.info(f"账户 ID: {account_id}")
            logger.info(f"查询日期范围：运行日期 -{days_before_end} 天 至 运行日期 -{days_before_start} 天")
            
            # 2. 读取广告主 Excel
            logger.info("步骤 1: 读取广告主 Excel...")
            loader = ExcelLoader(excel_path)
            
            # 列出所有 Sheet
            sheets = loader.list_sheets()
            logger.info(f"Excel 中的 Sheet: {sheets}")
            
            # 如果指定 Sheet 不存在，使用第一个
            if sheet_name not in sheets:
                logger.warning(f"Sheet '{sheet_name}' 不存在，使用第一个 Sheet: {sheets[0]}")
                sheet_name = sheets[0]
            
            # 加载并处理数据
            excel_df = loader.load_and_process(sheet_name, link_ids)
            logger.info(f"从 Excel 加载了 {len(excel_df)} 行数据")
            
            if excel_df.empty:
                logger.error("Excel 数据为空，请检查链接 ID 过滤条件")
                return False
            
            # 3. 查询数仓
            logger.info("步骤 2: 查询 StarRocks 数仓...")
            date_start, date_end = self.starrocks_query.get_date_range(
                days_before_start, days_before_end
            )
            logger.info(f"查询日期范围：{date_start} 至 {date_end}")
            
            starrocks_df = self.starrocks_query.query_cost_conv2(
                account_id=account_id,
                ad_package_names=self.ad_package_names,
                date_start=date_start,
                date_end=date_end,
            )
            logger.info(f"从数仓查询了 {len(starrocks_df)} 行数据")
            
            if starrocks_df.empty:
                logger.warning("数仓查询结果为空，可能没有对应日期的数据")
            
            # 4. 合并数据并计算指标
            logger.info("步骤 3: 合并数据并计算指标...")
            result_df = self.data_processor.process(excel_df, starrocks_df)
            logger.info(f"处理后数据：{len(result_df)} 行")
            
            # 5. 准备导出格式
            result_df = self.data_processor.prepare_for_export(result_df)
            
            # 6. 更新目标 Excel
            logger.info("步骤 4: 更新目标 Excel...")
            updater = ExcelUpdater(target_path, unique_keys=["分区", "链接 id"])
            updater.update(result_df, sheet_name="结算认可率", data_start_row=2)
            logger.info(f"已更新目标 Excel: {target_path}")
            
            # 7. 输出汇总统计
            logger.info("=" * 60)
            logger.info("处理完成！汇总统计:")
            
            if not result_df.empty:
                total_uv = result_df["uv"].sum()
                total_cost = result_df["消耗金额"].sum()
                total_conv2 = result_df["回传"].sum()
                total_settlement = result_df["结算金额"].sum()
                total_profit = result_df["盈亏金额"].sum()
                
                logger.info(f"  总 UV: {total_uv:,.0f}")
                logger.info(f"  总消耗金额：{total_cost:,.2f} 元")
                logger.info(f"  总回传 (conv2): {total_conv2:,.0f}")
                logger.info(f"  总结算金额：{total_settlement:,.2f} 元")
                logger.info(f"  总盈亏金额：{total_profit:,.2f} 元")
                
                if total_conv2 > 0:
                    logger.info(f"  整体结算认可率：{total_uv / total_conv2:.4f}")
            
            logger.info("=" * 60)
            return True
            
        except Exception as e:
            logger.exception(f"服务运行失败：{e}")
            return False


def print_banner():
    """打印欢迎横幅"""
    print("\n" + "=" * 60)
    print(" " * 18 + "结算认可率自动化服务")
    print(" " * 25 + "v1.1.0")
    print("=" * 60 + "\n")


def interactive_cli() -> Optional[Dict[str, Any]]:
    """
    交互式 CLI 配置
    
    Returns:
        配置字典或 None
    """
    print_banner()
    
    try:
        # 1. 广告主 Excel 路径
        print("请按提示输入配置项（直接回车使用默认值）\n")
        
        excel_path = input("1. 广告主 Excel 路径: ").strip()
        if not excel_path:
            print("❌ Excel 路径不能为空")
            return None
        
        if not Path(excel_path).exists():
            print(f"❌ 文件不存在：{excel_path}")
            return None
        
        # 2. 目标 Excel 路径
        target_path = input("2. 目标 Excel 路径: ").strip()
        if not target_path:
            print("❌ 目标路径不能为空")
            return None
        
        # 3. Sheet 名称
        sheet_name = input("3. Sheet 名称 (默认: Sheet1): ").strip() or "Sheet1"
        
        # 4. 账户 ID
        account_id_str = input("4. 账户 ID (默认: 10001390): ").strip() or "10001390"
        try:
            account_id = int(account_id_str)
        except ValueError:
            print(f"❌ 账户 ID 必须是整数：{account_id_str}")
            return None
        
        # 5. 链接 ID 列表
        link_ids_str = input("5. 链接 ID 列表 (默认: 2048,2049,2050,2051): ").strip() or "2048,2049,2050,2051"
        try:
            link_ids = [int(x.strip()) for x in link_ids_str.split(",") if x.strip()]
            if not link_ids:
                print("❌ 链接 ID 列表不能为空")
                return None
        except ValueError:
            print(f"❌ 链接 ID 格式错误：{link_ids_str}")
            return None
        
        # 6. 日期范围
        days_start_str = input("6. 查询开始日期 -N 天 (默认: 1): ").strip() or "1"
        days_end_str = input("7. 查询结束日期 -N 天 (默认: 8): ").strip() or "8"
        
        try:
            days_start = int(days_start_str)
            days_end = int(days_end_str)
        except ValueError:
            print(f"❌ 日期必须是整数")
            return None
        
        # 确认配置
        print("\n" + "-" * 40)
        print("配置确认:")
        print(f"  广告主 Excel: {excel_path}")
        print(f"  目标 Excel: {target_path}")
        print(f"  Sheet: {sheet_name}")
        print(f"  账户 ID: {account_id}")
        print(f"  链接 ID: {link_ids}")
        print(f"  查询范围：运行日期 -{days_end} 天 至 -{days_start} 天")
        print("-" * 40 + "\n")
        
        confirm = input("确认运行？(y/n): ").strip().lower()
        if confirm != 'y':
            print("已取消")
            return None
        
        return {
            "excel_path": excel_path,
            "target_path": target_path,
            "sheet_name": sheet_name,
            "link_ids": link_ids,
            "account_id": account_id,
            "days_before_start": days_start,
            "days_before_end": days_end,
        }
        
    except KeyboardInterrupt:
        print("\n\n❌ 已取消")
        return None
    except Exception as e:
        print(f"\n❌ 错误：{e}")
        return None


def main():
    """主函数"""
    parser = argparse.ArgumentParser(
        description="结算认可率自动化服务（纯 CLI 版本）",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  python main.py                      # 交互式 CLI 模式
  python main.py --excel xxx.xlsx --target yyy.xlsx --link-ids 2048,2049  # 直接模式
  python main.py --generate-template template.xlsx  # 生成模板
        """
    )
    
    parser.add_argument("--excel", type=str, help="广告主 Excel 路径")
    parser.add_argument("--target", type=str, help="目标 Excel 路径")
    parser.add_argument("--sheet", type=str, default="Sheet1", help="Sheet 名称")
    parser.add_argument("--link-ids", type=str, help="链接 ID 列表（逗号分隔）")
    parser.add_argument("--account-id", type=int, default=10001390, help="账户 ID")
    parser.add_argument("--days-start", type=int, default=1, help="查询开始日期（运行日期 -N 天）")
    parser.add_argument("--days-end", type=int, default=8, help="查询结束日期（运行日期 -N 天）")
    parser.add_argument("--generate-template", type=str, help="生成空白模板到指定路径")
    
    args = parser.parse_args()
    
    # 生成模板模式
    if args.generate_template:
        generator = TemplateGenerator()
        generator.generate(args.generate_template)
        print(f"\n✅ 模板已生成：{args.generate_template}\n")
        return
    
    # 构建配置
    config = {}
    
    # 直接模式
    if args.excel and args.target:
        if not args.link_ids:
            print("\n❌ 错误：必须指定 --link-ids\n")
            sys.exit(1)
        
        config = {
            "excel_path": args.excel,
            "target_path": args.target,
            "sheet_name": args.sheet,
            "link_ids": [int(x.strip()) for x in args.link_ids.split(",")],
            "account_id": args.account_id,
            "days_before_start": args.days_start,
            "days_before_end": args.days_end,
        }
    else:
        # 交互式 CLI 模式
        config = interactive_cli()
        
        if config is None:
            sys.exit(0)
    
    # 运行服务
    service = SettlementService(config)
    success = service.run()
    
    if success:
        print("\n✅ 服务运行完成\n")
        sys.exit(0)
    else:
        print("\n❌ 服务运行失败，请查看日志\n")
        sys.exit(1)


if __name__ == "__main__":
    main()
