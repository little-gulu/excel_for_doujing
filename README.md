# 结算认可率自动化服务

自动化结算认可率计算工具，将广告主提供的 Excel 数据与 StarRocks 数仓数据合并，自动填充结算金额、消耗金额、回传、结算认可率、盈亏金额等指标。

## 功能特性

- ✅ **自动读取广告主 Excel** - 提取基础信息列（A-Q 列）
- ✅ **智能链接 ID 映射** - 支持时间分界规则（20260803 前后不同映射）
- ✅ **数仓数据查询** - 自动查询 StarRocks 获取 cost 和 conv2
- ✅ **核心指标计算** - 结算金额、结算认可率、盈亏金额、实际 cpa
- ✅ **Excel 覆盖更新** - 以分区 + 链接 id 为唯一键，智能覆盖/追加
- ✅ **条件格式** - 盈亏金额自动红绿标记
- ✅ **交互式 CLI** - 简单命令行交互，无需额外依赖
- ✅ **模板生成** - 自动生成带表头的空白 Excel 模板

## 快速开始

### 1. 安装依赖

```bash
cd /home/dev_fz/settlement_service
pip install -r requirements.txt
```

### 2. 配置 StarRocks 连接

确保已配置 StarRocks DSN，支持以下方式：

```bash
# 方式 1：环境变量
export STARROCKS_DSN="mysql+pymysql://user:pass@host:9030/database"

# 方式 2：环境变量指向文件
export STARROCKS_DSN_FILE="/path/to/dsn_file"

# 方式 3：默认文件位置
# /home/dev_fz/dsp-ai/local_dev/starrocks_dsn
```

### 3. 运行服务

#### 交互式 CLI 模式（推荐）

```bash
python main.py
```

启动后会显示交互式提示：
1. 输入广告主 Excel 路径
2. 输入目标 Excel 路径
3. 输入 Sheet 名称（默认 Sheet1）
4. 输入账户 ID（默认 10001390）
5. 输入链接 ID 列表（默认 2048,2049,2050,2051）
6. 输入查询日期范围

#### CLI 模式

```bash
python main.py \
  --excel /path/to/advertiser.xlsx \
  --target /path/to/output.xlsx \
  --link-ids 2048,2049 \
  --account-id 10001390 \
  --days-start 1 \
  --days-end 8
```

### 4. 生成空白模板

```bash
python main.py --generate-template /path/to/template.xlsx
```

## 使用说明

### 输入：广告主 Excel

广告主提供的 Excel 文件应包含以下列（A-Q 列）：

| 列号 | 列名 | 说明 |
|------|------|------|
| A | 分区 | 日期分区（如 20260816） |
| B | 任务 id | 广告任务 ID |
| C | 渠道 | 渠道 ID |
| D | 代理名称 | 代理名称 |
| E | 广告 id | 广告 ID |
| F | 类目 id | 类目 ID |
| G | 链接 id | 链接 ID（2048/2049/2050/2051） |
| H | uv | 曝光量 |
| I | 发布 uv | 发布量 |
| J | 发布率 | 发布率 |
| K | 购买 uv | 购买量 |
| L | 购买率 | 购买率 |
| M | 留存 uv | 留存量 |
| N | 留存率 | 留存率 |
| O | 质量分 | 质量评分 |
| P | 结算单价 | 结算单价 |
| Q | 结算比例 | 结算比例 |

### 输出：目标 Excel

程序自动填充以下计算列（R-W 列）：

| 列号 | 列名 | 公式 |
|------|------|------|
| R | 结算金额 | 结算单价 × uv |
| S | 消耗金额 | SUM(cost) from StarRocks |
| T | 回传 | SUM(conv2) from StarRocks |
| U | 结算认可率 | uv / conv2 |
| V | 盈亏金额 | 结算金额 - 消耗金额（红绿条件格式） |
| W | 实际 cpa | 消耗金额 / conv2 |

### 链接 ID 映射规则

| 日期 | 链接 ID | 广告包名 | 说明 |
|------|--------|----------|------|
| ≤20260803 | 2048/2049/2050/2051 | com.taobao.fleamarket | 全部 iOS |
| ≥20260804 | 2048 | com.taobao.fleamarket | iOS |
| ≥20260804 | 2049 | com.taobao.idlefish | 安卓 |
| ≥20260804 | 2050/2051 | com.taobao.fleamarket | 历史兼容 |

### 数仓查询日期范围

默认查询**运行日期 -8 天 至 运行日期 -1 天**的数据。

例如：2026-08-17 运行，查询 2026-08-09 至 2026-08-16 的数据。

## 项目结构

```
settlement_service/
├── config/
│   └── config.yaml          # 配置文件
├── src/
│   ├── __init__.py
│   ├── excel_loader.py      # Excel 解析器
│   ├── link_id_mapper.py    # 链接 ID 映射
│   ├── starrocks_query.py   # 数仓查询
│   ├── data_processor.py    # 数据合并计算
│   └── excel_updater.py     # Excel 更新器
├── docs/
│   └── 扩展性设计文档.md     # 扩展性文档
├── logs/                     # 日志目录
├── output/                   # 输出目录
├── templates/                # 模板目录
├── main.py                   # 主入口
├── requirements.txt          # 依赖
└── README.md                 # 本文档
```

## 命令行参数

```
usage: main.py [-h] [--excel EXCEL] [--target TARGET] [--sheet SHEET]
               [--link-ids LINK_IDS] [--account-id ACCOUNT_ID]
               [--days-start DAYS_START] [--days-end DAYS_END]
               [--generate-template GENERATE_TEMPLATE] [--no-gui]

结算认可率自动化服务

optional arguments:
  -h, --help            显示帮助
  --excel EXCEL         广告主 Excel 路径
  --target TARGET       目标 Excel 路径
  --sheet SHEET         Sheet 名称（默认：Sheet1）
  --link-ids LINK_IDS   链接 ID 列表（逗号分隔）
  --account-id ACCOUNT_ID
                        账户 ID（默认：10001390）
  --days-start DAYS_START
                        查询开始日期（运行日期 -N 天，默认：1）
  --days-end DAYS_END   查询结束日期（运行日期 -N 天，默认：8）
  --generate-template GENERATE_TEMPLATE
                        生成空白模板到指定路径
  --no-gui              不使用 GUI，仅 CLI 模式
```

## 日志

运行日志保存在 `logs/service.log`，包含：
- 配置信息
- 数据处理步骤
- 汇总统计
- 错误信息

## 常见问题

### Q: 提示"未找到 StarRocks 连接串"
**A**: 请设置 `STARROCKS_DSN` 环境变量，或在 `dsp-ai/local_dev/starrocks_dsn` 文件中写入连接串。

### Q: 数仓查询结果为空
**A**: 检查以下项：
- 日期范围是否正确
- 广告包名是否与数仓中一致
- 账户 ID 是否有数据

### Q: Excel 更新后数据重复
**A**: 确认唯一键配置正确（分区 + 链接 id），检查 Excel 中是否有重复行。

## 扩展新项目

参考 [`docs/扩展性设计文档.md`](docs/扩展性设计文档.md) 了解如何快速适配新广告项目。

## 技术栈

- Python 3.8+
- pandas - 数据处理
- openpyxl - Excel 读写
- sqlalchemy + pymysql - StarRocks 连接
- pyyaml - 配置解析

## 版本历史

- v1.1.1 (2026-08-17) - 纯 CLI 版本（使用 input() 交互）
  - 移除 tkinter/PyQt/questionary 依赖
  - 使用标准库 input() 实现交互式 CLI
  - 最简依赖，兼容性强

- v1.0.0 (2026-08-17) - 初始版本
  - 支持账户 10001390（闲鱼双端）
  - 链接 ID 2048/2049/2050/2051 映射
  - 覆盖更新逻辑

## 联系方式

- 开发：[你的名字]
- 业务支持：[业务负责人]
- 数仓支持：[数据团队]
