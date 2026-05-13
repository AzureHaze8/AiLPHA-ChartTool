# AiLPHA-ChartTool

（面向AiLPHA 态势感知平台的攻击数据统计与图表生成辅助工具）

**AiLPHA-ChartTool** 是一个轻量级的第三方辅助工具，帮助安全运营人员快速汇总从 AiLPHA 平台统计攻击数据，并自动生成常见的数据统计图表，适用于月报制作、护网行动数据汇总等场景。

免责声明：**本工具为第三方辅助工具，与产品 AiLPHA 无任何官方关联。用户需自行确保数据来源合法且使用行为合规，作者不对使用后果承担任何责任。如涉及商标或名称争议，作者将配合调整或下架。使用本工具即视为同意上述声明**

## 一、功能概述

本脚本用于从态势感知系统获取攻击数据，进行统计分析，并生成可视化图表和 Excel 报表。

### 主要功能

- **数据采集**：从指定 API 接口获取攻击告警数据
- **统计分析**：按<u>**月份和周段统计外访外、外访内方向的高威胁、中威胁**</u>攻击数量
- **图表生成**：生成月度攻击态势图、周度网络安全态势图、汇总对比图
- **报表输出**：生成包含详细统计数据的 Excel 报表

### 适用场景

给本公司或者其他公司出安全月报的时候，需要采集态势感知的月度数据、每周数据、近六个月数据汇总图还有数据量表格，以此进行整体分析。

## 二、环境要求

- Python 3.10+
- 依赖库：见 `requirements.txt`

## 三、安装依赖

```bash
pip install -r requirements.txt
```

## 四、配置文件

在运行脚本前，需配置 `config.yaml` 文件。配置文件已包含详细注释，以下为关键配置项说明：

### 4.1 系统配置

```yaml
Cookie: "das-auth=xxx"    # API访问凭证，从浏览器开发者工具获取
host: "10.200.226.249"    # 目标服务器IP地址
```

### 4.2 报告配置

```yaml
report:
  report_year: 2026                    # 报告年份（备用）
  lookback_months: 6                   # 回溯月份数（用于近六个月统计）
  output_root: .                       # 输出根目录（. 表示当前目录）

  output_folder: XX公司攻击数据统计    # 输出文件夹名称（自动追加"（YYYY年MM月）"）
  workbook: XX公司数据统计表      # Excel工作簿名称（自动追加"（YYYY年MM月）"）
  monthly_chart: 月度外部攻击态势统计      # 月度图表名称前缀，无需更改
  weekly_chart: 每周网络安全态势统计      # 每周图表名称前缀，无需更改
  summary_chart: 近六个月XX公司统计  # 汇总图表名称
```

**文件名生成规则：**

- 输出文件夹：`{output_folder}（YYYY年MM月）`
- Excel报表：`{workbook}（YYYY年MM月）.xlsx`
- 月度图表：`{公司名}{monthly_chart}（YYYY年MM月）.png`
- 每周图表：`{公司名}{weekly_chart}（YYYY年MM月）.png`
- 汇总图表：`{summary_chart}.png`（不追加年月）

### 4.3 公司列表配置

```yaml
queryStr:
  - name: XX公司                   # 公司显示名称
    value: 'destOrgId == "XX" AND destOrgId == "XX"'      # 查询条件
    summary: false                       # 是否参与近六个月汇总图（true=参与，false=不参与）

  - name: XX子公司
    value: destOrgId == "org_id"
    summary: true
```

**字段说明：**

| 字段        | 说明                                 |
| --------- | ---------------------------------- |
| `name`    | 公司显示名称，用于图表标题和文件名                  |
| `value`   | 态势感知查询条件，格式为 `destOrgId == "xxx"`  |
| `summary` | 是否参与近六个月汇总图（`true` 参与，`false` 不参与） |

### 4.4 时间范围配置

```yaml
monthlyLimit:          # 月度时间范围配置
  "2026-04":
    startTime: "2026-04-01 00:00:00"
    endTime: "2026-04-30 23:59:59"

weeklyLimit:           # 周度时间范围配置（每个月固定4周）
  "2026-04":
    - week: 1
      startTime: "2026-04-01 00:00:00"
      endTime: "2026-04-07 23:59:59"
```

**注意：** 如果某个月份的时间范围缺失，脚本会自动计算该月的第一天和最后一天。

## 五、使用方法

### 交互式运行

```bash
# 使用默认配置，交互式输入年月。运行后按照提示输入统计年月（如：2026-04）
python security_report.py

# 指定统计年月（优先使用此条）
python security_report.py --period 2026-04

# 指定配置文件
python security_report.py --config ./config/my_config.yaml

# 指定年月并校验 SSL 证书
python security_report.py --period 2026-04 --verify-ssl
```

### 命令行参数

```bash
python security_report.py [选项]
```

| 参数              | 说明                            |
| --------------- | ----------------------------- |
| `-h, --help`    | 显示帮助信息                        |
| `--period <年月>` | 指定统计年月，格式 YYYY-MM，如 `2026-04` |
| `--config <路径>` | 指定配置文件路径，默认 `config.yaml`     |
| `--verify-ssl`  | 请求接口时校验 SSL 证书                |

## 六、输出内容

运行成功后，输出目录包含以下文件：3张图1张表

### 图表文件

- `<公司名>月度外部攻击态势统计（{year}年{month}月）.png` - 月度攻击趋势图

![](./img/Snipaste_2026-05-11_14-31-54.png)

- `<公司名>每周网络安全态势统计（{year}年{month}月）.png` - 周度攻击趋势图

![](./img/Snipaste_2026-05-11_14-31-31.png)

- `近六个月XX公司攻击统计（{start_label}-{end_label}）.png` - 汇总对比图

![](./img/Snipaste_2026-05-11_14-32-40.png)

### 报表文件

- `XX公司攻击数据统计表（{year}年{month}月）.xlsx` - Excel 报表

![](./img/Snipaste_2026-05-11_14-33-17.png)

## 注意事项

1. 确保配置文件中的 Cookie 有效
2. 网络环境需能够访问目标 API 接口
3. 首次运行可能需要等待字体加载
4. 在当前文件夹会自动创建输出目录
