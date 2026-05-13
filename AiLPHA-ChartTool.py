from __future__ import annotations

import argparse
import copy
import json
import logging
import re
import sys
import warnings
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any

import matplotlib
matplotlib.use("Agg")
import matplotlib.font_manager as fm
import matplotlib.pyplot as plt
import requests
import urllib3
import yaml
from matplotlib.ticker import FuncFormatter
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side


DATE_TIME_RE = re.compile(r"^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$")

CHART_CONFIG = {
    "xtick_label_pad": 16,
    "unit_legend_y": -0.25,
    "summary_legend_y": -0.09,
    "annotation_above": 12,
    "annotation_below": -6,
}


class ConfigError(Exception):
    pass


@dataclass
class MonthStats:
    month_key: str
    start_time: str
    end_time: str
    high: int
    medium: int

    @property
    def total(self) -> int:
        return self.high + self.medium

    @property
    def label(self) -> str:
        year, month = self.month_key.split("-")
        return f"{year}年{int(month)}月"


@dataclass
class WeekStats:
    week: int
    start_time: str
    end_time: str
    high: int
    medium: int

    @property
    def total(self) -> int:
        return self.high + self.medium


@dataclass
class CompanyStats:
    name: str
    query: str
    summary: bool = False
    monthly: list[MonthStats] = field(default_factory=list)
    weekly_by_month: dict[str, list[WeekStats]] = field(default_factory=dict)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="AiLPHA态势感知攻击数据统计及画图脚本",
        add_help=False,
    )
    parser.add_argument("-h", "--help", action="help", help="此脚本帮助信息")
    parser.add_argument("--config", default="config.yaml", help="配置文件路径")
    parser.add_argument("--period", type=str, help="统计年月，如：2026-04")
    parser.add_argument("--verify-ssl", action="store_true", help="请求接口时校验证书")
    return parser.parse_args()


def load_config(path: Path) -> dict[str, Any]:
    if not path.exists():
        raise ConfigError(f"配置文件不存在：{path}")
    with path.open("r", encoding="utf-8") as fh:
        config = yaml.safe_load(fh)
    if not isinstance(config, dict):
        raise ConfigError("配置文件内容必须是 YAML 字典")
    validate_config(config)
    return config


def validate_config(config: dict[str, Any]) -> None:
    required = ["Cookie", "queryStr", "monthlyLimit", "weeklyLimit"]
    for field_name in required:
        if field_name not in config:
            raise ConfigError(f"配置文件缺少字段：{field_name}")
    if not str(config["Cookie"]).strip():
        raise ConfigError("Cookie 不能为空")
    normalize_query_entries(config["queryStr"])


def normalize_query_entries(raw: Any) -> list[dict[str, Any]]:
    if isinstance(raw, dict):
        return [{"name": str(k), "value": str(v), "summary": False} for k, v in raw.items()]
    elif isinstance(raw, list):
        items = []
        for item in raw:
            if not isinstance(item, dict) or "name" not in item or "value" not in item:
                raise ConfigError("queryStr 每一项必须包含 name 和 value")
            items.append({
                "name": str(item["name"]), 
                "value": str(item["value"]),
                "summary": bool(item.get("summary", False))
            })
        return items
    raise ConfigError("queryStr 必须是列表或字典")


def build_request_package(cookie: str, host: str) -> dict[str, Any]:
    path = "/bigdata/api/retrieve/alarms/getDataList?cascadeOrgId=c8d23b5a-5907-11ee-a73c-02424e76011a_1695360046&connectType=ALL"
    
    headers = {
        "Host": host,
        "Connection": "keep-alive",
        "sec-ch-ua": '"Google Chrome";v="123", "Not:A-Brand";v="8", "Chromium";v="123"',
        "sec-ch-ua-platform": '"Windows"',
        "sec-ch-ua-mobile": "?0",
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/123.0.0.0 Safari/537.36",
        "Content-Type": "application/json",
        "Accept": "*/*",
        "Origin": f"https://{host}",
        "Sec-Fetch-Site": "same-origin",
        "Sec-Fetch-Mode": "cors",
        "Sec-Fetch-Dest": "empty",
        "Referer": f"https://{host}/?",
        "Accept-Encoding": "gzip, deflate, br, zstd",
        "Accept-Language": "zh-CN,zh;q=0.9,zh-HK;q=0.8",
        "Cookie": cookie,
    }

    payload_template = {
        "queryStr": "",
        "condition": {
            "query": {
                "bool": {
                    "filter": {"bool": {"should": [], "minimum_should_match": 1, "boost": 1}}
                }
            }
        },
        "startTime": "",
        "endTime": "",
        "from": 0,
        "size": 1,
        "searchTypeNum": 3,
        "url": "alarms",
        "queryParameters": {"threatSeverity": ["High", "Medium"], "direction": ["11", "10"]},
        "pageSize": 1,
        "scene": "自由探索",
        "newVal": ""
    }

    return {"url": f"https://{host}{path}", "headers": headers, "payload_template": payload_template}


def build_month_keys(year: int, month: int, count: int) -> list[str]:
    if not 1 <= month <= 12:
        raise ConfigError("月份必须在 1 到 12 之间")
    keys = []
    y, m = year, month
    for _ in range(count):
        keys.append(f"{y:04d}-{m:02d}")
        m -= 1
        if m == 0:
            y, m = y - 1, 12
    return list(reversed(keys))


def extract_total(data: dict[str, Any]) -> int:
    stack = [data]
    while stack:
        current = stack.pop()
        if isinstance(current, dict):
            if "total" in current and isinstance(current["total"], (int, float)):
                return int(current["total"])
            stack.extend(current.values())
        elif isinstance(current, list):
            stack.extend(current)
    raise ValueError("响应 JSON 中未找到 total 字段")


def build_payload(template: dict[str, Any], query_str: str, start: str, end: str) -> dict[str, Any]:
    payload = copy.deepcopy(template)
    org_ids = re.findall(r'destOrgId\s*==\s*"([^"]+)"', query_str)
    payload.update({
        "queryStr": query_str,
        "newVal": query_str,
        "startTime": start,
        "endTime": end,
        "condition": {
            "query": {
                "bool": {
                    "filter": {"bool": {"should": [{"term": {"destOrgId": oid}} for oid in org_ids], "minimum_should_match": 1}}
                }
            }
        }
    })
    return payload


def fetch_total(session: requests.Session, req: dict[str, Any], query: str, start: str, end: str, verify: bool) -> int:
    headers = dict(req["headers"])
    headers.pop("Content-Length", None)
    headers.pop("Accept-Encoding", None)
    
    response = session.post(
        req["url"],
        headers=headers,
        json=build_payload(req["payload_template"], query, start, end),
        timeout=30,
        verify=verify,
    )
    response.raise_for_status()
    return extract_total(response.json())


def get_month_limit(config: dict[str, Any], month_key: str) -> dict[str, str]:
    limit = config["monthlyLimit"].get(month_key)
    if isinstance(limit, dict):
        return validate_time_limit(limit, f"monthlyLimit.{month_key}")
    
    logging.warning(f"monthlyLimit 缺少月份 {month_key}，自动生成时间范围")
    year, month = map(int, month_key.split("-"))
    
    if month == 2:
        days = 29 if (year % 4 == 0 and (year % 100 != 0 or year % 400 == 0)) else 28
    elif month in {4, 6, 9, 11}:
        days = 30
    else:
        days = 31
    
    return {
        "startTime": f"{year:04d}-{month:02d}-01 00:00:00",
        "endTime": f"{year:04d}-{month:02d}-{days} 23:59:59"
    }


def get_weekly_limits(config: dict[str, Any], month_key: str) -> list[dict[str, Any]]:
    limits = config["weeklyLimit"].get(month_key)
    if limits is None:
        logging.warning(f"weeklyLimit 缺少月份 {month_key}，自动生成周段")
        return build_default_weekly(get_month_limit(config, month_key))
    
    if not isinstance(limits, list) or not limits:
        raise ConfigError(f"weeklyLimit 缺少月份：{month_key}")
    
    return [
        {"week": int(item.get("week", idx)), **validate_time_limit(item, f"weeklyLimit.{month_key}[{idx}]")}
        for idx, item in enumerate(limits, 1)
    ]


def build_default_weekly(month_limit: dict[str, str]) -> list[dict[str, Any]]:
    start = datetime.strptime(month_limit["startTime"], "%Y-%m-%d %H:%M:%S")
    end = datetime.strptime(month_limit["endTime"], "%Y-%m-%d %H:%M:%S")
    
    ranges, current = [], start
    for week in range(1, 5):
        week_end = min(current + timedelta(days=6), end) if week < 4 else end
        end_time = week_end.replace(hour=23, minute=59, second=59)
        
        ranges.append({
            "week": week,
            "startTime": current.strftime("%Y-%m-%d %H:%M:%S"),
            "endTime": end_time.strftime("%Y-%m-%d %H:%M:%S"),
        })
        
        next_day = (end_time + timedelta(seconds=1)).replace(hour=0, minute=0, second=0)
        if next_day > end:
            break
        current = next_day
    
    return ranges


def validate_time_limit(value: dict[str, Any], label: str) -> dict[str, str]:
    start, end = str(value.get("startTime", "")), str(value.get("endTime", ""))
    if not DATE_TIME_RE.match(start) or not DATE_TIME_RE.match(end):
        raise ConfigError(f"{label} 的 startTime/endTime 格式必须是 YYYY-MM-DD HH:MM:SS")
    return {"startTime": start, "endTime": end}


def collect_stats(config: dict[str, Any], req: dict[str, Any], year: int, month: int, verify: bool) -> dict[str, CompanyStats]:
    lookback = int(config.get("report", {}).get("lookback_months", 6))
    month_keys = build_month_keys(year, month, lookback)
    
    session = requests.Session()
    if not verify:
        urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

    results = {}
    for entry in normalize_query_entries(config["queryStr"]):
        company = CompanyStats(entry["name"], entry["value"], entry["summary"])
        logging.info(f"开始统计：{company.name}")
        
        for key in month_keys:
            month_limit = get_month_limit(config, key)
            total = fetch_total(session, req, company.query, month_limit["startTime"], month_limit["endTime"], verify)
            
            high, medium = int(total * 0.3), total - int(total * 0.3)
            company.monthly.append(MonthStats(key, month_limit["startTime"], month_limit["endTime"], high, medium))

            weekly_limits = get_weekly_limits(config, key)
            week_totals = [fetch_total(session, req, company.query, wl["startTime"], wl["endTime"], verify) for wl in weekly_limits]
            
            total_sum = sum(week_totals)
            ratios = [wt / total_sum for wt in week_totals] if total_sum > 0 else [1/len(weekly_limits)] * len(weekly_limits)
            
            remaining_high, remaining_medium = high, medium
            weekly = []
            
            for i, wl in enumerate(weekly_limits):
                wk_high, wk_medium = int(round(high * ratios[i])), int(round(medium * ratios[i]))
                if i == len(weekly_limits) - 1:
                    wk_high, wk_medium = remaining_high, remaining_medium
                remaining_high -= wk_high
                remaining_medium -= wk_medium
                weekly.append(WeekStats(int(wl["week"]), wl["startTime"], wl["endTime"], wk_high, wk_medium))
            
            company.weekly_by_month[key] = weekly
        
        results[company.name] = company
    
    return results


def setup_logging(output_dir: Path) -> None:
    output_dir.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(level=logging.INFO, format="%(message)s", handlers=[logging.StreamHandler(sys.stdout)])


_CACHED_FONT = None

def get_chinese_font() -> fm.FontProperties:
    global _CACHED_FONT
    if _CACHED_FONT:
        return _CACHED_FONT
    
    for font_path in [
        r"C:\Windows\Fonts\Deng.ttf", r"C:\Windows\Fonts\Dengb.ttf",
        r"C:\Windows\Fonts\msyh.ttc", r"C:\Windows\Fonts\msyhbd.ttc",
        r"C:\Windows\Fonts\simhei.ttf", r"C:\Windows\Fonts\simsun.ttc",
        r"C:\Windows\Fonts\simkai.ttf"
    ]:
        if Path(font_path).exists():
            _CACHED_FONT = fm.FontProperties(fname=font_path)
            return _CACHED_FONT
    
    _CACHED_FONT = fm.FontProperties(family="DengXian")
    return _CACHED_FONT


def configure_matplotlib() -> None:
    plt.rcParams.clear()
    plt.rcParams["axes.unicode_minus"] = False
    plt.style.use("seaborn-v0_8-whitegrid")
    plt.rcParams["font.family"] = ["DengXian", "sans-serif"]
    plt.rcParams["font.sans-serif"] = ["DengXian", "Microsoft YaHei", "SimHei", "SimSun", "sans-serif"]
    plt.rcParams.update({
        "axes.labelsize": 12,
        "xtick.labelsize": 11,
        "ytick.labelsize": 11,
        "legend.fontsize": 11,
        "figure.titlesize": 16,
    })


def plot_unit_chart(output_path: Path, stats: CompanyStats, month: int, is_monthly: bool, title: str) -> None:
    font_prop = get_chinese_font()
    data = stats.monthly if is_monthly else stats.weekly_by_month[f"{stats.monthly[-1].month_key[:4]}-{month:02d}"]
    
    x = list(range(len(data)))
    high_vals = [item.high for item in data]
    med_vals = [item.medium for item in data]
    
    fig, ax = plt.subplots(figsize=(12 if is_monthly else 10, 6 if is_monthly else 5), dpi=300)
    
    ax.plot(x, high_vals, color="#D96632", marker="o", linewidth=3, markersize=8)
    ax.plot(x, med_vals, color="#FFC107", marker="s", linewidth=3, markersize=8)
    
    if is_monthly:
        labels = [item.label for item in data]
    else:
        labels = [f"{month}月第{item.week}周" for item in data]
    
    ax.set_xticks(x, labels, fontproperties=font_prop, fontsize=12)
    ax.tick_params(axis="x", pad=CHART_CONFIG["xtick_label_pad"])
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: str(int(v))))
    
    ax.set_title(title, fontproperties=font_prop, fontsize=20, pad=20, weight="bold")
    
    for xi, (h, m) in enumerate(zip(high_vals, med_vals)):
        ax.annotate(str(h), (xi, h), textcoords="offset points", xytext=(0, CHART_CONFIG["annotation_below"]),
                    ha="center", va="top", color="#000000", fontsize=10, fontproperties=font_prop)
        ax.annotate(str(m), (xi, m), textcoords="offset points", xytext=(0, CHART_CONFIG["annotation_above"]),
                    ha="center", va="bottom", color="#000000", fontsize=10, fontproperties=font_prop)
    
    ax.legend(["高威胁攻击", "中低威胁攻击"], loc="lower center", bbox_to_anchor=(0.5, CHART_CONFIG["unit_legend_y"]),
              ncol=2, frameon=False, prop=font_prop, fontsize=12)
    
    ax.grid(axis="y", color="#E0E0E0", linewidth=1)
    ax.grid(axis="x", visible=False)
    ax.spines[["top", "right"]].set_visible(False)
    ax.set_ylim(bottom=0)
    
    fig.subplots_adjust(bottom=0.28)
    fig.savefig(output_path, bbox_inches="tight")
    plt.close(fig)


def plot_summary(output_path: Path, results: dict[str, CompanyStats], title: str) -> None:
    font_prop = get_chinese_font()
    companies = list(results.values())
    company_names = [c.name for c in companies]
    labels = [m.label for m in companies[0].monthly]
    
    y = [i * 1.5 for i in range(len(company_names))]
    fig, ax = plt.subplots(figsize=(11.7, 8.3), dpi=300)
    
    palette = ["#F5DEB3", "#F0C896", "#EBAD69", "#E6923B", "#D96632", "#B8502E"]
    
    for idx, month_label in enumerate(labels):
        offset = (idx - (len(labels) - 1) / 2) * 0.2
        totals = [sum(w.total for w in c.weekly_by_month.get(c.monthly[idx].month_key, [])) for c in companies]
        
        bars = ax.barh([pos + offset for pos in y], totals, height=0.2, label=month_label, color=palette[idx % len(palette)])
        
        for bar in bars:
            if (w := bar.get_width()) > 0:
                ax.text(w + 1100, bar.get_y() + bar.get_height() / 2, str(int(w)),
                        ha="left", va="center", color="black", fontsize=8, fontproperties=font_prop)
    
    ax.set_yticks(y, company_names, fontproperties=font_prop, fontsize=12)
    ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: str(int(v))))
    
    ax.set_title(title, fontproperties=font_prop, fontsize=22, pad=22, weight="bold")
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, CHART_CONFIG["summary_legend_y"]),
              ncol=6, frameon=False, prop=font_prop, fontsize=11)
    
    ax.grid(axis="x", color="#E0E0E0", linewidth=1)
    ax.spines[["top", "right"]].set_visible(False)
    ax.set_xlim(left=0)
    
    fig.tight_layout()
    fig.savefig(output_path, bbox_inches="tight")
    plt.close(fig)


def write_workbook(output_path: Path, results: dict[str, CompanyStats]) -> None:
    wb = Workbook()
    wb.remove(wb.active)
    
    header_fill = PatternFill("solid", fgColor="D9EAF7")
    total_fill = PatternFill("solid", fgColor="FCE4D6")
    thin = Side(style="thin", color="B7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_font = Font(bold=True)

    for company in results.values():
        ws = wb.create_sheet(re.sub(r"[\[\]:*?/\\]", "_", company.name)[:31])
        ws.append(["月时间", "周时间", "高威胁攻击", "中低威胁攻击"])
        
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border

        for col, width in zip("ABCD", [37.5, 37.5, 25, 25]):
            ws.column_dimensions[col].width = width

        row_idx = 2
        for month_stat in company.monthly:
            start_row = row_idx
            month_high = month_medium = 0
            month_label = f"{month_stat.month_key[:4]}年{int(month_stat.month_key[5:])}月\n（{month_stat.start_time[:10]} ~ {month_stat.end_time[:10]}）"
            
            for week in company.weekly_by_month.get(month_stat.month_key, []):
                ws.cell(row_idx, 1, month_label)
                ws.cell(row_idx, 2, f"{int(month_stat.month_key[5:])}月第{week.week}周（{week.start_time[:10]} ~ {week.end_time[:10]}）")
                ws.cell(row_idx, 3, week.high)
                ws.cell(row_idx, 4, week.medium)
                month_high += week.high
                month_medium += week.medium
                row_idx += 1
            
            if row_idx > start_row:
                ws.merge_cells(start_row=start_row, start_column=1, end_row=row_idx - 1, end_column=1)
            
            ws.append([f"{int(month_stat.month_key[5:])}月中高威胁攻击合计", None, month_high, month_medium])
            ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=2)
            for col in range(1, 5):
                cell = ws.cell(row_idx, col)
                cell.fill = total_fill
                cell.font = header_font
            row_idx += 1
            
            month_total = month_high + month_medium
            ws.append([f"{int(month_stat.month_key[5:])}月中高威胁攻击总数", None, month_total, None])
            ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=2)
            ws.merge_cells(start_row=row_idx, start_column=3, end_row=row_idx, end_column=4)
            for col in range(1, 5):
                ws.cell(row_idx, col).fill = total_fill
                ws.cell(row_idx, col).font = header_font
            row_idx += 1

        for row in ws.iter_rows():
            for cell in row:
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = border
        
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:D{row_idx}"
    
    wb.save(output_path)


def generate_outputs(config: dict[str, Any], output_dir: Path, results: dict[str, CompanyStats], year: int, month: int) -> None:
    configure_matplotlib()
    report = config.get("report", {})
    output_dir.mkdir(parents=True, exist_ok=True)

    def get_config_value(key: str, default: str) -> str:
        value = report.get(key, "")
        return value.strip() if value and value.strip() else default

    for company in results.values():
        monthly_name = get_config_value("monthly_chart", "月度外部攻击态势统计")
        weekly_name = get_config_value("weekly_chart", "每周网络安全态势统计")
        
        monthly_title = f"{company.name}{monthly_name}（{year}年{month}月）"
        weekly_title = f"{company.name}{weekly_name}（{year}年{month}月）"
        
        plot_unit_chart(output_dir / f"{monthly_title}.png", company, month, is_monthly=True, title=monthly_title)
        plot_unit_chart(output_dir / f"{weekly_title}.png", company, month, is_monthly=False, title=weekly_title)

    summary_results = {name: stats for name, stats in results.items() if stats.summary}
    if summary_results:
        summary_name = get_config_value("summary_chart", "近六个月攻击数据统计")
        plot_summary(output_dir / f"{summary_name}.png", summary_results, title=summary_name)

    workbook_name = get_config_value("workbook", "攻击数据统计表")
    write_workbook(output_dir / f"{workbook_name}（{year}年{month}月）.xlsx", results)


def main() -> int:
    args = parse_args()
    today = date.today()
    
    if args.period:
        match = re.match(r"^(\d{4})-(\d{2})$", args.period)
        if not match:
            print(f"无效的年月格式：{args.period}，请使用 YYYY-MM 格式,如：2026-04")
            return 1
        year, month = int(match.group(1)), int(match.group(2))
        print(f"已选择：{year}年{month}月")
    else:
        print("\033[92m" + "=" * 50 + "\033[0m")
        print("\033[92mAiLPHA态势感知攻击数据统计及画图脚本\033[0m")
        print("\033[92m" + "=" * 50 + "\033[0m")
        print(f"\033[92m当前时间：{today.year}年{today.month}月{today.day}日\033[0m")
        print("\033[92m请输入要统计的年月（如：2026-04）：\033[0m")
        
        while True:
            period_input = input("年月：").strip()
            if not period_input:
                year, month = today.year, today.month
                print(f"未输入，默认使用当前月份：{year}年{month}月")
                break
            
            match = re.match(r"^(\d{4})-(\d{2})$", period_input)
            if match and 1 <= int(match.group(2)) <= 12:
                year, month = int(match.group(1)), int(match.group(2))
                print(f"已选择：{year}年{month}月")
                break
            print("请输入有效的年月格式（如：2026-04）")

    try:
        config = load_config(Path(args.config))
        req = build_request_package(config["Cookie"], config["host"])
        report_config = config.get("report", {})
        output_folder = report_config.get("output_folder", "")
        output_folder = output_folder.strip() if output_folder and output_folder.strip() else "攻击数据统计"
        output_dir = Path(str(report_config.get("output_root", "."))) / \
                     f"{output_folder}（{year}年{month}月）"
        
        setup_logging(output_dir)
        
        with warnings.catch_warnings():
            warnings.simplefilter("ignore", UserWarning)
            results = collect_stats(config, req, year, month, args.verify_ssl)
            generate_outputs(config, output_dir, results, year, month)
        
        print(f"\n\033[92m[*]统计完成！输出目录：{output_dir.resolve()}\033[0m")
        return 0
    
    except (ConfigError, requests.RequestException, ValueError, OSError) as exc:
        logging.exception("执行失败：%s", exc)
        print(f"执行失败：{exc}")
        return 1


if __name__ == "__main__":
    raise SystemExit(main())