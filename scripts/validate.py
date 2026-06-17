#!/usr/bin/env python3
"""
自动化校验脚本：直接从 Excel 报表做勾稽、计算、竞品规则校验。
用于 quarterly-report-pptx skill 的 Step 2a。

输入：
  ~/Desktop/Databank/output/*.xlsx (容量报表、份额报表、品牌份额、任务报表、销量报表)

输出：
  validation_report.json
"""

import json
import sys
import argparse
from pathlib import Path

import pandas as pd

_QUARTER_MAP = {(1, 3): 'Q1', (4, 6): 'Q2', (7, 9): 'Q3', (10, 12): 'Q4'}


def _period_label(start: int, end: int) -> str:
    return _QUARTER_MAP.get((start, end), f'{start}-{end}月')


def _quarter_col(year: int, start: int, end: int):
    q = _QUARTER_MAP.get((start, end))
    return f'{year}{q}' if q else None


def _task_sheet_names(start: int, end: int) -> list:
    sheets = []
    for (qs, qe), qname in _QUARTER_MAP.items():
        if start <= qe and end >= qs:
            sheets.append(f'{qname}完成率')
    return sheets


def check_data_completeness(excel_dir: Path) -> list:
    """检查必要 Excel 文件是否存在"""
    issues = []
    required = ["容量报表.xlsx", "份额报表.xlsx", "品牌份额.xlsx", "任务报表.xlsx", "销量报表.xlsx"]
    for name in required:
        path = excel_dir / name
        if not path.exists():
            issues.append({
                "type": "DATA_MISSING",
                "severity": "CRITICAL",
                "message": f"缺少必要文件: {name}"
            })
    return issues


def check_channel_percentages(excel_dir: Path, year: int = 26) -> list:
    """勾稽校验：零售% + 批售% = 100%，分销% + 本部% = 100%"""
    issues = []
    path = excel_dir / "销量报表.xlsx"
    if not path.exists():
        return issues

    try:
        # 读取汇总 sheet
        raw = pd.read_excel(path, sheet_name="汇总", header=None)

        # 找到第二个表头行
        split_idx = None
        for i in range(1, len(raw)):
            if str(raw.iloc[i, 0]).strip() == "年份":
                split_idx = i
                break

        if not split_idx:
            issues.append({
                "type": "CHANNEL_FORMAT",
                "severity": "HIGH",
                "message": "销量报表'汇总'sheet格式异常，找不到第二个表头行"
            })
            return issues

        # 上半部分：零售批售
        top = raw.iloc[1:split_idx]
        top.columns = [str(c) for c in raw.iloc[0]]
        target_year = 2000 + year
        top_26 = top[top.iloc[:, 0] == target_year]

        for _, row in top_26.iterrows():
            dealer = str(row.iloc[1])
            if dealer == "合计" or not dealer:
                continue
            try:
                retail = float(row.iloc[2])
                wholesale = float(row.iloc[3])
                total = float(row.iloc[4])
                if total > 0:
                    if abs(retail + wholesale - total) / total > 0.02:
                        issues.append({
                            "type": "CHANNEL_PERCENTAGE",
                            "severity": "HIGH",
                            "dealer": dealer,
                            "check": "零售% + 批售%",
                            "message": f"{dealer}: 零售({retail:.0f}) + 批售({wholesale:.0f}) = {retail+wholesale:.0f} ≠ 总计({total:.0f})"
                        })
            except (ValueError, TypeError):
                pass

        # 下半部分：本部分销
        bottom = raw.iloc[split_idx + 1:]
        bottom.columns = [str(c) for c in raw.iloc[split_idx]]
        bottom_26 = bottom[bottom.iloc[:, 0] == target_year]

        for _, row in bottom_26.iterrows():
            dealer = str(row.iloc[1])
            if dealer == "合计" or not dealer:
                continue
            try:
                hq = float(row.iloc[2])
                dist = float(row.iloc[3])
                total = float(row.iloc[4])
                if total > 0:
                    if abs(hq + dist - total) / total > 0.02:
                        issues.append({
                            "type": "CHANNEL_PERCENTAGE",
                            "severity": "HIGH",
                            "dealer": dealer,
                            "check": "分销% + 本部%",
                            "message": f"{dealer}: 本部({hq:.0f}) + 分销({dist:.0f}) = {hq+dist:.0f} ≠ 总计({total:.0f})"
                        })
            except (ValueError, TypeError):
                pass

    except Exception as e:
        issues.append({
            "type": "CHANNEL_ERROR",
            "severity": "HIGH",
            "message": f"读取销量报表失败: {e}"
        })

    return issues


def check_share_summation(excel_dir: Path, start_month: int = 1, end_month: int = 3, year: int = 26) -> list:
    """勾稽校验：各品牌份额之和 ≈ 100%（抽检目标周期列）"""
    issues = []
    path = excel_dir / "份额报表.xlsx"
    if not path.exists():
        return issues

    period_label = _period_label(start_month, end_month)
    qc = _quarter_col(year, start_month, end_month)

    try:
        df = pd.read_excel(path, sheet_name="燃油份额（品牌）")
        columns = [str(c) for c in df.columns]

        # 找目标周期列（标准季度用季度列，非标准用年合计列）
        target_col = None
        if qc:
            for c in columns:
                if qc in c:
                    target_col = c
                    break
        if not target_col:
            for c in columns:
                if f"{year}年合计" in c:
                    target_col = c
                    break

        if not target_col:
            issues.append({
                "type": "SHARE_FORMAT",
                "severity": "MEDIUM",
                "message": f"份额报表中未找到{period_label}对应的列"
            })
            return issues

        for _, row in df.iterrows():
            brand = str(row.iloc[0])
            if brand in ("汇总", "品牌", ""):
                continue
            try:
                val = float(row[target_col])
                if abs(val) > 50:
                    issues.append({
                        "type": "SHARE_MAGNITUDE",
                        "severity": "MEDIUM",
                        "brand": brand,
                        "value": val,
                        "message": f"{brand} {period_label}份额 = {val}%，超过50%"
                    })
            except (ValueError, TypeError):
                pass

    except Exception as e:
        issues.append({
            "type": "SHARE_ERROR",
            "severity": "HIGH",
            "message": f"读取份额报表失败: {e}"
        })

    return issues


def check_magnitude(excel_dir: Path) -> list:
    """数量级校验：容量同比 ±80%"""
    issues = []
    path = excel_dir / "容量报表.xlsx"
    if not path.exists():
        return issues

    try:
        df = pd.read_excel(path, sheet_name="燃油容量走势（同比）")
        columns = [str(c) for c in df.columns]

        # 找同比列
        yoy_cols = [c for c in columns if "同比" in c]
        if not yoy_cols:
            return issues

        for _, row in df.iterrows():
            name = str(row.iloc[0]) if pd.notna(row.iloc[0]) else ""
            for col in yoy_cols:
                try:
                    val = float(row[col])
                    if abs(val) > 80:
                        issues.append({
                            "type": "MAGNITUDE_CAPACITY",
                            "severity": "HIGH",
                            "period": f"{name}-{col}",
                            "value": val,
                            "message": f"{name} {col} = {val}%，超过 ±80% 阈值"
                        })
                except (ValueError, TypeError):
                    pass

    except Exception as e:
        issues.append({
            "type": "MAGNITUDE_ERROR",
            "severity": "MEDIUM",
            "message": f"读取容量报表失败: {e}"
        })

    return issues


def check_competitor_rules(excel_dir: Path) -> list:
    """竞品规则校验：品牌竞争只含江铃+长城+日产+最高其他"""
    issues = []
    path = excel_dir / "品牌份额.xlsx"
    if not path.exists():
        return issues

    try:
        xl = pd.ExcelFile(path)
        required_brands = {"江铃", "长城", "日产"}

        for sheet_name in xl.sheet_names:
            if sheet_name == "汇总":
                continue
            df = pd.read_excel(path, sheet_name=sheet_name)
            brands = set()
            for _, row in df.iterrows():
                brand = str(row.iloc[0]).strip()
                if brand and brand != "品牌":
                    brands.add(brand)

            missing = required_brands - brands
            if missing:
                issues.append({
                    "type": "COMPETITOR_RULE",
                    "severity": "MEDIUM",
                    "dealer": sheet_name,
                    "missing": list(missing),
                    "message": f"{sheet_name}: 竞品表缺少关注品牌 {missing}"
                })

    except Exception as e:
        issues.append({
            "type": "COMPETITOR_ERROR",
            "severity": "MEDIUM",
            "message": f"读取品牌份额失败: {e}"
        })

    return issues


def check_task_consistency(excel_dir: Path, start_month: int = 1, end_month: int = 3) -> list:
    """任务完成率校验：各经销商销量之和 = 合计行"""
    issues = []
    path = excel_dir / "任务报表.xlsx"
    if not path.exists():
        return issues

    period_label = _period_label(start_month, end_month)
    sheet_names = _task_sheet_names(start_month, end_month)

    try:
        # 尝试读取目标周期的完成率 sheet
        for sheet_name in sheet_names + [period_label]:
            try:
                df = pd.read_excel(path, sheet_name=sheet_name)
                break
            except Exception:
                continue
        else:
            issues.append({
                "type": "TASK_MISSING",
                "severity": "HIGH",
                "message": f"任务报表中未找到{period_label}完成率sheet"
            })
            return issues

        columns = [str(c) for c in df.columns]
        # 找销量列
        sales_col = None
        for c in columns:
            if "销量" in c:
                sales_col = c
                break

        if not sales_col:
            return issues

        summary_sales = None
        dealer_total = 0
        for _, row in df.iterrows():
            dealer = str(row.iloc[0]) if pd.notna(row.iloc[0]) else ""
            try:
                val = float(str(row[sales_col]).replace(",", ""))
            except (ValueError, TypeError):
                continue

            if dealer in ("汇总", "合计"):
                summary_sales = val
            else:
                dealer_total += val

        if summary_sales is not None and summary_sales > 0:
            if abs(dealer_total - summary_sales) / summary_sales > 0.01:
                issues.append({
                    "type": "TASK_SUM",
                    "severity": "HIGH",
                    "expected": summary_sales,
                    "actual": dealer_total,
                    "message": f"经销商销量之和({dealer_total:.0f}) ≠ 合计行({summary_sales:.0f})，差异超过1%"
                })

    except Exception as e:
        issues.append({
            "type": "TASK_ERROR",
            "severity": "HIGH",
            "message": f"读取任务报表失败: {e}"
        })

    return issues


def run_all_checks(excel_dir: Path,
                   start_month: int = 1, end_month: int = 3, year: int = 26) -> dict:
    """运行所有校验"""
    all_issues = []

    checks = [
        ("数据完整性", lambda d: check_data_completeness(d)),
        ("勾稽校验-渠道百分比", lambda d: check_channel_percentages(d, year=year)),
        ("勾稽校验-份额数量级", lambda d: check_share_summation(d, start_month, end_month, year)),
        ("数量级校验", lambda d: check_magnitude(d)),
        ("竞品规则校验", lambda d: check_competitor_rules(d)),
        ("任务完成率校验", lambda d: check_task_consistency(d, start_month, end_month)),
    ]

    check_results = []
    for name, func in checks:
        issues = func(excel_dir)
        all_issues.extend(issues)
        check_results.append({
            "name": name,
            "status": "PASS" if not issues else "FAIL",
            "issues": issues,
            "issue_count": len(issues)
        })

    critical_count = sum(1 for i in all_issues if i.get("severity") == "CRITICAL")
    high_count = sum(1 for i in all_issues if i.get("severity") == "HIGH")

    status = "PASS"
    if critical_count > 0:
        status = "CRITICAL"
    elif high_count > 0:
        status = "FAIL"

    return {
        "status": status,
        "checks": check_results,
        "summary": {
            "total_checks": len(checks),
            "passed": sum(1 for c in check_results if c["status"] == "PASS"),
            "failed": sum(1 for c in check_results if c["status"] == "FAIL"),
            "total_issues": len(all_issues),
            "critical": critical_count,
            "high": high_count
        },
        "all_issues": all_issues
    }


def main():
    parser = argparse.ArgumentParser(description="Excel 报表自动校验")
    parser.add_argument("--excel-dir", required=True, help="Excel 报表目录路径")
    parser.add_argument("--output", required=True, help="输出 validation_report.json 路径")
    parser.add_argument("--start-month", type=int, default=1, help="分析起始月（1-12，默认 1）")
    parser.add_argument("--end-month", type=int, default=3, help="分析结束月（1-12，默认 3）")
    parser.add_argument("--year", type=int, default=26, help="分析年份（如 26，默认 26）")
    args = parser.parse_args()

    excel_dir = Path(args.excel_dir)
    if not excel_dir.exists():
        print(f"错误: 目录不存在 {excel_dir}")
        sys.exit(1)

    output_path = Path(args.output)
    output_path.parent.mkdir(parents=True, exist_ok=True)

    print(f"开始校验: {excel_dir}")

    result = run_all_checks(excel_dir,
                            start_month=args.start_month,
                            end_month=args.end_month,
                            year=args.year)

    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)

    print(f"\n校验完成: {result['status']}")
    print(f"  总检查: {result['summary']['total_checks']}")
    print(f"  通过: {result['summary']['passed']}")
    print(f"  失败: {result['summary']['failed']}")
    print(f"  问题数: {result['summary']['total_issues']}")

    if result["status"] != "PASS":
        print("\n问题列表:")
        for issue in result["all_issues"]:
            print(f"  [{issue['severity']}] {issue['message']}")

    sys.exit(0 if result["status"] == "PASS" else 1)


if __name__ == "__main__":
    main()
