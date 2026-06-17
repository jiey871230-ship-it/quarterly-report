# Quarterly Report Skill

根据 Databank 报表数据，生成指定区域的工作报告 Markdown。支持任意分析周期（Q1-Q4 或自定义月份范围）。

## 功能

- 从 Excel 报表提取结构化数据（容量、份额、任务、渠道、轻卡）
- 自动化数据校验（勾稽、计算、竞品规则）
- 经销商分类（成长型/承压型/问题代理商）
- 份额双维度对比（同期 + vs全年）
- 价格段竞品分析
- 生成完整 Markdown 工作报告

## 依赖

```bash
pip install -r requirements.txt
```

- `openpyxl` >= 3.1.0
- `pandas` >= 2.0.0

## 使用

在 Claude Code 中调用：

```
/quarterly-report 西大区 Q1
/quarterly-report 西大区 1-5月
/quarterly-report 东大区 Q2 --output ~/Desktop/report.md
```

### 命令行直接运行

```bash
# 提取数据
python3 scripts/extract_data.py \
  --excel-dir ~/Desktop/Databank/output \
  --output ~/Desktop/quarterly-report/ \
  --start-month 1 --end-month 5 --year 26

# 校验数据
python3 scripts/validate.py \
  --excel-dir ~/Desktop/Databank/output \
  --output ~/Desktop/quarterly-report/validation_report.json \
  --start-month 1 --end-month 5 --year 26
```

## 数据源

| 数据源 | 用途 |
|--------|------|
| 容量报表.xlsx | 市场容量、新能源渗透率 |
| 份额报表.xlsx | 品牌/车型/经销商份额 |
| 品牌份额.xlsx | 分代理商品牌份额（竞品分析） |
| 代理商价格段.xlsx | 分代理商价格段份额 |
| 任务报表.xlsx | 任务完成率 |
| 销量报表.xlsx | 渠道结构（零售/批售/本部/分销） |
| 轻卡报表.xlsx | 轻卡容量和份额 |

## 报告结构

1. **执行摘要** - 完成情况、份额、核心问题、下期重点
2. **市场情况** - 容量走势、份额表现、任务完成、轻卡市场
3. **经销商分析** - 分类、份额对比、渠道结构、增长/下滑归因、竞品分析、风险提示
4. **工作计划** - 下期重点、车型推广、行业圈层、后续规划
5. **附录** - 数据来源、口径说明、名称映射、审核记录
