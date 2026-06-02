# Automotive Feedback MIS Coursework

汽车用户反馈信息资源挖掘与管理决策支持课程项目。

本项目按“信息资源管理”课程作业组织，重点展示从公开汽车口碑数据到管理决策信息的完整过程：数据整理、信息抽取、问题聚类、统计分析、图表输出和管理建议。默认实验完全离线运行，不需要外部API key。

## 项目目标

- 将汽车用户评论从非结构化文本整理为结构化信息资源。
- 抽取产品特征、情感倾向、问题类别、证据词和管理建议。
- 构建1000条以上实验数据集，保留清洗、抽取和分析过程日志。
- 生成可直接放入课程报告/PPT的高饱和统计图表。

## 当前实验结果

已生成：

- 实验数据：3165条评论。
- 数据来源：2263条本地标注语料 + 902条公开网页口碑语料。
- 情感结构：负面1726条，正面1287条，中性152条。
- 离线模式：外部API调用次数为0。
- 图表资产：统计图、课程知识映射图、过程留痕截图和公开采集日志截图。
- Word报告：已生成完整课程报告，包含过程留痕、课堂知识映射、小组贡献说明、实验结果和真实运行截图。

## 目录结构

```text
.
├── configs/
│   ├── issue_taxonomy.json
│   └── prompt_templates/
├── data/
│   ├── raw/
│   └── processed/
├── docs/
│   ├── coursework_project_plan.md
│   ├── data_collection_notes.md
│   ├── experiment_results.md
│   └── process_log.md
├── outputs/
│   ├── figures/
│   ├── logs/
│   └── reports/
├── scripts/
│   ├── 01_build_coursework_dataset.py
│   ├── 02_offline_agent_extract.py
│   ├── 03_build_experiment_assets.py
│   ├── 04_collect_public_reviews.py
│   ├── 05_build_course_report.py
│   ├── 06_build_enhanced_course_report.py
│   ├── 07_build_template_coursework_report.py
│   ├── 08_insert_real_trace_screenshots.py
│   └── run_all.py
├── output/
│   └── doc/
├── features_list.json
├── test.xlsx
└── maiteng_2020_TSI.xlsx
```

## 快速运行

```bash
python scripts/run_all.py
```

或者分步运行：

```bash
python scripts/01_build_coursework_dataset.py
python scripts/02_offline_agent_extract.py
python scripts/03_build_experiment_assets.py
python scripts/06_build_enhanced_course_report.py
```

如需重新采集公开网页口碑数据，先执行：

```bash
python scripts/04_collect_public_reviews.py
```

## 核心输出

数据：

- `data/processed/reviews_1000plus_clean.csv`
- `data/processed/reviews_labeled.csv`
- `data/processed/demo_reviews.csv`

日志：

- `outputs/logs/cleaning_report.json`
- `outputs/logs/public_crawl_log.csv`
- `outputs/logs/offline_extraction_report.json`
- `outputs/logs/extraction_process_log.csv`
- `outputs/logs/experiment_assets_report.json`

报告表：

- `outputs/reports/data_overview.csv`
- `outputs/reports/cleaning_summary.csv`
- `outputs/reports/negative_issue_leaderboard.csv`
- `outputs/reports/management_priority_table.csv`
- `outputs/reports/typical_review_examples.csv`

图表：

- `outputs/figures/02_sentiment_distribution_bar.png`
- `outputs/figures/07_text_length_by_sentiment_boxplot.png`
- `outputs/figures/11_feature_sentiment_heatmap.png`
- `outputs/figures/14_management_priority_quadrant.png`

完整图表清单见：

- `outputs/reports/experiment_summary.md`

Word报告：

- `output/doc/汽车用户反馈信息资源挖掘与管理决策支持课程报告.docx`
- `output/doc/汽车用户反馈信息资源挖掘与管理决策支持课程作业_模板版.docx`
- `output/doc/汽车用户反馈信息资源挖掘与管理决策支持课程作业_最终版.docx`
- `output/doc/汽车用户反馈信息资源挖掘与管理决策支持课程作业_优化版_真实留痕版.docx`

## 方法说明

项目默认使用“离线信息抽取器”完成结构化处理：

- 已有极性字段时，优先使用参考极性作为情感标签。
- 产品特征从`features_list.json`标准词表中匹配。
- 问题类别按`configs/issue_taxonomy.json`映射。
- 对没有明确标注的新评论，使用关键词和否定规则作为fallback。
- 每条记录输出证据词、置信度、严重度和管理建议。

这种设计便于课堂作业展示过程留痕：规则可解释、字段可审计、结果可复现。

## 发布前注意

- 不提交任何API key或个人隐私信息。
- 若后续继续采集公开网页数据，需要记录来源URL、采集时间和清洗过程。
- 课程报告重点写信息资源管理流程、课堂知识映射和项目完成过程，不只写模型指标。
