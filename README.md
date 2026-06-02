# 汽车用户反馈信息资源挖掘与管理决策支持

![合肥工业大学校徽](docs/assets/hfut_logo.png)

本仓库为合肥工业大学（HFUT）钟金宏老师课堂作业项目，课程作业小组为第24组。项目围绕汽车用户公开口碑评论展开，目标是把分散、非结构化的用户反馈整理为可复核、可统计、可用于管理决策的信息资源。

## 小组信息

- 学校：合肥工业大学
- 课程：管理信息系统相关课堂作业
- 任课教师：钟金宏老师
- 小组：第24组
- 组长：常耕嘉
- 组员：常耕嘉、林荣城、肖嘉泽、崔屹松、彭帅阳、陈学鹏

## 项目简介

本项目以汽车用户评论为对象，完成了从数据获取、数据清洗、字段设计、离线信息抽取、统计分析、结果可视化到课程报告生成的一整套流程。我们重点保留了过程材料，包括公开评论采集日志、清洗报告、抽取记录、结果表格、统计图表、代码运行截图和Word报告生成记录。

项目不是单纯追求模型指标，而是按照课堂作业要求展示信息资源管理过程：数据如何产生、如何被清洗、如何变成信息、如何支撑管理判断，以及这些结果怎样和课堂知识对应起来。

## 完成内容

- 构建1000条以上汽车评论实验数据集。
- 将公开网页评论和本地整理数据合并为统一字段体系。
- 对评论进行情感倾向、产品特征、问题类别、证据词和管理建议抽取。
- 生成清洗报告、采集日志、抽取日志和实验统计表。
- 输出多张统计图，包括情感分布、特征频次、问题类别、特征-情感矩阵和管理优先级图。
- 生成课程报告Word文档，包含课堂知识映射、小组协作过程、真实运行截图和实验结果说明。

## 当前结果

- 最终有效评论记录：3165条
- 本地整理语料：2263条
- 公开网页口碑语料：902条
- 负面评论：1726条
- 正面评论：1287条
- 中性评论：152条
- 离线抽取模式：外部接口调用次数为0
- 主要过程材料：数据文件、日志文件、统计图表、真实运行截图和课程报告

## 目录结构

```text
.
├── configs/                 配置文件与问题分类规则
├── data/                    原始数据与处理后数据
├── docs/                    项目说明、过程记录和仓库图片资源
│   └── assets/              合肥工业大学校徽等展示资源
├── output/doc/              Word课程报告
├── outputs/figures/         统计图、过程图和真实留痕截图
├── outputs/logs/            数据清洗、采集和抽取日志
├── outputs/reports/         实验结果表和汇总表
├── scripts/                 数据处理、抽取、制图和报告生成脚本
├── features_list.json       汽车产品特征词表
├── requirements.txt         Python依赖说明
└── README.md                仓库说明
```

## 快速运行

完整执行流程：

```bash
python scripts/run_all.py
```

分步执行流程：

```bash
python scripts/01_build_coursework_dataset.py
python scripts/02_offline_agent_extract.py
python scripts/03_build_experiment_assets.py
python scripts/06_build_enhanced_course_report.py
```

如需重新采集公开网页评论，可执行：

```bash
python scripts/04_collect_public_reviews.py
```

如需把真实运行截图插入优化版课程报告，可执行：

```bash
python scripts/08_insert_real_trace_screenshots.py
```

## 主要输出文件

数据文件：

- `data/processed/reviews_1000plus_clean.csv`
- `data/processed/reviews_labeled.csv`
- `data/processed/demo_reviews.csv`

日志文件：

- `outputs/logs/cleaning_report.json`
- `outputs/logs/public_crawl_log.csv`
- `outputs/logs/offline_extraction_report.json`
- `outputs/logs/extraction_process_log.csv`
- `outputs/logs/experiment_assets_report.json`

结果表：

- `outputs/reports/data_overview.csv`
- `outputs/reports/cleaning_summary.csv`
- `outputs/reports/negative_issue_leaderboard.csv`
- `outputs/reports/management_priority_table.csv`
- `outputs/reports/typical_review_examples.csv`

课程报告：

- `output/doc/汽车用户反馈信息资源挖掘与管理决策支持课程作业_最终版.docx`
- `output/doc/汽车用户反馈信息资源挖掘与管理决策支持课程作业_优化版_真实留痕版.docx`

## 方法说明

项目默认使用离线信息抽取流程，便于课堂作业复核和复现。已有极性字段的评论优先采用原始极性作为参考，没有明确标注的评论则通过关键词、否定规则和特征词表进行补充判断。

处理过程主要包括四步：

1. 数据汇总：合并本地整理语料和公开网页评论。
2. 数据清洗：统一字段、去除重复记录、保留来源和时间信息。
3. 信息抽取：识别产品特征、情感倾向、问题类别、证据词和管理建议。
4. 结果表达：生成统计图、结果表、过程截图和课程报告。

## 课堂知识对应

项目围绕管理信息系统课程知识进行组织，重点体现以下内容：

- 数据、信息、知识之间的转化关系。
- 信息资源生命周期中的采集、组织、处理、分析和利用。
- 管理信息系统的输入、处理、存储、输出和控制功能。
- 面向操作层、管理层和战略层的不同信息需求。
- 信息质量、数据来源、过程留痕和公开数据边界。

## 发布说明

本仓库用于课程作业展示和过程复现。仓库不包含任何接口密钥，不上传个人隐私信息。公开评论数据仅用于课堂学习和信息资源管理流程展示，课程提交以Word报告为主，仓库用于说明代码、数据处理流程和过程材料。
