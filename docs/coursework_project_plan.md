# 课程项目实施规划

## 项目定位

项目名称：基于大模型的汽车用户反馈信息资源挖掘与管理决策支持系统

项目目标不是只追求一个模型指标，而是完整展示一个信息资源管理过程：
- 从公开汽车口碑页面采集非结构化用户反馈。
- 对原始评论进行清洗、去重、字段标准化和数据集扩充。
- 通过提示词工程调用大模型，把评论转为结构化的产品特征、情感倾向和问题类别。
- 汇总输出产品问题排行榜、负面问题聚类、典型评论证据和管理建议。
- 保留采集、清洗、标注、实验和报告生成过程的可追溯记录。

## 当前基础

已有本地材料：
- `test.xlsx`：2062条标注汽车评论，适合做模型提示和标签体系验证。
- `maiteng_2020_TSI.xlsx`：212条迈腾案例数据，适合做课程演示样本，但规模偏小。
- `features_list.json`：汽车产品特征词表。
- `product_issue_leaderboard.csv`：已有产品问题聚合结果。
- 脚本原型：情感分类、方面-情感联合抽取、负面问题聚类。

需要改造的问题：
- 脚本耦合度高，API key写死为空，缺少配置管理。
- 入口分散，缺少课堂演示脚本。
- 缺少数据采集、清洗、扩充和过程日志。
- 缺少面向课程报告的图表和管理分析输出。
- 原始项目结构不适合直接发布到新的课程项目仓库。

## 数据扩充方案

目标：把迈腾案例数据从212条扩充到1000条以上。

优先数据源：
- 懂车帝迈腾口碑页：https://www.dongchedi.com/auto/series/score/415-x-x-x-x-x-x
- 汽车之家口碑页：作为备用公开来源。
- 车质网口碑或投诉页：适合补充负面质量问题，但字段口径要单独标记。

Browser可行性检查结论：
- Browser插件可以打开懂车帝页面。
- 页面可见车型、车主评价、评论正文、标签计数和评分信息。
- 页面上能看到“动力十足(492)”“整体空间出色(439)”“有异响(122)”“变速箱换挡顿挫(87)”等聚合标签，说明该页面本身有足够的用户反馈信号。
- 当前页面一次可见约15条长评论，后续需要进一步确认分页或接口规则。

采集策略：
1. 先做小规模探测采集。
   - 只采集公开可见文本。
   - 不登录、不绕过验证码、不突破反爬限制。
   - 保存页面URL、采集时间、车型、正文、可见标签、来源平台。

2. 再做1000+数据扩充。
   - 如果懂车帝分页可稳定访问，则优先采集迈腾多页口碑。
   - 如果单一车型不足1000条，则加入帕萨特、雅阁、凯美瑞、天籁等同级B级车，形成“中型车用户反馈数据集”。
   - 报告中说明：主分析对象为迈腾，同级车型用于扩充语料、对照标签和增强模型判断。

3. 建立数据分层。
   - 原始数据：`data/raw/*.csv`
   - 清洗数据：`data/processed/reviews_clean.csv`
   - 标注数据：`data/processed/reviews_labeled.csv`
   - 课堂演示样本：`data/processed/demo_reviews.csv`

4. 数据字段设计。
   - `source_platform`
   - `source_url`
   - `crawl_time`
   - `brand`
   - `series`
   - `model_year`
   - `model_name`
   - `review_text`
   - `raw_tags`
   - `like_count`
   - `comment_count`
   - `clean_text`
   - `pred_feature`
   - `pred_sentiment`
   - `pred_issue_category`
   - `management_suggestion`

## 代码改造方案

目标结构：

```text
.
├── configs/
│   ├── config.example.yaml
│   └── prompt_templates/
├── data/
│   ├── raw/
│   └── processed/
├── docs/
│   ├── coursework_project_plan.md
│   ├── process_log.md
│   └── data_collection_notes.md
├── outputs/
│   ├── figures/
│   ├── logs/
│   └── reports/
├── src/
│   ├── data_collection/
│   ├── data_processing/
│   ├── llm_extraction/
│   ├── analysis/
│   └── reporting/
├── scripts/
│   ├── 01_collect_reviews.py
│   ├── 02_clean_reviews.py
│   ├── 03_label_with_llm.py
│   ├── 04_analyze_issues.py
│   └── 05_build_report_assets.py
└── app.py
```

第一阶段先不大规模重构，先加可运行能力：
- `requirements.txt`
- `.env.example`
- `configs/config.example.yaml`
- `scripts/data_overview.py`
- `scripts/demo_extract.py`
- `scripts/build_report_assets.py`

第二阶段再迁移到`src/`：
- 把提示词模板从脚本中拆出来。
- 把API调用封装成统一客户端。
- 把数据读取、清洗、标注、聚类、报表输出拆成模块。
- 保留旧脚本作为`legacy/`，体现项目从原型到课程系统的演进。

## 过程留痕设计

每一步都要产生可展示证据：

1. 数据采集留痕
   - `outputs/logs/crawl_log.csv`：采集URL、时间、页码、条数、状态。
   - `docs/data_collection_notes.md`：记录数据源选择理由、失败页面、反爬限制。
   - `outputs/figures/browser_source_screenshot.png`：公开页面截图。

2. 数据清洗留痕
   - 原始条数、去重条数、空值条数、最终条数。
   - `outputs/logs/cleaning_report.json`
   - 清洗前后样例对照表。

3. 提示词工程留痕
   - `configs/prompt_templates/*.md`保存每版提示词。
   - `outputs/logs/prompt_run_log.csv`记录模型、提示词版本、输入条数、解析成功率。
   - 保存若干原始LLM响应，展示JSON约束和错误修复过程。

4. 分析留痕
   - 情感分布图。
   - 产品特征Top N柱状图。
   - 负面问题排行榜。
   - 典型评论证据表。
   - 管理建议表。

5. Git留痕
   - 每个阶段一个commit。
   - commit主题建议：
     - `init coursework project structure`
     - `add review collection prototype`
     - `add data cleaning pipeline`
     - `add llm extraction demo`
     - `add issue analysis report assets`
     - `add coursework report draft`

## 课程报告表达方式

报告重点放在“过程”和“管理价值”，不是单纯模型分数。

建议章节：
1. 项目背景与问题定义
2. 数据源选择与信息采集过程
3. 数据清洗与信息组织
4. 大模型提示词工程设计
5. 汽车用户反馈结构化抽取
6. 负面问题聚类与管理分析
7. 系统演示与结果展示
8. 项目过程记录与工作量说明
9. 不足与后续改进

## 近期执行计划

第1步：数据源探测
- 用Browser确认懂车帝、汽车之家、车质网页面可见字段。
- 记录每个源的可采字段、限制、可预计数据量。
- 输出`docs/data_collection_notes.md`。

第2步：采集原型
- 写一个只采集10-30条的探测脚本。
- 保存`data/raw/source_probe.csv`。
- 输出采集日志和截图。

第3步：扩充到1000+
- 优先扩充迈腾。
- 不够则加入同级车型对照组。
- 输出`data/processed/reviews_clean.csv`。

第4步：大模型标注
- 先标注50条验证提示词。
- 再批量处理全部数据。
- 输出结构化字段和失败样本。

第5步：管理分析与报告素材
- 生成图表、排行榜、典型评论表、管理建议表。
- 准备Word报告和PPT。

