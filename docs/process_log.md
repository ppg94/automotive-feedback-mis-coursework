# 项目过程记录

## 2026-05-31

### 项目定位

将项目定位为“基于大模型的汽车用户反馈信息资源挖掘与管理决策支持系统”。

本项目按正常课堂作业推进，重点展示信息资源管理过程：
- 信息采集：公开汽车口碑数据。
- 信息组织：清洗、去重、字段标准化、产品特征词表。
- 信息处理：提示词工程和大模型结构化抽取。
- 信息服务：问题排行榜、负面聚类、管理建议。

### 仓库准备

已将代码仓库放到课程目录：

`F:\本科\管理信息系统\管理信息_课程报告\Implicit-Sentiment-Joint-Extraction-Automotive`

后续计划在此基础上改造成课程项目仓库，再发布到新的GitHub仓库。

### 数据基础检查

已有数据：
- `test.xlsx`：2062条汽车评论标注数据。
- `maiteng_2020_TSI.xlsx`：212条迈腾案例数据。
- `features_list.json`：汽车产品特征词表。

问题判断：
- 212条案例数据偏少，不足以支撑“信息资源采集与处理”的工作量展示。
- 需要扩充到1000条以上，并保留采集、清洗、标注和分析日志。

### Browser数据源探测

已使用Browser插件打开懂车帝迈腾口碑页：

`https://www.dongchedi.com/auto/series/score/415-x-x-x-x-x-x`

初步可见信息：
- 页面标题：迈腾怎么样_迈腾值得买吗_懂车帝
- 页面包含车型、车主评价、长文本评论、聚合标签和评分信息。
- 可见聚合标签示例：动力十足(492)、整体空间出色(439)、有异响(122)、变速箱换挡顿挫(87)、油耗高(58)、胎噪大(56)。
- 当前页面一次可见约15条长评论，需要进一步确认分页或接口规则。

下一步：
- 继续探测懂车帝分页或接口。
- 对比汽车之家、车质网等备用来源。
- 写小规模采集原型，先保存10-30条公开评论样本。

### 离线实验流水线实现

已新增课程项目脚本：

- `scripts/01_build_coursework_dataset.py`
- `scripts/02_offline_agent_extract.py`
- `scripts/03_build_experiment_assets.py`
- `scripts/run_all.py`

实验不调用外部API，使用已有极性字段、标准特征词表和离线规则抽取器完成结构化处理。

### 实验资产生成

执行命令：

`python scripts/run_all.py`

验证结果：

- 最终实验数据：2263条。
- 负面评论：1563条。
- 正面评论：700条。
- 外部API调用：0次。
- 产品特征任意命中率：0.9708。
- SVG图表：14张。
- PNG图表：14张。

关键输出：

- `data/processed/reviews_labeled.csv`
- `outputs/logs/extraction_process_log.csv`
- `outputs/reports/management_priority_table.csv`
- `outputs/reports/typical_review_examples.csv`
- `outputs/figures/07_text_length_by_sentiment_boxplot.png`
- `outputs/figures/14_management_priority_quadrant.png`

已视觉抽查柱状图、箱线图、热力图和四象限图，中文可读，配色满足高饱和展示要求。

### 公开网页数据采集与新版实验

已新增公开网页采集脚本：

- `scripts/04_collect_public_reviews.py`

采集结果：

- 访问公开口碑页面：147个。
- 采集唯一车主评价：902条。
- 原始数据：`data/raw/dongchedi_public_reviews.csv`
- 采集日志：`outputs/logs/public_crawl_log.csv`

合并公开网页语料后重新运行实验：

- 最终实验数据：3165条。
- 本地有参考标注记录：2263条。
- 公开网页无参考标注记录：902条。
- 外部API调用：0次。
- 情感来源：2263条使用已有极性字段，902条使用关键词fallback。
- 情感结构：负面1726条、正面1287条、中性152条。
- 产品特征任意命中率在有参考标注记录上为0.9708。
