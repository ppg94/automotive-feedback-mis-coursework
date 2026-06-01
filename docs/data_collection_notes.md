# 数据采集说明

## 采集原则

- 仅采集公开可见的汽车口碑文本和页面上已经展示的统计信息。
- 不登录账号、不提交表单、不绕过验证码、不破解接口限制。
- 控制采集频率，避免对网站造成压力。
- 原始数据保留来源URL和采集时间，便于课程报告中说明数据来源和可追溯性。
- 若某平台限制明显，则停止自动采集，改为采样截图或更换公开数据源。

## 候选数据源

### 懂车帝口碑

候选URL：

`https://www.dongchedi.com/auto/series/score/415-x-x-x-x-x-x`

适用性：
- 可见车主长文本评价。
- 可见车型信息。
- 可见标签统计，例如动力、空间、油耗、异响、顿挫等。
- 当前页面一次可见约15条评价，需要继续确认分页或动态加载规则。

拟采字段：
- `source_platform`
- `source_url`
- `crawl_time`
- `series`
- `model_name`
- `review_text`
- `raw_tags`
- `comment_count`
- `like_count`

### 汽车之家口碑

适用性：
- 作为备用数据源。
- 通常车系口碑页面结构较稳定，但可能有分页和反爬限制。

拟采字段：
- 车系、车型、购车时间、口碑正文、优点、缺点、评分。

### 车质网

适用性：
- 更偏投诉和质量问题。
- 适合补充负面反馈，但不能和普通口碑直接混用，需要在字段中标记来源类型。

拟采字段：
- 车型、问题描述、问题类别、投诉时间、处理状态。

## 数据规模方案

首选方案：
- 主体采集迈腾车主口碑，目标1000条以上。

备选方案：
- 如果迈腾单车型公开可采文本不足1000条，则加入同级B级车作为对照组：
  - 帕萨特
  - 雅阁
  - 凯美瑞
  - 天籁
  - 君越

报告表达：
- 迈腾作为主案例。
- 同级车型作为语料扩充和对照分析来源。
- 不把不同平台数据直接混为一个口径，保留`source_platform`和`series`字段。

## 采集产物

计划输出：
- `data/raw/dongchedi_maiteng_probe.csv`
- `data/raw/autohome_maiteng_probe.csv`
- `data/raw/reviews_raw.csv`
- `data/processed/reviews_clean.csv`
- `outputs/logs/crawl_log.csv`
- `outputs/logs/cleaning_report.json`

## 风险与处理

- 页面动态渲染：优先用Browser/Playwright采集可见文本。
- 接口变化：不依赖未确认的私有接口，先做页面可见文本采集。
- 反爬限制：降低频率，遇到验证码或登录要求立即停止。
- 数据重复：按`source_platform + series + model_name + review_text`去重。
- 长文本混杂：保留原文，另生成`clean_text`用于模型输入。

