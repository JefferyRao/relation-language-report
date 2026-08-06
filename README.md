---
name: relation-language-report
description: "关系语言健康度报告生成器 — 基于《关系语言模式自测问卷》(survey_id=27521196)，从 list_answers 拉取数据，填充空白 DOCX 模板生成个性化报告。使用位置索引（pos 0-10）而非硬编码 question ID。"
version: 1.0.0
author: Hermes Agent
license: MIT
metadata:
  hermes:
    tags: [report, tencent-survey, docx, scoring, home-farming]
    related_skills: [tencent-survey, wufu-assessment]
---

# 关系语言健康度报告 生成器

## 概述

基于《关系语言模式自测问卷》（survey_id=27521196）的作答数据，填充 30 张表 / 58 个占位符的空白 DOCX 模板，生成个性化《关系语言健康度报告》。

## 问卷结构

- **量表题（11题 Q4-Q14）**：亲子 4 题 + 伴侣 4 题 + 事业 3 题，每题 1-4 分
- **基本信息**：年龄段、想改善的关系、关系杀手排名（单选/多选）
- **改变意愿**：感受、期待、努力、学习形式（单选/多选）
- **收口**：关系评分、姓名、手机（单选 + 文本）

## 计分规则

| 指标 | 公式 |
|------|------|
| 总分 | sum(Q4-Q14)，范围 11-44 |
| 健康指数 | 100 − (raw − 11) ÷ 33 × 100 |
| 风险分级 | 11-19 低 / 20-27 预警 / 28-35 高 / 36-44 危机 |
| 场景分 | 亲子 4题(0-16) / 伴侣 4题(0-16) / 事业 3题(0-12) |

## 六种沟通画像

由 11 题按位置索引分组计分，取最高两组：

| 类型 | 对应题位 |
|------|---------|
| 指责批判型 | 0,4,5,9 |
| 比较否定型 | 1,8 |
| 控制打断型 | 2 |
| 冷战回避型 | 3,6 |
| 隐性期待型 | 7 |
| 骄傲硬话型 | 10 |

## 六级语言伤害

每题命中不同层级（3 能力 / 4 信念 / 5 人格 / 6 存在价值），得分 ≥ 3 计一次命中。

## 用法

```bash
# 1. 拉取作答数据
mcporter call tencent-survey.list_answers --args '{"survey_id":27521196,"per_page":100}' > answers.json

# 2. 生成报告
python3 templates/relation_report_generator.py answers.json --name "姓名" --output 报告.docx

# 3. 上传飞书
lark-cli drive +upload --file "./报告.docx" --folder-token <folder_token>
```

## 核心设计

1. **位置索引**：不依赖 question ID（list_answers 返回的 qid 与 DSM 序号不同），按 star 题在问卷中的自然顺序 pos 0-10 映射
2. **star 题解析**：分数在 `text` 字段（"1"/"2"/"3"/"4"），非 options
3. **模板占位符替换**：全局 scan + cell-level 逐项填充

## 常见陷阱

1. **star 题数据格式**：`list_answers` 返回 `{"type":"star","text":"3"}`，不是 `options[].checked`
2. **段落说明必答**：模板中的 `[段落说明]` 必须加 `[选答]`，否则翻页卡死
3. **问卷创建后状态=收集**：创建后直接进入回收状态，不可编辑；需在 DSL 中一步到位
4. **Table 10 场景优先级**：占位符分散在多个 run 中，需逐 run 匹配替换
5. **多项填空题不可用**：DSL 不支持 `[多项填空题]`，需拆为独立 `[单行文本题]`

## 模板位置

`/root/.hermes/cache/documents/doc_ca1711536e63_关系语言健康度报告_空白模板_原版课程引导优化.docx`

## 生成器脚本

见 `templates/relation_report_generator.py`
