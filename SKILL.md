---
name: relation-language-report
description: "关系语言健康度报告生成器 — 基于《关系语言模式自测问卷》(survey_id=27521196)，从 list_answers 拉取数据，填充空白 DOCX 模板生成个性化报告。支持单份和批量模式，自动去重、按日期归档。使用位置索引（pos 0-10）而非硬编码 question ID。"
version: 1.1.0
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

## 模板文件

空白模板已嵌入本 skill 的 `templates/` 目录：

- **空白模板**：`templates/关系语言健康度报告_空白模板.docx`（30 张表，58 个占位符）
- **生成器**：`templates/relation_report_generator.py`

生成器中的 `TEMPLATE_PATH` 已指向 skill 目录下的持久路径，重启/清理不会丢失。

## 用法

### 单份报告

```bash
# 1. 拉取作答数据
mcporter call tencent-survey.list_answers --args '{"survey_id":27521196,"per_page":100}' > answers.json

# 2. 生成报告
python3 templates/relation_report_generator.py answers.json --name "姓名" --output 报告.docx

# 3. 上传飞书
lark-cli drive +upload --file "./报告.docx" --folder-token <folder_token>
```

### 批量生成（推荐）

```bash
# 1. 拉取全量回答
mcporter call tencent-survey.list_answers --args '{"survey_id":27521196,"per_page":100}' > /tmp/hermes/answers_27521196_all.json

# 2. 批量生成（自动去重、按日期分目录）
python3 scripts/batch_generate_reports.py

# 3. 创建飞书文件夹并按日期归档
lark-cli drive +create-folder --name "关系语言报告_2026-08-06"
# 逐个上传到文件夹（注意用 --folder-token 非 --folder）
lark-cli drive +upload --folder-token <token> --file "./姓名_关系语言报告.docx"
```

批量脚本功能：
- 从 `answers_27521196_all.json` 读取全量回答
- 自动去重：按姓名匹配 `EXISTING_NAMES` 列表跳过已出报告
- 输出按日期分目录：`/tmp/hermes/reports_27521196/<date>/姓名_关系语言报告.docx`

## 核心设计

1. **位置索引**：不依赖 question ID（list_answers 返回的 qid 与 DSM 序号不同），按 star 题在问卷中的自然顺序 pos 0-10 映射
2. **star 题解析**：分数在 `text` 字段（"1"/"2"/"3"/"4"），非 options
3. **模板占位符替换**：全局 scan + cell-level 逐项填充

## 常见陷阱

1. **star 题数据格式**：`list_answers` 返回 `{"type":"star","text":"3"}`，不是 `options[].checked`
2. **段落说明必答**：模板中的 `[段落说明]` 必须加 `[选答]`，否则翻页卡死
3. **问卷创建后状态=收集**：创建后直接进入回收状态，不可编辑；需在 DSL 中一步到位
4. **Table 10 场景优先级**：占位符分布在多个 run 中，用 run 级前缀匹配（`'第一优先关系：' in run.text`）而非整体替换；不能先清空再追加——run 结构会被破坏
5. **多项填空题不可用**：DSL 不支持 `[多项填空题]`，需拆为独立 `[单行文本题]`
6. **Table 24 支持等级**：固定推荐 `☑ 需要群内打卡与反馈`（不分风险等级）
7. **模板占位文字清理**：生成报告前 `replace_in_cell` 移除「空白可编辑模板」→「个人专属报告」
9. **模板文件易丢失**：模板路径 `/root/.hermes/cache/documents/` 为缓存目录，系统清理/重启后可能丢失。已将模板备份到 skill 的 `templates/` 目录，批量脚本 `scripts/batch_generate_reports.py` 中的 `TEMPLATE_PATH` 默认指向该持久路径。每次模板更新后执行：`cp <新模板> /root/.hermes/skills/relation-language-report/templates/关系语言健康度报告_空白模板_原版课程引导优化.docx`

10. **姓名提取回退**：`respondent_nickname` 字段可能为空；必须回退到 text/textarea 类型题目的第一个非空值作为姓名。批量脚本 `parse_answers()` 已实现此逻辑。

11. **飞书上传参数**：lark-cli 的 `drive +upload` 参数是 `--folder-token`（不是 `--folder`）。文档归档按日期分文件夹：`关系语言报告_YYYY-MM-DD`。

## 生成器脚本

| 文件 | 用途 |
|------|------|
| `templates/relation_report_generator.py` | 单份报告生成器 |
| `scripts/batch_generate_reports.py` | 批量生成器（全量拉取→去重→计分→填充→按日期分目录） |
| `templates/关系语言健康度报告_空白模板_原版课程引导优化.docx` | DOCX 空白模板（持久备份） |
