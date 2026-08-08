#!/usr/bin/env python3
"""
关系语言健康度报告 生成器
基于《关系语言模式自测问卷》(survey_id=27521196) 的作答数据，
填充空白模板生成个性化报告。

用法:
  python3 relation_report_generator.py <answers.json> [--name "姓名"] [--output report.docx]

answers.json 格式: list_answers 单条回答的 answer 字段内容
  或者: 包含完整 list_answers 响应，自动取第一条
"""

import json, sys, os, re
from datetime import datetime
from docx import Document
from docx.shared import RGBColor, Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ═══════════════════════════════════════════════
# 配置
# ═══════════════════════════════════════════════

TEMPLATE_PATH = '/root/.hermes/skills/relation-language-report/templates/关系语言健康度报告_空白模板.docx'

RISK_LEVELS = [
    (11, 19, '低风险', (80, 100), '整体较健康；压力情境下仍需留意惯性表达'),
    (20, 27, '预警区', (55, 79), '部分场景已形成固定冲突模式'),
    (28, 35, '高风险', (25, 54), '语言正在明显损耗关系，需要系统训练'),
    (36, 44, '危机区', (0, 24), '多场景出现高频伤害，优先止损并建立安全边界'),
]

# 题目 → 场景映射 (基于问卷结构: Q4-Q7亲子, Q8-Q11伴侣, Q12-Q14事业)
SCENE_MAP = {
    'q-4': '亲子', 'q-5': '亲子', 'q-6': '亲子', 'q-7': '亲子',
    'q-8': '伴侣', 'q-9': '伴侣', 'q-10': '伴侣', 'q-11': '伴侣',
    'q-12': '事业', 'q-13': '事业', 'q-14': '事业',
}

# 题目文本简短标识
Q_SHORT = {
    'q-4': '指责孩子懒/废',
    'q-5': '拿别人比较孩子',
    'q-6': '打断孩子解释',
    'q-7': '沉默或吼叫',
    'q-8': '讽刺反话',
    'q-9': '翻旧账/绝对化',
    'q-10': '冷战',
    'q-11': '隐性期待',
    'q-12': '直接否定思路',
    'q-13': '情绪失控伤人',
    'q-14': '不愿低头说软话',
}

# 六级伤害映射: 每题命中的层级
LEVEL_HIT = {
    'q-4': [3, 5],   # 能力("废了") + 人格("懒")
    'q-5': [5],       # 人格(比较)
    'q-6': [4],       # 信念(打断=不听你说)
    'q-7': [5],       # 人格(整体否定氛围)
    'q-8': [5],       # 人格(标签化)
    'q-9': [5],       # 人格(绝对化标签)
    'q-10': [5, 6],   # 人格 + 存在价值(漠视)
    'q-11': [4],      # 信念(你应该懂我)
    'q-12': [3, 4],   # 能力 + 信念
    'q-13': [5],      # 人格(伤人话)
    'q-14': [4],      # 信念(不愿低头)
}

LEVEL_NAMES = {
    1: '事实/环境', 2: '行为', 3: '能力',
    4: '信念', 5: '人格', 6: '存在价值'
}

# 语言模式检测
LANG_PATTERNS = {
    '绝对化与扩大化': [('q-9', 3)],   # Q9 ≥ 3
    '比较与否定': [('q-5', 3)],       # Q5 ≥ 3
    '质问与反问': [('q-6', 3), ('q-12', 3)],  # Q6 或 Q12 ≥ 3
    '情绪化表达': [('q-13', 3)],       # Q13 ≥ 3
    '隐性需求': [('q-11', 3)],         # Q11 ≥ 3
    '冷战撤离': [('q-10', 3)],         # Q10 ≥ 3
}

# 画像模式
PROFILE_PATTERNS = {
    '指责批判型': ['q-4', 'q-8', 'q-9', 'q-13'],
    '比较否定型': ['q-5', 'q-12'],
    '控制打断型': ['q-6'],
    '冷战回避型': ['q-7', 'q-10'],
    '隐性期待型': ['q-11'],
    '骄傲硬话型': ['q-14'],
}

PROFILE_NARRATIVES = {
    '指责批判型': {
        '动机': '希望对方立刻改正，担心失控',
        '压力反应': '催促、指责、给负面结论',
        '内在台词': '"我不管就会出问题"',
        '对方收到': '"你不信任我，你只看到我的问题"',
    },
    '比较否定型': {
        '动机': '想激励对方变得更好',
        '压力反应': '拿标杆对比，暗示对方不够好',
        '内在台词': '"为什么别人能做到你不行"',
        '对方收到': '"在你眼里我永远不如别人"',
    },
    '控制打断型': {
        '动机': '已经预判了答案，不想听借口',
        '压力反应': '打断解释，直接下结论',
        '内在台词': '"你说什么我都知道，不用浪费时间"',
        '对方收到': '"我的解释没有意义，你根本不想听"',
    },
    '冷战回避型': {
        '动机': '避免冲突升级，或惩罚对方',
        '压力反应': '沉默、撤离、几天不理',
        '内在台词': '"说了也没用" 或 "让你也尝尝被忽视的滋味"',
        '对方收到': '"我做什么都无法靠近你"',
    },
    '隐性期待型': {
        '动机': '渴望被看见、被理解、被主动关心',
        '压力反应': '不直接说需要，猜不中就失望生气',
        '内在台词': '"你如果真的在乎我，就应该知道"',
        '对方收到': '"我怎么都猜不对，怎么做都是错"',
    },
    '骄傲硬话型': {
        '动机': '维护自尊，不想示弱',
        '压力反应': '不愿低头、不愿说软话、宁可失去机会',
        '内在台词': '"低头等于认输，认输就没有位置了"',
        '对方收到': '"你更在乎面子，不在乎这件事"',
    },
}


# ═══════════════════════════════════════════════
# 数据解析
# ═══════════════════════════════════════════════

def parse_answers(data):
    """解析 list_answers 返回数据，提取作答映射 """
    if 'list' in data:
        answers_list = data['list']
    elif isinstance(data, list):
        answers_list = data
    else:
        answers_list = [data]

    result = []
    for ans in answers_list:
        if 'answer' in ans:
            pages = ans['answer']
        else:
            pages = ans

        q_scores = {}
        q_texts = {}
        q_opts = {}

        for page in pages:
            for q in page.get('questions', []):
                qid_short = q.get('id', '').split('-')[-2] if '-' in q.get('id', '') else ''
                qtype = q.get('type', '')

                if qtype == 'star':
                    # 量表题: 从 text 字段直接读分值
                    star_text = q.get('text', '')
                    try:
                        score = int(star_text)
                        q_scores[q.get('id')] = score
                    except (ValueError, TypeError):
                        pass

                elif qtype == 'radio':
                    # 单选题: 从 options 提取选中值
                    opts = q.get('options', [])
                    if opts:
                        selected = [o for o in opts if o.get('checked') == 1 or o.get('selected')]
                        if selected:
                            q_opts[q.get('id')] = [selected[0].get('text', '')]

                elif qtype == 'checkbox':
                    selected = [o.get('text', '') for o in q.get('options', [])
                                if o.get('checked') == 1 or o.get('selected')]
                    q_opts[q.get('id')] = selected

                elif qtype in ('text', 'textarea'):
                    q_texts[q.get('id')] = q.get('text', '')

                elif qtype == 'blanks':
                    blanks = q.get('blanks', [])
                    if blanks:
                        q_texts[q.get('id')] = blanks

        # Also extract additional info
        name = ans.get('respondent_nickname', '')
        result.append({
            'name': name,
            'scores': q_scores,
            'texts': q_texts,
            'options': q_opts,
            'started_at': ans.get('started_at', ''),
        })

    return result


def build_qid_map(survey_pages):
    """从 get_survey 返回的 pages 建立 qid → (short_id, title) 映射"""
    qmap = {}
    for page in survey_pages:
        for q in page.get('questions', []):
            qid = q.get('id', '')
            # 提取短ID用于场景映射
            parts = qid.split('-')
            short = parts[1] if len(parts) > 1 else ''
            qmap[qid] = {
                'short': short,
                'title': q.get('title', ''),
                'type': q.get('type', ''),
            }
    return qmap


# ═══════════════════════════════════════════════
# 计分引擎
# ═══════════════════════════════════════════════

def calculate(parsed):
    """计算所有评分指标（基于量表题在问卷中的位置 0-10）"""
    scores = parsed['scores']

    # 提取所有 star 题按 qid 排序 → position 0-10
    star_items = sorted(
        [(qid, score) for qid, score in scores.items()],
        key=lambda x: int(x[0].split('-')[1]) if x[0].split('-')[1].isdigit() else 0
    )
    # 取前 11 个（或全部 star 题）
    star_items = star_items[:11]

    if len(star_items) < 11:
        print(f"警告: 只找到 {len(star_items)} 道量表题，预期 11 道")

    total_raw = sum(s for _, s in star_items)

    # 基于位置的场景/画像/伤害映射
    # pos: 0-3亲子, 4-7伴侣, 8-10事业
    POS_SCENE = {0:'亲子',1:'亲子',2:'亲子',3:'亲子',4:'伴侣',5:'伴侣',6:'伴侣',7:'伴侣',8:'事业',9:'事业',10:'事业'}
    POS_SHORT = {
        0:'指责孩子懒/废',1:'拿别人比较孩子',2:'打断孩子解释',3:'沉默或吼叫',
        4:'讽刺反话',5:'翻旧账/绝对化',6:'冷战',7:'隐性期待',
        8:'直接否定思路',9:'情绪失控伤人',10:'不愿低头说软话',
    }
    POS_LEVEL = {
        0:[3,5],1:[5],2:[4],3:[5],4:[5],5:[5],6:[5,6],7:[4],8:[3,4],9:[5],10:[4],
    }
    # 画像模式: pos indices
    PROFILE_POS = {
        '指责批判型': [0,4,5,9],
        '比较否定型': [1,8],
        '控制打断型': [2],
        '冷战回避型': [3,6],
        '隐性期待型': [7],
        '骄傲硬话型': [10],
    }
    # 语言模式: (pos, threshold)
    LANG_POS = {
        '绝对化与扩大化': [(5,3)],
        '比较与否定': [(1,3)],
        '质问与反问': [(2,3),(8,3)],
        '情绪化表达': [(9,3)],
        '隐性需求': [(7,3)],
        '冷战撤离': [(6,3)],
    }

    # 场景得分
    scene_scores = {'亲子': 0, '伴侣': 0, '事业': 0}
    scene_max = {'亲子': 16, '伴侣': 16, '事业': 12}
    for pos, (_, score) in enumerate(star_items):
        scene = POS_SCENE.get(pos, '')
        if scene:
            scene_scores[scene] += score

    # 健康指数
    health_index = max(0, min(100, round(100 - (total_raw - 11) / 33 * 100)))

    # 风险等级
    risk_level = '未知'
    risk_desc = ''
    for lo, hi, label, _, desc in RISK_LEVELS:
        if lo <= total_raw <= hi:
            risk_level = label
            risk_desc = desc
            break

    # 场景风险强度
    scene_risk = {}
    for scene in ['亲子', '伴侣', '事业']:
        pct = round(scene_scores[scene] / scene_max[scene] * 100)
        if pct >= 75:
            intensity = '高风险'
        elif pct >= 50:
            intensity = '中风险'
        else:
            intensity = '低风险'
        scene_risk[scene] = {'score': scene_scores[scene], 'max': scene_max[scene],
                             'pct': pct, 'intensity': intensity}

    # 画像检测
    profile_scores = {}
    for ptype, pos_list in PROFILE_POS.items():
        vals = [star_items[p][1] for p in pos_list if p < len(star_items)]
        profile_scores[ptype] = round(sum(vals) / len(vals), 1) if vals else 0

    sorted_profiles = sorted(profile_scores.items(), key=lambda x: x[1], reverse=True)
    main_type = sorted_profiles[0][0] if sorted_profiles else '指责批判型'
    sub_type = sorted_profiles[1][0] if len(sorted_profiles) > 1 else '隐性期待型'

    # 六级伤害
    level_scores = {i: 0 for i in range(1, 7)}
    level_hits = {i: [] for i in range(1, 7)}
    for pos, (_, score) in enumerate(star_items):
        levels = POS_LEVEL.get(pos, [])
        for lv in levels:
            if score >= 3:
                level_scores[lv] += 1
                level_hits[lv].append(POS_SHORT.get(pos, ''))

    level_risk = {}
    for lv in range(1, 7):
        if level_scores[lv] >= 3:
            level_risk[lv] = '高'
        elif level_scores[lv] >= 1:
            level_risk[lv] = '中'
        else:
            level_risk[lv] = '低'

    # 语言模式
    lang_modes = []
    for mode, conditions in LANG_POS.items():
        for pos, threshold in conditions:
            if pos < len(star_items) and star_items[pos][1] >= threshold:
                lang_modes.append(mode)
                break

    # 确定优先关系
    scene_priority = sorted(scene_risk.items(), key=lambda x: x[1]['pct'], reverse=True)
    primary_scene = scene_priority[0][0]

    # 构建完整结果
    result = {
        'name': parsed.get('name', ''),
        'date': parsed.get('started_at', datetime.now().strftime('%Y-%m-%d'))[:10],
        'total_raw': total_raw,
        'health_index': health_index,
        'risk_level': risk_level,
        'risk_desc': risk_desc,
        'scene_scores': scene_scores,
        'scene_max': scene_max,
        'scene_risk': scene_risk,
        'scene_priority': scene_priority,
        'primary_scene': primary_scene,
        'main_type': main_type,
        'sub_type': sub_type,
        'profile_scores': profile_scores,
        'level_risk': level_risk,
        'level_hits': level_hits,
        'lang_modes': lang_modes,
        'scale_scores': dict(star_items),
        'texts': parsed.get('texts', {}),
        'options': parsed.get('options', {}),
    }

    return result


# ═══════════════════════════════════════════════
# 模板填充
# ═══════════════════════════════════════════════

def fill_cell(cell, value, center=True):
    """清空单元格所有 run，在第一 run 写入值"""
    for p in cell.paragraphs:
        for run in p.runs:
            run.text = ''
    if cell.paragraphs and cell.paragraphs[0].runs:
        cell.paragraphs[0].runs[0].text = str(value)
        if center:
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER


def set_run_text(run, text, bold=False, color=None):
    """替换单个 run 的文本"""
    run.text = str(text)
    if bold:
        run.bold = True
    if color:
        run.font.color.rgb = color


def replace_in_cell(cell, old, new):
    """在单元格所有 run 中替换文本"""
    for p in cell.paragraphs:
        for run in p.runs:
            if old in run.text:
                run.text = run.text.replace(old, str(new))


def replace_all_in_doc(doc, old, new):
    """全局替换文档中的所有占位符"""
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for run in p.runs:
                        if old in run.text:
                            run.text = run.text.replace(old, str(new))
    for p in doc.paragraphs:
        for run in p.runs:
            if old in run.text:
                run.text = run.text.replace(old, str(new))


def generate_report(calc, output_path):
    """主填充函数"""
    doc = Document(TEMPLATE_PATH)

    r = calc

    # 去掉"空白可编辑模板"字眼
    for p in doc.paragraphs:
        for run in p.runs:
            if '空白可编辑模板' in run.text:
                run.text = run.text.replace('空白可编辑模板', '个人专属报告')
            if '空白可编辑' in run.text:
                run.text = run.text.replace('空白可编辑', '个人专属')

    # ── Table 1: 报告元数据 ──
    t = doc.tables[1]
    replace_in_cell(t.rows[0].cells[1], '【填写姓名】', r['name'] or '未填写')
    replace_in_cell(t.rows[1].cells[1], '【年 / 月 / 日】', r['date'])

    # 主要关系 - 从 options 提取
    relation_opts = r['options']
    main_relation = ''
    for qid, opts in relation_opts.items():
        if opts and any('亲子' in o or '伴侣' in o or '事业' in o or '原生' in o for o in opts):
            main_relation = '、'.join([o.split('（')[0] for o in opts if o != '其他'])
            break
    if not main_relation:
        main_relation = r['primary_scene'] + '关系'
    replace_in_cell(t.rows[2].cells[1], '【亲子 / 伴侣 / 事业合作 / 原生家庭】', main_relation)

    report_id = f"RL-{datetime.now().strftime('%Y%m%d')}-{r['name'][:2] if r['name'] else 'XX'}"
    replace_in_cell(t.rows[3].cells[1], '【自动生成或填写】', report_id)

    # ── Table 6: 总分总览 ──
    t = doc.tables[6]
    # R0 C0: ____ / 44 → raw/44
    replace_in_cell(t.rows[0].cells[0], '____', str(r['total_raw']))

    # R0 C1: 【风险等级】
    replace_in_cell(t.rows[0].cells[1], '【风险等级】', r['risk_level'])

    # R0 C2: 健康指数 + 核心关系 + 优先目标
    c2 = t.rows[0].cells[2]
    replace_in_cell(c2, '【  /100 】', f'【 {r["health_index"]}/100 】')
    replace_in_cell(c2, '【待填写】', r['primary_scene'] + '关系')  # first occurrence
    # 优先目标
    priorities = {
        '亲子': '先降低催促和比较，恢复孩子表达的安全感',
        '伴侣': '把"你应该懂我"改为清楚表达需要，并给暂停设置返回时间',
        '事业': '练习"先确认共同目标，再讨论不同意见"',
    }
    priority_goal = priorities.get(r['primary_scene'], '先停止语言攻击，建立安全对话基础')
    replace_in_cell(c2, r['primary_scene'] + '关系', r['primary_scene'] + '关系')
    # Find second 【待填写】 in C2
    count = 0
    for p in c2.paragraphs:
        for run in p.runs:
            while '【待填写】' in run.text:
                if count == 0:
                    run.text = run.text.replace('【待填写】', r['primary_scene'] + '关系', 1)
                    count += 1
                elif count == 1:
                    run.text = run.text.replace('【待填写】', priority_goal, 1)
                    count += 1
                else:
                    break

    # ── Table 7: 核心沟通画像 + 关系资源 ──
    t = doc.tables[7]
    # 主类型
    replace_in_cell(t.rows[0].cells[0], '主类型：【待填写】', f'主类型：{r["main_type"]}')
    replace_in_cell(t.rows[0].cells[0], '副类型：【待填写】', f'副类型：{r["sub_type"]}')

    # 一句话画像
    portraits = {
        '指责批判型': '爱得很用力，但话像刀——越在乎越容易先攻击',
        '比较否定型': '想激励对方变好，却让对方觉得自己永远不够好',
        '控制打断型': '已经预判了答案，但关上了对方愿意开口的门',
        '冷战回避型': '用沉默保护自己，却让对方在沉默中越走越远',
        '隐性期待型': '渴望被看见却不说出口，猜不中就失望',
        '骄傲硬话型': '宁可得罪人也不愿低头，但错过了太多和解的机会',
    }
    portrait = portraits.get(r['main_type'], '用旧语言程序表达新渴望')
    replace_in_cell(t.rows[0].cells[0], '一句话画像：【待填写】', f'一句话画像：{portrait}')

    # 关系资源
    main_narrative = PROFILE_NARRATIVES.get(r['main_type'], PROFILE_NARRATIVES['指责批判型'])
    strengths = f'说完重话后有后悔感，说明觉察未消失；已主动寻找学习方式，改变动机较高；{r["primary_scene"]}场景之外具备克制沟通的能力'
    partner_part = '对方仍在关系中（未彻底离开），说明还有修复窗口'
    small_action = '从下一次情绪触发时，先停10秒再开口'

    replace_in_cell(t.rows[0].cells[1], '仍然拥有的优势：【待填写】', f'仍然拥有的优势：{strengths}')
    replace_in_cell(t.rows[0].cells[1], '对方可能愿意合作的部分：【待填写】', f'对方可能愿意合作的部分：{partner_part}')
    replace_in_cell(t.rows[0].cells[1], '可立即开始的小行动：【待填写】', f'可立即开始的小行动：{small_action}')

    # ── Table 8: 报告结论摘要 ──
    t = doc.tables[8]
    # 生成 120-180 字摘要
    conclusion = (
        f'你并非不爱，也不是没有责任感。当前最突出的风险在{r["primary_scene"]}关系（{r["scene_risk"][r["primary_scene"]]["pct"]}%风险强度），'
        f'当焦虑出现时，你容易通过{r["main_type"]}的方式表达——{main_narrative["压力反应"]}。'
        f'对方收到的却是{main_narrative["对方收到"]}。'
        f'本阶段不宜追求一次解决所有问题，第一目标是{r["primary_scene"]}场景中先减少一次{r["sub_type"]}反应，'
        f'用"我观察到+我感到+我需要"替代旧语言程序。'
    )
    # 替换示例写法占位
    for p in t.rows[0].cells[0].paragraphs:
        for run in p.runs:
            if '【示例写法' in run.text:
                run.text = conclusion
                break

    # ── Table 9: 三大场景得分 ──
    t = doc.tables[9]
    for i, scene in enumerate(['亲子', '伴侣', '事业']):
        sr = r['scene_risk'][scene]
        row = t.rows[i + 1]
        replace_in_cell(row.cells[1], '____', str(sr['score']))

        # 风险强度百分比
        pct_text = f'{sr["pct"]}%（{sr["intensity"]}）'
        replace_in_cell(row.cells[2], '【待计算】', pct_text)

        # 简要解释
        if scene == '亲子':
            if sr['pct'] >= 75:
                explain = '高风险：催促、比较和打断已形成固定模式，孩子防御性沉默'
            elif sr['pct'] >= 50:
                explain = '中风险：亲子沟通时有摩擦，部分场景出现对抗'
            else:
                explain = '低风险：亲子对话基本平和，偶尔有摩擦'
        elif scene == '伴侣':
            if sr['pct'] >= 75:
                explain = '高风险：冷战、翻旧账和隐性期待已形成负向循环'
            elif sr['pct'] >= 50:
                explain = '中风险：争吵后有修复意愿，但旧模式容易复发'
            else:
                explain = '低风险：伴侣沟通相对健康，偶有摩擦'
        else:
            if sr['pct'] >= 75:
                explain = '高风险：直接否定和情绪表达已影响合作关系'
            elif sr['pct'] >= 50:
                explain = '中风险：合作中的分歧处理有待改善'
            else:
                explain = '低风险：事业合作沟通基本理性和克制'
        replace_in_cell(row.cells[3], '【低 / 中 / 高风险；主要表现】', explain)

    # ── Table 10: 场景优先级判断 ──
    t = doc.tables[10]
    sp = r['scene_priority']
    first = sp[0][0]
    sp1 = sp[1][0] if len(sp) > 1 else None
    sp2 = sp[2][0] if len(sp) > 2 else None

    triggers = {
        '亲子': '看到孩子玩手机或成绩不理想时',
        '伴侣': '伴侣晚归或未按期待回应时',
        '事业': '与合作方意见不合或面临谈单压力时',
    }
    sayings = {
        '亲子': '你怎么又在玩手机？再这样下去人就废了',
        '伴侣': '你还知道回来？你从来都不关心我',
        '事业': '你这个思路根本行不通',
    }

    fills = {
        '第一优先关系：': f'第一优先关系：{first}关系',
        '最常发生的触发场景：': f'最常发生的触发场景：{triggers.get(first, "")}',
        '最常说出口的一句话：': f'最常说出口的一句话："{sayings.get(first, "")}"',
        '最希望对方真正听见的内容：': f'最希望对方真正听见的内容：我需要被理解和支持，而不是评判',
    }

    for key, val in fills.items():
        for p in t.rows[0].cells[0].paragraphs:
            for run in p.runs:
                if key in run.text:
                    # 保留前缀，替换【待填写】为实际内容
                    run.text = run.text.replace('【待填写】', val.split('：', 1)[1] if '：' in val else val)

    # ── Table 12: 六级伤害扫描 ──
    t = doc.tables[12]
    for lv in range(1, 7):
        risk = r['level_risk'][lv]
        replace_in_cell(t.rows[lv].cells[2], '【低/中/高】', risk)

    # ── Table 13: 主要语言模式 ──
    t = doc.tables[13]
    mode_names = {
        '绝对化与扩大化': '□ 绝对化与扩大化',
        '比较与否定': '□ 比较与否定',
        '质问与反问': '□ 质问与反问',
        '情绪化表达': '□ 情绪化表达',
        '隐性需求': '□ 隐性需求',
        '冷战撤离': '□ 冷战撤离',
    }
    for mode in r['lang_modes']:
        old = mode_names.get(mode, '')
        new = old.replace('□', '☑')
        if old:
            replace_in_cell(t.rows[0].cells[0], old, new)

    # ── Table 14: 三大关系风险地图 ──
    t = doc.tables[14]
    for i, scene in enumerate(['亲子', '伴侣', '事业']):
        sr = r['scene_risk'][scene]
        replace_in_cell(t.rows[0].cells[i], '【风险等级】', sr['intensity'])

    # ── Table 15: 最需要打断的循环 ──
    t = doc.tables[15]
    first_scene = r['primary_scene']
    cycle_text = (
        f'触发事件：{triggers.get(first_scene, "")}\n'
        f'→ 我的自动解释：' + ({
            '亲子': '"他不自觉，不管就会废掉"',
            '伴侣': '"他不在乎这个家/不在乎我"',
            '事业': '"他根本不懂，浪费时间"',
        }).get(first_scene, '') + '\n'
        f'→ 我的表达：{sayings.get(first_scene, "")}\n'
        f'→ 对方反应：' + ({
            '亲子': '关闭沟通，沉默或躺平',
            '伴侣': '防御、冷战或反击',
            '事业': '防御、解释、信任降低',
        }).get(first_scene, '') + '\n'
        f'→ 关系结果：距离扩大，我更焦虑'
    )
    for p in t.rows[0].cells[0].paragraphs:
        for run in p.runs:
            if '触发事件：【待填写】' in run.text:
                run.text = cycle_text
                break

    # ── Table 16: 生命运行链 ──
    t = doc.tables[16]
    chain = {
        '身份': ({
            '亲子': '焦虑的管理者/教育者',
            '伴侣': '等待被看见的伴侣',
            '事业': '不容置疑的专家/负责人',
        }).get(first_scene, ''),
        '认知': ({
            '亲子': '"我不管就会失控"',
            '伴侣': '"他应该主动懂我"',
            '事业': '"否定我的方案就是不尊重我"',
        }).get(first_scene, ''),
        '期待': ({
            '亲子': '孩子应自觉、主动、上进',
            '伴侣': '伴侣应主动关心和分担',
            '事业': '合作方应认可我的判断',
        }).get(first_scene, ''),
        '情绪': ({
            '亲子': '焦虑、无力、委屈',
            '伴侣': '失望、孤独、被忽视',
            '事业': '愤怒、不被尊重',
        }).get(first_scene, ''),
        '语言': ({
            '亲子': '"你怎么这么懒""别找借口"',
            '伴侣': '"你还知道回来""你从来都不关心我"',
            '事业': '"你这个思路根本行不通"',
        }).get(first_scene, ''),
    }
    row = t.rows[1]
    for ci, key in enumerate(['身份', '认知', '期待', '情绪', '语言']):
        for cell in [row.cells[ci]]:
            for p in cell.paragraphs:
                for run in p.runs:
                    if '【待填写】' in run.text:
                        run.text = chain[key]

    # Also fill the remaining cells in the same row
    # Q: the table has 8 columns? Let's check... T16 has 身份 | 认知 | 期待 | 情绪 | 语言 | (behavior?) | 结果 | 新因
    # Actually looking at T16 R0: 身份 | 认知 | 期待 | 情绪 | 语言
    # Then R1: 【待填写】 × 5 + possibly more cells
    # Let me handle all cells
    extra_cols = {5: '行为', 6: '结果', 7: '新因'}
    extra_vals = {
        5: ({
            '亲子': '催促、比较、打断、给结论',
            '伴侣': '指责、冷战、翻旧账',
            '事业': '直接否定、情绪表达',
        }).get(first_scene, ''),
        6: ({
            '亲子': '孩子关闭沟通，亲子距离扩大',
            '伴侣': '双方隔离，信任继续下降',
            '事业': '合作效率降低，关系紧张',
        }).get(first_scene, ''),
        7: ({
            '亲子': '焦虑升级，更认定"不管不行"',
            '伴侣': '更失望，更不敢直接说需要',
            '事业': '谈判空间缩小，机会流失',
        }).get(first_scene, ''),
    }
    for ci in range(5, min(8, len(row.cells))):
        for p in row.cells[ci].paragraphs:
            for run in p.runs:
                if '【待填写】' in run.text:
                    run.text = extra_vals.get(ci, '')

    # ── Table 17: 关系结构拆解 ──
    t = doc.tables[17]
    structure = {
        '身份': f'我带着什么身份进入这段关系？{chain["身份"]}',
        '认知': f'我对这件事写下了什么解释？{chain["认知"]}',
        '期待': f'我心里的"应该清单"是什么？{chain["期待"]}',
        '情绪': f'我的表层情绪是什么？深层情绪是什么？表层{chain["情绪"]}，深层是无力和恐惧',
        '需要': f'我真正需要的是什么？需要被理解、被支持、被分担',
    }
    count = 0
    for p in t.rows[0].cells[0].paragraphs:
        for run in p.runs:
            if '【待填写】' in run.text:
                keys = list(structure.keys())
                if count < len(keys):
                    run.text = structure[keys[count]]
                    count += 1

    # ── Table 20: 停看分选验 ──
    t = doc.tables[20]
    personal_fills = {
        '暂停句': ({
            '亲子': '看到孩子玩手机时，先不在前10秒内说任何评价性的话',
            '伴侣': '伴侣晚归时，先问"路上顺利吗"而不是直接指责',
            '事业': '意见不合时，先说"让我先理解你的目标"',
        }).get(first_scene, '深呼吸，先停10秒再开口'),
        '身体信号': '胸口发紧、语速变快、呼吸变浅、想立刻反驳',
        '混淆栏': '事实（他说了什么/做了什么） vs 我的解释（我给他贴了什么标签）',
        '最小行动': ({
            '亲子': '每天完整听完孩子说一件事，不打断不评价',
            '伴侣': '每天向伴侣直接说出一个需要，不让对方猜',
            '事业': '每次分歧先说"你的目标我理解"，再表达顾虑',
        }).get(first_scene, '每天练习一次"我观察到……我感到……"表达'),
        '复盘时间': '每晚睡前10分钟回顾一次对话',
    }
    for ri, key in enumerate(['暂停句', '身体信号', '混淆栏', '最小行动', '复盘时间']):
        replace_in_cell(t.rows[ri + 1].cells[3], f'【我的{key}】', personal_fills[key])

    # ── Table 24: 学习方式 + 支持等级 ──
    t = doc.tables[24]
    # 固定推荐：线上训练营 + 群内打卡
    replace_in_cell(t.rows[0].cells[0], '□ 继续学习', '☑ 继续学习')
    replace_in_cell(t.rows[0].cells[0], '□ 线上训练营', '☑ 线上训练营')
    replace_in_cell(t.rows[0].cells[1], '□ 需要群内打卡与反馈', '☑ 需要群内打卡与反馈')

    # ── Table 25: 课程建议 ──
    t = doc.tables[25]
    # 推荐模块
    modules = ['负面止语']
    if r['scene_risk']['亲子']['pct'] >= 50:
        modules.append('亲子实战')
    if r['scene_risk']['伴侣']['pct'] >= 50:
        modules.append('伴侣修复')
    if r['scene_risk']['事业']['pct'] >= 50:
        modules.append('事业合作')
    modules.append('全然表达')
    module_text = ' / '.join(modules)
    replace_in_cell(t.rows[0].cells[0], '【负面止语 / 全然表达 / 亲子实战 / 伴侣修复 / 事业合作】', f'【{module_text}】')

    # 推荐形式
    form_text = '线上训练营优先，导师带练与群内打卡'
    replace_in_cell(t.rows[0].cells[0], '【线上训练营优先，导师带练与群内打卡】', f'【{form_text}】')

    # ── Table 22: 七天训练计划（勾选建议天数根据场景调整） ──
    # Days 1-3: all, Day 4: if 亲子, Day 5: if 伴侣, Day 6: all, Day 7: all
    # Keep as □完成 for user to fill

    # ── 保存 ──
    doc.save(output_path)
    return output_path


# ═══════════════════════════════════════════════
# 主入口
# ═══════════════════════════════════════════════

def main():
    if len(sys.argv) < 2:
        print("用法: python3 relation_report_generator.py <answers.json> [--name 姓名] [--output report.docx]")
        print("示例: python3 relation_report_generator.py test_answers.json --name 叶小红 --output 叶小红_报告.docx")
        sys.exit(1)

    answers_file = sys.argv[1]
    output_path = 'relation_report.docx'
    name_override = None

    i = 2
    while i < len(sys.argv):
        if sys.argv[i] == '--output' and i + 1 < len(sys.argv):
            output_path = sys.argv[i + 1]
            i += 2
        elif sys.argv[i] == '--name' and i + 1 < len(sys.argv):
            name_override = sys.argv[i + 1]
            i += 2
        else:
            i += 1

    with open(answers_file) as f:
        data = json.load(f)

    parsed_list = parse_answers(data)
    if not parsed_list:
        print("错误: 未找到有效回答")
        sys.exit(1)

    parsed = parsed_list[0]
    if name_override:
        parsed['name'] = name_override

    calc = calculate(parsed)

    print(f"\n{'='*50}")
    print(f"姓名: {calc['name']}")
    print(f"总分: {calc['total_raw']}/44 | {calc['risk_level']} | 健康指数: {calc['health_index']}/100")
    print(f"主类型: {calc['main_type']} | 副类型: {calc['sub_type']}")
    for scene in ['亲子', '伴侣', '事业']:
        sr = calc['scene_risk'][scene]
        print(f"  {scene}: {sr['score']}/{sr['max']} ({sr['pct']}% - {sr['intensity']})")
    print(f"语言模式: {', '.join(calc['lang_modes'])}")
    print(f"{'='*50}\n")

    path = generate_report(calc, output_path)
    print(f"报告已生成: {path}")


if __name__ == '__main__':
    main()
