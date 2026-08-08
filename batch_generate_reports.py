#!/usr/bin/env python3
"""批量生成报告 — 基于新模板"""
import json, sys, os, re
from datetime import datetime
from docx import Document
from docx.shared import RGBColor, Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

TEMPLATE_PATH = '/root/.hermes/skills/relation-language-report/templates/关系语言健康度报告_空白模板.docx'
ALL_ANSWERS_FILE = '/tmp/hermes/answers_27521196_all.json'
OUTPUT_DIR = '/tmp/hermes/reports_27521196'

RISK_LEVELS = [
    (11, 19, '低风险', (80, 100), '整体较健康；压力情境下仍需留意惯性表达'),
    (20, 27, '预警区', (55, 79), '部分场景已形成固定冲突模式'),
    (28, 35, '高风险', (25, 54), '语言正在明显损耗关系，需要系统训练'),
    (36, 44, '危机区', (0, 24), '多场景出现高频伤害，优先止损并建立安全边界'),
]

Q_SHORT = {
    'q-4': '指责孩子懒/废', 'q-5': '拿别人比较孩子', 'q-6': '打断孩子解释', 'q-7': '沉默或吼叫',
    'q-8': '讽刺反话', 'q-9': '翻旧账/绝对化', 'q-10': '冷战', 'q-11': '隐性期待',
    'q-12': '直接否定思路', 'q-13': '情绪失控伤人', 'q-14': '不愿低头说软话',
}

PROFILE_NARRATIVES = {
    '指责批判型': {'动机': '希望对方立刻改正，担心失控', '压力反应': '催促、指责、给负面结论', '内在台词': '"我不管就会出问题"', '对方收到': '"你不信任我，你只看到我的问题"'},
    '比较否定型': {'动机': '想激励对方变得更好', '压力反应': '拿标杆对比，暗示对方不够好', '内在台词': '"为什么别人能做到你不行"', '对方收到': '"在你眼里我永远不如别人"'},
    '控制打断型': {'动机': '已经预判了答案，不想听借口', '压力反应': '打断解释，直接下结论', '内在台词': '"你说什么我都知道，不用浪费时间"', '对方收到': '"我的解释没有意义，你根本不想听"'},
    '冷战回避型': {'动机': '避免冲突升级，或惩罚对方', '压力反应': '沉默、撤离、几天不理', '内在台词': '"说了也没用" 或 "让你也尝尝被忽视的滋味"', '对方收到': '"我做什么都无法靠近你"'},
    '隐性期待型': {'动机': '渴望被看见、被理解、被主动关心', '压力反应': '不直接说需要，猜不中就失望生气', '内在台词': '"你如果真的在乎我，就应该知道"', '对方收到': '"我怎么都猜不对，怎么做都是错"'},
    '骄傲硬话型': {'动机': '维护自尊，不想示弱', '压力反应': '不愿低头、不愿说软话、宁可失去机会', '内在台词': '"低头等于认输，认输就没有位置了"', '对方收到': '"你更在乎面子，不在乎这件事"'},
}

PROFILE_POS = {
    '指责批判型': [0,4,5,9], '比较否定型': [1,8], '控制打断型': [2],
    '冷战回避型': [3,6], '隐性期待型': [7], '骄傲硬话型': [10],
}

LANG_POS = {
    '绝对化与扩大化': [(5,3)], '比较与否定': [(1,3)],
    '质问与反问': [(2,3),(8,3)], '情绪化表达': [(9,3)],
    '隐性需求': [(7,3)], '冷战撤离': [(6,3)],
}

POS_SCENE = {0:'亲子',1:'亲子',2:'亲子',3:'亲子',4:'伴侣',5:'伴侣',6:'伴侣',7:'伴侣',8:'事业',9:'事业',10:'事业'}
POS_SHORT = {0:'指责孩子懒/废',1:'拿别人比较孩子',2:'打断孩子解释',3:'沉默或吼叫',4:'讽刺反话',5:'翻旧账/绝对化',6:'冷战',7:'隐性期待',8:'直接否定思路',9:'情绪失控伤人',10:'不愿低头说软话'}
POS_LEVEL = {0:[3,5],1:[5],2:[4],3:[5],4:[5],5:[5],6:[5,6],7:[4],8:[3,4],9:[5],10:[4]}

def parse_answers(data):
    if 'list' in data: answers_list = data['list']
    elif isinstance(data, list): answers_list = data
    else: answers_list = [data]
    result = []
    for ans in answers_list:
        pages = ans.get('answer', ans)
        q_scores, q_texts, q_opts = {}, {}, {}
        for page in pages:
            for q in page.get('questions', []):
                qtype = q.get('type', '')
                if qtype == 'star':
                    try: q_scores[q.get('id')] = int(q.get('text', ''))
                    except: pass
                elif qtype == 'radio':
                    sel = [o for o in q.get('options', []) if o.get('checked') == 1 or o.get('selected')]
                    if sel: q_opts[q.get('id')] = [sel[0].get('text', '')]
                elif qtype == 'checkbox':
                    q_opts[q.get('id')] = [o.get('text', '') for o in q.get('options', []) if o.get('checked') == 1 or o.get('selected')]
                elif qtype in ('text', 'textarea'):
                    q_texts[q.get('id')] = q.get('text', '')
        # Extract name from first text/textarea question
        name = ans.get('respondent_nickname', '')
        if not name:
            text_vals = [v for v in q_texts.values() if v and v.strip()]
            if text_vals: name = text_vals[0]
        result.append({'name': name, 'scores': q_scores, 'texts': q_texts, 'options': q_opts, 'started_at': ans.get('started_at', ''), 'answer_id': ans.get('answer_id', 0), 'respondent_nickname': ans.get('respondent_nickname', '')})
    return result

def calculate(parsed):
    scores = parsed['scores']
    star_items = sorted([(qid, score) for qid, score in scores.items()], key=lambda x: int(x[0].split('-')[1]) if x[0].split('-')[1].isdigit() else 0)[:11]
    total_raw = sum(s for _, s in star_items)
    scene_scores, scene_max = {'亲子': 0, '伴侣': 0, '事业': 0}, {'亲子': 16, '伴侣': 16, '事业': 12}
    for pos, (_, score) in enumerate(star_items):
        scene = POS_SCENE.get(pos, '')
        if scene: scene_scores[scene] += score
    health_index = max(0, min(100, round(100 - (total_raw - 11) / 33 * 100)))
    risk_level, risk_desc = '未知', ''
    for lo, hi, label, _, desc in RISK_LEVELS:
        if lo <= total_raw <= hi: risk_level, risk_desc = label, desc; break
    scene_risk = {}
    for scene in ['亲子', '伴侣', '事业']:
        pct = round(scene_scores[scene] / scene_max[scene] * 100)
        intensity = '高风险' if pct >= 75 else '中风险' if pct >= 50 else '低风险'
        scene_risk[scene] = {'score': scene_scores[scene], 'max': scene_max[scene], 'pct': pct, 'intensity': intensity}
    profile_scores = {}
    for ptype, pos_list in PROFILE_POS.items():
        vals = [star_items[p][1] for p in pos_list if p < len(star_items)]
        profile_scores[ptype] = round(sum(vals) / len(vals), 1) if vals else 0
    sorted_profiles = sorted(profile_scores.items(), key=lambda x: x[1], reverse=True)
    main_type, sub_type = sorted_profiles[0][0] if sorted_profiles else '指责批判型', sorted_profiles[1][0] if len(sorted_profiles) > 1 else '隐性期待型'
    level_scores, level_hits = {i: 0 for i in range(1, 7)}, {i: [] for i in range(1, 7)}
    for pos, (_, score) in enumerate(star_items):
        for lv in POS_LEVEL.get(pos, []):
            if score >= 3: level_scores[lv] += 1; level_hits[lv].append(POS_SHORT.get(pos, ''))
    level_risk = {}
    for lv in range(1, 7):
        if level_scores[lv] >= 3: level_risk[lv] = '高'
        elif level_scores[lv] >= 1: level_risk[lv] = '中'
        else: level_risk[lv] = '低'
    lang_modes = []
    for mode, conditions in LANG_POS.items():
        for pos, threshold in conditions:
            if pos < len(star_items) and star_items[pos][1] >= threshold: lang_modes.append(mode); break
    scene_priority = sorted(scene_risk.items(), key=lambda x: x[1]['pct'], reverse=True)
    primary_scene = scene_priority[0][0]
    return {'name': parsed.get('name', ''), 'date': parsed.get('started_at', datetime.now().strftime('%Y-%m-%d'))[:10],
            'total_raw': total_raw, 'health_index': health_index, 'risk_level': risk_level, 'risk_desc': risk_desc,
            'scene_scores': scene_scores, 'scene_max': scene_max, 'scene_risk': scene_risk,
            'scene_priority': scene_priority, 'primary_scene': primary_scene,
            'main_type': main_type, 'sub_type': sub_type, 'profile_scores': profile_scores,
            'level_risk': level_risk, 'level_hits': level_hits, 'lang_modes': lang_modes,
            'scale_scores': dict(star_items), 'texts': parsed.get('texts', {}), 'options': parsed.get('options', {})}

# ── 模板填充函数 ──
def replace_in_cell(cell, old, new):
    for p in cell.paragraphs:
        for run in p.runs:
            if old in run.text: run.text = run.text.replace(old, str(new))

def generate_report(calc, output_path):
    doc = Document(TEMPLATE_PATH)
    r = calc
    for p in doc.paragraphs:
        for run in p.runs:
            if '空白可编辑模板' in run.text: run.text = run.text.replace('空白可编辑模板', '个人专属报告')
            if '空白可编辑' in run.text: run.text = run.text.replace('空白可编辑', '个人专属')

    # Table 1: 元数据
    t = doc.tables[1]
    replace_in_cell(t.rows[0].cells[1], '【填写姓名】', r['name'] or '未填写')
    replace_in_cell(t.rows[1].cells[1], '【年 / 月 / 日】', r['date'])
    relation_opts = r['options']
    main_relation = ''
    for qid, opts in relation_opts.items():
        if opts and any('亲子' in o or '伴侣' in o or '事业' in o or '原生' in o for o in opts):
            main_relation = '、'.join([o.split('（')[0] for o in opts if o != '其他']); break
    if not main_relation: main_relation = r['primary_scene'] + '关系'
    replace_in_cell(t.rows[2].cells[1], '【亲子 / 伴侣 / 事业合作 / 原生家庭】', main_relation)
    report_id = f"RL-{datetime.now().strftime('%Y%m%d')}-{r['name'][:2] if r['name'] else 'XX'}"
    replace_in_cell(t.rows[3].cells[1], '【自动生成或填写】', report_id)

    # Table 6: 总分
    t = doc.tables[6]
    replace_in_cell(t.rows[0].cells[0], '____', str(r['total_raw']))
    replace_in_cell(t.rows[0].cells[1], '【风险等级】', r['risk_level'])
    c2 = t.rows[0].cells[2]
    replace_in_cell(c2, '【  /100 】', f'【 {r["health_index"]}/100 】')
    replace_in_cell(c2, '【待填写】', r['primary_scene'] + '关系')
    priorities = {'亲子': '先降低催促和比较，恢复孩子表达的安全感', '伴侣': '把"你应该懂我"改为清楚表达需要，并给暂停设置返回时间', '事业': '练习"先确认共同目标，再讨论不同意见"'}
    priority_goal = priorities.get(r['primary_scene'], '先停止语言攻击，建立安全对话基础')
    count = 0
    for p in c2.paragraphs:
        for run in p.runs:
            while '【待填写】' in run.text:
                if count == 0: run.text = run.text.replace('【待填写】', r['primary_scene'] + '关系', 1); count += 1
                elif count == 1: run.text = run.text.replace('【待填写】', priority_goal, 1); count += 1
                else: break

    # Table 7: 画像
    t = doc.tables[7]
    replace_in_cell(t.rows[0].cells[0], '主类型：【待填写】', f'主类型：{r["main_type"]}')
    replace_in_cell(t.rows[0].cells[0], '副类型：【待填写】', f'副类型：{r["sub_type"]}')
    portraits = {'指责批判型': '爱得很用力，但话像刀——越在乎越容易先攻击', '比较否定型': '想激励对方变好，却让对方觉得自己永远不够好', '控制打断型': '已经预判了答案，但关上了对方愿意开口的门', '冷战回避型': '用沉默保护自己，却让对方在沉默中越走越远', '隐性期待型': '渴望被看见却不说出口，猜不中就失望', '骄傲硬话型': '宁可得罪人也不愿低头，但错过了太多和解的机会'}
    portrait = portraits.get(r['main_type'], '用旧语言程序表达新渴望')
    replace_in_cell(t.rows[0].cells[0], '一句话画像：【待填写】', f'一句话画像：{portrait}')
    strengths = f'说完重话后有后悔感，说明觉察未消失；已主动寻找学习方式，改变动机较高；{r["primary_scene"]}场景之外具备克制沟通的能力'
    partner_part = '对方仍在关系中（未彻底离开），说明还有修复窗口'
    small_action = '从下一次情绪触发时，先停10秒再开口'
    replace_in_cell(t.rows[0].cells[1], '仍然拥有的优势：【待填写】', f'仍然拥有的优势：{strengths}')
    replace_in_cell(t.rows[0].cells[1], '对方可能愿意合作的部分：【待填写】', f'对方可能愿意合作的部分：{partner_part}')
    replace_in_cell(t.rows[0].cells[1], '可立即开始的小行动：【待填写】', f'可立即开始的小行动：{small_action}')

    # Table 8: 结论
    t = doc.tables[8]
    main_narrative = PROFILE_NARRATIVES.get(r['main_type'], PROFILE_NARRATIVES['指责批判型'])
    conclusion = f'你并非不爱，也不是没有责任感。当前最突出的风险在{r["primary_scene"]}关系（{r["scene_risk"][r["primary_scene"]]["pct"]}%风险强度），当焦虑出现时，你容易通过{r["main_type"]}的方式表达——{main_narrative["压力反应"]}。对方收到的却是{main_narrative["对方收到"]}。本阶段不宜追求一次解决所有问题，第一目标是{r["primary_scene"]}场景中先减少一次{r["sub_type"]}反应，用"我观察到+我感到+我需要"替代旧语言程序。'
    for p in t.rows[0].cells[0].paragraphs:
        for run in p.runs:
            if '【示例写法' in run.text: run.text = conclusion; break

    # Table 9: 场景得分
    t = doc.tables[9]
    for i, scene in enumerate(['亲子', '伴侣', '事业']):
        sr = r['scene_risk'][scene]; row = t.rows[i + 1]
        replace_in_cell(row.cells[1], '____', str(sr['score']))
        replace_in_cell(row.cells[2], '【待计算】', f'{sr["pct"]}%（{sr["intensity"]}）')
        if scene == '亲子':
            explain = '高风险：催促、比较和打断已形成固定模式，孩子防御性沉默' if sr['pct'] >= 75 else '中风险：亲子沟通时有摩擦，部分场景出现对抗' if sr['pct'] >= 50 else '低风险：亲子对话基本平和，偶尔有摩擦'
        elif scene == '伴侣':
            explain = '高风险：冷战、翻旧账和隐性期待已形成负向循环' if sr['pct'] >= 75 else '中风险：争吵后有修复意愿，但旧模式容易复发' if sr['pct'] >= 50 else '低风险：伴侣沟通相对健康，偶有摩擦'
        else:
            explain = '高风险：直接否定和情绪表达已影响合作关系' if sr['pct'] >= 75 else '中风险：合作中的分歧处理有待改善' if sr['pct'] >= 50 else '低风险：事业合作沟通基本理性和克制'
        replace_in_cell(row.cells[3], '【低 / 中 / 高风险；主要表现】', explain)

    # Table 10: 场景优先级
    t = doc.tables[10]
    sp = r['scene_priority']; first = sp[0][0]
    triggers = {'亲子': '看到孩子玩手机或成绩不理想时', '伴侣': '伴侣晚归或未按期待回应时', '事业': '与合作方意见不合或面临谈单压力时'}
    sayings = {'亲子': '你怎么又在玩手机？再这样下去人就废了', '伴侣': '你还知道回来？你从来都不关心我', '事业': '你这个思路根本行不通'}
    fills = {'第一优先关系：': f'第一优先关系：{first}关系', '最常发生的触发场景：': f'最常发生的触发场景：{triggers.get(first, "")}', '最常说出口的一句话：': f'最常说出口的一句话："{sayings.get(first, "")}"', '最希望对方真正听见的内容：': f'最希望对方真正听见的内容：我需要被理解和支持，而不是评判'}
    for key, val in fills.items():
        for p in t.rows[0].cells[0].paragraphs:
            for run in p.runs:
                if key in run.text: run.text = run.text.replace('【待填写】', val.split('：', 1)[1] if '：' in val else val)

    # Table 12: 六级伤害
    t = doc.tables[12]
    for lv in range(1, 7): replace_in_cell(t.rows[lv].cells[2], '【低/中/高】', r['level_risk'][lv])

    # Table 13: 语言模式
    t = doc.tables[13]
    mode_names = {'绝对化与扩大化': '□ 绝对化与扩大化', '比较与否定': '□ 比较与否定', '质问与反问': '□ 质问与反问', '情绪化表达': '□ 情绪化表达', '隐性需求': '□ 隐性需求', '冷战撤离': '□ 冷战撤离'}
    for mode in r['lang_modes']:
        old = mode_names.get(mode, '')
        if old: replace_in_cell(t.rows[0].cells[0], old, old.replace('□', '☑'))

    # Table 14: 风险地图
    t = doc.tables[14]
    for i, scene in enumerate(['亲子', '伴侣', '事业']): replace_in_cell(t.rows[0].cells[i], '【风险等级】', r['scene_risk'][scene]['intensity'])

    # Table 15: 打断循环
    t = doc.tables[15]
    cycle_text = f'触发事件：{triggers.get(first, "")}\n→ 我的自动解释：' + {'亲子': '"他不自觉，不管就会废掉"', '伴侣': '"他不在乎这个家/不在乎我"', '事业': '"他根本不懂，浪费时间"'}.get(first, '') + f'\n→ 我的表达：{sayings.get(first, "")}\n→ 对方反应：' + {'亲子': '关闭沟通，沉默或躺平', '伴侣': '防御、冷战或反击', '事业': '防御、解释、信任降低'}.get(first, '') + '\n→ 关系结果：距离扩大，我更焦虑'
    for p in t.rows[0].cells[0].paragraphs:
        for run in p.runs:
            if '触发事件：【待填写】' in run.text: run.text = cycle_text; break

    # Table 16: 生命运行链
    t = doc.tables[16]
    chain = {'身份': {'亲子': '焦虑的管理者/教育者', '伴侣': '等待被看见的伴侣', '事业': '不容置疑的专家/负责人'}.get(first, ''),
             '认知': {'亲子': '"我不管就会失控"', '伴侣': '"他应该主动懂我"', '事业': '"否定我的方案就是不尊重我"'}.get(first, ''),
             '期待': {'亲子': '孩子应自觉、主动、上进', '伴侣': '伴侣应主动关心和分担', '事业': '合作方应认可我的判断'}.get(first, ''),
             '情绪': {'亲子': '焦虑、无力、委屈', '伴侣': '失望、孤独、被忽视', '事业': '愤怒、不被尊重'}.get(first, ''),
             '语言': {'亲子': '"你怎么这么懒""别找借口"', '伴侣': '"你还知道回来""你从来都不关心我"', '事业': '"你这个思路根本行不通"'}.get(first, '')}
    row = t.rows[1]
    for ci, key in enumerate(['身份', '认知', '期待', '情绪', '语言']):
        for p in row.cells[ci].paragraphs:
            for run in p.runs:
                if '【待填写】' in run.text: run.text = chain[key]
    extra_vals = {5: {'亲子': '催促、比较、打断、给结论', '伴侣': '指责、冷战、翻旧账', '事业': '直接否定、情绪表达'}.get(first, ''),
                  6: {'亲子': '孩子关闭沟通，亲子距离扩大', '伴侣': '双方隔离，信任继续下降', '事业': '合作效率降低，关系紧张'}.get(first, ''),
                  7: {'亲子': '焦虑升级，更认定"不管不行"', '伴侣': '更失望，更不敢直接说需要', '事业': '谈判空间缩小，机会流失'}.get(first, '')}
    for ci in range(5, min(8, len(row.cells))):
        for p in row.cells[ci].paragraphs:
            for run in p.runs:
                if '【待填写】' in run.text: run.text = extra_vals.get(ci, '')

    # Table 17: 关系结构拆解
    t = doc.tables[17]
    structure = {'身份': f'我带着什么身份进入这段关系？{chain["身份"]}', '认知': f'我对这件事写下了什么解释？{chain["认知"]}',
                 '期待': f'我心里的"应该清单"是什么？{chain["期待"]}', '情绪': f'我的表层情绪是什么？深层情绪是什么？表层{chain["情绪"]}，深层是无力和恐惧',
                 '需要': f'我真正需要的是什么？需要被理解、被支持、被分担'}
    count = 0; keys = list(structure.keys())
    for p in t.rows[0].cells[0].paragraphs:
        for run in p.runs:
            if '【待填写】' in run.text:
                if count < len(keys): run.text = structure[keys[count]]; count += 1

    # Table 20: 停看分选验
    t = doc.tables[20]
    personal_fills = {'暂停句': {'亲子': '看到孩子玩手机时，先不在前10秒内说任何评价性的话', '伴侣': '伴侣晚归时，先问"路上顺利吗"而不是直接指责', '事业': '意见不合时，先说"让我先理解你的目标"'}.get(first, '深呼吸，先停10秒再开口'),
                      '身体信号': '胸口发紧、语速变快、呼吸变浅、想立刻反驳',
                      '混淆栏': '事实（他说了什么/做了什么） vs 我的解释（我给他贴了什么标签）',
                      '最小行动': {'亲子': '每天完整听完孩子说一件事，不打断不评价', '伴侣': '每天向伴侣直接说出一个需要，不让对方猜', '事业': '每次分歧先说"你的目标我理解"，再表达顾虑'}.get(first, '每天练习一次"我观察到……我感到……"表达'),
                      '复盘时间': '每晚睡前10分钟回顾一次对话'}
    for ri, key in enumerate(['暂停句', '身体信号', '混淆栏', '最小行动', '复盘时间']):
        replace_in_cell(t.rows[ri + 1].cells[3], f'【我的{key}】', personal_fills[key])

    # Table 24: 学习方式
    t = doc.tables[24]
    replace_in_cell(t.rows[0].cells[0], '□ 继续学习', '☑ 继续学习')
    replace_in_cell(t.rows[0].cells[0], '□ 线上训练营', '☑ 线上训练营')
    replace_in_cell(t.rows[0].cells[1], '□ 需要群内打卡与反馈', '☑ 需要群内打卡与反馈')

    # Table 25: 课程建议
    t = doc.tables[25]
    modules = ['负面止语']
    if r['scene_risk']['亲子']['pct'] >= 50: modules.append('亲子实战')
    if r['scene_risk']['伴侣']['pct'] >= 50: modules.append('伴侣修复')
    if r['scene_risk']['事业']['pct'] >= 50: modules.append('事业合作')
    modules.append('全然表达')
    module_text = ' / '.join(modules)
    replace_in_cell(t.rows[0].cells[0], '【负面止语 / 全然表达 / 亲子实战 / 伴侣修复 / 事业合作】', f'【{module_text}】')
    replace_in_cell(t.rows[0].cells[0], '【线上训练营优先，导师带练与群内打卡】', f'【线上训练营优先，导师带练与群内打卡】')

    doc.save(output_path)
    return output_path


if __name__ == '__main__':
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    with open(ALL_ANSWERS_FILE) as f:
        data = json.load(f)

    parsed = parse_answers(data)
    existing_names = ['缘觉', '叶小红']
    generated = []

    for p in parsed:
        name = p['name']
        if name in existing_names:
            print(f"跳过已出报告: {name}")
            continue
        calc = calculate(p)
        date = calc['date']
        date_dir = os.path.join(OUTPUT_DIR, date)
        os.makedirs(date_dir, exist_ok=True)
        output = os.path.join(date_dir, f'{name}_关系语言报告.docx')
        generate_report(calc, output)
        print(f"✓ {name} | {calc['total_raw']}/44 | {calc['risk_level']} | 主:{calc['main_type']} → {output}")
        generated.append({'name': name, 'path': output, 'date': date, 'calc': {
            'total_raw': calc['total_raw'], 'risk_level': calc['risk_level'],
            'health_index': calc['health_index'], 'main_type': calc['main_type'],
            'sub_type': calc['sub_type'], 'primary_scene': calc['primary_scene'],
            'lang_modes': calc['lang_modes'], 'scene_risk': calc['scene_risk']
        }})

    print(f"\n=== 生成完成: {len(generated)} 份 ===")
    for g in generated:
        print(f"  {g['name']} → {g['path']}")
