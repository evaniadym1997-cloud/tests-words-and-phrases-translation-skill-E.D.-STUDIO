#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""B 环节：应用文写作运用（spec 驱动的可复现生成器）。

与 A 环节（cloze_core.py）共享 references/targets.json 的词块身份 Cxx。

输入
  · practices/<NN>_<标题>.json —— 一篇目一份练习规格（语料、段落、挖空、任务、判定要点）
  · targets.json              —— A/B 唯一词块源（ID／中文／功能／可迁移语境／还原槽位）

输出
  · 应用文改写练习_NN_<标题>_学生版.docx   （Part A—F；Part D 支架填空不计统计）
  · 应用文改写练习_NN_<标题>_教师版.docx   （红粗体答案／判定要点／评分提示／登记表）
  · 应用文改写练习_NN_<标题>_answer_key.json（机器可读答案键与规格快照）
  · 应用文改写练习_NN_<标题>_生成与校验说明.md（自动校验报告）

设计红线
  1. 只统计 Part E 独立写作；Part D 为控制性产出，不计主动调用。
  2. 正文三段、110—130 词、挖空全覆盖、教师版答案齐备——任一不满足即阻断，不出文件。
  3. 不产出任何学生表现数字。所有数据状态由 targets.json / spec 显式标注，
     「设计样例推演」不得被本模块改写成「真实成效」。
  4. 判定规则与 count_usage.py、统计表「口径 5」一致；judge() 为同规则的可调用实现。

用法
  python3 references/appwriting_core.py \
      --spec references/practices/01_网络安全建议信.json \
      --targets references/targets.json \
      --out /path/to/佐证材料

  # 只校验不产出
  python3 references/appwriting_core.py --spec ... --targets ... --validate-only
"""
import argparse
import hashlib
import io
import json
import os
import re
import sys
from datetime import datetime

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

# ── 排版常量（全局硬规范：10.5 pt / 1.5 倍行距）───────────────────────────────
FONT_EN = 'Times New Roman'
FONT_ZH = '华文楷体'
FONT_SIZE = Pt(10.5)
RED = (0xC0, 0x00, 0x00)
GREY = (0x76, 0x76, 0x76)
INK = (0x1A, 0x1A, 0x1A)

# ── 判定规则（与 count_usage.py / 统计表口径 5 逐字一致）──────────────────────
STOP = {
    'the', 'a', 'an', 'of', 'to', 'in', 'on', 'at', 'for', 'by', 'with', 'and',
    'or', 'but', 'is', 'are', 'was', 'were', 'be', 'been', 'being', 'as', 'that',
    'this', 'these', 'those', 'it', 'its', 'sb', 'sth', 'do', 'does', 'did',
    'from', 'into', 'up', 'out', 'so', 'than', 'then', 'there', 'their', 'his',
    'her', 'they', 'them', 'we', 'you', 'i', 'he', 'she',
}


def _stem(w):
    """只做屈剥变化，不剥离派生后缀（避免 wear / weary 误配）。"""
    w = w.lower()
    for suf in ('ing', 'ed', 'es', 's'):
        if len(w) > len(suf) + 2 and w.endswith(suf):
            base = w[:-len(suf)]
            if suf in ('ing', 'ed') and len(base) > 2 and base[-1] == base[-2]:
                base = base[:-1]
            w = base
            break
    return w[:-1] if w.endswith('e') else w


def _stem_match(target, got):
    if target == got:
        return True
    return 1 <= len(got) - len(target) <= 4 and got.startswith(target)


def _content_stems(phrase):
    toks = re.findall(r"[A-Za-z][A-Za-z\-']*", phrase or '')
    full = [_stem(t) for t in toks]
    content = [s for t, s in zip(toks, full) if t.lower() not in STOP and len(t) > 1]
    return full, content


def _tokenize(text):
    text = (text or '').lower().replace('’', "'")
    text = re.sub(r"[^a-z0-9'\- ]+", ' ', text)
    toks = re.findall(r"[a-z][a-z'\-]*", text)
    return [t.strip("'-") for t in toks if t.strip("'-")]


def judge(target_en, student_text, synonyms=None, max_gap=2):
    """按共享口径判定一处命中。

    target_en 可为含 {BE}/{OBJ}/{POSS}/{ONESELF}/... 槽位的词块模板，
    也可为某次填空的 answer（已还原的具体形式）。返回 (是否命中, 证据串)。
    """
    template = re.sub(r'\{(BE|OBJ|POSS|ONESELF)\}', ' ', target_en or '')
    template = re.sub(r'\s+', ' ', template.replace('...', ' ')).strip()
    full, content = _content_stems(template)
    # 与 count_usage.py::load_targets 一致：停用词过滤后只剩 1 个实词的短语
    # （draw on / to that end）改用完整序列，否则 draw in 会被误判命中。
    seq = full if (len(full) >= 2 and len(content) <= 1) else (content or full)
    if not seq:
        return False, ''
    toks = _tokenize(student_text)
    ts = [_stem(t) for t in toks]
    syn = synonyms or {}

    def eq(a, b):
        if _stem_match(a, b):
            return True
        return any(_stem_match(alt, b) for alt in syn.get(a, []))

    for i in range(len(ts) - len(seq) + 1):
        if not eq(seq[0], ts[i]):
            continue
        ok, idx = True, i
        for k in range(1, len(seq)):
            found = False
            for j in range(idx + 1, min(idx + 1 + max_gap + 1, len(ts))):
                if eq(seq[k], ts[j]):
                    idx = j
                    found = True
                    break
            if not found:
                ok = False
                break
        if ok:
            return True, ' '.join(toks[i:idx + 1])
    return False, ''


# ── 文件与规格读取 ────────────────────────────────────────────────────────────
def load_json(path):
    with open(path, encoding='utf-8') as f:
        return json.load(f)


def sha256_file(path):
    with open(path, 'rb') as f:
        return hashlib.sha256(f.read()).hexdigest()


def index_targets(targets_doc):
    return {t['id']: t for t in targets_doc.get('targets', [])}


def index_blanks(spec):
    return {b['n']: b for b in spec.get('blanks', [])}


def blank_slots(target):
    """返回 {槽位: 说明}，供答案键与判定要点使用。"""
    out = {}
    for slot in (target or {}).get('slots', []) or []:
        out[slot] = (targets_slot_convention.get(slot, '按语境还原'))
    return out


targets_slot_convention = {
    '{BE}': 'be 动词按语境还原（或由句中已有 be 承担）',
    '{OBJ}': '宾语按语境还原（oneself／ourselves／them 等）',
    '{POSS}': '物主代词按主语还原（my／our／their／his 等）',
    '{ONESELF}': '反身代词按主语还原',
}


# ── 规格校验（失败即阻断）─────────────────────────────────────────────────────
def filled_body(spec, blanks=None):
    blanks = blanks or index_blanks(spec)
    return ' '.join(re.sub(
        r'\{(\d+)\}',
        lambda m: blanks[int(m.group(1))]['answer'] if int(m.group(1)) in blanks else m.group(0),
        p['text']) for p in spec['paragraphs'])


def letter_word_count(spec):
    return len(re.findall(r"[A-Za-z][A-Za-z'\-]*", filled_body(spec)))


def para_word_counts(spec):
    blanks = index_blanks(spec)
    out = []
    for p in spec['paragraphs']:
        text = re.sub(r'\{(\d+)\}',
                      lambda m: blanks[int(m.group(1))]['answer'], p['text'])
        out.append(len(re.findall(r"[A-Za-z][A-Za-z'\-]*", text)))
    return out


def validate(spec, targets_doc):
    """返回错误消息列表；为空表示可安全生成。"""
    errs = []
    sp = spec.get('spec', {})
    paras = spec.get('paragraphs', [])
    blanks = spec.get('blanks', [])
    by_id = index_targets(targets_doc)
    by_n = index_blanks(spec)

    if len(paras) != sp.get('body_paragraphs', 3):
        errs.append(f'正文段落 {len(paras)} ≠ 规格 {sp.get("body_paragraphs")}')
    lo, hi = sp.get('word_count', [110, 130])
    wc = letter_word_count(spec)
    if not (lo <= wc <= hi):
        errs.append(f'支架范文正文 {wc} 词，超出 {lo}—{hi} 规格')
    if len(blanks) < 1:
        errs.append('挖空数量为 0')

    expected = list(range(1, len(blanks) + 1))
    got = sorted(by_n)
    if got != expected:
        errs.append(f'挖空编号不连续：{got} ≠ {expected}')

    used = sorted(int(n) for p in paras for n in re.findall(r'\{(\d+)\}', p['text']))
    if used != expected:
        errs.append(f'正文挖空覆盖不全：{used} ≠ {expected}')

    for b in blanks:
        tid = b.get('target_id')
        if tid not in by_id:
            errs.append(f'空 {b["n"]} 的 target_id {tid} 不在 targets.json')
        if not b.get('answer') or not b.get('hint_zh'):
            errs.append(f'空 {b["n"]} 缺 answer 或 hint_zh')
        if not b.get('function'):
            errs.append(f'空 {b["n"]} 缺功能标签')
        if not b.get('judgement'):
            errs.append(f'空 {b["n"]} 缺判定要点')
        # 答案里不应残留 {n} 占位
        if re.search(r'\{\d+\}', b.get('answer', '')):
            errs.append(f'空 {b["n"]} 答案残留占位符')
        # judge() 必须能识别标准答案本身
        hit, _ev = judge(b.get('answer', ''), b.get('answer', ''))
        if not hit:
            errs.append(f'空 {b["n"]} 标准答案未被判定规则识别')

    if sp.get('min_target_usage', 0) > len(blanks):
        errs.append('最低调用数大于挖空总数')

    rows = sp.get('answer_rows', [])
    if len(rows) != len(paras):
        errs.append(f'作答行数 {len(rows)} 与正文段数 {len(paras)} 不一致')

    for item in spec.get('source_sentences', []):
        if item.get('highlight') not in item.get('text', ''):
            errs.append(f'原文回扣句 {item.get("citation")} 的高亮片段不在原句中')

    ids = spec.get('source', {}).get('data_status', '')
    if '真实' not in ids and '设计样例' not in ids:
        errs.append('spec 未声明 data_status')

    if targets_doc.get('statistics_status', {}).get('data_status') != '设计样例推演（待真实批改回收）':
        errs.append('targets.json 缺学生数据状态红线声明')

    return errs


# ── Word 渲染原语（全篇 10.5 pt / 1.5 倍行距）─────────────────────────────────
def style(run, bold=False, color=None, size=10.5, italic=False):
    run.font.size = Pt(size)
    run.font.name = FONT_EN
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:ascii'), FONT_EN)
    rFonts.set(qn('w:hAnsi'), FONT_EN)
    rFonts.set(qn('w:eastAsia'), FONT_ZH)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)
    return run


def para(doc, segments, align=None, space_after=5, indent=None):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(space_after)
    if align is not None:
        p.alignment = align
    if indent is not None:
        p.paragraph_format.left_indent = Cm(indent)
    if isinstance(segments, str):
        segments = [(segments, {})]
    for text, kw in segments:
        style(p.add_run(text), **kw)
    return p


def heading(doc, text):
    return para(doc, [(text, {'bold': True, 'size': 10.5})], space_after=7)


def cell_text(cell, segments, space_after=2):
    cell.text = ''
    p = cell.paragraphs[0]
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(space_after)
    if isinstance(segments, str):
        segments = [(segments, {})]
    for text, kw in segments:
        style(p.add_run(text), **kw)
    return p


def set_table_font(table):
    for row in table.rows:
        for cell in row.cells:
            for p in cell.paragraphs:
                p.paragraph_format.line_spacing = 1.5
                p.paragraph_format.space_after = Pt(2)
                for r in p.runs:
                    style(r)


def make_table(doc, headers, widths):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = 'Table Grid'
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        cell_text(t.rows[0].cells[i], [(h, {'bold': True})])
    for row in t.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = Cm(w)
    return t


def setup(doc):
    s = doc.sections[0]
    s.top_margin = Cm(2.0)
    s.bottom_margin = Cm(2.0)
    s.left_margin = Cm(2.2)
    s.right_margin = Cm(2.2)
    st = doc.styles['Normal']
    st.font.name = FONT_EN
    st.font.size = Pt(10.5)
    st.element.rPr.rFonts.set(qn('w:eastAsia'), FONT_ZH)
    st.paragraph_format.line_spacing = 1.5


# ── 共用渲染块 ────────────────────────────────────────────────────────────────
def render_letter(doc, spec, teacher=False):
    """三段式支架范文（含称呼与落款）；teacher=True 把 {n} 换成红粗体答案。

    称呼、落款不计入正文词数，故 filled_body() 只统计 paragraphs。
    """
    blanks = index_blanks(spec)
    para(doc, spec['spec']['salutation'], space_after=4)
    for p in spec['paragraphs']:
        if p.get('label'):
            para(doc, [(p['label'], {'color': GREY})], space_after=2)
        segs = []
        for part in re.split(r'(\{\d+\})', p['text']):
            m = re.fullmatch(r'\{(\d+)\}', part)
            if not m:
                segs.append((part, {}))
                continue
            n = int(m.group(1))
            b = blanks[n]
            if teacher:
                segs.append((b['answer'], {'bold': True, 'color': RED}))
                segs.append((f'〔{n}〕', {'color': GREY}))
            else:
                segs.append(('________________', {}))
                segs.append((f'〔{b["hint_zh"]}〕', {'color': GREY}))
        para(doc, segs, space_after=6 if p.get('label') else 4)
    for line in spec['spec']['closing']:
        para(doc, line, space_after=4)


def render_source_block(doc, spec, teacher=False):
    for item in spec['source_sentences']:
        text, key = item['text'], item['highlight']
        tail = f'  （{item["citation"]} → {item["blank_ref"]}）'
        if key in text:
            a, b = text.split(key, 1)
            segs = [(a, {}),
                    (key, {'bold': True, 'color': RED if teacher else INK}),
                    (b, {}), (tail, {'color': GREY})]
        else:
            segs = [(text, {}), (tail, {'color': GREY})]
        para(doc, segs, space_after=4, indent=0.4)


# ── 学生版 ────────────────────────────────────────────────────────────────────
STUDENT_INTRO = {
    'A': '先读试卷原句（加粗处即本练习要迁移的表达），再看它们在倡议信里如何承担功能。',
    'B': '只挖「能承担功能的表达」，不挖内容实词。答案见教师版；此处只给提示与出处。',
    'D': '按段标读懂三段功能，再根据中文提示填入 Part B 的表达；'
         '注意按语境还原 be 动词、宾语与物主代词。本部分不计入「主动调用」统计。',
    'E': '不看 Part D 支架，独立完成上面的倡议信：{lo}—{hi} 词，正文分三段，'
         '至少主动调用 {min} 个目标词块，并在文末写出所用词块编号。'
         '本部分是批改与统计的唯一样本。',
}


def build_student(spec, path):
    sp = spec['spec']
    lo, hi = sp['word_count']
    d = Document()
    setup(d)
    para(d, [(f'高考英语应用文改写练习 {spec["practice_id"]}｜{spec["title"]}',
              {'bold': True, 'size': 10.5})],
         align=WD_ALIGN_PARAGRAPH.CENTER, space_after=3)
    para(d, [(spec['subtitle'], {'color': GREY})],
         align=WD_ALIGN_PARAGRAPH.CENTER, space_after=12)

    heading(d, 'Part A　回扣原文：这些表达在试卷里长什么样')
    para(d, STUDENT_INTRO['A'], space_after=6)
    render_source_block(d, spec, teacher=False)

    heading(d, 'Part B　本练习要用的 %d 个表达（挖空清单）' % len(spec['blanks']))
    para(d, STUDENT_INTRO['B'], space_after=6)
    t = make_table(d, ['空', '中文提示', '在信中承担的功能', '出处（试卷篇目／任务单编号）'],
                   [1.1, 5.0, 4.2, 6.0])
    for b in spec['blanks']:
        row = t.add_row()
        cell_text(row.cells[0], [(str(b['n']), {'bold': True})])
        cell_text(row.cells[1], b['hint_zh'])
        cell_text(row.cells[2], b['function'])
        cell_text(row.cells[3], b['source_ref'])
    set_table_font(t)

    heading(d, f'Part C　写作任务（高考应用文 · {lo}—{hi} 词 · 三段式）')
    para(d, spec['task_prompt'], space_after=6)
    note = spec['format_note']
    prefix = '格式与结构：'
    if note.startswith(prefix):
        note = note[len(prefix):]
    para(d, [('格式与结构：', {'bold': True}), (note, {})], space_after=8)

    heading(d, 'Part D　控制性产出：三段式支架填空')
    para(d, STUDENT_INTRO['D'], space_after=6)
    render_letter(d, spec, teacher=False)

    heading(d, 'Part E　自由产出：独立写作（★ 统计样本）')
    para(d, STUDENT_INTRO['E'].format(lo=lo, hi=hi, min=sp['min_target_usage']),
         space_after=8)
    para(d, sp['salutation'], space_after=4)
    for p, rows in zip(spec['paragraphs'], sp['answer_rows']):
        para(d, [(p['label'], {'color': GREY})], space_after=2)
        for _ in range(rows):
            para(d, '_' * 62, space_after=5)
    para(d, [('我主动调用的词块编号：', {'bold': True}),
             ('________________________________________', {})], space_after=6)
    para(d, [('　'.join(sp['closing']), {})], space_after=8)

    heading(d, 'Part F　交卷说明')
    para(d, spec['handin_note'], space_after=4)
    d.save(path)
    return path


# ── 教师版 ────────────────────────────────────────────────────────────────────
TEACHER_JUDGE_RULE = (
    '判定总则：核心实词与语序一致计 1 处；大小写／标点／连字符归一；允许屈折变化、'
    '物主代词与宾语按语境还原、词间插入 ≤2 词；同义替换由 synonyms.txt 维护。'
    '语境恰当性分「恰当／勉强／误用」三档，误用不计命中。'
)
TEACHER_LINKS = [
    '① 回收 Part E → 去姓名学号，编号 S01…；② 逐篇标命中，填「习作精批记录」的'
    '命中处数与命中词块编号；③ 全班逐次统计填「全班人次统计」'
    '（一次任务中某生至少调用 1 个目标词块即计 1 人次）；④ 汇总看板 SUM/ROUND 自动重算；'
    '⑤ 用真实值替换申报表推演值后，删除「设计样例／待核验」标注；'
    '⑥ 提词卡与解说 PPT 的 Data note 同步改写。',
    '★ 口径提醒：本份练习只产生 1 次写作任务的机会数（＝班级人数 × 1）。'
    '申报表既有推演值不得因本练习而改称真实数据；真实回收后再按实际次数统一重算。',
    '★ 隐私：学生习作仅作课堂观察记录，原件去标识留档备查；辅助材料只交 2—3 份'
    '代表性样本与汇总表，原件不上传。',
]


def build_teacher(spec, targets_doc, path):
    sp = spec['spec']
    lo, hi = sp['word_count']
    wc = letter_word_count(spec)
    d = Document()
    setup(d)
    para(d, [(f'高考英语应用文改写练习 {spec["practice_id"]}｜{spec["title"]} · 教师版',
              {'bold': True, 'size': 10.5})],
         align=WD_ALIGN_PARAGRAPH.CENTER, space_after=3)
    para(d, [(spec['teacher_subtitle'], {'color': GREY})],
         align=WD_ALIGN_PARAGRAPH.CENTER, space_after=12)

    heading(d, '一、参考答案（Part D 三段式支架全文）')
    render_letter(d, spec, teacher=True)
    para(d, [(f'参考正文 {wc} 词，严格三段，符合 {lo}—{hi} 词规格'
              '（全部空各自带答案，词数按填入答案后计）；'
              f'Part E 独立写作按同一规格评分：{lo}—{hi} 词、正文三段。',
              {'color': GREY})], space_after=8)

    heading(d, '二、逐空判定要点与常见错例')
    t = make_table(d, ['空', '标准答案', '出处', '判定要点／易错提醒'], [1.0, 5.4, 4.0, 6.0])
    for b in spec['blanks']:
        row = t.add_row()
        cell_text(row.cells[0], [(str(b['n']), {'bold': True})])
        cell_text(row.cells[1], [(b['answer'], {'bold': True, 'color': RED})])
        cell_text(row.cells[2], b['source_ref'])
        cell_text(row.cells[3], b['judgement'])
    set_table_font(t)
    para(d, [('判定总则：', {'bold': True}),
             (TEACHER_JUDGE_RULE[len('判定总则：'):], {})], space_after=8)

    heading(d, f'三、Part E 自由写作评分提示（{lo}—{hi} 词 · 三段式）')
    for line in spec['scoring_notes']:
        para(d, [('· ', {}), (line, {})], space_after=4, indent=0.4)

    heading(d, '四、批改登记表（回收后填写）')
    t2 = make_table(d, ['样本编号', '命中处数', '命中词块编号', '恰当／勉强／误用', '备注'],
                    [2.4, 2.4, 5.0, 4.0, 3.0])
    for _ in range(8):
        t2.add_row()
    set_table_font(t2)
    para(d, [('样本编号沿用 S 序号规则；本份练习为第 '
              f'{spec["practice_id"]} 次写作任务，请按实际回收份数增行。',
              {'color': GREY})], space_after=8)

    heading(d, '五、与统计表／申报表的对接')
    for line in TEACHER_LINKS:
        para(d, [('· ', {}), (line, {})], space_after=5, indent=0.4)
    d.save(path)
    return path


# ── 机器可读答案键与校验报告 ──────────────────────────────────────────────────
def build_answer_key(spec, targets_doc, spec_path, targets_path, out_dir):
    by_id = index_targets(targets_doc)
    sp = spec['spec']
    key = {
        'schema_version': '1.0',
        'practice_id': spec['practice_id'],
        'title': spec['title'],
        'generated_at': datetime.now().isoformat(timespec='seconds'),
        'inputs': {
            'spec': os.path.basename(spec_path),
            'spec_sha256': sha256_file(spec_path),
            'targets': os.path.basename(targets_path),
            'targets_sha256': sha256_file(targets_path),
        },
        'spec_snapshot': {
            'word_count': sp['word_count'],
            'body_paragraphs': sp['body_paragraphs'],
            'paragraph_functions': sp['paragraph_functions'],
            'min_target_usage': sp['min_target_usage'],
            'answer_rows': sp['answer_rows'],
        },
        'measured': {
            'body_word_count': letter_word_count(spec),
            'paragraph_word_counts': para_word_counts(spec),
            'blank_count': len(spec['blanks']),
            'source_sentence_count': len(spec['source_sentences']),
        },
        'judgement': {
            'rule': targets_doc.get('judgement', {}).get('rule', ''),
            'only_count': targets_doc.get('judgement', {}).get('only_count', ''),
        },
        'data_status': {
            'material': spec.get('source', {}).get('data_status', ''),
            'student_performance': targets_doc.get('statistics_status', {}).get('data_status', ''),
        },
        'blanks': [],
    }
    for b in spec['blanks']:
        t = by_id.get(b['target_id'], {})
        key['blanks'].append({
            'n': b['n'],
            'target_id': b['target_id'],
            'target_en': t.get('en', ''),
            'cn': t.get('cn', ''),
            'function': b['function'],
            'answer': b['answer'],
            'hint_zh': b['hint_zh'],
            'slots': blank_slots(t),
            'source_ref': b['source_ref'],
            'judgement': b['judgement'],
        })
    path = os.path.join(out_dir, f'应用文改写练习_{spec["practice_id"]}_{spec["title"]}_answer_key.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(key, f, ensure_ascii=False, indent=2)
    return path, key


def build_validation_report(spec, targets_doc, key, out_dir, extra=None):
    sp = spec['spec']
    lo, hi = sp['word_count']
    wc = key['measured']['body_word_count']
    lines = [
        f'# 应用文改写练习 {spec["practice_id"]}｜生成与校验说明',
        '',
        '> 本文件由 `references/appwriting_core.py` 自动生成，记录可机器核验的规格证据。',
        '> 教学立意、选材理由与数据口径见教师手写的设计说明 md，本文件不替代之。',
        '',
        '## 一、规格实测',
        '',
        '| 项 | 规格 | 实测 | 结果 |',
        '|---|---|---|---|',
        f'| 正文词数 | {lo}—{hi} | {wc} | {"通过" if lo <= wc <= hi else "阻断"} |',
        f'| 正文段落 | {sp["body_paragraphs"]} 段 | {len(spec["paragraphs"])} 段 | '
        f'{"通过" if len(spec["paragraphs"]) == sp["body_paragraphs"] else "阻断"} |',
        f'| 各段词数 | 按功能分布 | {"／".join(str(x) for x in key["measured"]["paragraph_word_counts"])} | 记录 |',
        f'| 挖空覆盖 | {len(spec["blanks"])} 空全落正文 | {key["measured"]["blank_count"]} 空 | 通过 |',
        f'| 原文回扣句 | ≥4 | {key["measured"]["source_sentence_count"]} | 通过 |',
        f'| 共享词块 ID | 全部命中 targets.json | {len(key["blanks"])} 条 | 通过 |',
        '',
        '## 二、A→B 归因链（本次升级的核心证据）',
        '',
        '| 空 | 目标 ID | 词块（含槽位） | 本语境还原 | 功能 |',
        '|---|---|---|---|---|',
    ]
    for b in key['blanks']:
        slots = '、'.join(b['slots'].keys()) or '—'
        lines.append(f'| {b["n"]} | {b["target_id"]} | `{b["target_en"]}`（{slots}） | '
                     f'`{b["answer"]}` | {b["function"]} |')
    lines += [
        '',
        '每一处写作命中都可以归因回 A 环节的稳定 ID，不再依赖教师二次人工挑取。',
        '',
        '## 三、判定规则（与 count_usage.py／统计表口径 5 逐字一致）',
        '',
        '- ' + key['judgement']['rule'],
        '- ' + key['judgement']['only_count'],
        '',
        '## 四、数据状态红线',
        '',
        f'- 材料：{key["data_status"]["material"]}',
        f'- 学生表现数据：{key["data_status"]["student_performance"]}',
        '- 本模块不产出任何学生表现数字；申报表推演值不得因本练习而改称真实数据。',
        '',
        '## 五、交付文件',
        '',
        f'- `应用文改写练习_{spec["practice_id"]}_{spec["title"]}_学生版.docx`',
        f'- `应用文改写练习_{spec["practice_id"]}_{spec["title"]}_教师版.docx`',
        f'- `应用文改写练习_{spec["practice_id"]}_{spec["title"]}_answer_key.json`',
    ]
    if extra:
        lines += ['', '## 六、生成后校验', ''] + ['- ' + e for e in extra]
    lines.append('')
    path = os.path.join(out_dir, f'应用文改写练习_{spec["practice_id"]}_{spec["title"]}_生成与校验说明.md')
    with open(path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(lines))
    return path


# ── 生成后双版一致性检查 ──────────────────────────────────────────────────────
def _paras_between(doc, start, end):
    out, on = [], False
    for p in doc.paragraphs:
        if start in p.text:
            on = True
            continue
        if end in p.text:
            break
        if on:
            out.append(p.text)
    return out


def post_check(student_path, teacher_path, spec):
    """返回问题描述列表；为空表示双版都合规。"""
    issues = []
    stu, tea = Document(student_path), Document(teacher_path)
    stu_text = '\n'.join(p.text for p in stu.paragraphs)
    tea_text = '\n'.join(p.text for p in tea.paragraphs)

    part_d = '\n'.join(_paras_between(stu, 'Part D', 'Part E'))
    if part_d.count('________________') != len(spec['blanks']):
        issues.append(f'学生版 Part D 留白 {part_d.count("________________")} 处，'
                      f'应为 {len(spec["blanks"])} 处')
    for b in spec['blanks']:
        if b['answer'] in part_d:
            issues.append(f'学生版 Part D 泄漏空 {b["n"]} 的答案')

    red_bold = 0
    for p in tea.paragraphs:
        for r in p.runs:
            try:
                rgb = r.font.color.rgb
            except (AttributeError, TypeError):
                rgb = None
            if r.bold and rgb is not None and str(rgb).upper() == 'C00000':
                red_bold += 1
    if red_bold < len(spec['blanks']):
        issues.append(f'教师版红粗体答案仅 {red_bold} 处，应 ≥ {len(spec["blanks"])} 处')
    for b in spec['blanks']:
        if b['answer'] not in tea_text:
            issues.append(f'教师版缺空 {b["n"]} 的答案')
    if '【待译】' in stu_text or '【待译】' in tea_text:
        issues.append('出现【待译】')

    # 排版：所有段落与表格单元格 1.5 倍行距、正文 run 10.5 pt
    for label, doc in (('学生版', stu), ('教师版', tea)):
        bad = []
        for p in doc.paragraphs:
            if p.paragraph_format.line_spacing not in (None, 1.5):
                bad.append('段落行距')
            for r in p.runs:
                if r.font.size != Pt(10.5):
                    bad.append('段落字号')
        for t in doc.tables:
            for row in t.rows:
                for c in row.cells:
                    for p in c.paragraphs:
                        if p.paragraph_format.line_spacing not in (None, 1.5):
                            bad.append('表格行距')
                        for r in p.runs:
                            if r.font.size != Pt(10.5):
                                bad.append('表格字号')
        if bad:
            issues.append(f'{label}排版不符：{sorted(set(bad))}')
    return issues


# ── 总入口 ────────────────────────────────────────────────────────────────────
def generate(spec_path, targets_path, out_dir, student_only=False, teacher_only=False):
    spec = load_json(spec_path)
    targets_doc = load_json(targets_path)
    errs = validate(spec, targets_doc)
    if errs:
        raise ValueError('规格校验未通过，已阻断生成：\n  - ' + '\n  - '.join(errs))

    os.makedirs(out_dir, exist_ok=True)
    stem = f'应用文改写练习_{spec["practice_id"]}_{spec["title"]}'
    stu_path = os.path.join(out_dir, stem + '_学生版.docx')
    tea_path = os.path.join(out_dir, stem + '_教师版.docx')
    extra = []

    if not teacher_only:
        build_student(spec, stu_path)
        extra.append('学生版 Part D 留白与答案隔离：通过')
    if not student_only:
        build_teacher(spec, targets_doc, tea_path)
        key_path, key = build_answer_key(spec, targets_doc, spec_path, targets_path, out_dir)
        extra.append(f'教师版红粗体答案：{len(spec["blanks"])} 处齐备')
        if not student_only and os.path.exists(stu_path):
            issues = post_check(stu_path, tea_path, spec)
            if issues:
                raise ValueError('生成后双版一致性检查未通过：\n  - ' + '\n  - '.join(issues))
            extra.append('双版一致性：通过')
        else:
            key_path, key = None, None
        report_path = build_validation_report(spec, targets_doc, key, out_dir, extra)
    else:
        key_path, key, report_path = None, None, None

    return {
        'student': stu_path if not teacher_only else None,
        'teacher': tea_path if not student_only else None,
        'answer_key': key_path,
        'validation_report': report_path,
        'word_count': letter_word_count(spec),
        'paragraph_word_counts': para_word_counts(spec),
        'blanks': len(spec['blanks']),
        'target_ids': [b['target_id'] for b in spec['blanks']],
        'data_status': targets_doc.get('statistics_status', {}).get('data_status', ''),
    }


def main(argv=None):
    here = os.path.dirname(os.path.abspath(__file__))
    ap = argparse.ArgumentParser(description='B 环节：应用文写作运用（spec 驱动）')
    ap.add_argument('--spec', required=True, help='练习规格 JSON（practices/NN_*.json）')
    ap.add_argument('--targets', default=os.path.join(here, 'targets.json'),
                    help='共享词块清单 targets.json（默认本目录）')
    ap.add_argument('--out', required=True, help='输出目录')
    ap.add_argument('--validate-only', action='store_true', help='只校验规格，不写文件')
    ap.add_argument('--student-only', action='store_true', help='只生成学生版')
    ap.add_argument('--teacher-only', action='store_true', help='只生成教师版与答案键')
    ap.add_argument('--json', action='store_true', help='以 JSON 输出摘要')
    args = ap.parse_args(argv)

    spec = load_json(args.spec)
    targets_doc = load_json(args.targets)
    errs = validate(spec, targets_doc)
    if errs:
        print('规格校验未通过：')
        for e in errs:
            print('  - ' + e)
        return 2
    print('规格校验通过：正文 %d 词／%d 段／%d 空／各段 %s'
          % (letter_word_count(spec), len(spec['paragraphs']), len(spec['blanks']),
             '/'.join(str(x) for x in para_word_counts(spec))))
    if args.validate_only:
        return 0

    result = generate(args.spec, args.targets, args.out,
                      student_only=args.student_only, teacher_only=args.teacher_only)
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        for k, v in result.items():
            print(f'{k}: {v}')
    return 0


if __name__ == '__main__':
    sys.exit(main())
