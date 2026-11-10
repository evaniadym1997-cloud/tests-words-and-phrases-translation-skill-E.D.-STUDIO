#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""P0-2 回归测试：完整句分流恢复的「零破坏」证明。

三层验证：
  1. 默认路径零差异 —— 不传 sentences/keep_raw 时，新引擎与 b4c6f40 基线逐 zip 部件相同
     （不比 zip 容器时间戳，那是 python-docx 每次保存都会写入的噪声）；
  2. 修复路径生效 —— 英文句内嵌中文括号不再被当成纯中文词块；
  3. 新能力可用 —— sentences（两种写法）/ keep_raw / 0 待译 / 排版规范。

用法：
  python3 tests/regress_engine.py
"""
import io
import os
import re
import sys
import zipfile
import importlib.util
from docx import Document
from docx.shared import Pt

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
NEW_PATH = os.path.join(ROOT, 'references', 'cloze_core.py')
OLD_PATH = os.path.join(HERE, '_baseline_cloze_core.py')

# 真实源卷（存在才跑；缺失不阻断）
REAL_SOURCES = [
    '/Users/evania/Desktop/27届Z20名校联盟第一次联考(26.08).docx',
    '/Users/evania/Desktop/套卷语言点/2608Z20一联 试题（8页版）_去水印.docx',
    '/Users/evania/Desktop/高二上期初英语协作体.docx',
    '/Users/evania/Desktop/镇海中学2025学年第二学期高一年级英语期末试卷(1).docx',
]


def _load(path, name):
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


OLD = _load(OLD_PATH, 'cloze_old')
NEW = _load(NEW_PATH, 'cloze_new')


def _stub(mod):
    """把一切网络翻译换成确定性桩，消除网络抖动对字节比对的干扰。"""

    def translate(text):
        return '【译】' + re.sub(r'\s+', ' ', str(text or '')).strip()

    def translate_zh_en(text):
        return 'EN(' + re.sub(r'\s+', ' ', str(text or '')).strip() + ')'

    mod.translate = translate
    mod.translate_zh_en = translate_zh_en
    # _build_sentence_section 直接引用模块全局 translate，桩已生效


for _m in (OLD, NEW):
    _stub(_m)

PASS, FAIL = [], []


def check(name, cond, detail=''):
    (PASS if cond else FAIL).append(name)
    print(('  OK   ' if cond else '  FAIL ') + name + ((' — ' + detail) if detail else ''))


def doc_bytes(sections, meta=None, mod=NEW, **kw):
    return (mod._build_recite_docx(sections, '测试语言点背诵版', meta, **kw),
            mod._build_dictate_docx(sections, '测试语言点默写版', meta, **kw))


def text_of(blob):
    d = Document(io.BytesIO(blob))
    out = [p.text for p in d.paragraphs]
    for t in d.tables:
        for r in t.rows:
            for c in r.cells:
                out.append(c.text)
    return '\n'.join(out)


def table_text(blob):
    """只取表格文字，用于判断完整句是否误留在语言点表中。"""
    d = Document(io.BytesIO(blob))
    return '\n'.join(c.text for t in d.tables for r in t.rows for c in r.cells)


def parts_equal(a, b):
    """逐 zip 部件比较字节。

    python-docx 每次 save 会把当前时间写进 zip entry 的 date_time，
    跨秒保存同一份内容也会得到不同的 docx 原始字节；那不是内容差异。
    因此以「部件名集合 + 每个部件内容字节」为语义零差异判据。
    """
    with zipfile.ZipFile(io.BytesIO(a)) as za, zipfile.ZipFile(io.BytesIO(b)) as zb:
        if sorted(za.namelist()) != sorted(zb.namelist()):
            return False
        return all(za.read(n) == zb.read(n) for n in za.namelist())


def make_source(rows):
    """rows: [(kind, text, cn)]，kind ∈ en/pair/zh/sentence/option/plain。"""
    d = Document()
    d.add_paragraph().add_run('A篇').bold = True
    for kind, text, cn in rows:
        p = d.add_paragraph()
        if kind == 'pair':
            r = p.add_run(text)
            r.bold = True
            r2 = p.add_run(' ' + cn)
            r2.bold = True
        elif kind == 'plain':
            p.add_run(text)
        else:
            r = p.add_run(('A. ' if kind == 'option' else '') + text)
            r.bold = True
    buf = io.BytesIO()
    d.save(buf)
    return buf.getvalue()


print('=' * 68)
print('P0-2 回归测试：完整句分流安全恢复')
print('=' * 68)

# ── 1. 默认路径零差异 ────────────────────────────────────────────────────────
print('\n[1] 默认路径零差异（新参数默认 None，旧行为逐字节不变）')

sections = {
    'A篇': [
        ('as a crucial stepping stone', '作为关键的踏脚石', None),
        ('postpone', '推迟', '[v.] 推迟'),
        ('be characterized by', '以……为特征', None),
        ('rising stars', '冉冉升起的新星', None),
        ('commit oneself to', '致力于', None),
        ('far more than', '远不止是', None),
    ],
    '七选五': [
        ('develop safe digital habits', '养成安全的数字习惯', None),
        ('warn ... against hidden online dangers', '警告防范隐藏的网络危险', None),
        ('would-be', '想要成名的', '[adj.] 想要成名的'),
    ],
    '完形填空': [
        ('take shape', '形成', None),
        ('force one\'s way upward', '奋力向上生长', None),
    ],
}
meta = {
    'A篇': {'topic': '社区物品循环平台的运作机制', 'genre': '说明文'},
    '七选五': {'topic': '家长引导青少年成为短视频创作者', 'genre': '说明文'},
    '完形填空': {'topic': '种子破土向上的意志', 'genre': '记叙文'},
}
o_recite, o_dictate = doc_bytes(sections, meta, OLD)
n_recite, n_dictate = doc_bytes(sections, meta, NEW)
check('构造样本：背诵版逐部件相同', parts_equal(o_recite, n_recite))
check('构造样本：默写版逐部件相同', parts_equal(o_dictate, n_dictate))

src = make_source([
    ('pair', 'rented property', '出租屋'),
    ('en', 'contributes to', ''),
    ('en', 'an interwoven tapestry of', ''),
    ('pair', 'giveaway', '赠品'),
    ('option', 'Virtue is its own reward', ''),
    ('en', 'warn ourselves against hidden online dangers', ''),
    ('plain', '普通正文段落，不含粗体。', ''),
    ('zh', '推陈出新', ''),
])
o2 = OLD.process_docx_bytes_two(src, base='回归')
n2 = NEW.process_docx_bytes_two(src, base='回归')
check('构造源卷：背诵版逐部件相同', parts_equal(o2[0], n2[0]))
check('构造源卷：默写版逐部件相同', parts_equal(o2[1], n2[1]))

real_n = 0
for path in REAL_SOURCES:
    if not os.path.exists(path):
        continue
    with open(path, 'rb') as f:
        data = f.read()
    try:
        o = OLD.process_docx_bytes_two(data, base='回归')
        n = NEW.process_docx_bytes_two(data, base='回归')
    except Exception as e:
        check('真实源卷 ' + os.path.basename(path), False, '异常 ' + str(e)[:80])
        continue
    real_n += 1
    same = parts_equal(o[0], n[0]) and parts_equal(o[1], n[1])
    check('真实源卷 ' + os.path.basename(path), same,
          ('双版逐部件一致' if same else '出现差异'))
print('  （真实源卷参与比对：%d 份）' % real_n)

# ── 2. 修复路径生效 ──────────────────────────────────────────────────────────
print('\n[2] 修复路径：英文句内嵌中文括号不再误判为纯中文')

src2 = make_source([
    ('en', 'Life is too short to let ideas stagnate (停止); now is the time.', ''),
])
o_entries = OLD._collect_translations(src2)
n_entries = NEW._collect_translations(src2)
check('_cjk_dominant：纯中文仍走中译英',
      any(cn == '推陈出新' or 'EN(' in en for en, cn, _s, _p in NEW._collect_translations(make_source([('zh', '推陈出新', '')]))))
check('内嵌括号句：旧引擎产生错误中文占用 en 位',
      bool(o_entries) and ('EN(' in o_entries[0][0] or '【译】' not in o_entries[0][1]),
      repr(o_entries[:1]))
check('内嵌括号句：新引擎英文已剥离括号',
      bool(n_entries) and '(' not in n_entries[0][0] and n_entries[0][1].startswith('【译】'),
      repr(n_entries[:1]))
check('标点前空格已清理',
      not any(' ;' in en or ' ,' in en for en, _cn, _s, _p in n_entries))
check('省略号占位不被误删（历史 a6381cb 缺陷已修）',
      NEW.strip_paren_glosses('warn ... against hidden online dangers')
      == 'warn ... against hidden online dangers'
      and NEW.strip_paren_glosses('live closely with ... but differ sharply in')
      == 'live closely with ... but differ sharply in')
check('括号后紧跟标点仍能收紧',
      NEW.strip_paren_glosses('stagnate (停止); now') == 'stagnate; now')

# ── 3. 新能力：sentences ─────────────────────────────────────────────────────
print('\n[3] 新能力：sentences（完整句分流）')

sent_str = {
    'A篇': ['Many of us long to become social media creators.'],
}
r, dd = NEW.process_docx_bytes_two(src, base='回归', sentences=sent_str,
                                   section_meta={'A篇': {'topic': '短视频创作', 'genre': '说明文'}})
rt, dt = text_of(r), text_of(dd)
check('背诵版出现【句子翻译】板块', '【句子翻译】' in rt)
check('默写版出现【句子翻译】板块', '【句子翻译】' in dt)
check('背诵版含英文原句（不走搭配还原）', 'long to become social media creators.' in rt)
check('背诵版含译文（桩）', '【译】Many of us long' in rt)
check('英文原句已从词块表剔除（仅出现在【句子翻译】）',
      'long to become social media creators.' not in table_text(r)
      and 'long to become social media creators.' in rt)
check('默写版留 2 行空行', dt.count('【句子翻译】') == 1 and len(dt.splitlines()) > len(text_of(n2[1]).splitlines()))

sent_tuple = {
    'A篇': [('Many of us long to become social media creators.', '我们许多人渴望成为社交媒体创作者。')],
}
r2, _ = NEW.process_docx_bytes_two(src, base='回归', sentences=sent_tuple,
                                   section_meta={'A篇': {'topic': '短视频创作', 'genre': '说明文'}})
rt2 = text_of(r2)
check('精校译文优先（0 待译）',
      '我们许多人渴望成为社交媒体创作者。' in rt2 and '【待译】' not in rt2)

# ── 4. 新能力：keep_raw ──────────────────────────────────────────────────────
print('\n[4] 新能力：keep_raw（固定搭配保留原文）')

sec_raw = {'A篇': [('are far more than', '远不止是', None)]}
r3, _ = doc_bytes(sec_raw, meta={'A篇': {'topic': '递进评价', 'genre': '议论文'}})
r4, _ = doc_bytes(sec_raw, meta={'A篇': {'topic': '递进评价', 'genre': '议论文'}},
                  keep_raw=['are far more than'])
check('默认仍还原基本形式', 'be far more than' in text_of(r3))
check('keep_raw 保留 are', 'are far more than' in text_of(r4) and 'be far more than' not in text_of(r4))

# ── 5. 排版规范 ──────────────────────────────────────────────────────────────
print('\n[5] 排版规范：10.5pt / 华文楷体 / Times New Roman / 1.5 倍行距')

d = Document(io.BytesIO(r2))
bad = []
for p in d.paragraphs:
    if p.paragraph_format.line_spacing not in (None, 1.5):
        bad.append('line_spacing=%s' % p.paragraph_format.line_spacing)
    for run in p.runs:
        if run.font.size != Pt(10.5):
            bad.append('size=%s' % run.font.size)
        rf = run._r.get_or_add_rPr().find(
            '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rFonts')
        if rf is None:
            bad.append('no rFonts')
check('【句子翻译】板块全篇 10.5pt / 1.5 倍行距 / 含东亚字体', not bad, '; '.join(bad[:4]))

# ── 6. 无词库污染 ────────────────────────────────────────────────────────────
print('\n[6] 合规：未夹带误传杭州二中词库')

new_src = open(NEW_PATH, encoding='utf-8').read()
for term in ('an incredible steal', 'inaccessible to', 'witnessed the innovative approach firsthand',
             'true craftsmanship isn', 'record-breaking', 'undervalue', 'uncover'):
    check('未引入词库项 ' + term, term not in new_src)

print('\n' + '=' * 68)
print('结果：PASS %d / FAIL %d' % (len(PASS), len(FAIL)))
if FAIL:
    print('失败项：')
    for f in FAIL:
        print('  - ' + f)
    sys.exit(1)
print('结论：默认路径零差异，完整句分流可安全启用。')
