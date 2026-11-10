# -*- coding: utf-8 -*-
"""
材料解析层：把「背诵版 / 默写版」docx 统一解析成结构化词条，供质检与批改复用。

判定原则：**内容驱动**，不依赖表格列数
  （实测：定稿版背诵是 3 列，旧版默写是 2 列，列数无法区分）
  · 整行合并 → 标题 / 篇目行（非词条）
  · 行内同时存在「含汉字的文本」+「含拉丁字母的文本」→ 背诵词条（中文 | 英文）
  · 行内只有「含汉字的文本」，其余为空 → 默写词条（中文提示 | 作答区留空）
"""
import os
import re

from docx import Document
from docx.oxml.ns import qn

# ── 词性识别 ────────────────────────────────────────────────────────────────
BRACKET_POS_RE = re.compile(r'^\[([a-zA-Z]{1,6}\.?)\]\s*')      # [adj.] [n.] [v.]
TRAIL_POS_RE = re.compile(r'\s*([a-z]{1,6}\.)$')                   # "占主导地位 adj."
POS_TOKENS = {
    'n', 'v', 'vt', 'vi', 'adj', 'adv', 'prep', 'conj', 'pron', 'num', 'art',
    'aux', 'modal', 'interj', 'phr', 'det', 'link', 'int', 'abbr', 'pl', 'sing',
}


def _tc_text(tc):
    parts = []
    for p in tc.findall(qn('w:p')):
        seg = ''.join(t.text or '' for t in p.iter(qn('w:t')))
        if seg:
            parts.append(seg)
    return '\n'.join(parts).strip()


def _tc_span(tc):
    tcPr = tc.find(qn('w:tcPr'))
    if tcPr is None:
        return 1
    g = tcPr.find(qn('w:gridSpan'))
    return int(g.get(qn('w:val'))) if g is not None else 1


def _row_cells(row):
    return [(tc, _tc_span(tc), _tc_text(tc)) for tc in row._tr.tc_lst]


def is_cjk(s):
    return bool(re.search(r'[\u4e00-\u9fff]', s or ''))


def is_latin(s):
    return bool(re.search(r'[A-Za-z]', s or ''))


def has_bracket_pos(text):
    m = BRACKET_POS_RE.match((text or '').strip())
    return bool(m) and m.group(1).rstrip('.').lower() in POS_TOKENS


def has_trail_pos(text):
    m = TRAIL_POS_RE.search((text or '').strip())
    return bool(m) and m.group(1).rstrip('.').lower() in POS_TOKENS


def strip_bracket_pos(text):
    return BRACKET_POS_RE.sub('', (text or '').strip(), count=1)


def strip_trail_pos(text):
    return TRAIL_POS_RE.sub('', (text or '').strip(), count=1)


def pos_of(text):
    """返回 (是否标注词性, 词性串, 呈现形式)

    呈现形式共 5 类（用于量化"格式种类数"）：
      bracket  方括号前缀      [adj.] 新推出的
      trail    后置带空格      先前的，早先的 adj.
      trail2   后置双空格      避难所 ,收容所  n.
      glued    粘连无空格      耗时的adj.
      none     未标注
    """
    s = (text or '').strip()
    m = BRACKET_POS_RE.match(s)
    if m and m.group(1).rstrip('.').lower() in POS_TOKENS:
        return True, m.group(1), 'bracket'
    m = re.search(r'\s{2,}([a-z]{1,6}\.)$', s)
    if m and m.group(1).rstrip('.').lower() in POS_TOKENS:
        return True, m.group(1), 'trail2'
    m = TRAIL_POS_RE.search(s)
    if m and m.group(1).rstrip('.').lower() in POS_TOKENS:
        return True, m.group(1), 'trail'
    m = re.search(r'([a-z]{1,6}\.)$', s)
    if m and m.group(1).rstrip('.').lower() in POS_TOKENS:
        return True, m.group(1), 'glued'
    return False, '', 'none'


POS_FORM_CN = {
    'bracket': '方括号前缀[adj.]', 'trail': '后置带空格 adj.',
    'trail2': '后置双空格  n.', 'glued': '粘连无空格 adj.', 'none': '未标注',
}


def classify_row(cells, ncols):
    """返回 ('header'|'recite'|'dictate'|'skip', cn, en)"""
    if not cells:
        return ('skip', '', '')
    if len(cells) == 1 and cells[0][1] >= ncols:
        return ('header', cells[0][2], '')
    texts = [c[2] for c in cells]
    if not any(t for t in texts):
        return ('skip', '', '')
    cn_cands = [t for t in texts if is_cjk(t)]
    en_cands = [t for t in texts if not is_cjk(t) and is_latin(t)]
    if cn_cands and en_cands:
        cn = max(cn_cands, key=len)
        en = max(en_cands, key=len)
        return ('recite', cn, en)
    if cn_cands:
        cn = max(cn_cands, key=len)
        return ('dictate', cn, '')
    return ('skip', '', '')


def parse_docx(path):
    doc = Document(path)
    entries, sections = [], []
    ncols = 0
    for t in doc.tables:
        ncols = max(ncols, len(t.columns))
        for row in t.rows:
            cells = _row_cells(row)
            kind, cn, en = classify_row(cells, ncols)
            if kind == 'header':
                sections.append({'text': cn, 'row': len(entries)})
            elif kind in ('recite', 'dictate'):
                entries.append({'cn': cn, 'en': en, 'idx': len(entries), 'kind': kind})
    n_rec = sum(1 for e in entries if e['kind'] == 'recite')
    n_dic = sum(1 for e in entries if e['kind'] == 'dictate')
    return {
        'entries': entries, 'sections': sections,
        'kind': 'recite' if n_rec >= n_dic else 'dictate',
        'n_recite': n_rec, 'n_dictate': n_dic,
    }


def materialize(base='/Users/evania/Desktop/套卷语言点'):
    out = []
    for root, dirs, files in os.walk(base):
        dirs[:] = [d for d in dirs if not d.startswith('.')]
        for fn in sorted(files):
            if not fn.lower().endswith('.docx') or fn.startswith('~$'):
                continue
            if '语言点' not in fn:
                continue
            p = os.path.join(root, fn)
            try:
                parsed = parse_docx(p)
            except Exception as e:
                print('  ! 解析失败 %s: %s' % (fn, e))
                continue
            if not parsed['entries']:
                continue
            out.append((p, fn, parsed))
    return out


if __name__ == '__main__':
    tot = 0
    for p, name, pr in materialize():
        tot += len(pr['entries'])
        print('%-44s %-8s 词条=%3d (背%3d/默%3d) 节=%2d' % (
            name[:44], pr['kind'], len(pr['entries']), pr['n_recite'], pr['n_dictate'], len(pr['sections'])))
    print('\n合计词条', tot)
