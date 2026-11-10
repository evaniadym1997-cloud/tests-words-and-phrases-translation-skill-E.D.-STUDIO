# -*- coding: utf-8 -*-
"""
作文中目标词块使用率统计：回答「学生把默写的词块真的用进作文了吗」。

输入
  · 目标词块清单（默认从「背诵版」自动提取）
  · 学生作文目录（每人一份 .docx，文件名即学生标识）
输出（xlsx + 终端摘要）
  · 逐生：篇数 / 命中词块数 / 使用率
  · 逐词块：出现在多少篇作文中（可迁移度排行）
  · 汇总：整体写作应用率、人均每篇命中词块数

匹配规则（对学生的真实写法留有余量）
  · 大小写、标点、连字符归一
  · 词形变化可匹配：muscle / muscled / muscling → muscle
  · 多词短语允许词间插入 ≤2 个词，并要求语序一致
  · 冠词/介词等功能词不参与匹配
"""
import os
import re
import sys
import glob
import json
import argparse
from collections import defaultdict

from docx import Document

from matparse import parse_docx, strip_bracket_pos, strip_trail_pos

STOP = {
    'the', 'a', 'an', 'of', 'to', 'in', 'on', 'at', 'for', 'by', 'with', 'and',
    'or', 'but', 'is', 'are', 'was', 'were', 'be', 'been', 'being', 'as', 'that',
    'this', 'these', 'those', 'it', 'its', 'sb', 'sth', 'do', 'does', 'did',
    'from', 'into', 'up', 'out', 'so', 'than', 'then', 'there', 'their', 'his',
    'her', 'they', 'them', 'we', 'you', 'i', 'he', 'she',
}


def stem(w):
    """规范化词形：只做屈折变化（ing/ed/es/s）+ 去尾 e。

    刻意**不做**派生后缀剥离：英文中 wear / weary / wearable 是三个不同词，
    一旦把 wearable 归并成 wear，weary 就会被误判为命中（实测误配）。
    派生差异（sycophantic / sycophantically）改由 stem_match 的前缀规则覆盖。
    """
    w = w.lower()
    for suf in ('ing', 'ed', 'es', 's'):
        if len(w) > len(suf) + 2 and w.endswith(suf):
            base = w[:-len(suf)]
            if suf in ('ing', 'ed') and len(base) > 2 and base[-1] == base[-2]:
                base = base[:-1]
            w = base
            break
    return w[:-1] if w.endswith('e') else w


def stem_match(target, got):
    """规范化后比较：
       ① 完全相等
       ② got 以 target 开头且长度多 1—4（复数/时态/派生形态：muscle→muscled、
          safe→safely、sycophantic→sycophantically）
    刻意**不**允许「target 以 got 开头」：那会把 a 误配成 atop、wear 误配成 weary。
    """
    if target == got:
        return True
    if 1 <= len(got) - len(target) <= 4 and got.startswith(target):
        return True
    return False


def content_stems(phrase):
    """返回 (全部词干, 实质词干)。停用词在匹配时按需保留，避免短语信息量塌缩。"""
    toks = re.findall(r"[A-Za-z][A-Za-z\-']*", phrase or '')
    full = [stem(t) for t in toks]
    content = [s for t, s in zip(toks, full) if t.lower() not in STOP and len(t) > 1]
    return full, content


def doc_text(path):
    d = Document(path)
    parts = [p.text for p in d.paragraphs]
    for t in d.tables:
        for r in t.rows:
            for c in r.cells:
                parts.append(c.text)
    return '\n'.join(parts)


def tokenize(text):
    text = text.lower().replace('’', "'")
    text = re.sub(r"[^a-z0-9'\- ]+", ' ', text)
    toks = re.findall(r"[a-z][a-z'\-]*", text)
    return [t.strip("'-") for t in toks if t.strip("'-")]


def matches(target, toks, syn=None):
    """target = {'seq': [...]}；语序一致，允许词间插入 ≤2 词。

    返回 (是否命中, 证据串)。syn 为可选近义词表 {规范化词干: [近义词干…]}，
    用于覆盖"学生用意译替换"的情况（如 cheated → deceived），可由教师维护。
    """
    seq = target['seq']
    if not seq:
        return False, ''
    ts = [stem(t) for t in toks]
    syn = syn or {}

    def eq(target_s, got_s):
        if stem_match(target_s, got_s):
            return True
        for alt in syn.get(target_s, []):
            if stem_match(alt, got_s):
                return True
        return False

    n, m = len(seq), len(ts)
    gap = 2
    for i in range(m - n + 1):
        if not eq(seq[0], ts[i]):
            continue
        ok, idx, ev = True, i, [toks[i]]
        for s in seq[1:]:
            found = False
            for j in range(idx + 1, min(idx + gap + 2, m)):
                if eq(s, ts[j]):
                    idx = j
                    ev.append(toks[j])
                    found = True
                    break
            if not found:
                ok = False
                break
        if ok:
            return True, ' '.join(ev)
    return False, ''


def load_synonyms(path=None):
    """近义词表：每行 "词1  词2  词3"（空格/逗号分隔），同组内任一命中即视为匹配"""
    syn = {}
    if not path or not os.path.exists(path):
        return syn
    with open(path, encoding='utf-8') as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith('#'):
                continue
            parts = re.split(r'[\s,，、|]+', line)
            parts = [p.strip() for p in parts if p.strip()]
            if len(parts) < 2:
                continue
            keys = [stem(p) for p in parts]
            for k in keys:
                syn.setdefault(k, [])
                for alt in keys:
                    if alt != k and alt not in syn[k]:
                        syn[k].append(alt)
    return syn


def load_targets(recite_path):
    pr = parse_docx(recite_path)
    out = []
    for e in pr['entries']:
        if e['kind'] != 'recite':
            continue
        en = e['en'].strip()
        cn = strip_trail_pos(strip_bracket_pos(e['cn'])).strip()
        if not en:
            continue
        full, content = content_stems(en)
        if not full:
            continue
        # 停用词过滤后信息量塌缩的短语（如 up to now → now）改用完整序列匹配
        if len(full) >= 2 and len(content) <= 1:
            seq = full
        else:
            seq = content or full
        out.append({'en': en, 'cn': cn, 'seq': seq, 'stems': content})
    seen, uniq = set(), []
    for t in out:
        k = tuple(t['seq'])
        if not k or k in seen:
            continue
        seen.add(k)
        uniq.append(t)
    return uniq


def load_targets_json(path, practice_id=None):
    """从 B 环节共享词块清单 targets.json 读取目标，支持按练习编号过滤。

    与 load_targets() 的区别：
      · 保留 Cxx 稳定 ID 与教师精校的 function／slots，命中可归因回 A 环节；
      · {BE}/{OBJ}/{POSS}/{ONESELF} 与 ... 占位在匹配时归一为空格，
        由 matches() 的「词间插入 ≤2 词」规则覆盖按语境还原；
      · 未传 --practice 时读全部 Cxx；传入时只读该 practice 的 target_ids。

    **不产出、不修改任何学生表现数据**。
    """
    with open(path, encoding='utf-8') as f:
        doc = json.load(f)
    ids = None
    if practice_id:
        for p in doc.get('practices', []) or []:
            if str(p.get('id')) == str(practice_id):
                ids = set(p.get('target_ids', []) or [])
                break
        if ids is None:
            raise ValueError('targets.json 中没有练习编号 %s' % practice_id)

    out = []
    for t in doc.get('targets', []) or []:
        if ids is not None and t.get('id') not in ids:
            continue
        raw = t.get('en', '') or ''
        template = re.sub(r'\{(BE|OBJ|POSS|ONESELF)\}', ' ', raw)
        template = re.sub(r'\s+', ' ', template.replace('...', ' ')).strip()
        full, content = content_stems(template)
        if not full:
            continue
        # 与 load_targets() 同样的塌缩保护：实词只剩 1 个时改用完整序列
        seq = full if (len(full) >= 2 and len(content) <= 1) else (content or full)
        out.append({
            'en': template,                 # 匹配与统计键（槽位已归一）
            'target_en': raw,               # 展示键（保留 Cxx 词块原貌与槽位）
            'id': t.get('id', ''),
            'function': t.get('function', ''),
            'cn': t.get('cn', ''),
            'seq': seq,
            'stems': content,
        })
    if ids is not None:
        order = {tid: i for i, tid in enumerate(
            next(p['target_ids'] for p in doc['practices']
                 if str(p.get('id')) == str(practice_id)))}
        out.sort(key=lambda x: order.get(x['id'], 999))
    return out


def analyze(composition_dir, targets, exts=('.docx', '.txt'), syn=None):
    files = []
    for e in exts:
        files += glob.glob(os.path.join(composition_dir, '**/*' + e), recursive=True)
    files = [f for f in sorted(files) if not os.path.basename(f).startswith('~$')]

    per_student = []
    target_hits = defaultdict(int)     # 词块 → 命中篇数
    evidence = {}                      # 词块 → 命中证据（首个样本）
    for f in files:
        toks = tokenize(doc_text(f))
        hit = 0
        hit_list = []
        for t in targets:
            ok, ev = matches(t, toks, syn)
            if ok:
                hit += 1
                target_hits[t['en']] += 1
                hit_list.append(t['en'])
                evidence.setdefault(t['en'], ev)
        per_student.append({
            'name': os.path.splitext(os.path.basename(f))[0],
            'file': f, 'tokens': len(toks), 'hits': hit, 'hit_list': hit_list,
            'rate': hit / len(targets) if targets else 0,
        })
    return per_student, target_hits, len(files), evidence


def write_xlsx(per_student, target_hits, targets, n_files, out_path, evidence=None):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    hf = Font(bold=True, size=10)
    fill = PatternFill('solid', fgColor='DDEBF7')

    ws = wb.active
    ws.title = '逐生作文应用'
    ws.append(['学生', '作文文件', '词数', '命中目标词块数', '使用率%', '命中的词块（节选）'])
    for c in range(1, 7):
        ws.cell(row=1, column=c).font = hf
        ws.cell(row=1, column=c).fill = fill
    for s in sorted(per_student, key=lambda x: -x['hits']):
        ws.append([s['name'], os.path.basename(s['file']), s['tokens'], s['hits'],
                   round(s['rate'] * 100, 1), '；'.join(s['hit_list'][:8])])
    for i, w in enumerate([20, 34, 10, 16, 12, 60], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws2 = wb.create_sheet('词块可迁移度')
    with_ids = any(t.get('id') for t in targets)
    header = (['目标ID', '目标词块（含槽位）', '中文提示', '功能', '命中篇数', '命中率%',
               '命中证据（学生实际写法）'] if with_ids else
              ['目标词块', '中文提示', '命中篇数', '命中率%', '命中证据（学生实际写法）'])
    ws2.append(header)
    for c in range(1, len(header) + 1):
        ws2.cell(row=1, column=c).font = hf
        ws2.cell(row=1, column=c).fill = fill
    ev = evidence or {}
    for t in targets:
        h = target_hits.get(t['en'], 0)
        row = ([t.get('id', ''), t.get('target_en', t['en']), t['cn'], t.get('function', ''),
                h, round(h / n_files * 100, 1) if n_files else 0, ev.get(t['en'], '')]
               if with_ids else
               [t['en'], t['cn'], h, round(h / n_files * 100, 1) if n_files else 0,
                ev.get(t['en'], '')])
        ws2.append(row)
    widths = ([10, 40, 28, 22, 10, 10, 34] if with_ids else [40, 28, 10, 10, 34])
    for i, w in enumerate(widths, start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    ws3 = wb.create_sheet('汇总')
    tot_hits = sum(s['hits'] for s in per_student)
    rows = [
        ('【总体】', ''),
        ('作文篇数', n_files),
        ('目标词块总数', len(targets)),
        ('命中总人次', tot_hits),
        ('平均每篇命中词块数', round(tot_hits / n_files, 2) if n_files else 0),
        ('平均使用率%', round(sum(s['rate'] for s in per_student) / n_files * 100, 1) if n_files else 0),
        ('完全未命中任何词块的篇数', sum(1 for s in per_student if s['hits'] == 0)),
        ('', ''),
        ('【命中篇数 TOP15 词块】', '篇数'),
    ]
    for w, c in sorted(target_hits.items(), key=lambda x: -x[1])[:15]:
        rows.append((w, c))
    for r in rows:
        ws3.append(list(r))
    ws3.cell(row=1, column=1).font = hf
    ws3.column_dimensions['A'].width = 46
    ws3.column_dimensions['B'].width = 14
    wb.save(out_path)


def main(argv=None):
    ap = argparse.ArgumentParser(
        description='作文目标词块使用率统计（支持 A 环节背诵版 / B 环节 targets.json）',
        formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__)
    ap.add_argument('comp_dir', help='学生作文目录（每人一份 .docx / .txt）')
    ap.add_argument('source', help='目标清单：A 环节背诵版 .docx，或 targets.json')
    ap.add_argument('out', help='输出 xlsx 路径')
    ap.add_argument('syn_path', nargs='?', default=None, help='可选：近义词表 synonyms.txt')
    ap.add_argument('--targets', default=None,
                    help='B 环节共享词块清单 targets.json（优先于位置参数 source）')
    ap.add_argument('--practice', default=None,
                    help='只统计某次练习的目标词块（如 01），需配合 --targets')
    args = ap.parse_args(argv)
    comp_dir, out = args.comp_dir, args.out

    targets_path = args.targets or (args.source if args.source.lower().endswith('.json') else None)
    if targets_path:
        targets = load_targets_json(targets_path, args.practice)
        print('目标来源：targets.json%s（Cxx 归因，共 %d 条）'
              % ((' · 练习 ' + str(args.practice)) if args.practice else '', len(targets)))
    else:
        if args.practice:
            print('提示：--practice 需配合 --targets，已忽略。')
        targets = load_targets(args.source)
        print('目标来源：背诵版 %s（共 %d 条）' % (os.path.basename(args.source), len(targets)))
    syn = load_synonyms(args.syn_path)
    per_student, target_hits, n_files, evidence = analyze(comp_dir, targets, syn=syn)
    if not per_student:
        print('✗ 未在 %s 找到作文文件' % comp_dir)
        return
    write_xlsx(per_student, target_hits, targets, n_files, out, evidence)
    print('=' * 72)
    print('作文目标词块使用率')
    print('=' * 72)
    print('作文篇数        : %d' % n_files)
    print('目标词块总数    : %d' % len(targets))
    tot = sum(s['hits'] for s in per_student)
    print('命中总人次      : %d' % tot)
    print('平均每篇命中    : %.2f 个' % (tot / n_files))
    print('平均使用率      : %.1f%%' % (sum(s['rate'] for s in per_student) / n_files * 100))
    print('\n逐生：')
    for s in sorted(per_student, key=lambda x: -x['hits']):
        print('   %-20s 词数 %5d  命中 %3d  使用率 %5.1f%%' % (
            s['name'][:20], s['tokens'], s['hits'], s['rate'] * 100))
    print('\n最易迁移词块 TOP10（含学生实际写法证据）：')
    for w, c in sorted(target_hits.items(), key=lambda x: -x[1])[:10]:
        print('   %-40s %d 篇   证据：%s' % (w[:40], c, (evidence or {}).get(w, '')))
    print('\n✓ 报告已生成：%s' % out)


if __name__ == '__main__':
    main()
