#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""B 环节回归与契约测试（P0-3 / P0-4 / P0-5 的机器验收）。

  1. 规格校验：越界词数、挖空漏位、未知 ID、数据红线缺失必须阻断
  2. judge()：槽位还原、屈折变化、语序、插入上限；并与 count_usage.py 逐例对拍
  3. export_targets()：稳定 ID 合并、教师精校字段不被覆盖、不产出学生数据
  4. 端到端：一键双版 + 答案键 + 校验报告 + post_check 全部通过
  5. 数据红线：生成物不得把 585／13 次任务等推演值写成事实

用法：python3 tests/test_b_module.py
"""
import copy
import importlib.util
import json
import os
import sys
import tempfile

from docx import Document

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
REFS = os.path.join(ROOT, 'references')
sys.path.insert(0, REFS)  # count_usage.py 需要 matparse

SPEC_PATH = os.path.join(REFS, 'practices', '01_网络安全建议信.json')
TARGETS_PATH = os.path.join(REFS, 'targets.json')


def _load(path, name):
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


aw = _load(os.path.join(REFS, 'appwriting_core.py'), 'appwriting_core_test')
cloze = _load(os.path.join(REFS, 'cloze_core.py'), 'cloze_core_batch1_test')
cu = _load(os.path.join(REFS, 'count_usage.py'), 'count_usage_contract')

with open(SPEC_PATH, encoding='utf-8') as f:
    SPEC = json.load(f)
with open(TARGETS_PATH, encoding='utf-8') as f:
    TARGETS = json.load(f)

PASS, FAIL = [], []


def check(name, cond, detail=''):
    (PASS if cond else FAIL).append(name)
    print(('  OK   ' if cond else '  FAIL ') + name + ((' — ' + detail) if detail else ''))


def expect_error(name, spec, targets, keyword):
    errs = aw.validate(spec, targets)
    check(name, any(keyword in e for e in errs), '; '.join(errs[:2]))


def doc_text(path):
    d = Document(path)
    out = [p.text for p in d.paragraphs]
    for t in d.tables:
        for row in t.rows:
            for c in row.cells:
                out.append(c.text)
    return '\n'.join(out)


print('=' * 70)
print('B 环节回归与契约测试（spec 驱动 + A/B 共享 ID + 判定一致）')
print('=' * 70)

# ── 1. 规格校验 ──────────────────────────────────────────────────────────────
print('\n[1] 规格校验：不满足即阻断')
check('基准规格可通过', aw.validate(SPEC, TARGETS) == [])

s = copy.deepcopy(SPEC)
s['spec']['word_count'] = [150, 160]
expect_error('词数越界被阻断', s, TARGETS, '超出')

s = copy.deepcopy(SPEC)
s['paragraphs'][2]['text'] = s['paragraphs'][2]['text'].replace('{10}', 'a new ending')
expect_error('挖空漏位被阻断', s, TARGETS, '覆盖不全')

s = copy.deepcopy(SPEC)
s['blanks'][3]['target_id'] = 'C999'
expect_error('未知目标 ID 被阻断', s, TARGETS, '不在 targets.json')

s = copy.deepcopy(TARGETS)
s['statistics_status']['data_status'] = '真实数据'
expect_error('学生数据状态红线被篡改时阻断', SPEC, s, '数据状态红线')

s = copy.deepcopy(SPEC)
s['source_sentences'][0]['highlight'] = '不存在的片段'
expect_error('原文回扣句与高亮不符时阻断', s, TARGETS, '高亮片段')

# ── 2. judge() 与 count_usage.py 契约对拍 ────────────────────────────────────
print('\n[2] 判定规则：本体正确性 + 与 count_usage.py 逐例对拍')

cases = [
    ('develop safe digital habits', 'We should develop safe digital habits.', True),
    ('develop safe digital habits', 'We should develops safe digital habit.', True),
    ('warn ... against hidden online dangers', 'warn ourselves against hidden online dangers', True),
    ('warn ... against hidden online dangers', 'warn against hidden dangers', False),
    ('be targeted by scams', 'they may be targeted by scams', True),
    ('be targeted by scams', 'they are targeted by phishing calls', False),
    ('would-be', 'would-be creators gain visibility', True),
    ('long to become social media creators', 'Many long to become social media creators.', True),
    ('far more than', 'Short videos are far more than a trend.', True),
    ('avoid shutting down their enthusiasm', 'avoid shutting down their enthusiasm', True),
    ('To that end', 'to that end, I offer two suggestions', True),
    ('draw on', 'draw in what we have learnt', False),
]
for target, text, want in cases:
    got, ev = aw.judge(target, text)
    check(f'judge：{target[:24]} → {want}', got == want, f'got={got} ev={ev}')

cu_targets = cu.load_targets_json(TARGETS_PATH, '01')
matrix_texts = [c[1] for c in cases] + [
    'As would-be young influencers start gaining visibility, they may be targeted by scams.',
    'With proper guidance, we can build our voice without compromising our safety.',
    'Never post home addresses or schedules.',
]
mismatch = []
for t in cu_targets:
    for text in matrix_texts:
        cu_hit, _ = cu.matches(t, cu.tokenize(text))
        aw_hit, _ = aw.judge(t['en'], text)
        if cu_hit != aw_hit:
            mismatch.append((t['id'], text[:40], cu_hit, aw_hit))
check(f'契约一致：{len(cu_targets)} 目标 × {len(matrix_texts)} 句 = {len(cu_targets)*len(matrix_texts)} 例',
      not mismatch, '; '.join(str(m) for m in mismatch[:3]))

# ── 3. export_targets() 稳定 ID ──────────────────────────────────────────────
print('\n[3] A→B 合并：稳定 ID 与教师精校字段保护')

sections = {
    '七选五': [
        ('draw on', '利用，借助', None),                 # 已存在（stable_key 命中）
        ('brand new phrase', '全新词块', None),          # 新增
    ],
}
merged = cloze.export_targets(sections, existing=copy.deepcopy(TARGETS),
                              paper='回归测试卷', source_docx='回归.docx')
by_id = {t['id']: t for t in merged['targets']}
check('仅新增 1 条（已存在词块不重复）', merged['_last_export_added'] == 1,
      str(merged['_last_export_added']))
check('旧 ID 全部保留', all(i in by_id for i in ('C01', 'C03', 'C08', 'C14', 'C26')))
check('已存在词块不换 ID', by_id['C01']['en'] == 'draw on'
      and by_id['C01']['function'] == '引出依据／经验')
check('新词块按序取 C27', by_id.get('C27', {}).get('en') == 'brand new phrase')
check('新词块带篇目且精校字段留空',
      by_id.get('C27', {}).get('source_section') == '七选五'
      and by_id.get('C27', {}).get('function') == '')
check('数据状态红线随文件输出',
      merged['statistics_status']['data_status'] == '设计样例推演（待真实批改回收）')
check('不产出学生表现数据',
      not any(k in merged for k in ('hits', 'rates', 'students', 'usage')))
with tempfile.TemporaryDirectory() as td:
    p = os.path.join(td, 'targets.json')
    cloze.write_targets_json(merged, p)
    loaded = json.load(open(p, encoding='utf-8'))
    check('落盘不带内部计数字段', '_last_export_added' not in loaded)

# ── 4. 端到端 ────────────────────────────────────────────────────────────────
print('\n[4] 端到端：一键双版 + 答案键 + 校验报告')
with tempfile.TemporaryDirectory() as td:
    result = aw.generate(SPEC_PATH, TARGETS_PATH, td)
    check('正文 129 词', result['word_count'] == 129, str(result['word_count']))
    check('三段词数 45/57/27', result['paragraph_word_counts'] == [45, 57, 27],
          str(result['paragraph_word_counts']))
    check('10 空齐备', result['blanks'] == 10)
    check('目标 ID 与 targets.json 对应',
          result['target_ids'] == ['C26', 'C21', 'C03', 'C01', 'C14', 'C22', 'C23', 'C24', 'C08', 'C25'])
    for k in ('student', 'teacher', 'answer_key', 'validation_report'):
        check(f'{k} 已产出', bool(result[k]) and os.path.exists(result[k]))
    check('post_check 通过', aw.post_check(result['student'], result['teacher'], SPEC) == [])

    key = json.load(open(result['answer_key'], encoding='utf-8'))
    check('答案键 10 条', len(key['blanks']) == 10)
    check('每条答案键带 Cxx／槽位／判定要点',
          all(b['target_id'] and b['answer'] and b['judgement'] and isinstance(b['slots'], dict)
              for b in key['blanks']))
    check('答案键记录规格快照', key['measured']['body_word_count'] == 129)
    check('答案键含判定规则与仅统计 Part E',
          '核心实词与语序一致计 1 处' in key['judgement']['rule']
          and 'Part E' in key['judgement']['only_count'])
    report = open(result['validation_report'], encoding='utf-8').read()
    check('校验报告含 129 词与 C26 归因', '129' in report and 'C26' in report)
    check('校验报告含数据状态红线', '设计样例推演' in report)

    # ── 5. 数据红线 ────────────────────────────────────────────────────────
    print('\n[5] 数据红线：不把推演值写成事实')
    tea = doc_text(result['teacher'])
    for bad in ('585', '312', '13 次任务', '84%'):
        check(f'教师版不出现推演数字 {bad}', bad not in tea)
    check('教师版保留「不得改称真实数据」提示', '不得因本练习而改称真实数据' in tea)
    check('答案键学生数据状态仍为设计样例',
          key['data_status']['student_performance'] == '设计样例推演（待真实批改回收）')

print('\n' + '=' * 70)
print('结果：PASS %d / FAIL %d' % (len(PASS), len(FAIL)))
if FAIL:
    print('失败项：')
    for f in FAIL:
        print('  - ' + f)
    sys.exit(1)
print('结论：B 环节可复现、可归因、判定与 count_usage.py 一致，数据口径守住红线。')
