# 语言点翻译材料制作（E.D. STUDIO）

> 把英语试卷 / 外刊精读 `.docx` 里的**粗体英文语言点**做成两套教学材料，并把同一批词块迁移到高考应用文写作，形成可归因、可统计的 A→B 闭环。

[![Python](https://img.shields.io/badge/python-3.9%2B-blue.svg)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE)
[![Skill](https://img.shields.io/badge/type-WorkBuddy%20Skill-orange.svg)](SKILL.md)

---

## 双环节闭环

```
真实试卷 .docx（粗体英文）
   │
   ├── A 环节 · 套卷语料整理 ──► 背诵版.docx（中｜英） + 默写版.docx（中｜空）
   │                              │
   │                              └──► export_targets() ──► targets.json
   │                                     Cxx + 中文 + 功能 + 语境 + 还原槽位
   └── B 环节 · 应用文写作运用 ◄──────────────┘
          spec 驱动 → 学生版（Part A—F） + 教师版（红粗体答案）
                    → answer_key.json + 生成与校验说明.md
                    → count_usage.py --targets --practice（按 Cxx 归因）
```

**A 解决「见词知义、写得出来」；B 解决「主动调用、用对语境」。**
两环节共用 `targets.json` 的稳定 ID，写作命中可逐条归因回 A 环节的具体语言点。

---

## 核心特性

### A 环节
- **固定搭配标准化**：`is packed with → be packed with`、`caters to all tastes → cater to all tastes`；be / have / 三单 / 过去分词还原，非谓语保留，整句守卫防误伤。
- **词性标注**：单词类方括号前置 `[n.]/[v.]/[adj.]/[adv.]`，一词多性全列；短语不标。
- **细化文本话题 + 体裁**：每篇目写描述性主题句，不用「社会现象」这类笼统词。
- **0 待译**：离线词典 + Agent 精校，确定性生成。
- **完整句分流**：外刊精读源含整句加粗时，文末另出【句子翻译】板块（背诵版附原句、默写版留 2 行空行）。
- **稳定词块 ID**：`export_targets()` 按英文归一化键合并，旧 Cxx 与教师精校字段永不覆盖。

### B 环节
- **spec 驱动**：一份 `practices/NN_标题.json` 定义一个练习，换篇目不用改代码。
- **规格断言**：正文严格三段、110—130 词、挖空全覆盖、教师版答案齐备，任一不满足即阻断。
- **功能挖空**：按段位绑定功能（引出／表态／衔接／依据／措施／风险／升华），不是按原文顺序堆砌。
- **只统计 Part E**：Part D 支架填空是控制性产出，不计主动调用。
- **槽位还原**：`{BE}/{OBJ}/{POSS}/{ONESELF}` 记录「词块原貌 → 本语境还原」，直击 `at its heart be → is` 这类高频错点。
- **答案键 + 校验报告**：机器可读的 Cxx→答案→槽位→判定，以及可复核的规格证据。
- **原创题样例**：练习 02「AI时代的真实成长」用真实试卷词块自定英文演讲稿题，113 词／3 段／10 空，题面为教学设计样例。

### 统计
- `count_usage.py --targets targets.json --practice 01` 按练习的目标 ID 统计，xlsx 带「目标ID／含槽位词块／功能」列。
- 兼容旧路径：不传 `--targets` 时仍从背诵版 docx 读全部词条。
- 判定规则与 B 模块的 `judge()` 有 150 例契约对拍测试。

---

## 安装

```bash
# 作为 WorkBuddy 技能
cp -r "tests-words-and-phrases-translation-skill-E.D.-STUDIO" ~/.workbuddy/skills/

# Python 依赖
pip install python-docx requests openpyxl
```

---

## 快速开始

### A：双轨材料 + 共享词块清单

```python
import sys
sys.path.insert(0, 'references')
from cloze_core import process_docx_bytes_two, _group_translations, export_targets, write_targets_json

data = open('试题.docx', 'rb').read()
section_meta = {
    'A': {'topic': '伦敦 2026 年度精选戏剧演出指南', 'genre': '应用文'},
    'B': {'topic': '作者回忆童年经济拮据的圣诞节', 'genre': '记叙文'},
}
# 有整句时传入 sentences（推荐二元组写法，保证 0 待译）
sentences = {'A': [('Life is too short to let ideas stagnate.', '人生苦短，不能让想法停滞。')]}
recite, dictate = process_docx_bytes_two(data, base='套卷语言点',
                                         section_meta=section_meta, sentences=sentences)
open('套卷语言点背诵版.docx', 'wb').write(recite)
open('套卷语言点默写版.docx', 'wb').write(dictate)

# 把 A 的词块并入共享清单（旧 ID 与精校字段自动保留）
old = __import__('json').load(open('references/targets.json', encoding='utf-8'))
merged = export_targets(_group_translations(data), existing=old,
                        paper='套卷', source_docx='试题.docx')
write_targets_json(merged, 'references/targets.json')
```

### B：一键双版练习

```bash
# 先校验规格
python3 references/appwriting_core.py \
  --spec references/practices/01_网络安全建议信.json \
  --targets references/targets.json --out ./out --validate-only

# 再生成双版 + 答案键 + 校验报告
python3 references/appwriting_core.py \
  --spec references/practices/01_网络安全建议信.json \
  --targets references/targets.json --out ./out
```

输出：
```
out/应用文改写练习_01_网络安全建议信_学生版.docx
out/应用文改写练习_01_网络安全建议信_教师版.docx
out/应用文改写练习_01_网络安全建议信_answer_key.json
out/应用文改写练习_01_网络安全建议信_生成与校验说明.md
```

### 原创应用文写作设计练习 02（英文演讲稿）

```bash
python3 references/appwriting_core.py \
  --spec references/practices/02_AI时代的真实成长.json \
  --targets references/targets.json --out ./out02
```

### 统计写作调用

```bash
python3 references/count_usage.py <作文目录> references/targets.json ./usage.xlsx \
    --targets references/targets.json --practice 01
```

---

## 仓库结构

```
.
├── SKILL.md                       # 技能规则（A + B + 闭环 + 验收）
├── README.md
├── LICENSE / requirements.txt
├── references/
│   ├── cloze_core.py              # A 引擎 + export_targets()
│   ├── appwriting_core.py         # B 引擎（spec 驱动）
│   ├── targets.json               # A/B 唯一词块源（Cxx）
│   ├── practices/                 # 每次 B 练习的规格
│   │   ├── 01_网络安全建议信.json
│   │   └── 02_AI时代的真实成长.json
│   ├── count_usage.py             # 命中统计（支持 --targets / --practice）
│   ├── matparse.py / synonyms.txt
│   ├── cloze_app.html / cloze_web_v3.py   # A 的本地 Web 交互层
│   └── requirements.txt
└── tests/
    ├── _baseline_cloze_core.py    # b4c6f40 基线引擎
    ├── regress_engine.py          # A 回归：31 项
    └── test_b_module.py           # B 回归 + 契约对拍：48 项
```

## 核心 API

| 函数 / 命令 | 作用 |
|---|---|
| `process_docx_bytes_two(..., sentences=None, keep_raw=None)` | A：一键产出 `(背诵版, 默写版)` |
| `_collect_translations` / `_group_translations` | 粗体词对提取与分篇 |
| `export_targets` / `write_targets_json` | A→B 共享清单合并与落盘 |
| `appwriting_core.generate(spec, targets, out)` | B：一键双版 + 答案键 + 校验报告 |
| `appwriting_core.validate(spec, targets)` | B：规格断言，失败即阻断 |
| `appwriting_core.judge(target_en, student_text)` | 判定一处命中（与 count_usage.py 同规则） |
| `count_usage.py --targets ... --practice NN` | 按 Cxx 归因统计 |

## 排版规范

中文 **华文楷体** / 英文 **Times New Roman**，**10.5 pt**，**1.5 倍行距**；A4；标题只用加粗区分层级。

---

## 回归测试

```bash
python3 tests/regress_engine.py   # A：默认路径逐 zip 部件零差异；完整句分流；未夹带误传词库
python3 tests/test_b_module.py    # B：校验阻断、判定契约、稳定 ID、端到端、数据红线
```

A 的回归用 `git show` 之外的基线副本与当前引擎对拍，把网络翻译替换为确定性桩；
比较的是 docx **逐 zip 部件内容**（排除 python-docx 每次保存写入的容器时间戳噪声）。

## 命名约定

- 参赛材料与技能文档中的 A 环节统一称「套卷语料整理」。
- 工具界面标题与运行时输出文件名按兼容性约定保留历史命名，不随文档术语替换改动。
- Git 历史 commit 标题为不可变史实，保留原措辞；本仓库当前文档以上述约定为准。

## 数据口径

- 词块本体来自真实试卷与背诵版，可逐条核查；**学生表现数据不随本仓库产出**。
- `targets.json` 显式声明 `statistics_status`：未回收真实批改前一律「设计样例推演（待真实批改回收）」。
- B 模块生成的教师版刻意不写死机会数／任务次数，避免把推演值固化进模板。
- 练习 02 题面为教学设计样例，不含虚构学生数据；113 词／10 空是规格证据，不是学生成效。
- 赛事红线：严禁虚构、造假；不把预期成效当成事实。学生习作去标识（S01…），原件留档。

## License

MIT — 见 [LICENSE](LICENSE)。
