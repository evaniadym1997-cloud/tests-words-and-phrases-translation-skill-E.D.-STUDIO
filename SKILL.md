---
name: 语言点翻译材料制作-E.D.STUDIO
description: "把英语试卷 / 外刊精读 .docx 的粗体语言点做成「背诵版 + 默写版」（A 环节·套卷语料整理），并把同一批词块经共享 targets.json 迁移到 110—130 词三段式应用文双版练习与命中统计（B 环节·应用文写作运用）。当用户要求套卷语料整理 / 语言点 / 背诵版+默写版 / 中英对照表 / 应用文改写 / 写作词块迁移练习 / 写作调用统计 / A→B 闭环材料时使用。"
agent_created: true
---

# 语言点翻译材料制作（E.D. STUDIO）

**这是一个双环节技能，不是单线制表工具。**

```
真实试卷 .docx（粗体英文）
        │
        ▼
【A 环节·套卷语料整理】──► 背诵版.docx（中｜英）＋ 默写版.docx（中｜空）
        │                      │
        │                      └─► export_targets() 落盘共享词块清单
        │                                  targets.json（Cxx + 中文 + 功能 + 语境 + 槽位）
        ▼                                  ▼
              【B 环节·应用文写作运用】appwriting_core.py
              原文回扣 → 三段式支架填空 → Part E 独立写作 → 命中判定
        │                                  │
        │                                  ▼
        │                        count_usage.py --targets ... --practice NN
        │                        （按 Cxx 归因，不是人工二次挑词）
        ▼                                  ▼
   真实数据回填申报表 ◄──── 去标识 S 编号习作 + 汇总表
```

**A 解决「输入与识记」（见词知义、写得出来）；B 解决「输出与迁移」（主动调用、用对语境）。**
没有 B，只能证明材料生产效率；没有 A→B 的 ID 贯通，B 的命中数无法归因到具体语言点。

## 何时使用

| 意图 | 走哪个环节 | 触发说法 |
|---|---|---|
| 从试卷 / 外刊做双轨材料 | **A** | 套卷语料整理、语言点、背诵版 + 默写版、中英对照表 |
| 外刊精读源含整句加粗 | **A（混合版式）** | 句子翻译板块、整句默写 |
| 把词块迁移进应用文 | **B** | 应用文改写、迁移练习、支架填空、三段式、110—130 词 |
| 统计学生是否真的用上 | **B + 统计** | 写作调用率、词块命中、命中归因、S 编号习作 |
| 一套材料参赛 / 交差 | **A→B 闭环** | 双轨积累、教学设计、证据链、作品说明 |

---

## 文件地图

| 文件 | 角色 |
|---|---|
| `SKILL.md` | 本说明（A + B + 闭环 + 验收） |
| `references/cloze_core.py` | A 引擎：提取 → 标准化 → 双版 docx → `export_targets()` |
| `references/appwriting_core.py` | B 引擎：spec 驱动生成双版练习 + 答案键 + 校验报告 |
| `references/targets.json` | **A/B 唯一词块源**（Cxx 稳定 ID、功能、语境、槽位、判定规则、数据状态） |
| `references/practices/NN_标题.json` | 每次 B 练习的规格（语料、段落、挖空、任务、评分要点）；现有 01 倡议信、02 原创演讲稿 |
| `references/count_usage.py` | 命中统计（`--targets` / `--practice` 支持 Cxx 归因，兼容旧读背诵版） |
| `references/matparse.py` / `synonyms.txt` | 统计依赖 / 教师维护的同义替换表 |
| `references/cloze_app.html` / `cloze_web_v3.py` | A 环节的本地 Web 交互版（B 目前为 CLI/spec 驱动；界面标题与输出文件名按兼容性保留历史命名） |
| `tests/regress_engine.py` | A 回归：默认路径逐 zip 部件零差异 + 完整句分流 |
| `tests/test_b_module.py` | B 回归：校验阻断、判定契约对拍、稳定 ID、数据红线 |

---

## 环节 A｜套卷语料整理

### 硬性交付约定
1. **双文档**：`XX语言点背诵版.docx` + `XX语言点默写版.docx`（同目录）。
2. **标准表格版（普通试卷源）**：背诵版 2 列 `中文(+词性)`｜`英文`；默写版 3 列 `中文(+词性)` 宽列｜`空白`。每篇目结构：篇头（合并行）→ `【文本话题】：…` → `【文本体裁】：…` → 逐条词块，无单独列头行。
3. **外刊精读源（混合版式）**：非整句词块走表格版；**完整句**在文末另辟 **【句子翻译】** 板块，编号列表——背诵版附英文原句，默写版留 2 行 1.5 倍行距空行。原句不做搭配还原。
4. **0 待译**：纯英文源（无双语词对）注入离线 `TRANSLATIONS` 或 Agent 精校，确定性生成，绝不留 `【待译】`。
5. **细化话题 + 体裁**：每篇目写**描述性主题句**（概括本文讲什么，非「社会现象」这类笼统词）+ 体裁（应用文/记叙文/说明文/议论文）。纯词块表无正文可读时才退化为 8 类话题之一，并向用户说明。

### 通用原则
- **固定搭配标准化**：be 动词 → `be`；助动词 have/has/had → 后继动词原形或 `be`；实义 → `have`；`_VERB_BASE` 命中的动词 → 原形；开头被动分词补 `be`；名词/形容词/短语不误伤；非谓语（to do / doing）保留。整句守卫 `_is_full_sentence` 跳过还原。函数：`normalize_collocation(s)`。
- **词性标注**：单词类中文前**方括号前置** `[n.]/[v.]/[adj.]/[adv.]/[prep.]`，一词多性全列；短语/搭配不标。函数：`apply_pos(en, cn)`。
- **内嵌中文括号**：`stagnate (停止); now...` 须先 `strip_paren_glosses()` 再翻译；清理括号后的标点前空格，但**必须保留 `...` 占位省略号前的空格**。

### 核心 API（`references/cloze_core.py`）
```python
process_docx_bytes_two(input_bytes, base='', section_meta=None,
                       sentences=None, keep_raw=None) -> (背诵版_bytes, 默写版_bytes)
```
- `section_meta`：`{篇目: {'topic':..,'genre':..}}`；为 None 时自动概括（质量较低，优先手填）。
- `sentences`：`{篇目: ['英文原句', ...]}` 或 `{篇目: [('英文原句','精校中文'), ...]}`。传入后完整句**从词块表剔除**，文末生成【句子翻译】；不传则行为与基础版完全一致（已由 31 项回归验证）。推荐用二元组写法保证 0 待译。
- `keep_raw`：英文词块列表，命中者不做搭配还原（用于还原会破坏语境的固定搭配）。
- `_collect_translations` / `_group_translations`：提取 `(en, cn, section, pos)` 并分篇。
- `_build_recite_docx` / `_build_dictate_docx`：可直接用精校 `sections` 绕过噪声提取。
- `export_targets(sections, existing=..., paper=..., source_docx=...) -> dict`：把 A 的词块合并进共享 `targets.json`。按 `stable_key`（英文基本形式小写）识别同一词块——**旧 Cxx 与教师精校字段永不覆盖**，新词块按篇目顺序追加 `Cxx`。只登记身份，不产出学生数据。
- `write_targets_json(targets_doc, path)`：落盘。

### A 处理流程
1. **探查**：`_read_section_texts` 看篇目；`_collect_translations` 看粗体质量（双语词对 / 纯英文 / 错译 / 截断 / 整句加粗）。
2. **研判来源**：标准套卷 → 表格版；外刊精读（编号列表、内嵌中文括号）→ 混合版式。
3. **精校**：纯英文源或无可靠中文时通读正文逐条写中文；**过滤**整句加粗与无意义虚词；还原基本形式；补全 `_POS`。整句另存为 `sentences`（推荐带精校译文）。
4. **生成**：`process_docx_bytes_two(...)`；精校场景可直接组装 `sections` 调 `_build_*_docx`。
5. **落盘共享清单**：`export_targets(sections, existing=targets.json)` → `write_targets_json()`。新落入条目的 `function/context/slots` 留空，等 B 要用时再精校，不要臆填。
6. **验收**：见下方 A 清单。

### A 验收清单
- [ ] 双文档已产出，命名正确（无「语言点语言点」重复）
- [ ] 0 个 `【待译】`；话题/体裁 0 留空
- [ ] 单词类 100% 带 `[词性]`，一词多性全列；短语不标
- [ ] 默写版英文列（第 3 列）全空白
- [ ] 非整句已还原基本形式；`...` 占位省略号未被误删
- [ ] 有整句时【句子翻译】板块存在，且句末原句不从词块表重复出现
- [ ] `targets.json` 已更新，旧 Cxx 未变，新条目按篇目追加
- [ ] 中文华文楷体 / 英文 Times New Roman / 10.5 pt / 1.5 倍行距

---

## 环节 B｜应用文写作运用（spec 驱动）

### 何时用
用户要把同一批语言点迁移到**高考应用文**（建议信 / 倡议信 / 投稿 / 演讲稿），或要「支架填空 + 独立写作 + 命中统计」的配套练习时使用。**B 必须引用 `targets.json` 的 Cxx，禁止另起一套人工词表。**

### 规格红线（写进 spec，由脚本断言）
- 正文严格 **110—130 词**、**三段式**（默认功能：点题与写信目的／具体建议与缘由／风险提醒与收束）；称呼与落款**不计入**词数。
- 挖空按**段位绑定功能**（首段引出/表态/衔接，中段依据/措施/风险，尾段递进/升华），不是按原文顺序堆砌。
- 只挖**功能词块**，不挖内容实词（如 `privacy settings`、`strong passwords` 保留）。
- **只统计 Part E 独立写作**；Part D 支架填空是控制性产出，**不计主动调用**。
- 学生版无答案泄漏（Part D 只给中文提示）；教师版答案**红粗体**齐备。
- 全篇 10.5 pt / 华文楷体 / Times New Roman / 1.5 倍行距；标题只用加粗区分层级。

### 输入与输出
```
输入：references/practices/NN_标题.json  +  references/targets.json
输出：应用文改写练习_NN_标题_学生版.docx      （Part A—F）
      应用文改写练习_NN_标题_教师版.docx      （参考答案／逐空判定／评分提示／登记表）
      应用文改写练习_NN_标题_answer_key.json  （机器可读 Cxx→答案→槽位→判定）
      应用文改写练习_NN_标题_生成与校验说明.md（自动规格证据）
```

### CLI
```bash
# 只校验规格（不写文件，适合改完 spec 先跑）
python3 references/appwriting_core.py \
  --spec references/practices/01_网络安全建议信.json \
  --targets references/targets.json --out <目录> --validate-only

# 一键双版 + 答案键 + 校验报告
python3 references/appwriting_core.py \
  --spec references/practices/01_网络安全建议信.json \
  --targets references/targets.json --out <目录>

# 原创应用文写作设计练习 02（英文演讲稿）
python3 references/appwriting_core.py \
  --spec references/practices/02_AI时代的真实成长.json \
  --targets references/targets.json --out <目录>
```
可选 `--student-only` / `--teacher-only` / `--json`。**任一断言失败即阻断，不出文件。**

### 新写一份练习的规格（JSON 要点）
| 字段 | 填写要求 |
|---|---|
| `practice_id` / `title` / `subtitle` | 编号与标题；`subtitle` 写明真实语料来源 |
| `source.data_status` | 必须声明「真实试卷文本（可核查）」或「设计样例」 |
| `spec` | `word_count:[110,130]`、`body_paragraphs:3`、`paragraph_functions`、`answer_rows`、`min_target_usage`、`salutation`、`closing` |
| `source_sentences` | 试卷原句 + `highlight`（必须能在原句中找到）+ `citation` + `blank_ref` |
| `paragraphs` | 三段 `{tag,label,text}`，`text` 用 `{1}`…`{n}` 标挖空位 |
| `blanks` | 每空 `n / target_id / answer / hint_zh / function / source_ref / judgement`；`target_id` 必须存在于 targets.json |
| `scoring_notes` | 结构字数／内容要点／只统计 Part E／语言准确（重点标出 be、宾语、物主代词还原） |
| `handin_note` | 只交 Part E、不写姓名学号、去标识 S 号、判定规则、回填统计表 |

**槽位写法**：`targets.json` 里词块可带 `{BE}/{OBJ}/{POSS}/{ONESELF}/...`，`answer` 写本语境还原后的具体形式。答案键会自动记录「词块原貌 → 本语境还原 → 槽位说明」，这就是「背了却用不对」高发点的证据。

### B 验收清单
- [ ] `--validate-only` 通过；正文三段、110—130 词、挖空连续且全覆盖
- [ ] `targets.json` 的 Cxx 全部命中；每空有功能标签与判定要点
- [ ] 学生版 Part D 留白数 = 挖空数，且无答案泄漏；教师版红粗体答案齐备
- [ ] `judge()` 与 `count_usage.py` 契约对拍通过（`tests/test_b_module.py`）
- [ ] 答案键含规格快照、判定规则、数据状态；生成与校验说明含 Cxx 归因表
- [ ] **生成物不出现任何学生表现数字**，不把推演值说成真实成效

### 教学设计样例：原创题 02「AI时代的真实成长」

- 题面：`references/practices/02_AI时代的真实成长.json`；体裁为英文演讲稿，与练习 01 倡议信不同。
- 真实语料：D 篇 AI 谄媚与人际成长、语法填空马头琴、完形 Kofi、阅读 B 篇 Houdini；`source_sentences` 逐条带 `citation` 与 `blank_ref`。
- 规格：正文 113 词、3 段（32／42／39）、10 空；目标词块 C19、C09、C13、C11、C12、C02、C16、C10、C08、C20。
- 数据状态：题目情境为**教学设计样例**，不含虚构学生数据；真实词块与试卷原句可逐条核查。
- 教学用途：先展示「真实词块 → 原创情境 → 三段式功能挖空 → 双版答案键」，再发 Part E 独立写作，回收后按 Cxx 回填统计。

---

## 闭环工作流：从 A 到真实数据回填

1. **A 出双轨材料** + `export_targets()` 更新 `targets.json`（Cxx 稳定）。
2. **教师精校**新词块的 `function/context/slots`；挑出适合改写的篇目（`现象 + 建议` 结构最易同构）。原创情境样例见 `practices/02_AI时代的真实成长.json`，真实语料来自 D 篇／语法填空／完形／阅读 B 篇，题面为教学设计样例。
3. **B 写 spec** 并跑 `appwriting_core.py`，产出学生版 / 教师版 / 答案键 / 校验报告。
4. **课堂发 Part E**，回收后去姓名学号、编 S 号、原件留档。
5. **教师逐篇标命中**：`count_usage.py <作文目录> targets.json <结果.xlsx> --targets targets.json --practice NN`（结果表带「目标ID／含槽位词块／功能」列，可归因回 A）。语境恰当性分「恰当／勉强／误用」，误用不计命中。
6. **回填申报表 / 分镜 / PPT 的 Data note**，删除「设计样例／待核验」标注——**只能在真实批改完成后做**。

---

## 数据口径与伦理红线（最高优先级）

- 每个产物必须能追溯数据状态：**「真实可核查」**或**「设计样例推演」**，二者不可混用。
- 本技能**不产出、不修改学生表现数据**；`targets.json` 只登记词块身份。
- 学生习作去标识（S01…），原件留档备查；辅助材料只交 2—3 份代表性样本与汇总表，原件不上传。
- 赛事红线：**严禁虚构、造假**；「不把预期成效当成事实」。未回收真实批改前，84%／58%／312 人次／585 机会／52 处命中一律标注为设计样例推演值，不得改称真实数据。
- `appwriting_core.py` 生成的教师版**刻意不写死任何具体机会数或任务次数**，避免把推演值固化进模板。

---

## 总验收（A + B + 闭环）
- [ ] 一次投料能同时产出 A 双轨材料与 B 应用文双版练习，共用同一份 `targets.json`
- [ ] B 产物正文三段、110—130 词、功能挖空按段位分布；学生版无答案、教师版答案齐备
- [ ] 判定规则与 `count_usage.py`、统计表「口径 5」逐字一致；回收习作可直接填表
- [ ] 每份材料有明确数据状态；无「把预期当事实」表述；学生样本已去标识
- [ ] SKILL.md 的每条能力承诺都能在引擎里找到对应函数与参数
- [ ] `python3 tests/regress_engine.py` 与 `python3 tests/test_b_module.py` 全绿
- [ ] 申报表、视频分镜、解说 PPT、佐证材料四处都能找到 A→B 闭环与原创题 02 的对应位置

---

## 排版规范（全局硬约束）
中文 **华文楷体** / 英文 **Times New Roman**，**10.5 pt**，**1.5 倍行距**；A4；标题只用加粗区分层级，不改字号。
`python-docx` 实现：同时设置 `run.font.name`（西文）与 `run._element.rPr.rFonts.set(qn('w:eastAsia'),'华文楷体')`，并设 `paragraph_format.line_spacing = 1.5`。
