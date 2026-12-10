---
name: academic-talk-organizer
description: 把已有科研材料（论文 PDF、研究记录、图表）按指定听众、时长和模板组织成可上台的学术汇报：产出基于模板的可编辑 PPTX、逐页讲稿、页级证据映射、问答预案和渲染预览。用于组会/答辩/评审汇报的内容组织与交付；不做论文精读、写作成稿或绘图素材生产。
---

# 学术汇报内容组织（按听众与时长）

一句话：**先定"这次汇报要达成什么"，再决定哪些内容上页、按什么顺序讲、每页留一句什么话，并让每句话都能回到原文。**

本 Skill 的核心不是"生成 PPT"，而是一个可审计的中间层：

```
源材料 ──► deckplan.json（页级主张 + 证据指针 + 讲稿 + 时间预算）
              │
              ├─► build_deck.py  ──► slides.pptx（用赛题模板的母版/版式）
              ├─► verify_deck.py ──► verification.json（每个数字都能回溯）
              ├─► render_preview.py ──► render/*.pdf、*.png
              └─► make_result.py ──► notes.md / evidence_map.json / qa_bank.md / result.json
```

## 何时使用

- 输入：一篇论文或一份研究材料 + 汇报约束（听众、时长、页数、模板、语言）。
- 输出：可直接上台的汇报包（可编辑 PPTX、讲稿、证据映射、问答预案、渲染预览）。
- 不适用：论文精读与复现、从零写作、科研绘图素材生产、与汇报无关的文档排版。

## 执行流程（严格按顺序，每步都有产物落盘）

工作目录：`/app/work`；交付目录：`/app/output`。两者都先建好再动手。

### 第 1 步：盘点输入（1 次请求，跑脚本）

```bash
python3 scripts/inspect_inputs.py --input /input --work /app/work
```

读 `work/summary.txt` 与 `work/inventory.json`。必须确认四件事，缺一件就写进 `_limits`：

1. 事实来源是哪个文件（通常是 PDF），共几页，文本层是否可用（`engine` 字段）。
2. 模板是哪个 `.pptx`，版式有哪些（`layouts` 列表，注意 index 与名称），主题字体是什么。
3. 约束：听众、时长（分钟）、页数、语言、是否给了起始 deck（需要"改"而不是"重建"）。
4. 图表：`work/figures.json` 里有几张可用位图、分别在哪一页、分辨率多少。

> 读 `work/paper_pages.json`（按页带文本），不要反复解析 PDF。查看图表用 `work/pages/page-NN.png` 或 `work/figs/fig_pNN_M.png`。

### 第 2 步：定目标与页数预算（1 次请求，只写几行）

先回答三个问题，写进 `deckplan.json` 的 `deck` 段：

- **目标**：这次汇报结束时，听众应该相信/决定什么？（写成一句可检验的话）
- **听众**：他们已知什么、会质疑什么、不需要什么。
- **时间**：`页数 = round(分钟 / 每页分钟数)`，组会每页 1.0–1.5 分钟，答辩 0.8–1.2 分钟。
  若题目已给定页数，以题目为准，并把总时长按页分配完（`verify_deck.py` 会检查 85%–115%）。

页数分配建议（10 分钟、8 页主讲为例）：

| 段落 | 页数 | 作用 |
|-|-|-|
| 标题 / 问题 | 2 | 说明为什么值得听，给出落差或空白 |
| 方法 | 2 | 只讲支撑结论所需的设计选择，不讲实现细节 |
| 结果 | 2 | 每页一个数字结论 + 一张图 |
| 边界与结论 | 2 | 主动说出限制，再给结论与下一步 |
| 备用页 | 2–4 | 不计入时长，答问时翻 |

### 第 3 步：写页级计划（2–4 次请求，分批写，别一次写完）

`deckplan.json` 是唯一事实源，字段见 `references/deckplan-schema.md`。硬性规则：

1. **每页只有一个主张**（`claim`，一句话、可念出来、≤ 40 字为宜）。页面上的 bullet 是这句话的证据，不是第二第三个观点。
2. **每页至少一个证据指针**（`evidence`），指向原文的章节/图/表/页码，并尽量带原文引用 `quote`（≤ 200 字符，逐字照抄）。校验脚本会真的去原文里找这句话，找不到就报错。
3. **数字必须能回溯**。页面上的每个数字都要么出现在原文里，要么写进 `derived_numbers` 并给出算式（例如 `78 - 61`，算式里的操作数必须能在原文找到）。
4. **讲稿不重复页面**。`notes` 写"怎么讲、为什么这么讲、哪里要停顿"，不要把 bullet 抄一遍；每页 `seconds` 要与讲稿字数匹配（中文约 3.6 字/秒，英文约 2.7 词/秒）。
5. **证据强度要标**。`strong`（原文直接给出数字/结论）、`moderate`（原文间接支持或引用他人结果）、`weak`（仅设计说明、无实验支撑）、`limit`（原文自己承认的局限）。拿不准就标低一级，并写 `uncertain: true` + `uncertainty_note`。
6. **备用页放最后**（`backup: true`，`seconds: 0`），不占主讲时长。

写法建议：先写 3–4 页就落盘一次（`python3 -c "import json;..."` 或直接编辑文件），再继续。**先有一版能构建的完整计划，再回头打磨措辞**——预算耗尽时至少有一份可交付成果。

### 第 4 步：构建、校验、渲染（各 1 次请求）

```bash
python3 scripts/build_deck.py --plan /app/work/deckplan.json \
    --out /app/output/slides.pptx --template <模板路径> --report /app/output/build_report.json

python3 scripts/verify_deck.py --plan /app/work/deckplan.json --work /app/work \
    --out /app/output/verification.json --case /input/case.json \
    --deck /app/output/slides.pptx --pdf /app/output/render/slides.pdf --render-dir /app/output/render

python3 scripts/render_preview.py --deck /app/output/slides.pptx \
    --out-dir /app/output/render --report /app/output/render_report.json
```

`verify_deck.py` 退出码：0 通过、1 有问题、2 无法校验。**看到非 0 必须回去改 deckplan，不能改校验脚本来迁就内容。**

### 第 5 步：出交付物（1 次请求）

```bash
python3 scripts/make_result.py --plan /app/work/deckplan.json --out-dir /app/output \
    --case /input/case.json --deck slides.pptx --verification verification.json \
    --render-report render_report.json
```

产出 `notes.md`（讲稿+计时）、`evidence_map.json`（页级证据映射）、`qa_bank.md`（问答）、`change_log.md`（取舍记录）、`result.json`（含 `case_id`、`status`、`sources`、`uncertainty`、`limits`）。

### 第 6 步：人工看一眼渲染图

打开 `render/slide-01.png … slide-NN.png`，检查：标题是否被截断、图与图注是否重叠、文字是否溢出、页脚来源是否被压住。发现问题改 deckplan 的 `font_size` / 文字长度，重跑第 4 步。**渲染图有问题但没修，等于没检查。**

## 内容取舍规则（决定"哪些上页、哪些进备用"）

1. **听众决定背景比例**：组会 10%–20% 背景即可；答辩 15%–25%；评审不超过 10%，把时间留给证据。
2. **时长决定粒度**：8 分钟以内不讲网络结构、不讲逐项消融；15 分钟以上才展开方法细节。
3. **每页只回答一个问题**：如果一页需要两个"因此"，拆成两页或删掉一个。
4. **数字优先于形容词**："显著提升"要换成"提升 10.4 个百分点"。
5. **主动暴露弱点**：把原文承认的局限做成一页主讲（不是备用页），听众的信任度会明显提高，也避免被问倒。
6. **超出原文的话不能上页**：任何推断、外推、评价都要么删掉，要么标 `uncertain` 并说明这是汇报者的判断。

## 问答准备

为每个可能被追问的点准备一条 `qa`：问题、回答要点（2–3 条）、可引用的页码、原文位置。必答的四类追问：

- **机制**：为什么这个设计能work？（指向方法页 + 备用页）
- **数据**：数据规模、划分、是否有泄漏？（指向结果页）
- **对照**：基线是否公平、超参是否调过？（指向备用页）
- **局限**：结论能推广到什么程度？（指向边界页）

详见 `references/qa-playbook.md`。

## 异常处理

| 情况 | 处理 |
|-|-|
| PDF 无文本层（扫描件） | 先试 OCR；失败则在 `_limits` 写明"仅依据图像页阅读，未做逐字校验"，并把 `evidence.quote` 留空、只给页码，`verify_deck` 会跳过引文校验 |
| 图表缺失或分辨率过低 | 用整页渲染图裁剪代替，或改成纯文字 + 表格；在图注里写明"示意/重绘"，不得伪造数据 |
| 公式/符号丢失 | 用文字描述公式含义并标注原文位置；不要猜符号 |
| 模板版式与内容冲突 | 优先保留模板母版与配色，改用 `layout` 字段指定其他版式；冲突记入 `build_report.deviations` |
| 字体缺失 | 渲染脚本会输出 `fonts_missing`；把字体名写进 `_limits`，正文回退到主题字体 |
| 导出失败 | 记录失败原因，保留 pptx 源文件；`result.json` 标 `partial` 并说明"预览未生成" |
| 超时/预算不足 | 先交付已完成的页（`status: partial`），把未完成部分写进 `limits`，不要交空白文件 |

## 交付前自查（`verify_deck.py` 已覆盖的项）

- [ ] 页数符合题目要求，备用页不计入主讲
- [ ] 总时长在目标时长的 85%–115%
- [ ] 每个内容页有且仅有一个主张
- [ ] 每个主张都有证据指针，引文能在原文中找到
- [ ] 页面上的每个数字都能回溯（或声明为派生数字并给出算式）
- [ ] 讲稿不是页面文字的复述
- [ ] 叙事包含问题、方法、结果、边界、结论
- [ ] 问答条目指向的页面存在
- [ ] 使用了赛题模板的版式，未自建主题
- [ ] PDF/PNG 预览存在且与页数一致，且肉眼检查过

## 资源

- `scripts/inspect_inputs.py`：输入盘点、PDF 分页取文、图表抽取、模板版式解析
- `scripts/build_deck.py`：deckplan → 模板化 PPTX（含备注、页脚来源、图注、自适应字号）
- `scripts/verify_deck.py`：主张/证据/数字/时长/结构/模板/渲染七项校验
- `scripts/render_preview.py`：PPTX → PDF/PNG（LibreOffice → PowerPoint COM → 明确记录不可用）
- `scripts/make_result.py`：讲稿、证据映射、问答、取舍记录、`result.json`
- `references/method.md`：听众与时长如何决定页面组织（方法与理由）
- `references/deckplan-schema.md`：deckplan.json 字段说明与完整示例
- `references/qa-playbook.md`：问答预演方法与模板
- `references/template-rules.md`：模板/母版/占位符/导出规范
- `references/troubleshooting.md`：异常与降级策略详解
- `examples/`：最小调用示例（**示意产物，不是正式案例答案**）

## 依赖

Python 3.9+；`python-pptx`、`PyMuPDF`（可选，缺失时降级）；渲染需要 LibreOffice（评测环境通常提供 `office-renderer`）或 Windows PowerPoint。安装：

```bash
python3 -m pip install python-pptx pymupdf
```

## 维护

- 版本：1.0.0；变更记录见 `CHANGELOG.md`。
- 方法依据：本 Skill 的取舍规则与证据映射方式见 `references/method.md`，可直接替换为其他课题的模板与规则。
