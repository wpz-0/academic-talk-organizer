# academic-talk-organizer

把已有科研材料（论文 PDF、研究记录、图表）按**听众、时长、模板**组织成可上台的学术汇报：基于赛题模板的可编辑 PPTX、逐页讲稿、页级证据映射、问答预案、渲染预览。

## 它解决什么问题

同一篇论文，组会要讲清方法与进度，答辩要讲清创新点与边界，评审要讲清结论与证据强度。常见失败是：把摘要和 Results 逐段搬成页面、页数与时长脱节、图表与页内结论不对应、备注缺失或与页面重复、导出后字体母版不合规、被追问时没有准备。

本 Skill 用一个**可审计的中间层**（`deckplan.json`）把"讲什么、按什么顺序、每页留什么证据"显式写下来，再用脚本构建、校验、渲染：

- 每页只有一个主张，且必须能在原文中找到位置；
- 页面上的每个数字都要么来自原文，要么声明为派生并给出算式；
- 讲稿与页面文字不重复，且字数与该页时间预算匹配；
- 备用页与问答预案独立于主讲，不占时长；
- 模板母版、版式、主题字体与配色保持不变。

## 快速开始

```bash
python3 -m pip install python-pptx pymupdf

# 1. 盘点输入（论文、模板、约束、图表）
python3 scripts/inspect_inputs.py --input /input --work /app/work

# 2. 写 deckplan.json（字段见 references/deckplan-schema.md）

# 3. 构建 + 校验 + 渲染
python3 scripts/build_deck.py --plan /app/work/deckplan.json \
    --out /app/output/slides.pptx --template /input/template.pptx \
    --report /app/output/build_report.json
python3 scripts/verify_deck.py --plan /app/work/deckplan.json --work /app/work \
    --out /app/output/verification.json --case /input/case.json \
    --deck /app/output/slides.pptx --pdf /app/output/render/slides.pdf \
    --render-dir /app/output/render
python3 scripts/render_preview.py --deck /app/output/slides.pptx \
    --out-dir /app/output/render --report /app/output/render_report.json

# 4. 生成讲稿、证据映射、问答与 result.json
python3 scripts/make_result.py --plan /app/work/deckplan.json \
    --out-dir /app/output --case /input/case.json
```

## 输出

| 文件 | 内容 |
|-|-|
| `slides.pptx` | 基于模板版式的可编辑演示文稿（含讲者备注、页脚来源、图注） |
| `notes.md` | 逐页讲稿与计时 |
| `evidence_map.json` | 页级主张 → 原文页码/章节/引文 |
| `qa_bank.md` | 预判追问、回答要点、可引用页面 |
| `change_log.md` | 保留/降级/舍弃的内容及理由 |
| `verification.json` | 页数、时长、主张、证据、数字、讲稿、结构、模板、渲染九项自查 |
| `render/` | PDF 与逐页 PNG 预览 |
| `result.json` | 含 `case_id`、`status`、`sources`、`uncertainty`、`limits` |

## 目录

```
SKILL.md                  主入口：触发条件、执行流程、取舍规则、异常处理
scripts/
  inspect_inputs.py       输入盘点、PDF 分页取文、图表抽取、模板版式解析
  build_deck.py           deckplan -> 模板化 PPTX（含无 python-pptx 时的最小 OOXML 回退）
  verify_deck.py          主张/证据/数字/时长/结构/模板/渲染校验
  render_preview.py       PPTX -> PDF/PNG（LibreOffice 或 PowerPoint COM，失败如实记录）
  make_result.py          讲稿、证据映射、问答、取舍记录、result.json
references/
  method.md               听众与时长如何决定页面组织
  deckplan-schema.md      deckplan.json 字段说明
  qa-playbook.md         问答预演方法
  template-rules.md       模板、占位符、字体与导出规范
  troubleshooting.md      异常与降级策略
assets/
  theme-minimal.xml       无 python-pptx 回退路径使用的最小主题
  notesMaster-minimal.xml 同上，备注母版
examples/
  deckplan.example.json   完整示意计划（不是正式案例答案）
  case.example.json      示意输入契约
  make_demo_case.py      生成一份合成示例论文用于离线试跑
  README.md              最小调用示例
```

## 边界

- 只做"从已有材料到可讲页面"的组织与交付；不做论文精读、写作成稿、绘图素材生产。
- 缺图、低分辨率、公式丢失、模板冲突、字体缺失、导出失败等情况都会降级并如实记录，不伪造数据或渲染结果。
- `status` 只有三种：`complete`（自查全过）、`partial`（有未解决问题）、`failed`（无法产出可编辑演示文件）。

## 维护

版本 1.0.0，变更见 `CHANGELOG.md`。方法与规则可替换：改 `references/method.md` 与 `deckplan.json` 的约定即可迁移到其他汇报场景。
