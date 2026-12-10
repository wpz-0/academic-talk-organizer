# deckplan.json 字段说明

`deckplan.json` 是本 Skill 的唯一事实源：构建、校验、讲稿、证据映射都从它生成，因此改内容只需改这一个文件再重跑脚本。

最小可用示例见 `examples/deckplan.example.json`（**示意产物**）。

## 顶层结构

```json
{
  "case_id": "案例 id，与 /input/case.json 的 id 一致",
  "deck": { ... },
  "sources": [ {"file": "paper.pdf", "role": "paper_or_material"} ],
  "slides": [ ... ],
  "qa": [ ... ],
  "decisions": [ ... ],
  "kept_out_of_scope": [ ... ]
}
```

## deck

| 字段 | 类型 | 说明 |
|-|-|-|
| `title` | string | 封面标题（也是 PPTX 文件属性标题） |
| `subtitle` | string | 封面副标题（时长、场合、汇报人） |
| `template` | string | 模板路径。相对路径依次在输出目录、当前目录、`/app/work`、`/input` 下查找 |
| `minutes` | number | 目标时长（分钟）。校验脚本用它检查 85%–115% |
| `slide_count_required` | int | 题目要求的**主讲**页数（不含备用页） |
| `audience` | string | 听众描述：先验知识、关注点、可能质疑什么 |
| `goal` | string | 汇报要达成的结束状态（一句可检验的话） |
| `footer` | bool | 是否在每页左下角显示来源（默认 `true`，建议保持开启） |
| `keep_slides` | int[] | 当题目给了"起始 deck"且要求在其上修改时，保留的原始页码（1 起） |

## slides[]

| 字段 | 类型 | 必填 | 说明 |
|-|-|-|-|
| `n` | int | 是 | 页码（主讲 1..N，备用页接在后面） |
| `role` | string | 是 | `title` / `section` / `content` / `figure` / `table` / `conclusion` / `backup` |
| `title` | string | 是 | 页面标题（渲染时按长度自动缩小字号） |
| `claim` | string | 内容页必填 | 这一页唯一的主张，一句话 |
| `bullets` | string[] | 否 | 支撑主张的要点；`"- "` 前缀表示二级 |
| `notes` | string | 是 | 讲稿：怎么讲、停顿、过渡。不要抄 bullet |
| `seconds` | number | 是 | 本页时间预算（秒）；备用页填 `0` |
| `evidence` | object[] | 内容页必填 | 见下 |
| `evidence_strength` | string | 内容页必填 | `strong` / `moderate` / `weak` / `limit` |
| `figure` | object | 否 | `{"path": "figs/fig_p03_1.png", "caption": "图 1：…（原文第 3 页）"}` |
| `derived_numbers` | object[] | 否 | `[{"value": "17", "formula": "78 - 61", "note": "百分点差为本文计算"}]` |
| `uncertain` | bool | 否 | 该页含汇报者推断或原文未直接支持的判断 |
| `uncertainty_note` | string | `uncertain` 为真时必填 | 不确定在哪、为什么 |
| `layout` | string \| int | 否 | 强制指定模板版式（名称或 index）。默认按 `role` 自动匹配 |
| `font_size` | number | 否 | 强制正文字号；默认按文字量自动选择 |
| `backup` | bool | 否 | `true` 表示备用页，不占时长 |
| `source_line` | string | 否 | 覆盖自动生成的页脚来源文字 |

## evidence[]

| 字段 | 类型 | 说明 |
|-|-|-|
| `kind` | string | `figure` / `table` / `section` / `data` / `quote` |
| `ref` | string | 引用名，如 `Figure 3`、`Table 2`、`3.2 Ablation` |
| `page` | int | 原文**物理页码**（1 起），必须真实存在 |
| `section` | string | 章节名（可替代 `ref`） |
| `quote` | string | 原文逐字片段（≤ 200 字符）。校验脚本会做归一化匹配 |

## qa[]

| 字段 | 类型 | 说明 |
|-|-|-|
| `question` | string | 预判的问题（用听众的口吻写） |
| `answer` | string[] | 回答要点，2–3 条 |
| `slide_ref` | int | 回答时可翻到的页码（必须存在） |
| `source` | string | 原文位置，如 `paper.pdf p.7 §4.1` |

## decisions[] / kept_out_of_scope

- `decisions`: `[{"dropped": "被舍弃的内容", "reason": "为什么舍弃（时长/听众/与主线无关）"}]`
- `kept_out_of_scope`: 明确不覆盖的范围（字符串数组），避免被追问时越界承诺。

## 写计划的顺序

1. 先写 `deck`（目标、听众、时长、页数）。
2. 再写 3–4 页就落盘，跑一次 `build_deck.py` 确认能出文件。
3. 补完主讲页，再补备用页与问答。
4. 跑 `verify_deck.py`，按报错回改，不要改脚本。
