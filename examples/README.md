# 最小调用示例（示意产物）

> 本文件中的所有内容都是**示意产物**，用于说明接口与流程，**不是任何正式案例的答案**，也不包含真实科研结论。示例论文是 `make_demo_case.py` 生成的合成文本。

## 1. 准备一份最小输入

```bash
python3 examples/make_demo_case.py --out /tmp/demo_case
# 得到 /tmp/demo_case/paper.pdf（合成论文，6 页，含 1 张图）
# 再放一个模板：cp <任意模板.pptx> /tmp/demo_case/template.pptx
```

`/input/case.json` 的形状（示意）：

```json
{"id": "demo-case-001", "title": "示例汇报",
 "constraints": {"audience": "组会", "minutes": 10, "slide_count": 8, "template": "template.pptx"}}
```

## 2. 四条命令跑完

```bash
python3 scripts/inspect_inputs.py --input /tmp/demo_case --work /tmp/work

python3 scripts/build_deck.py --plan examples/deckplan.example.json \
    --out /tmp/out/slides.pptx --template /tmp/demo_case/template.pptx \
    --report /tmp/out/build_report.json

python3 scripts/verify_deck.py --plan examples/deckplan.example.json --work /tmp/work \
    --out /tmp/out/verification.json --deck /tmp/out/slides.pptx

python3 scripts/make_result.py --plan examples/deckplan.example.json \
    --out-dir /tmp/out --case /tmp/demo_case/case.json \
    --deck slides.pptx --verification verification.json
```

## 3. 示意输出

```
/tmp/out/
  slides.pptx          # 8 页主讲 + 2 页备用，含讲者备注与页脚来源
  notes.md             # 逐页讲稿与计时（合计约 8.8 分钟 / 目标 10 分钟）
  evidence_map.json    # 每页主张 -> 原文页码/章节/引文
  qa_bank.md           # 4 条预判追问及可引用页面
  change_log.md        # 保留/降级/舍弃的内容及理由
  verification.json    # 7 项校验全部通过
  build_report.json    # 版式选择与构建偏差
  result.json          # 含 case_id、status、sources、uncertainty、limits
```

## 4. 常见返回

- `verification.json` 的 `issues` 非空 → 按提示回改 `deckplan.json`（数字缺证据、引文找不到、时长超范围等）。
- `render_report.json` 的 `limits` 含 "no libreoffice" → 环境没有渲染器，`result.json` 会记为 `partial` 并说明预览未生成。
