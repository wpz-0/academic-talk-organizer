# 变更记录

## 1.0.0 (2026-12-10)

首个版本。

- 新增 `deckplan.json` 作为唯一事实源：页级主张、证据指针、讲稿、时间预算、问答与取舍记录集中在一处。
- 新增 `scripts/inspect_inputs.py`：输入盘点、PDF 分页取文（PyMuPDF → pdfminer → CLI 三级回退）、图表抽取、模板版式与主题字体解析。
- 新增 `scripts/build_deck.py`：按角色匹配模板版式，保留母版与主题；图片页采用"图 + 图注 + 要点条"分区避免重叠；标题按长度自动缩放；支持 `keep_slides` 在起始 deck 上修改；python-pptx 缺失时回退到内置最小 OOXML 写入器（主题与备注母版内联在脚本中，不依赖额外资源文件）。
- 新增 `scripts/verify_deck.py`：页数、时长、单页主张、证据定位与逐字引文、数字回溯（含派生数字算式校验）、讲稿重复度、叙事骨架、问答引用、模板与渲染共九项校验，退出码区分通过与失败。
- 新增 `scripts/render_preview.py`：LibreOffice → PowerPoint COM → 明确记录不可用，输出 PDF 与逐页 PNG，并记录使用字体与缺失字体。
- 新增 `scripts/make_result.py`：由 deckplan 生成讲稿、证据映射、问答手册、取舍记录与 `result.json`（按案例声明的 `output_contract` 填充，无法生成的字段显式列为 `unmapped_fields`）。
- 新增 `references/`：方法、字段规范、问答手册、模板规范、异常处理五份文档。
- 新增 `examples/`：示意输入、完整示意计划、合成示例论文生成器与最小调用说明。
