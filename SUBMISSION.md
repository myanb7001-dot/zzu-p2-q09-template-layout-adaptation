# 第 9 题提交说明：学术 PPT 模板与格式适配

## 好任务

科研汇报适配的真实难点不是把论文段落放进任意 PPT，而是在指定模板的母版、版式和占位符继承关系不变的前提下，得到页数准确、内容可编辑、证据可定位、图片不变形且能真实渲染复核的整册产物。本作品针对独立模板与起始 deck 并存、同版式机械复制、旧样例正文残留、长文本硬塞和渲染失败被掩盖等可复现问题。

## 好作品

入口为 `src/reproduce.py`，读取实际 `/input/case.json`、`task.md` 与材料，结果写入 `/app/output`；也可用 `PG_INPUT_DIR/PG_OUTPUT_DIR/PG_WORK_DIR` 运行本地示例。

- 同时提供独立 template 与 starting deck 时，以真实 template 为 OOXML 基包，starting deck 只作为带来源定位的内容输入，并记录该选择。
- 根据真实 slideLayout 的 `type`、名称和 placeholder 结构选择封面、正文、图文与结束页；每页从 layout 实例化占位符，不复制最后一张样例页。旧 slide-local 文本、图片和图表形状被清除。
- 没有合适 title/body placeholder 时生成可编辑的非占位符文本框，并在逐页记录中报告。masters/layouts/theme/原 media 逐字节保护并比较哈希。
- 保持要求页数与真实 notesSlide；证据映射保存完整原文，图片按真实容器等比 contain。长文本先按版面容量缩短展示，完整原文仍在证据中，不用低于 16 pt 的字号硬塞。
- 输出 PPTX、`evidence_map.json`、逐页 layout 选择理由与偏差记录、大纲、渲染报告和动态 `output_contract` 字段齐全的 `result.json`。只有真实 LibreOffice/PowerPoint PDF 和逐页 PNG 才算预览；失败时诚实标为 `partial`。

## 好效果

2026-12-14 的真实合成回归 `python scripts/selftest.py` 已通过，覆盖并验证：

- 独立模板与起始 deck 同时存在时选择模板基包，起始 deck 内容以 `slide:` 定位进入证据；
- 6 页输出、6 份 linked notes，封面/正文/图文/结束页实际选中 4 个不同 layout part，并逐页记录选择理由；
- 12 个受保护 master/layout/theme/原媒体部件哈希不变，模板与起始 deck 输入文件也不变；
- 旧模板正文和 layout 提示文本均不出现在输出页，图 1 绑定真实输入图片且宽高比保持；
- 长合成结果在版面内缩短展示且未触发溢出或低于 16 pt，完整原文仍逐字保存在证据中；
- 零页/空 layout 能从真实 layout 新页并报告可编辑文本框降级，动态新增契约字段未丢失；未适配的 2000 字密文本仍能触发溢出审计。

本轮合成回归禁用 PowerPoint COM，未产生真实 PDF/PNG，检查结果为 `preview_count=0`、`status=partial`，未把 XML 检查冒充视觉通过。未运行组织方冻结案例，不声称官方分数或相对基础 Agent 的实测提升。
