---
name: zzu-p2-q09
description: "ZZU P2 question 9: 学术 PPT 模板与格式适配。独立模板优先，按真实 slideLayout 的 type/name/placeholder 选择并实例化封面、正文、图文和结束页，保护 masters/layouts/theme/media，清除旧样例并验证页数、证据、notes、图片比例、容量和真实 PDF/PNG。"
---

# 学术 PPT 模板与格式适配（第 9 题）

## 用途与完成标准

把真实论文材料或起始 deck 内容写入指定模板，而不是只检查模板后丢弃。完成标准包括：输出以实际输入 PPTX 为基底；每页具有真实且适配页面角色的 layout 关系；原 masters/layouts/theme/media 未缺失或被改写；页数满足 brief；无旧样例正文；文本、图号与来源一致；可编辑并附真实渲染或诚实失败记录。

## 调用与输入输出

```bash
python src/reproduce.py
python scripts/selftest.py
```

读取 `/input/case.json`、`/input/task.md` 和材料，工作目录 `/app/work`，输出 `/app/output`。可用 `PG_INPUT_DIR/PG_OUTPUT_DIR/PG_WORK_DIR` 覆盖；受限/并行会话可设 `PG_DISABLE_POWERPOINT=1` 禁止 COM 并诚实降级。`result.json` 动态补齐原始 `output_contract` 所有字段，不预填固定案例内容。

## 核心流程

1. **模板优先与内容来源**：从显式 case 路径、文件名和任务语义区分 template 与 starting deck。Q9 同时收到两者时，始终以独立真实 template 为 OOXML 基包；starting deck 只作内容来源，原文定位使用 `slide:N;char:M`，并在 changes、evidence 和自检中记录。只有 starting deck 时才编辑它；不得再用 `starting or template` 丢弃模板。
2. **真实版式选择**：枚举实际 slideLayout，读取 `type`、`cSld name/matchingName` 及 placeholder 的 type/idx/name/geometry；必要时沿 layout→master 关系解析继承几何。封面优先 title/cover/ctrTitle，正文优先 title+body/obj，图文优先 pic/picture 类型或名称，结束页优先 closing/thank/结束/致谢。逐页保存 layout part、类型、名称、占位符、得分与选择理由；无语义匹配时明确记录确定性降级。
3. **从 layout 实例化整册**：每页从所选真实 layout 的 placeholder 实例化新 shape tree，而非复制最后页。已有页也重建 slide-local 内容以清除所有旧标题、正文、图片和图表，新增页走同一机制。仅复制内容占位符，不修改静态 layout/master；页数不足或零页模板均按 presentation/rels 新建，超出则删除尾页关系。
4. **缺槽位降级**：没有合适 title/body placeholder 时，生成可编辑的非占位符文本框；缺几何值时使用明确的 slide-local 默认几何，均在逐页 `placeholder_fallbacks` 中报告，不静默冒充占位符继承。
5. **继承保护**：仅改 presentation/slides/notes、必要新媒体和 content types；对输入 masters/layouts/theme/原媒体逐项做 SHA/字节比较，记录 missing/changed，失败即中止，不用新建默认 deck 冒充模板适配。
6. **正文与真实备注分离**：正文放可核验主张及 source label；真实 notesSlide 放讲述任务、过渡与复核定位，验证 linked notes 数等于页数。`evidence_map.json` 保留完整 quote、来源、字符/页码或起始 deck 页序定位及哈希。
7. **图表适配**：只绑定真实输入图或可渲染 PDF 来源页；后者明确不是 figure crop。优先使用真实 picture placeholder 的容器，否则使用报告的右侧容器；图片等比 contain，设置 `noChangeAspect=1`，记录源/输出宽高比，新增 media 不覆盖原媒体。
8. **容量主动修复**：固定页数下按主线分页，每页承载可定位主张；写入前根据所选 placeholder 的实际宽高估算行数，合并被硬换行切碎的同一段并缩短展示。标题或正文被缩短时记录 `display_shortened` 与实际 display 文本，完整原文仍在证据，不靠字号硬塞。所有新写正文为 18 pt、标题为 24 pt，审计明确标记任何 `<16 pt`；仍存在的 outside/overflow 风险不隐瞒。
9. **真实渲染**：LibreOffice 或 Windows PowerPoint 只读导出 PDF，再由 PyMuPDF/Poppler 生成逐页 PNG，检查文件签名和页数。失败不伪造预览，状态为 `partial`，XML/容量检查不能代替视觉通过。
10. **最终降级**：只有没有可用输入 PPTX 时才生成最小 OOXML，明确 `minimal_ooxml_fallback` 和“无输入继承可验证”。

## 输出

- `template_layout_adaptation.pptx`；
- `layout_checks.json`：模板角色、受保护部件、页数、逐页 layout part/选择理由、placeholder 降级、显示缩短、溢出、字号、图片比例、图号与渲染检查；
- `evidence_map.json`、实际显示内容大纲、`render_report.json`；
- 渲染成功时 PDF/PNG；
- 含 `case_id/status/sources/uncertainty/changes/self_check` 和动态契约字段的 `result.json`。

## 依赖、边界与限制

核心标准库，可选已有 Pillow/PyMuPDF/LibreOffice/PowerPoint/Poppler；不联网、不安装。为彻底清除旧样例，输出重建 slide-local shape tree；原页特有动画、切换、SmartArt、嵌入对象和局部装饰不承诺保留，复杂模板仍须目标 Office 实测。主题/母版/layout/原媒体保持字节不变，新证据图片是新增媒体。容量估算和结构校验不保证视觉无溢出，字体替换、对比度、裁切须看真实 PDF/PNG。遵守 900 秒、50 个 UTF-8 文本文件、总 2MB、无软链接限制。

合成回归覆盖双文件模板优先、多 layout 选择、旧文本清除、长文本修复、零页与 placeholder 降级、模板继承、媒体保留和渲染诚实降级，详见 `SELF_CHECK.md` 与根目录 `SUBMISSION.md`。
