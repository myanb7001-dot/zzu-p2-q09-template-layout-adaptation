# 第 9 题自检说明

- 官方 ID：`ppt-710fbc72`；入口 `src/reproduce.py` → `scripts/run.py`。
- 核心：独立模板优先、真实 layout 语义选择与占位符实例化、旧样例清除、masters/layouts/theme/media 字节保护、页数/notes/证据/图片比例/容量/渲染核验。

## 可执行自检

```bash
python -m compileall -q scripts
python scripts/selftest.py
python ../tools/preflight.py .
python ../tools/isolated_test.py q09_template_layout_adaptation
python ../tools/check_decoupling.py .
```

公共 tools 不修改。Windows 沙箱可设置预建的 `PG_SELFTEST_ROOT`；测试临时目录结束后自动删除，测试产物不进入 Skill 资源。需要明确禁用 COM 时设置 `PG_DISABLE_POWERPOINT=1`。

## 已执行的合成回归

2026-12-14 执行 `PG_DISABLE_POWERPOINT=1 python scripts/selftest.py`，通过。测试运行时创建独立 2 页旧样例模板、4 个挂到同一 master 的真实 layout、4 页起始 deck、受保护原媒体、图 1 和超长合成结果，请求 6 页：

1. **双文件优先级**：`base_deck` 是 template，`base_mode=template_adaptation_with_starting_content`；starting deck 不作为基包，只作为内容来源，证据含 `slide:N;char:M`。
2. **版式选择与实例化**：封面选择 `slideLayout1.xml`，正文选择 `slideLayout2.xml`，图文结果页选择 `slideLayout3.xml`，结束页选择 `slideLayout4.xml`；6 页均有 layout part、type/name/placeholder、选择理由和实例化记录，没有复制最后页。
3. **旧文本清除**：输出 presentation 顺序页不含 `TEMPLATE_OLD...` 或 `OLD_LAYOUT_PROMPT...`；旧 slide-local 形状被清除。
4. **继承与页数**：实际/请求/填充页数均为 6，linked notes 为 6；模板和起始 deck 输入哈希不变，12 个受保护 master/layout/theme/原媒体部件输出哈希逐项一致，内部关系可解析。
5. **图片与证据**：图 1 有真实 visual binding，无 unsupported 编号；结果页图片 `noChangeAspect=1`，源/输出宽高比差小于测试阈值。
6. **主动容量修复**：长结果页 `display_shortened=true`，无 overflow/outside/`<16pt` 页；证据 quote 与完整长原文逐字相等。另用未适配的 2000 字合成 deck 确认 overflow 审计仍会报警，而不是被关闭。
7. **零页与缺 placeholder**：零页 blank layout 生成 2 页并通过结构验证；两页都明确报告可编辑非占位符文本框降级。
8. **动态契约与渲染**：合成 case 新增的 `dynamic_flag` 字段保留；本轮无真实 PDF/PNG，`preview_count=0`、`status=partial`，没有把 XML 检查冒充视觉通过。

测试终端摘要为：`Q09 SYNTH PASS`，包含 6 slides、6 notes、12 protected parts、4 个 layout、template precedence、旧样例清除、长文本证据保留及 dynamic contract 的通过标记。这是本地合成回归，不是官方成绩或基础 Agent 对照。

同轮还实际执行并通过：`python -m compileall -q scripts`；`preflight: PASS (1/1)`；`check_decoupling: PASS (0 hits)`；`isolated_test: 1/1 passed` 且 `fields_ok=True`。最终目录为 16 个文本文件，总计约 0.14 MiB，最大单文件约 50KB，低于 50 文件、单文件 500KB、总计 2MB 的限制；编译产生的 `__pycache__` 已删除。

## 复核清单

1. 检查 `base_mode/base_deck/deck_roles/content_source_decks`：双文件时必须是模板基包、起始 deck 内容源。
2. 检查 `protected_part_preservation`；任何 missing/changed 都不能宣称模板继承通过，输入文件自身哈希也应不变。
3. 检查实际/请求/填充页数、linked notes、rels 目标，以及 `layout_selection` 每页的 layout part 与选择理由；图文页应优先真实 pic placeholder。
4. 检查 `old_slide_local_shapes_cleared` 和实际 `slide_texts`，确认旧样例正文、提示文字、旧图片/图表未进入输出页。
5. 对照 `evidence_map.json` 复核文字、数值、图号、单位；starting deck 内容应有 `slide:` 定位，PDF 有页码；未引用某张源图不是错误，unsupported 页内引用才是错误。
6. 检查 visual binding 是独立图匹配还是整页 PDF 证据；后者不能冒充精确 figure crop。核对 `media` 源/输出宽高比与 `noChangeAspect`。
7. 检查 `display_shortened/display_fit`、overflow/outside 和 `below_16pt_slides`；缩短页的完整 quote 必须仍在证据。容量估算不等于视觉通过。
8. 检查真实 PDF/PNG 的签名、页数和逐页字体、对比度、图片比例、裁切、页脚；没有真实渲染时必须是 `partial`。
9. 核对动态 output_contract、状态、不确定性、changes 和 placeholder 降级记录。

## 缺失项

组织方冻结模板/起始 deck、真实材料、页数/听众/时长、目标 Office 版本、动态 output_contract、白板与成绩未提供。本轮没有官方固定案例或基础 Agent 对照结果。

## 假设与限制

无可用输入 PPTX 才最小 OOXML 降级，且不宣称输入继承。为清除旧样例，已有页和新增页都重建 slide-local shape tree；原页动画、切换、SmartArt、嵌入对象及局部装饰不承诺保留，静态 master/layout/theme/原媒体不变。复杂模板、字体替换与目标 Office 兼容性必须实测；容量估算不保证视觉无溢出。本测试不代表官方评分。
