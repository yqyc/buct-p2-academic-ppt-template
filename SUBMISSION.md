# 学术PPT模板与格式适配 Skill

## 好任务

本题解决“内容已读懂，但套进指定模板后仍不可交付”的实际问题：母版和版式没有真实继承、双栏占位符写错、旧模板正文/组合/备注残留、被替换旧图仍藏在包内、图片被拉伸、复制页面共享备注，以及结构有效但真实渲染或最终文件之间不一致。作品把论文主线与科学判断留给Agent回源核验，把可确定检查的PPTX操作、PDF资产溯源和整册交付验收固化为可复用工具。

## 好作品

输入为论文/科研材料、实际PPTX模板或起始稿及案例页数要求；输出为可编辑PPTX、页计划、页级证据映射、独立备注、结构审计、实际PDF/PNG渲染件、逐页目检记录和统一交付审计。

核心流程为：

1. `inspect` 读取真实slide→layout→master关系、占位符、形状几何及继承来源、容器宽高比、显式字号、autofit、备注和不支持特性；
2. `pdf_asset.py` 调用实际Poppler提取UTF-8文本、指定页PNG或像素裁剪，记录源PDF哈希、页码、DPI、裁剪、命令和输出哈希；
3. Agent依据原文建立页级主张与证据，编写 `page_plan.json`，最终启用 `review_cloned_content=true`；
4. `apply` 按页序克隆源页，支持重排、重复源页、单/双栏、中文、独立备注及PNG/JPEG的contain/cover适配；继承文本、图片、图表/组合和旧备注必须替换、清空、删除或写明保留理由，并清理未使用图片关系和孤立媒体；
5. `audit` 检查ZIP/XML、关系闭包、Content Types、layout/master、文本/备注、图片关系、严格继承内容、孤立slide/notes/media和未使用图片关系；
6. 使用实际可用的PowerPoint或LibreOffice逐页渲染，分别记录科学回源和逐页目检；可选 `render_powerpoint.txt` 在运行时复制为 `.ps1`；
7. `verify_delivery.py` 读取原始 `output_contract`，联动核对结果字段、逐页证据、PPT/PDF/PNG页数、PNG连续编号、最终哈希和逐页目检记录。其 `pass` 仅表示技术一致性，不自动判定科学真实性或视觉质量。

```bash
python scripts/pptx_adapt.py inspect --deck template.pptx --output inspection.json
python scripts/pdf_asset.py render --pdf paper.pdf --page 6 --dpi 200 --output page-6.png
python scripts/pptx_adapt.py apply --plan page_plan.json --output deck.pptx --audit audit.json
python scripts/verify_delivery.py --case case.json --plan page_plan.json --result result.json --audit audit.json --render-audit render-audit.json --source-root . --output delivery-audit.json
```

PPTX计算和交付脚本只使用Python标准库；PDF资产工具和PDF页数检查需要实际Poppler，真实渲染验收需要实际Office渲染器。不可用时必须明确报告缺口，不伪造通过。最小示意输入为 `examples/minimal/plan.json`，其中 `template.pptx` 与 `paper.pdf` 代表用户实际输入，不包含预制答案或正式案例输出。

## 好效果

### 已完成的官方结果

V2正式Attempt **174330** 最终成绩为 **73/100**，`scoreIsFinal=true`，Harbor完整评分且 `harbor_errors=0`。平台未提供案例级得分、评分项扣分明细或基础Agent配对差值，因此不能把V3的本地改进直接解释为官方提分。此前174261只因 `.ps1` 资源类型在预检被退回，未进入沙箱且平台明确不扣次数。

### V3本地验证

- **57项自动回归通过**：39项PPTX/OOXML测试、13项最终交付测试、5项PDF资产测试。覆盖旧正文、旧图、旧备注和组合的严格处置，几何继承，孤立媒体与未使用图片关系篡改负例，合同字段/枚举、缺页、陈旧哈希、未完成目检、PDF裁剪及失败时不覆盖上一版。
- 一次隔离的新Agent合成冷试在 **832.617秒** 完成4页：输入含旧组合和旧图片的脏模板及三页带图PDF，Agent完成严格内容处置、Figure 1裁剪、独立备注、真实PowerPoint渲染和统一交付门禁。该时间低于900秒，但仅代表此合成案例。
- 主线独立复核额外发现：旧图虽不可见，字节仍作为孤立媒体留在初次冷试PPTX中。随后补充媒体清理和审计，由主线用同一页计划重新apply和PowerPoint渲染；最终包不再含旧图字节，4张最终PNG与主线已逐页查看的PNG逐字节一致，结构和交付审计均通过。**832.617秒不是最终媒体修复版的一次重新冷试时长**，最终修复由主线复验。
- 上述结果证明V3技术链和一次复杂合成任务可执行，不证明相对V2或基础Agent的官方质量增益；V3尚未进行正式固定案例评测。

## 适用范围与限制

仅处理标准PPTX；签名稿、宏/幻灯片/模板包、自定义放映、章节引用、评论和加密文件需明确转换或报告。严格模式能检查顶层形状及组合内遗留内容，可删除或保留整个组合，但不提供组合内部通用编辑。图片支持PNG/JPEG及contain/cover，不支持拉伸。`verify_delivery.py` 要求Agent如实提供科学回源与逐页目检记录，不会替代这些判断。字体可用性、数字单位、图号对应、图件裁剪完整性和实际视觉效果仍须结合原材料及渲染件复核。
