---
name: academic-ppt-template
description: 将论文或科研材料适配到指定PPTX模板或起始稿，保留真实母版、版式、占位符、主题与页脚关系，交付可编辑整稿、页级证据、演讲备注、结构审计及PDF/PNG渲染件。用于“论文+模板→PPT”“按现有母版改稿”“统一整册模板与格式”“重排/复制页面但不破坏版式”等任务。纯学术写作、没有PPTX输入的通用海报或不要求模板继承的绘图任务不使用。
---

# 学术PPT模板与格式适配

## 1. 先确认任务与事实来源

1. 读取实际 `/input/case.json`、`/input/task.md`、源论文/材料、指定模板和起始稿。识别 `case_id`、原始 `output_contract`、受众、时长、页数上限或固定页数、必须保留的页面及允许修改范围。实际文件优先于领域标签。
2. 本Skill负责内容到模板的适配，不代替论文精读或科学判断。从原论文提取研究问题、方法、关键结果、限制与结论；数字、单位、图号、结论强度必须回到原文复核。
3. 确认实际 `.pptx` 至少含一张可克隆页面。签名稿、宏稿、`.ppsx`、`.potx`、自定义放映、章节引用、评论或加密文件不能静默按普通PPTX处理；使用任务许可的真实转换工具，或明确记录不支持并保留输入。
4. 不全局安装依赖。Python代码只使用标准库；`pdf_asset.py` 和PDF页数检查需要实际Poppler，PowerPoint、LibreOffice或其他渲染器按实际环境探测，不得假定存在。

## 2. 先保存可用的阶段产物

900秒预算采用阶段检查点：180秒内完成输入、PDF定向抽取与模板inspect；360秒内完成首个可编辑候选；540秒内完成结构审计和首次真实渲染；720秒内完成逐页证据与视觉复核；剩余时间处理严格 `result.json`、最终提升和复验。长论文优先读摘要、方法、结果/图注、限制和结论的相关页，不做无目标的逐字精读。落后时减少非必要页面装饰，不跳过证据或渲染验收。

在 `/app/work/candidate-<task>/` 中生成新版本，不覆盖输入或上一版可用稿。首个成功技术版本应立即作为**临时部分交付**复制到 `/app/output`，随后继续完善；最终状态必须反映实际完成范围。

完整案例应保留以下文件；缺失或未通过的项目必须在结果中如实标为部分交付：

- `deck.pptx`：可编辑整稿；
- `page_plan.json`：页序、源页、内容处置、占位符、备注和页级证据；
- `inspection.json` 与 `audit.json`：模板结构和整包技术检查；
- `evidence-map.json`：每页主张到论文页码、图、表、章节或数据的映射，并声明是否完成回源核验；
- `rendered.pdf` 与 `previews/slide-*.png`：实际导出与连续编号的逐页预览；
- `render-audit.json`：实际渲染器、输入/PDF哈希、溢出和越界检查；
- `visual-review.json`：最终PPT/PDF哈希及每页PNG的实际目检记录；
- `delivery-audit.json`：合同、证据、页数和哈希的统一技术复核；
- `result.json`：严格按原始 `output_contract` 投影，含 `case_id`、真实状态、来源、不确定性及修改记录。

## 3. 按“证据主线→页面计划→模板适配”执行

### A. 建立页级主线

先写页面角色与主张，再排版。封面、问题、方法、关键证据、限制和结论按案例要求取舍；不要把论文段落按顺序切块。每页应有可讲述的单一主张，并保留至少一项证据定位。议程或过渡页也应链接到任务要求或主线来源，不得伪造证据。

图件优先使用论文原图或清晰裁剪，保留图号、坐标轴、图例、单位和必要条件。不得把示意图当实验数据，不得凭印象改数或重绘；无法提取时记录缺口，不生成替代数据。

Poppler实际可用时，用随附工具生成文本和指定页PNG；输出旁的 `.provenance.json` 记录源PDF哈希、页码、DPI、裁剪和实际命令：

```bash
python "$SKILL_DIR/scripts/pdf_asset.py" text --pdf /actual/input/paper.pdf --output /app/work/candidate-task/paper.txt
python "$SKILL_DIR/scripts/pdf_asset.py" render --pdf /actual/input/paper.pdf --page 6 --dpi 200 --output /app/work/candidate-task/page-6.png
# 仅在已确认输出像素坐标时添加：--crop X Y WIDTH HEIGHT
```

插入前仍须对照原页确认图号、图例、坐标轴、单位和裁剪完整性。工具不存在、页码越界或输出为空时，脚本返回失败；不得改用无来源的替代图。

### B. 检查真实模板

将本Skill目录记为 `SKILL_DIR`，从该目录解析脚本，而不是依赖当前工作目录：

```bash
python "$SKILL_DIR/scripts/pptx_adapt.py" inspect \
  --deck /actual/input/template.pptx \
  --output /app/work/candidate-task/inspection.json
```

检查 `slides[].layout.part`、`master_part`、占位符 `type/idx/name/id`、形状 `geometry` 及其slide/layout/master来源、容器宽高比、显式字号、autofit、备注页和页面尺寸。先查看 `unsupported_features`，不要等apply才处理自定义放映、章节或评论。根据内容长度和图件宽高比选择 `source_slide`；同一源页可以复制多次。标题页、正文页、双栏页和图片页应各用匹配的源页，不用任意文本框伪装模板继承。几何与显式字号是选择依据，不替代真实渲染。

### C. 编写并应用页计划

字段和选择器详见 [references/page-plan.md](references/page-plan.md)，最小示意输入见 [examples/minimal/plan.json](examples/minimal/plan.json)。最终计划的根节点设置 `"review_cloned_content": true`：每页继承的正文、图片、图表/组合和旧备注必须分别通过 `text/images` 替换、`clear_text` 清空、`remove` 删除，或在 `preserve` 中给出具体保留理由。旧备注的显式保留键为 `notes`；空白装饰不要求逐项登记。未分类残留会产生 `UNREVIEWED_CLONED_CONTENT`，候选不会替换上一版。

```bash
python "$SKILL_DIR/scripts/pptx_adapt.py" apply \
  --plan /app/work/candidate-task/page_plan.json \
  --output /app/work/candidate-task/deck.pptx \
  --audit /app/work/candidate-task/audit.json
```

- `slides` 的顺序就是输出页序，数量必须满足案例要求。
- 文本默认继承主题字体、颜色和字号。用段落数组表达层级；不要嵌入换行代替段落，不要为塞入长文而缩小到难以阅读。
- 选择器优先使用检查得到的 `idx:N`；`title`匹配普通/居中标题，`body`在双栏页通常有歧义。
- 图片默认 `contain`；只有允许居中裁切时用 `cover`。不支持拉伸。
- 每页备注补充过渡、强调点和回答问题时所需的来源，不简单复读页面文字。
- 输出必须与 `base_deck` 不同。失败时保留上一版，阅读结构化错误码后修复计划；不要反复覆盖或绕过审计。

需要复查已有文件时：

```bash
python "$SKILL_DIR/scripts/pptx_adapt.py" audit \
  --deck /app/work/candidate-task/deck.pptx \
  --plan /app/work/candidate-task/page_plan.json \
  --output /app/work/candidate-task/audit.json
```

## 4. 真实渲染与逐页验收

技术审计只证明OOXML结构、指定文本/备注/图片关系和证据字段满足计划；`scientific_content_checked=false`、`visual_render_checked=false` 是刻意保留的边界。apply同时清理未使用的slide图片关系和孤立媒体，audit拒绝这两类残留，防止被替换旧图继续隐藏在包内。

1. 使用当前环境真实可用的PowerPoint、LibreOffice或任务指定渲染器导出PDF，再逐页转PNG。Windows且COM实际可用时，可调用随附的 `scripts/render_powerpoint.txt`；它记录版本、输入/PDF哈希、文本边界和实际字体名，但不代替目检：

   ```powershell
   Copy-Item "$SKILL_DIR/scripts/render_powerpoint.txt" "/app/work/candidate-task/render_powerpoint.ps1"
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "/app/work/candidate-task/render_powerpoint.ps1" -InputPath /actual/deck.pptx -PdfPath /actual/rendered.pdf -AuditPath /actual/render-audit.json -ExpectedSlides 5
   ```

   Linux且 `soffice` 实际存在时，用 `soffice --headless --convert-to pdf --outdir <candidate> <deck.pptx>` 导出；PDF转PNG可用实际存在的 `pdftoppm -png -r 120 rendered.pdf previews/slide`。记录实际软件、版本、命令、字体替换和失败日志；没有渲染器时交付临时部分件并明确 `visual_render_checked=false`。
2. 查看**每一页**PNG，而非只检查首页或抽样。检查标题换行、文本溢出/裁切、最小可读字号、图片变形、图例与坐标轴、字体缺字、页脚页码、元素越界和整册一致性。`visual-review.json` 记录 `case_id`、最终PPT/PDF哈希、`visual_render_checked/all_pages_reviewed`、总页数，以及每页的 `page/file/sha256/read_image_completed/status/observations`。
3. 对照原文逐页核验主张、数字、单位、图号和结论范围；技术检查通过不能替代这一步。`evidence-map.json` 的 `slides` 按 `slide_id` 覆盖整册，每项 `claims` 写明来源定位和原文摘录/支撑关系；只有实际完成后才声明 `scientific_content_checked=true`。
4. 若需修改，更新 `page_plan.json` 并生成新的候选版本，重新执行apply、audit和全部渲染检查。不要在审计后直接改写PPTX而不复验。
5. 全部验收后，将完整候选非破坏性地提升为 `/app/output` 的最终交付；任何未完成项在 `result.json` 中明确标为partial及限制。

## 5. 最终交付门禁

最终文件提升后运行统一检查，不使用记忆中的页数或旧哈希代替回读：

```bash
python "$SKILL_DIR/scripts/verify_delivery.py" \
  --case /input/case.json \
  --plan /app/output/page_plan.json \
  --result /app/output/result.json \
  --audit /app/output/audit.json \
  --render-audit /app/output/render-audit.json \
  --source-root /input \
  --output /app/output/delivery-audit.json
```

检查器读取原始 `output_contract`，核对合同键/类型/允许值、逐页证据、PPT/PDF/PNG页数、PNG连续编号、结构审计和渲染记录的新鲜度、最终PPT/PDF哈希及逐页目检记录。`pass` 仅表示技术一致性；科学真实性和视觉质量仍是Agent明确声明的独立验收项，脚本不会替它们作出判断。任何失败都应修复并重跑；无法修复则保持 `partial` 和具体限制，不得删除检查来取得通过。

## 6. 异常处理

- **占位符缺失**：优先选择具有正确占位符的源页。仅当对应layout确有该占位符且计划明确设置 `create_from_layout=true` 时补回；否则返回错误，不创建无继承关系的替代品。
- **备注母版缺失**：不生成简化伪备注页。可使用环境中真实Office工具建立备注后重新审计；无法完成时保留可编辑稿并记录备注缺口。
- **字体缺失**：保留主题字体声明，检查实际替换和换行；不得把字体名称写入文件当作字体已安装的证据。
- **图片缺失或位图无法取数**：引用可核验原图/原页裁剪并标明限制，不编造数值。
- **页数超限**：优先压缩重复细节、合并同角色页面，不靠缩字或溢出解决。
- **渲染失败**：保留最后可用PPTX和结构审计，记录实际错误；不得宣称已打开、无溢出或视觉通过。
