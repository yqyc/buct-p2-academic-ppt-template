# 学术PPT模板与格式适配 Skill

## 好任务

本题解决“内容已读懂，但套进指定模板后仍然不可交付”的实际问题：母版和版式没有真实继承、双栏占位符写错、图片被拉伸、复制页面共享备注、整册只检查首页，以及结构有效但PowerPoint无法打开。作品把论文主线与科学判断留给Agent回源核验，把可确定检查的PPTX操作和整包审计固化为可复用工具。

## 好作品

输入为论文/科研材料、实际PPTX模板或起始稿及案例页数要求；输出为可编辑PPTX、页计划、页级证据映射、独立备注、结构审计和实际PDF/PNG渲染件。

核心流程为：

1. `inspect` 读取真实slide→layout→master关系、占位符和备注结构；
2. Agent依据原文建立页级主张与证据，编写 `page_plan.json`；
3. `apply` 按页序克隆源页，支持重排、重复源页、单/双栏占位符、中文文本、独立备注及PNG/JPEG的contain/cover适配；
4. `audit` 检查ZIP/XML、关系闭包、Content Types、layout/master、文本/备注回读、图片关系和孤立部件；
5. 使用实际可用渲染器逐页复核，科学内容与视觉质量不由结构脚本代替判断。随附可选 `render_powerpoint.txt`（运行时复制为 `.ps1`）记录PowerPoint版本、输入/PDF哈希、文本边界和字体名；Linux使用实际可用的LibreOffice与Poppler。

运行脚本只需要Python标准库。PowerPoint或LibreOffice不是脚本依赖，但真实渲染验收需要至少一个实际渲染器；不可用时必须交付带限制的partial。最小示意输入为 `examples/minimal/plan.json`，其中 `template.pptx` 与 `paper.pdf` 代表用户实际输入，不包含预制答案或正式案例输出。

```bash
python scripts/pptx_adapt.py inspect --deck template.pptx --output inspection.json
python scripts/pptx_adapt.py apply --plan page_plan.json --output deck.pptx --audit audit.json
python scripts/pptx_adapt.py audit --deck deck.pptx --plan page_plan.json --output audit-recheck.json
```

## 好效果

当前证据来自**本地合成最小测试，不是官方固定案例或官方分数**：

- 使用真实PowerPoint建立标题、正文、双栏和图片四类页面，完成五页重排、复制、中文、独立备注和两种图片适配；
- 五页均通过PowerPoint真实打开、PDF导出和逐页PNG目检，自动边界检查为0文本溢出、0页面越界；
- 同一输入与计划的两次PPTX输出字节一致，原模板未改变；
- 28项自动回归通过，覆盖源备注保留、notesMaster回退、缺失notes Master负例、损坏master、独立layout复核、JPEG与已有图片替换、后写审计失败、路径互撞及提交资源扩展名；
- 初期简化备注页曾被PowerPoint判为损坏，已通过最小隔离定位并改为真实备注模板克隆及关系重连，保留该失败作为验证依据。

另完成一次不读取既有答案的新Agent冷启动：输入为两页实际合成PDF与真实PPTX模板，Agent在648.240秒内完成3页整稿、页级证据、独立备注、严格七字段结果合同、PowerPoint渲染及三张PNG逐页目检；主线随后复跑独立审计，并核对PPTX/PDF哈希与所有记录一致。该时长和结果只代表这一合成案例，不能保证官方长论文或三案例均在900秒内达到相同结果。

这些结果证明最小技术链和一次新Agent端到端调用可执行，不证明相对基础Agent的官方质量增益。Attempt 174261因首版包含 `.ps1` 而在资源类型预检被退回，未进入固定案例评测、没有成绩；平台日志明确标注不扣次数。当前版本仅将该可选脚本改为 `.txt` 并要求运行时复制为 `.ps1`，PPTX计算引擎不变。修正版的正式固定案例评测尚未执行。

## 适用范围与限制

仅处理标准PPTX；签名稿、宏/幻灯片/模板包、自定义放映、章节引用、评论和加密文件需明确转换或报告。脚本支持PNG/JPEG及contain/cover，不支持拉伸。字体可用性、科学正确性、数字单位、图号对应和视觉质量必须由Agent结合原材料及实际渲染复核。缺失占位符只有在计划明确授权且对应layout存在时才补回；缺失notes master时不生成伪备注页。
