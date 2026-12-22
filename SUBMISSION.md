# 学术PPT模板与格式适配 Skill

## 好任务

本题解决“内容已读懂，但套进指定模板后仍然不可交付”的实际问题：母版和版式没有真实继承、双栏占位符写错、图片被拉伸、被替换旧图仍藏在包内、复制页面共享备注、整册只检查首页，以及结构有效但PowerPoint无法打开。作品把论文主线与科学判断留给Agent回源核验，把可确定检查的PPTX操作和整包审计固化为可复用工具。

## 好作品

V4以V2的简洁工作流为底，保留真实模板适配、页级证据、独立备注、实际渲染和逐页复核。仅移植低风险的媒体关系清理，并把PDF资产与交付一致性检查作为**按需工具**，不启用V3的严格继承内容审查全流程，也不增加强制几何inspect要求。

核心流程为：

1. `inspect` 读取真实slide→layout→master关系、占位符和备注结构；
2. Agent依据原文建立页级主张与证据，编写 `page_plan.json`；
3. `apply` 按页序克隆源页，支持重排、重复源页、单/双栏占位符、中文文本、独立备注及PNG/JPEG的contain/cover适配，同时清理未使用slide图片关系和孤立 `ppt/media`；
4. `audit` 检查ZIP/XML、关系闭包、Content Types、layout/master、文本/备注回读、图片关系、孤立slide/notes/media，并拒绝未使用slide图片关系及孤立媒体；
5. 使用实际可用渲染器逐页复核，结构审计不被当作科学内容或视觉质量通过。随附可选 `render_powerpoint.txt`（运行时复制为 `.ps1`）记录PowerPoint版本、输入/PDF哈希、文本边界和字体名；需要原生表格、真实自然段和批量文本框时复用 `powerpoint_layout.txt`，避免逐案例重写通用COM函数；Linux使用实际可用的LibreOffice与Poppler；
6. 确需定向抽取PDF文本/图件时使用 `pdf_asset.py`，保留来源、页码、DPI、裁剪和哈希；确需统一核对合同、证据、页数和最终哈希时使用 `verify_delivery.py`。两者的技术通过都不替代科学回源或逐页目检。

```bash
python scripts/pptx_adapt.py inspect --deck template.pptx --output inspection.json
python scripts/pptx_adapt.py apply --plan page_plan.json --output deck.pptx --audit audit.json
python scripts/pptx_adapt.py audit --deck deck.pptx --plan page_plan.json --output audit-recheck.json
# 以下按需执行，不是默认全流程的强制步骤：
python scripts/pdf_asset.py render --pdf paper.pdf --page 6 --dpi 200 --output page-6.png
python scripts/verify_delivery.py --case case.json --plan page_plan.json --result result.json --audit audit.json --render-audit render-audit.json --source-root . --output delivery-audit.json
```

PPTX计算与交付检查脚本只使用Python标准库；PDF资产工具和PDF页数检查需要实际Poppler。真实渲染验收需要至少一个实际渲染器；不可用时必须交付带限制的partial。最小示意输入沿用V2的 `examples/minimal/plan.json`，其中 `template.pptx` 与 `paper.pdf` 代表用户实际输入，不包含预制答案或正式案例输出。

## 好效果：本地验证与边界

V4本地回归本次运行 **49/49通过**（PPTX/OOXML 30项、PDF资产5项、交付一致性14项，0失败、0错误、0跳过），覆盖V2原28项及媒体清理正例与篡改反例。新增真实格式兼容测试：证据页可命名为`slides`或`pages`，原文摘录支持`original_text/original_evidence`，视觉复核哈希支持完整字段名或`deck_sha256/pdf_sha256`别名，错误别名哈希仍必须拒绝。日志为 `validation/v4/regression.log`，机器可读汇总为 `validation/v4/summary.json`。V3的 `remove`/`clear_text`/`preserve` 严格内容审查用例不纳入V4，因为这些字段不属于V2计划schema；媒体正例改用V2原生图片替换流程验证，未为凑数放宽断言。

公开DistilBERT配对冷试中，V2与V4均产出4页可编辑PPT、真实PDF/PNG及完整证据，但耗时分别为1645.007秒和938.293秒，均超过900秒，均保持partial；单次结果不能证明稳定提速。匿名视觉反馈认为两版整体接近，V2图件页更清楚，双方存在重点竞争及空格模拟表格问题。进一步手绘反馈指出，真正缺陷是同级内容未编号、知识点堆叠、图文板块与内容量不匹配，以及顶部拥挤而底部留白；仅突出一个重点不能替代信息层级。V4据此改为“同级显式编号、一级/子级分层、按内容量分配图文比例、利用整页高度、数字表禁止空格对齐、图件须看未缩并单页”。事后修订版已按这些规则重排，并采用原生固定列表格和实际渲染复核；其参考了V2图件和几何，不是纯版本消融或新冷试。第二个独立ResNet案例由全新执行上下文从零生成，4页科学/结构/真实渲染/逐页视觉记录齐全，但1784.002秒超过预算，保持partial。用户逐页反馈后的 `refined-v4/` 已修正图注层级、同级语义、图表指代和原文/边界分组；原始冷试全部哈希不变，修订版结构与真实渲染通过、0溢出/越界，V4回归49/49。用户进一步要求避免无关机构校徽干扰评委，最新 `refined-v4-no-logo/` 已删除4页8个校徽/底块实例，保留真实模板继承；Skill仅在任务未要求机构品牌且标识与汇报身份无关时允许此处理，不伪造替代标识。第二轮反馈进一步形成 `refined-v4-page2/`：结论式页标题、标明估读的曲线量级/动态特征、完整的过拟合对照与优化困难推理、残差公式承接下文，以及不含内部调试词的正常引用。用户认可该版进步后，`refined-v4-spacing/` 进一步区分编号条目与自然段。最新 `refined-v4-flow/` 将这一排版推广到第4页，并建立“问题—方法—证据”全册承接：页内按观察、比较、解释与边界推进，页间用具体问题和下一页证据衔接，末页回收主线；实际OOXML与渲染均通过复核。随后 `refined-v4-clarity/` 按受众简化公式符号并保留原式备注、统一中文功能术语、补齐自然段格式，同时为表格高亮色补充对象与依据说明，区分原图证据和汇报者视觉编码。新增U-Net独立冷试以不同论文类型检验架构图与原生IOU表格；首次实际2449.291秒、因超过900秒记partial，主审版仅补封面来源与两处过渡。用户指出留白后，V4加入有效密度规则、共享PowerPoint布局函数和分阶段预算记录；第二轮1167.186秒仍partial，第三轮860.403秒在900秒内complete，主Agent独立逐页复核、交付0错误且49项回归通过。第三轮保留模板校园背景与圆角面板，但第3页底部小字和中间里程碑迟到仍是限制；单案例结果不声称普遍限时或官方增益。详见 `validation/v4/README.md` 与各案例记录。

这些测试只证明本地技术行为，不证明相对V2、V3或基础Agent的质量增益。科学保真、实际字体、图号与单位、图件裁剪完整性及页面视觉质量仍须独立复核。

## 已有官方结果与V4身份

- V2正式Attempt **174330** 的已有官方成绩为 **73/100**，`scoreIsFinal=true`。
- V3正式Attempt **174541** 的已有官方成绩为 **69.6667/100**，`scoreIsFinal=true`。
- **V4为本题公开工作副本，未提交Attempt、未获得官方成绩；不声称V4官方提分。**
- `GITHUB_URL.txt` 指向本题作品公开仓库；公开链接不构成官方验收或成绩证明。

官方回执没有可用于定位V4效果的案例级或评分项明细，因此不对V2/V3分差作单项归因，也不把本地回归结果换算为官方分数。

## 适用范围与限制

仅处理标准PPTX；签名稿、宏/幻灯片/模板包、自定义放映、章节引用、评论和加密文件需明确转换或报告。脚本支持PNG/JPEG及contain/cover，不支持拉伸。字体可用性、科学正确性、数字单位、图号对应和视觉质量必须由Agent结合原材料及实际渲染复核。缺失占位符只有在计划明确授权且对应layout存在时才补回；缺失notes master时不生成伪备注页。`verify_delivery.py` 只检查技术一致性，不会独立判断科学真实性或视觉质量。
