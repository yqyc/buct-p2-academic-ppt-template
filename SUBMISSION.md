# 学术PPT模板与格式适配 Skill

## 好任务

本题解决“内容已读懂，但套进指定模板后仍不可交付”的实际问题：母版和版式没有真实继承、双栏占位符写错、图片被拉伸、旧图仍藏在包内、复制页面共享备注、数字表用空格对齐、整册只检查首页，以及结构有效但PowerPoint无法打开。作品把论文主线与科学判断留给Agent回源核验，把可确定检查的PPTX操作、整包审计和真实渲染固化为可复用工具。

## 好作品

V5保留V4的轻量证据主线、真实模板适配、独立备注和逐页渲染，不恢复V3的严格内容处置全流程。针对V4仍依赖COM完成原生表格、自然段和内容页几何调整的问题，V5把这些操作前移到Python标准库计划内核：

1. `inspect` 读取真实slide→layout→master关系、占位符、备注结构和页面尺寸。
2. Agent依据原文建立页级主张与证据，编写 `page_plan.json`。
3. `apply` 按页序克隆源页，支持重排、重复源页、占位符写入、独立备注、PNG/JPEG的contain/cover适配、适配前点单位图片容器与可选前景顺序、真实首行缩进/段后距/倍行距、原生 `a:tbl` 表格、已有形状点单位几何及按唯一名称删除slide级实例。
4. 图片与图片占位符不通过通用几何字段拉伸；缺省容器按slide→layout→master解析，显式 `images.container` 也只定义等比适配前的区域。删除只作用于克隆页，不修改layout/master，并拒绝删除与编辑或新表同名冲突。
5. `audit` 检查ZIP/XML、关系闭包、Content Types、源页范围、layout/master、文本/备注、显式文本样式和段落格式、表格内容/几何/全部文本run/边框、删除与几何指令、图片媒体SHA-256、contain/cover精确几何及显式前景顺序，并拒绝孤立slide/notes/media和未使用图片关系。
6. 使用实际渲染器逐页复核。可选 `render_powerpoint.txt` 在运行时复制为 `.ps1`，记录PowerPoint版本、输入/PDF哈希、可用形状文本边界、原生表格单元格边界和字体名；单元格检查不可用或溢出会使技术渲染状态失败。COM布局辅助仅用于schema外且任务确需的操作。
7. 按需使用 `pdf_asset.py` 做定向PDF抽取，使用 `verify_delivery.py` 核对合同、证据、页数与最终哈希；两者都不替代科学回源或逐页目检。

```bash
python scripts/pptx_adapt.py inspect --deck template.pptx --output inspection.json
python scripts/pptx_adapt.py apply --plan page_plan.json --output deck.pptx --audit audit.json
python scripts/pptx_adapt.py audit --deck deck.pptx --plan page_plan.json --output audit-recheck.json
# 按需工具：
python scripts/pdf_asset.py render --pdf paper.pdf --page 6 --dpi 200 --output page-6.png
python scripts/verify_delivery.py --case case.json --plan page_plan.json --result result.json --audit audit.json --render-audit render-audit.json --source-root . --output delivery-audit.json
```

PPTX计算与交付检查脚本只使用Python标准库；PDF资产工具和PDF页数检查需要实际Poppler。真实渲染验收需要至少一个实际渲染器；不可用时必须交付带限制的partial。CLI先成功写出最终audit，再原子替换PPTX；audit写入失败不会覆盖上一版。所有输出、audit、派生失败audit、模板、计划和来源图片路径均进行冲突检查。

最小示意输入为 `examples/minimal/plan.json`，其中 `template.pptx` 与 `paper.pdf` 代表用户实际输入，不包含预制答案或正式案例输出。

## 好效果：本地验证与边界

V5本地回归 **68/68通过**：PPTX/OOXML 49项、PDF资产5项、交付一致性14项，0失败、0错误、0跳过。除V4既有回归外，新增确定性、负例和独立篡改审计，覆盖：

- 原生表格值、几何、列宽、单元格填充、全部run与尾段样式、四边线和 `firstRow`；
- 自然段缩进/间距/行距，以及文本字号、粗体、斜体和段落级别；
- 同尺寸不同内容图片替换、contain居中位移、cover裁切篡改、master-only图片容器，以及显式容器越界/缺字段/零尺寸和前景顺序篡改；
- 越界几何、图片直接拉伸、选择器别名删除冲突、删除与新表同名、未知字段和布尔 `level`；
- 来源图片与派生失败audit路径冲突，以及最终audit写入失败时保留上一版PPTX。

日志和机器可读汇总分别为 `validation/v5/regression.log`、`validation/v5/summary.json`。方法名数量检查只用于防漏项，不把测试数量解释为质量分数。

真实U-Net功能案例位于 `validation/v5/cases/unet-native-table/`：从实际模板克隆2页，以论文Figure 3和Table 2验证自然段、真实图片、原生表格、几何调整与无关实例删除。根据用户留白反馈，第1页改为宽幅图带＋下方正文，保留原图比例与a—d完整面板；第2页在相同PowerPoint导出参数下与修改前PNG逐字节一致。构建阶段仅使用Python标准库；Microsoft PowerPoint 16.0实际打开并导出PDF，2页、12个表格单元格完成文本边界检查，0溢出、0越界、0单元格检查失败，两张PNG均由主Agent目检。该案例是本地功能验证，不是正式评分结果，也不是900秒全案例冷试。

这些测试只证明所记录的工具行为和案例表现，不证明相对V2/V3/V4的官方质量增益。科学保真、实际字体、图号与单位、图件裁剪完整性及页面视觉质量仍须逐案复核。

## 已有官方结果与V5身份

- V2正式Attempt **174330**：**73/100**，`scoreIsFinal=true`。
- V3正式Attempt **174541**：**69.6667/100**，`scoreIsFinal=true`。
- V4正式Attempt **176535**：**71.3333/100**，`scoreIsFinal=true`。
- V5的公开版本以 `GITHUB_URL.txt` 所指向仓库的提交记录为准；正式Attempt与官方成绩只在平台回执确认后记录，本说明不预填Attempt编号或成绩。

官方回执没有案例级或评分项明细，因此不对版本分差作单项归因，也不把本地回归、单页视觉效果或单次运行时间换算为官方分数。

## 适用范围与限制

仅处理标准PPTX；签名稿、宏/幻灯片/模板包、自定义放映、章节引用、评论和加密文件需明确转换或报告。脚本支持PNG/JPEG及contain/cover，不支持拉伸。缺失占位符只有在计划明确授权且对应layout存在时才补回；缺失notes master时不生成伪备注页。原生表格适合规则矩形数据，不宣称支持所有合并单元格、复杂公式或任意Office特效。字体可用性、科学正确性和最终视觉质量必须由Agent结合原材料及实际渲染复核；`verify_delivery.py` 只检查技术一致性。
