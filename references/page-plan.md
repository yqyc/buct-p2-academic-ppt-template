# 页计划与错误处理参考

## 1. 文件结构

计划必须是UTF-8 JSON对象，路径相对于计划文件解析。输出路径由CLI单独指定，禁止与 `base_deck` 相同。

```json
{
  "schema_version": "academic-ppt-template/v1",
  "base_deck": "template.pptx",
  "slides": [
    {
      "slide_id": "S02-method",
      "source_slide": 2,
      "expected_layout": "ppt/slideLayouts/slideLayout2.xml",
      "text": {
        "title": "页级主张",
        "idx:1": ["第一条", {"text": "二级说明", "level": 1}]
      },
      "images": {"idx:3": {"path": "figure.png", "fit": "contain"}},
      "notes": "过渡、强调点与补充证据。\n换行形成新的备注段落。",
      "evidence": [
        {"source": "paper.pdf", "locator": "p. 6, Fig. 2", "supports": "本页主张与图件来源"}
      ]
    }
  ]
}
```

`source_slide` 是 `base_deck` 中的1基页码；输出顺序由 `slides` 数组决定。同一源页可复制多次，每次得到独立slide与notes部件。计划省略 `notes` 时保留源页已有备注及格式；只有源页无备注且计划也未提供备注时才不创建notes部件。`slide_id` 使用1–64位字母数字、下划线或连字符，且在同一计划中唯一。`expected_layout` 可写实际layout部件路径或layout名称，用于防止选错源页。

## 2. 选择器

| 选择器 | 含义 | 使用条件 |
|---|---|---|
| `title` | 普通 `title` 或居中 `ctrTitle` | 恰好匹配一个形状 |
| `subtitle` | `subTitle` | 恰好匹配一个 |
| `body` | 默认正文占位符 | 单栏页；双栏页通常有歧义 |
| `pic` | 图片占位符 | 恰好匹配一个 |
| `idx:N` | 指定占位符idx | 双栏或多图页优先使用 |
| `name:VALUE` | 指定形状名称 | 名称在页面内唯一时使用 |
| 其他OOXML ph类型 | 如 `ftr`、`sldNum` | 确认任务允许修改 |

若选择器没有匹配，默认返回 `PLACEHOLDER_NOT_FOUND`；匹配多个返回 `AMBIGUOUS_SELECTOR`。只有文本或图片对象含 `create_from_layout: true`，且对应layout存在同一选择器时，脚本才把该占位符复制到slide并保持继承关系。复制后的形状获得新的页面内形状ID。

## 3. 文本与备注

文本可为字符串、字符串/对象数组，或含 `paragraphs` 的对象。每段支持：

- `text`：必填字符串，不允许段内换行；
- `level`：0–8整数；
- `font_size_pt`：6–96，仅在模板层级不足以容纳且仍可读时使用；
- `bold`、`italic`：布尔值；
- `first_line_indent_pt`：0–288 pt，自然段首行缩进；写入 `marL=0` 与正 `indent`；
- `space_after_pt`：0–144 pt，真实段后距；
- `line_spacing`：0.8–3.0倍行距。

对象级 `font_size_pt`、`bold`、`italic`、`level` 及上述三个段落格式字段可作用于整组段落，段级值覆盖对象级值。`level` 必须为0–8整数，布尔值不被当作整数接受。默认复制原首个段落的段落属性和首个run属性，保留主题样式；不主动改主题色或字体。空字符串清除文本，空段落数组生成一个空段落。独立audit按段落回读明确计划的 `lvl/sz/b/i`、首行缩进、行距与段后距，并检查所有run及 `endParaRPr`。

先列出同级要点及数量，再组织文本与版面。同级部分用“一、二、三”等一级序号，子级用“1. 2. 3.”或“（1）（2）（3）”等一致格式；不得把多个同级知识点堆成无序段落。同级标题还须属于同一语义维度并能自然并列，不为凑固定数量而增设不同类标题。来源事实、原文解释与汇报者推断应分开；自己的限制或使用提醒用“注意”“结果边界”等独立标签，不伪装成与原文结果并列的发现。标题、节标题、公式与正文可以有多级层级，通过位置、字号、对齐和间距区分，不是只给一项加粗或染色。页标题优先写本页证据支持的结论句；结果段交代比较对象、面板/模型、方向及可得的量级和动态特征，曲线估读必须标明。讨论写清观察、替代解释、证据为何不符及原文问题；下一页若提供解决方法，可用问题和方法公式承接，不用空泛免责收尾。编号条目与自然段分开处理：编号项保持对齐/悬挂缩进，无序号论述使用真实段落、约两个汉字首行缩进和明确段后间距，不手敲空格或以段内换行冒充段落；调整后复查实际渲染。公式中的参数集合、下标和函数首次出现时用自然语言定义；为受众简化记号时在备注保留原式与简化映射，不直接搬运未解释的`{W_i}`、`W_s`。自制标题与正文保持术语语言一致，中文汇报优先中文功能名称，必要英文缩写给中文释义，原图英文配中文读图说明。页脚只保留正常来源引用，不写内部验收词。

每页记录“承接上一页的问题／本页回答／给下一页的问题或主线回扣”。页内按观察、比较、解释与边界推进；过渡可用封面主线、页首承接句、页尾引子或备注，必须包含具体问题及下一页的方法或证据，不写空泛“下面介绍”，不机械增加过渡页。末页回收主线。

目录是否设置服从任务要求、篇幅与章节跳转需要。短汇报不强制独立目录页，封面可用一句汇报主线提示顺序；不得为设置目录挤占指定内容页。封面来源在空间充足且可单行容纳时仍须可读。

文字较少时采用窄文字栏并让图成为主体，文字充足时才分配较宽文字区；利用整页高度拉开章节，避免顶部拥挤和底部空白，不为填满而添加无来源内容。机构标识服从任务身份与品牌要求；与论文和汇报者无关的第三方校徽可删除slide级实例，但仍保留真实母版、版式和主题关系，不伪造替代标识，并记录修改。无关校园照片也不必逐页重复：封面可保留以维持模板识别，内容页若挤占图件、表格或正文空间，可删除照片并扩展内容区，同时保留母版、主题、圆角面板和分隔线。图注不得意外大于正文；必要时保留图号与来源，另写简洁的小号图注，同时完整保留坐标轴和图例。图表解释直接点名面板、曲线、模型、条件和关键数字，不让读者自行回表查对象。数字表不得用连续空格模拟列对齐；规则矩形表优先通过 `tables` 直接生成原生表格，复杂表格可使用实际PowerPoint/Office后处理，或用具有固定列坐标的独立文本框，并在最终渲染中核对各列与单元格。底色或高亮色表达最佳、异常或回退时，在邻近位置补充颜色与对象/依据的对应说明；汇报者新增编码不得冒充原图表颜色。

备注为字符串，换行符划分段落。脚本要求notes master存在，并为每个输出页建立独立notes slide、slide反向关系和notes master关系。备注正文必须可由后续audit精确回读。

## 4. 原生表格、已有形状几何与删除

`tables` 为数组，每项生成一个可编辑 `a:tbl`。示例：

```json
{
  "name": "ResultsTable",
  "x_pt": 80,
  "y_pt": 240,
  "width_pt": 800,
  "height_pt": 240,
  "rows": [
    ["模型", "指标"],
    ["U-Net", "0.9203"]
  ],
  "column_widths_pt": [500, 300],
  "font_size_pt": 20,
  "font_family": "Microsoft YaHei",
  "header": true,
  "highlight_row": 2,
  "highlight_fill": "#E2F0D9"
}
```

- `name` 使用1–64位字母数字、下划线或连字符，页内唯一且不得与已有形状同名；`rows` 必须为非空矩形数组，最多100行、30列，单元格必须为不含换行的字符串，以保留数字的显式写法。
- `x_pt/y_pt/width_pt/height_pt` 为页面点坐标，表格必须完整位于页面内。`column_widths_pt` 省略时等宽；提供时列数必须一致、每列为正且总和等于 `width_pt`（容差0.01 pt）。行高均分，取整余量分配给最后一行或列。
- `header` 默认 `true`；`highlight_row` 为1基行号。可显式设置 `header_fill/body_fill/alternate_fill/highlight_fill/text_color/header_text_color/grid_color`，均为 `#RRGGBB`。`font_family` 可选，写入latin/ea/cs字体声明；是否实际安装仍由渲染复核。首列左对齐，其余列居中。新增高亮是汇报者视觉编码时，必须在页面或备注中说明。
- audit回读单元格值、外框几何、列宽/行高、`firstRow`、全部run与 `endParaRPr` 的字号/粗体/颜色/字体，以及四边线宽、颜色和线型。它仍不判断表格科学含义或实际可读性。

`geometry` 是以选择器为键的对象，每项至少包含 `x_pt/y_pt/width_pt/height_pt` 之一，仅调整已有文本形状、普通图形、表格框或连接线。缺省几何按slide→layout→master解析，最终结果不得越界；非连接线宽高必须为正，连接线可使用零高度或零宽度。图片及图片占位符不接受该字段，必须使用 `images.container`（可选）设置适配区域，再由 `images.fit=contain|cover` 等比处理，避免直接拉伸。

`remove_shapes` 为唯一 `name:VALUE` 选择器数组，只删除克隆slide的直接形状实例，不修改layout或master。不得用 `title`、`idx:N` 或通配符批量删除；同一形状即使通过不同选择器别名，也不能同时删除和编辑。删除与新表同名也在计划阶段拒绝。图片实例删除后，apply清理未使用关系和孤立媒体，audit独立确认目标形状不存在。

## 5. 图片

仅支持真实PNG/JPEG。图片值必须含 `path`，`fit` 为：

- `contain`：默认；等比缩放并居中，完整保留图件；
- `cover`：等比填满原容器，使用对称 `srcRect` 居中裁切。

不支持 `stretch`。每次替换新增独立媒体部件和slide relationship，不覆盖被其他页面共享的原图。缺省图片容器按slide→layout→master解析；三者都不可用时报错。

需要按图件比例重排可用区域时，可显式声明：

```json
{
  "path": "figure-3.png",
  "fit": "contain",
  "container": {"x_pt": 80, "y_pt": 220, "width_pt": 1400, "height_pt": 340},
  "z_order": "front"
}
```

- `container` 必须且只能包含四个点单位字段，宽高为正且整个容器位于页内。它只设置等比适配前的可用区域；contain最终图幅仍按源图宽高比居中计算，cover仍按该容器居中裁切。
- `z_order` 缺省为 `preserve`。仅当扩大背景或调整装饰后确实遮住图片时设为 `front`；脚本把图片置于slide直接形状的最前层、保留 `extLst` 位置，audit核对该顺序。它不处理组合形状内部层级，也不代替遮挡目检。
- 图片字段仅接受 `path/fit/create_from_layout/container/z_order`，未知字段立即报错。独立audit比较计划图片与包内媒体SHA-256，并从显式或继承容器重算contain的最终居中几何或cover的精确 `srcRect`；同尺寸换图、错误裁切、容器位移和显式前景顺序被篡改均不能通过。

## 6. 证据字段

每页 `evidence` 必须为非空数组，每项含非空：

- `source`：实际论文、补充材料或数据文件；
- `locator`：页码、图/表/公式/章节或数据位置；
- `supports`：该来源支撑的具体页面内容。

脚本只检查字段存在，不验证科学真实性。Agent必须逐项回源核验；无法定位的内容不能标记为已验证。

## 7. 审计范围与主要错误码

`audit` 在载入时解析包内全部XML/RELS，检查ZIP CRC、整包内部关系闭包、Content Types覆盖/顺序及关键部件MIME、页数/页序、源页范围、独立复核expected_layout、layout/master关系、文本/备注精确回读、显式文本样式与段落格式、源备注保留、图片内容哈希、contain/cover几何和显式前景顺序、原生表格内容/几何/样式、几何与删除指令、孤立slide/notes/media、未使用slide图片关系及备注页必要结构。apply在写候选前清理未使用slide图片关系及孤立 `ppt/media`；独立audit会拒绝这两类残留。它重新打开原始 `base_deck` 以核对源备注、源页范围和图片容器；原稿不可用会使审计失败。它不检查科学质量、字体实际安装、视觉溢出或PDF/PNG。渲染脚本另检查PowerPoint可打开性、可用形状文本边界、原生表格单元格边界与形状越界，单元格检查不可用或溢出会使技术渲染状态失败，但仍不能代替逐页目检。

| 错误码 | 含义与处置 |
|---|---|
| `INVALID_PPTX_ZIP` / `INVALID_XML` | 输入不是有效PPTX包；保留输入并报告 |
| `UNSUPPORTED_PRESENTATION_TYPE` | 非标准PPTX；需任务许可的真实转换 |
| `SIGNED_DECK_UNSUPPORTED` | 签名会因编辑失效；不静默删除签名 |
| `CUSTOM_SHOWS_UNSUPPORTED` / `SECTIONED_DECK_UNSUPPORTED` | 自定义放映或章节含页级引用；使用明确解除这些引用的副本 |
| `COMMENTS_UNSUPPORTED` | 评论需要单独审阅；使用明确接受或删除评论的副本 |
| `SOURCE_SLIDE_OUT_OF_RANGE` | 修正1基源页码 |
| `LAYOUT_MISMATCH` | 源页不是预期layout |
| `PLACEHOLDER_NOT_FOUND` | 换源页或显式从layout补回 |
| `AMBIGUOUS_SELECTOR` | 改用 `idx:N` 或唯一名称 |
| `NOTES_MASTER_MISSING` | 不伪造备注；用真实Office工具或报告缺口 |
| `IMAGE_NOT_FOUND` / `UNSUPPORTED_IMAGE` | 修正路径或使用真实PNG/JPEG |
| `UNSUPPORTED_IMAGE_FIT` | 改用contain/cover，禁止拉伸 |
| `UNKNOWN_PLAN_FIELD` / `UNKNOWN_SLIDE_FIELD` / `UNKNOWN_IMAGE_OPTION` | 修正拼写或移除schema外字段；不静默忽略 |
| `INVALID_PARAGRAPH_LEVEL` | level只接受0–8整数，布尔值也拒绝 |
| `INVALID_FIRST_LINE_INDENT` / `INVALID_SPACE_AFTER` / `INVALID_LINE_SPACING` | 按文档范围修正自然段格式 |
| `INVALID_TABLE_*` / `TABLE_NOT_RECTANGULAR` / `COLUMN_WIDTH_SUM_MISMATCH` | 修正表格schema、行列值或列宽 |
| `TABLE_OUTSIDE_SLIDE` / `GEOMETRY_OUTSIDE_SLIDE` | 调整点坐标和尺寸，使对象完整位于页内 |
| `PICTURE_GEOMETRY_UNSUPPORTED` | 图片使用images.container与fit，不通过geometry直接拉伸 |
| `INVALID_IMAGE_CONTAINER` / `IMAGE_CONTAINER_OUTSIDE_SLIDE` | 补齐四个点单位字段，使用正宽高并移回页内 |
| `INVALID_IMAGE_Z_ORDER` | z_order仅接受preserve/front；遮挡仍须目检 |
| `REMOVE_REQUIRES_NAME` / `REMOVE_EDIT_CONFLICT` | 使用唯一name选择器，并解除删除与编辑/新表同名冲突 |
| `OUTPUT_PATH_COLLISION` | 输出、audit、失败audit不得覆盖计划、模板、来源图片或彼此 |
| `POST_WRITE_AUDIT_FAILED` | 候选未替换旧输出；查看失败审计 |

所有生成先写临时候选，候选审计成功后才替换目标。CLI先成功写出最终audit，再原子替换PPTX；最终audit写入失败不会覆盖上一版。若随后的PPTX提交失败，命令返回错误，已写audit不能单独视为提交成功。其他失败同样不覆盖已有输出；`.audit.failed.json` 是失败证据，不是成功交付，其路径也不得覆盖任何输入。
