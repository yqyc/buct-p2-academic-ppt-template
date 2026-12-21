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
- `bold`、`italic`：布尔值。

对象级 `font_size_pt`、`bold`、`italic`、`level` 可作用于整组段落。默认复制原首个段落的段落属性和首个run属性，保留主题样式；不主动改主题色或字体。空字符串清除文本，空段落数组生成一个空段落。

备注为字符串，换行符划分段落。脚本要求notes master存在，并为每个输出页建立独立notes slide、slide反向关系和notes master关系。备注正文必须可由后续audit精确回读。

## 4. 图片

仅支持真实PNG/JPEG。图片值必须含 `path`，`fit` 为：

- `contain`：默认；等比缩放并居中，完整保留图件；
- `cover`：等比填满原容器，使用对称 `srcRect` 居中裁切。

不支持 `stretch`。每次替换新增独立媒体部件和slide relationship，不覆盖被其他页面共享的原图。图片容器缺少slide与layout几何时返回错误。

## 5. 证据字段

每页 `evidence` 必须为非空数组，每项含非空：

- `source`：实际论文、补充材料或数据文件；
- `locator`：页码、图/表/公式/章节或数据位置；
- `supports`：该来源支撑的具体页面内容。

脚本只检查字段存在，不验证科学真实性。Agent必须逐项回源核验；无法定位的内容不能标记为已验证。

## 6. 审计范围与主要错误码

`audit` 在载入时解析包内全部XML/RELS，检查ZIP CRC、整包内部关系闭包、Content Types覆盖/顺序及关键部件MIME、页数/页序、独立复核expected_layout、layout/master关系、文本/备注精确回读、源备注保留、图片目标和宽高比策略、孤立slide/notes、备注页必要结构。它重新打开原始 `base_deck` 以核对源备注；原稿不可用会使审计失败。它不检查科学质量、实际字体、视觉溢出或PDF/PNG。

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
| `POST_WRITE_AUDIT_FAILED` | 候选未替换旧输出；查看失败审计 |

所有生成先写临时候选，审计成功后才替换目标。失败不会覆盖已有输出；`.audit.failed.json` 是失败证据，不是成功交付。
