# 排版配置项

配置文件与 Markdown 同名（`.toml` / `.json` / `.yaml`）即自动加载，也可以用
`--config` 指定。只写要改的项即可，其余用下面的默认值。

想看当前版本的完整默认值，运行 `python scripts/md_to_report_docx.py --print-defaults`。

## page — 页面

| 键 | 默认值 | 说明 |
| --- | --- | --- |
| `width_cm` | `21.0` | 页宽 |
| `height_cm` | `29.7` | 页高 |
| `margin_cm` | `2.5` | 四边页边距，正文宽度 = 页宽 − 2 × 此值 |
| `header_distance_cm` | `1.2` | 页眉距顶边 |
| `footer_distance_cm` | `1.3` | 页脚距底边 |

## fonts — 字体

| 键 | 默认值 | 说明 |
| --- | --- | --- |
| `latin` | `Times New Roman` | 西文字体，用于正文、行内代码（默认）和表格 |
| `cjk` | `宋体` | 中文正文字体 |
| `cjk_bold` | `黑体` | 中文加粗（标题）字体 |
| `mono` | `Consolas` | 等宽字体（默认用于多行代码块，行内代码切为 `mono` 时也使用此项） |

中文必须靠 `w:eastAsia` 指定，只设 `font.name` 对中文无效——这一点脚本已经处理。

## sizes — 字号（磅）

| 键 | 默认值 | | 键 | 默认值 |
| --- | --- | --- | --- | --- |
| `title` | `20.0` | | `caption` | `10.5` |
| `subtitle` | `12.0` | | `code` | `10.5` |
| `body` | `12.0` | | `table` | `10.5` |
| `h1` | `16.0` | | `reference` | `10.5` |
| `h2` | `14.0` | | `toc` | `12.0` |
| `h3` | `12.0` | | `footer` | `10.5` |

## body — 正文段落

| 键 | 默认值 | 说明 |
| --- | --- | --- |
| `first_line_indent_pt` | `24.0` | 首行缩进，24 磅 = 2 个 12 磅字符 |
| `line_spacing` | `1.5` | 行距倍数 |
| `line_spacing_rule` | `multiple` | `multiple` 倍数行距（不裁切行内公式和上标）；`exact` 固定值行距 |
| `space_after` | `3.5` | 正文段后距（磅） |
| `align` | `justify` | `left` / `center` / `right` / `justify` |

## headings — 标题

| 键 | 默认值 | 说明 |
| --- | --- | --- |
| `line_spacing` | `1.35` | 行距倍数 |
| `space_before` | `[14.0, 10.0, 6.0]` | 一/二/三级标题的段前距 |
| `space_after` | `[6.0, 4.0, 2.0]` | 一/二/三级标题的段后距（也兼容填单个数字） |
| `page_break_level1` | `true` | 正文第一个标题另起一页，让封面和目录单独占一页 |
| `page_break_prefixes` | `["附录 "]` | 一级标题以这些词开头时也另起一页 |

## inline_code — 行内代码 `` `...` ``

行内代码与多行代码块拆开配置。默认与所在段落保持一致（去掉反引号、无底纹、沿用正文字体和字号），同时保护内部的下划线、`$` 和 `[1]` 不被误解析。

| 键 | 默认值 | 说明 |
| --- | --- | --- |
| `font` | `latin` | `latin` 沿用正文西文字体；`mono` 使用 `fonts.mono` 等宽字体 |
| `size` | `inherit` | `inherit` 继承当前段落字号；也可填具体磅值（如 `10.5`） |
| `shading` | `""` | 字符底纹色值（如 `F2F4F6`）；留空表示无底纹 |

## cover — 封面与目录

封面与目录放在独立的前置节（不显示页码），目录默认独立成页；正文另起新节并从第 1 页开始编页码。

| 键 | 默认值 | 说明 |
| --- | --- | --- |
| `template` | `""` | 封面模板；留空（或 `default`）用简洁默认封面；`scnu_lab` 为华南师范大学《本科学生实验（实践）报告》封面（默认关闭） |
| `break_before` | `课程设计报告` | 默认封面标题里出现这个词时前面换行；留空字符串表示不换行 |
| `toc_title` | `目录` | 目录标题文字；留空则不生成目录 |
| `toc_page_break` | `true` | 目录单独占一页（封面之后分页，目录之后分节进入正文） |
| `subtitle_from_next_line` | `true` | 把 `#` 标题之后的第一个非空正文行当副标题（`scnu_lab` 模式下可自动填入实验课程） |
| `footer_text` | `""` | 封面首页底部页脚文字（仅封面显示，目录与正文不显示；`scnu_lab` 默认 `华南师范大学教务处`） |
| `fields` | 见下 | 启用 `template = "scnu_lab"` 时的封面信息字段 |

启用华南师范大学实验报告封面模板示例（写入同名 `.toml`）：

```toml
[cover]
template = "scnu_lab"

[cover.fields]
department = "计算机学院"
course = "人工智能导论"
project = "基于深度强化学习的 Atari Breakout 智能体设计"
instructor = "xxx"
term = "2026 ～ 2027 年度第 1 学期"
major = "计算机科学与技术"
class_name = "2024 级 1 班"
student = "张三"
student_id = "202400000001"
```

`fields.project` 留空时自动取 Markdown 的 `#` 标题；其余字段留空时保留标签空白便于打印手填。

## captions — 图表题注

| 键 | 默认值 | 说明 |
| --- | --- | --- |
| `figure_patterns` | `["^图\\s*\\d+(?:[.\\-]\\d+)?\\s+"]` | 图片题注匹配规则，写在图片下面（同时支持 `图 1`、`图 3-1`、`图 3.1`） |
| `table_patterns` | `["^表\\s*\\d+(?:[.\\-]\\d+)?\\s+"]` | 表格题注匹配规则，写在表格上面（同时支持 `表 1`、`表 3-1`、`表 3.1`） |
| `patterns` | `[]` | 旧配置的通用列表，会同时并进上面两项 |
| `require_preceding_image` | `true` | 图题注必须紧跟图片之后，避免正文里的「图 3-1」被误判 |
| `require_following_table` | `true` | 表题注后面必须紧跟表格，避免正文里的「表 3-1」被误判 |
| `table_bold` | `true` | 表题注加粗（图题注保持常规体） |

**题注必须贴着图或表才算数。** 图题注看它上面是不是图片，表题注看它下面是不是表格，
两个要求各自可以用上面的开关关掉。

```markdown
![系统架构](架构图.png)
图 3-1 系统架构

表 3-1 商品表字段

| 字段 | 类型 |
| --- | --- |
| id | BIGINT |
```

图题注写在图片之后，图片会带 `keep_with_next` 跟住它；表题注写在表格之前，题注自己带
`keep_with_next` 跟住下面的表格。

改成 `图 1.1` 风格：`figure_patterns = ["^图 \\d+\\.\\d+ "]`。

## images — 图片

| 键 | 默认值 | 说明 |
| --- | --- | --- |
| `max_width_cm` | `0.0` | 最大宽度；`0` 表示用正文宽度 |
| `max_height_cm` | `16.0` | 最大高度，宽度按高宽比反推 |

## tables — 表格

| 键 | 默认值 | 说明 |
| --- | --- | --- |
| `style` | `three_line` | `three_line` 学术三线表（顶底 1.5pt、表头下 0.75pt，无竖线）；`grid` 全框网格 |
| `width_mode` | `auto` | `auto` 按内容分配；`equal` 均分；`rules` 用表头规则 |
| `minimum_column_cm` | `1.4` | 任何一列不低于此宽度 |
| `maximum_weight` | `40.0` | 单个单元格再长也不会把该列撑过这个权重 |
| `header_fill` | `F2F2F2` | 表头浅灰底纹；设为空字符串 `""` 可关闭 |
| `border_color` | `000000` | 三线表边框颜色（纯黑） |
| `grid_border_color` | `D9D9D9` | `grid` 模式边框颜色 |
| `keep_together_max_rows` | `10` | 数据行数不超过此值时整表尽量保持在同一页 |
| `center_values` | `["是","否","1:1","1:N","M:N","ref","index","—","-","N/A"]` | 这些值居中；数值/百分数/`±`/短单位也自动居中，其余左对齐 |
| `rules` | `{}` | `rules` 模式的表头规则 |

`rules` 模式的键是表头用逗号连接，值是各列宽度（厘米）：

```toml
[tables]
width_mode = "rules"

[tables.rules]
"字段,类型,可空,说明" = [4.0, 3.6, 1.2, 7.2]
```

匹配不到规则的表会退回均分，宽度数量写错会直接报错。

## lists — 列表与引用

| 键 | 默认值 | 说明 |
| --- | --- | --- |
| `bullet_chars` | `["•","◦","▪"]` | 一/二/三层无序列表的项目符号 |
| `bullet_indent_cm` | `0.74` | 每层缩进量 |
| `number_pattern` | `^\d+\. ` | 有序列表识别规则 |
| `number_hanging_indent_cm` | `0.6` | 有序列表悬挂缩进 |
| `quote_indent_cm` | `0.74` | 引用块缩进 |

## references — 参考文献与正文引用

| 键 | 默认值 | 说明 |
| --- | --- | --- |
| `pattern` | `^\[\d+\]\s+` | 参考文献条目识别规则 |
| `hanging_indent_cm` | `0.75` | 悬挂缩进（兼容两位数编号 `[10]+`） |
| `line_spacing` | `1.35` | 参考文献行距倍数（字号由 `sizes.reference` 控制，默认五号 10.5pt） |
| `space_after` | `3.0` | 条目段后距（磅） |
| `superscript_citations` | `true` | 正文里的 `[1]`、`[1,8,9]`、`[1-3]` 自动设为上标 |

## cross_references — 文内交叉引用跳转

为正文里的文献引用和图表编号自动挂载 Word 内部书签跳转（`w:bookmarkStart` + `w:hyperlink w:anchor`），保持纯黑无下划线外观，在 Word 里 `Ctrl+点击` 或导出 PDF 后直接点击即可跳转。只会为文档中**确实存在**的参考文献和图/表题注生成跳转。

| 键 | 默认值 | 说明 |
| --- | --- | --- |
| `citations` | `true` | 正文引用 `[1]`、`[2,3]`、`[1-3]` 跳转到对应参考文献条目 |
| `figures_and_tables` | `true` | 正文里的 `图 3-1`、`表 1` 等跳转到对应图片顶部或表题注 |

## math — 数学公式

| 键 | 默认值 | 说明 |
| --- | --- | --- |
| `enabled` | `true` | 是否把 `$...$` / `$$...$$` 转成 Word 原生 OMML 公式 |
| `font` | `Cambria Math` | 公式西文字体（公式内中文沿用 `fonts.cjk`） |
| `space_before` | `4.0` | 独立公式段前距（磅） |
| `space_after` | `4.0` | 独立公式段后距（磅） |
| `number_width_cm` | `1.6` | 带编号独立公式右侧编号列宽 |

## code — 代码块

| 键 | 默认值 | 说明 |
| --- | --- | --- |
| `frame` | `true` | 是否装箱；`false` 则只输出 Report Code 段落 |
| `shading` | `F6F8FA` | 单元格底纹 |
| `border_color` | `D9D9D9` | 边框颜色 |
| `split_after_lines` | `30` | 超过这个行数允许跨页断开 |
| `keep_with_next_for_text` | `true` | `text` 块里对齐的 ASCII 内容不要断开 |
| `font` | `mono` | `mono` 用 `fonts.mono` 等宽字体；`latin` 沿用正文字体 |
| `wrap_indent_cm` | `0.6` | 折行后的缩进量，让折下来的部分与上一行区分开；`0` 关闭 |
| `palette` | 见下 | 语法配色 |

`palette` 的键和默认色值：

| 键 | 色值 | | 键 | 色值 |
| --- | --- | --- | --- | --- |
| `text` | `24292F` | | `function` | `006D77` |
| `keyword` | `1F4E79` | | `decorator` | `6F42A0` |
| `string` | `985C10` | | `operator` | `455265` |
| `comment` | `58724C` | | `punctuation` | `334155` |
| `number` | `7C3F8C` | | `inserted` | `1A7F37` |
| `deleted` | `CF222E` | | | |

`inserted` 和 `deleted` 用于 `diff` 代码块的增删行。

## metadata — 文档属性

| 键 | 默认值 | 说明 |
| --- | --- | --- |
| `title` | `""` | 文档标题属性 |
| `subject` | `""` | 主题属性 |
| `keywords` | `""` | 关键词属性 |

留空则不写入。
