# swiss-docx

把一篇中文 Word 稿排成瑞士国际排版风格（Swiss / International Typographic
Style）的定稿：A4 白底、黑＋一个红、大标题、双栏、刊头线、引文红线、页脚页码，
每页余量按上 2／下 1 分配。**文字逐字不改**——只换版式。

输入 `.docx`，输出 `.docx`，可批量。整条流水线两个脚本：一个排版，一个校验。

## 效果

| 输入 | 输出 |
| --- | --- |
| 单栏文稿（标题、可选日期行、`一、` 小标题、`：` 结尾的短标签、`“…”` 引文、`——` 出处、文末日期＋署名） | 同一段文字，一页一节的双栏版式，含刊头、页码、收尾线 |

`examples/` 里有一份自动生成的示范文稿和它的成品牌面，可以直接打开对照。

## 安装

```bash
pip install python-docx
```

测量调优（可选，但成品质量靠它）：

- **LibreOffice 路线**（跨平台）：装 LibreOffice 与 poppler-utils，保证
  `soffice`、`pdftotext`、`pdfinfo` 在 PATH 上，直接用
  `scripts/swiss_typeset.py`。
- **Word 路线**（Windows）：装 Microsoft Word、`pywin32`、`PyMuPDF`，用
  `scripts/typeset_word.py`。Word 的行高比 LibreOffice 略高，装页预算要用
  `--pack-factor` 收紧（A4、9.5 pt 正文一般 0.76–0.82），否则 Word 会把表格行
  拆到下一页并重复页眉页码。

没有测量引擎也能出稿（`--no-tune`），只是 2:1 留白和标题居中未经渲染验证。

## 用法

```bash
# 单篇
python3 scripts/swiss_typeset.py 稿件.docx --red-chars 甲,乙

# 批量（同一套参数）
python3 scripts/swiss_typeset.py --dir ./稿件

# Windows：Word 作为渲染与量尺
python3 scripts/typeset_word.py 稿件.docx --pack-factor 0.80

# 交付前必跑：逐字比对 + 结构校验
python3 scripts/verify_docx.py 稿件.docx 稿件_瑞士风格双栏版.docx
```

常用参数：

| 参数 | 说明 |
| --- | --- |
| `--red-chars 甲,乙` | 标题中用红色印的字；不指定就全黑，并在交付说明里指出哪几个字适合上红 |
| `--date YYYY-MM-DD` | 刊头日期覆盖，只用于有意回溯；默认取当天，星期由日期算出 |
| `--weather TEXT` / `--no-weather` | 刊头天气；默认按日期与地点向 Open-Meteo 取，取不到就留空并提示 |
| `--location` | 刊头地点，默认 `北京市朝阳区` |
| `--title-size N` | 标题字号，默认 40 pt |
| `--suffix S` | 输出名后缀，默认 `_瑞士风格双栏版` |
| `--no-tune` / `--force` / `--dry-run` / `--report-classify` | 跳过调优／覆盖同名输出／只列出待转文件／打印段落分类表 |

## 版面规则

全部量化参数在 [references/spec.md](references/spec.md)，要点：

- A4，上下 1.9 cm、左右 2.0 cm；每页一节，页眉页脚互不链接，页码是静态文字
  （不用 PAGE 域，避免不刷新域的阅读器每页都显示“1”）。
- 刊头：三格表格，下边框 0.9 pt 黑线；左日期（算出星期）、中地点·天气、右
  `第 n / N 页 共 N 页`。
- 标题：SimHei 40 pt；8 字以上拆两行、第二行缩进 1.6 cm；标题上下留白相等
  （调优器用两个垫高段互相换）。
- 正文：微软雅黑 9.5 pt、行距 1.5；每页两栏是一张无边框两列表格，中间一条
  0.5 pt 竖线；表格宽度归一化，否则渲染器会把整张表左移 0.19 cm。
- 引文：单元格左边框当红线（2.5 pt、`E2001A`），行距 1.0——1.35 时红线会
  比文字上下各出头约半行（实测 2.0 / 7.6 pt，改 1.0 后 1.5 / 2.1 pt）。
- 末页页码下方一条收尾线，与刊头线镜像。

## 校验

`scripts/verify_docx.py` 检查九项，全过才 PASS：正文逐字一致、每页一节一表、
后续节页眉页脚未链接、刊头静态页数、页脚静态页码、末页收尾线、无任何域、
表格归一化、没有一栏以出处行开头。

## 已知限制

- 段落级流水线：原稿自带表格会被拒绝（会被当成已排版文件）。
- 分类靠规则（引号深度计数等），没有人工覆盖开关；分类错了说明原稿形状不标准。
- 默认字号/行距是针对中文正文与拉丁混排校准的，换语种要重调 spec 里的数值。
- 天气取不到时不会编造，只会留空并提示。

## 许可

MIT，见 [LICENSE](LICENSE)。
