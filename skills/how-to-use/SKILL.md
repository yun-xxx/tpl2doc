---
name: tpl2doc-how-to-use
description: 介绍 tpl2doc 项目（低代码 Word/PPT 文档生成平台）的使用方法：安装、Content 资料规范、三种生成方式、target 管理、常用命令。当用户问"tpl2doc 怎么用 / 这个项目怎么用 / 如何生成文档 / 如何生成 PPT"时使用。
---

# Skill：使用 tpl2doc（本项目使用方法）

tpl2doc 是**低代码 Word/PPT 文档生成平台**：配置 YAML + Content 资料驱动，一键生成研究报告、标书、论文、答辩 PPT 等批量文档。

```
配置 YAML（声明变量） + Content/（image/ doc/ *.md 资料） ──► 数据 dict ──► 成品 .docx / .ppt / .pptx
```

## 1. 安装与命令入口

**技能包内置副本（推荐，可移植）**：技能包 `scripts/tpl2doc/` 内打包了 tpl2doc 项目本体，无需安装直接运行：

```bash
pip install -r ../scripts/tpl2doc/requirements.txt   # 首次使用装依赖
python ../scripts/tpl2doc/tpl2doc.py --help
```

**全局安装（本机长期使用）**：

```bash
cd 自动化程序制作
pip install -e .
```

获得全局命令 `tpl2doc`。也可 `PYTHONPATH=src` 后 `python src/cli.py` 运行。

> 本文以下命令统一写作 `tpl2doc`；技能包内置副本用 `python ../scripts/tpl2doc/tpl2doc.py` 代替，二者等价。
> 三个 skill（make-target / make-content / how-to-use）共享同一个 tpl2doc 入口，不重复实现脚本。
> 项目为三层架构：CLI（src/cli.py）→ 调度层（tpl2doc/api.py 对外 API）→ 底层（parser 解析 / builder 生成）。
> 运行环境：Windows + WPS Office（Word/演示组件，COM 驱动）。

## 2. 准备资料（Content 目录）

> ⚠ **重要**：制作自己的 Content 时，**不要直接修改 target 目录中的示例 Content**。请在其他位置单独创建一个 Content 目录，或将示例 Content 复制出来再修改。target 内的示例 Content 应保持原样，作为对照参考和后续其他主题的模板。

```
Content/
├── image/            # 图片（png/jpg/jpeg/gif/bmp/webp），按文件名匹配
├── doc/              # 文档（docx/doc/pptx/ppt），供 docx_insert / docx_source / pptx_insert / docx_table 使用
└── 作品介绍.md       # 文本资源（全目录只能有一个 .md）
```

md 只识别**标题**和**文本块**（代码块，语言标识符即 id），其余作注释：

````markdown
# 文档标题

## 摘要

```abstract
文本块内容，abstract 即文本 id。
空行保留为段落分隔；支持 abstract[1::2] 按行切片。
```
````

## 3. 准备模板与配置

- **模板**：Word（.doc/.docx）或 PPT（.ppt/.pptx）文档中把要动态填充的位置替换为 `{{ 变量名 }}`
- **配置**：`config.yaml`（也兼容 JSON 写法）声明每个变量的类型与来源

```yaml
template: template.docx        # 模板文件名；document_type 缺省时按扩展名自动推断
output_name: 输出文档名         # 可选：输出文件名（自动加扩展名）
formats:                       # 可选：命名格式表，变量用 format 引用
  body:
    font_name: 宋体
    font_size: 12
    line_spacing: 1.5
    alignment: justify
    first_line_indent: 2
  img_center:
    width_mm: 140
    alignment: center

variables:
  - jinja_var: doc_title
    type: text
    heading: { level: 1, index: 1 }
    format: doc_title
  - jinja_var: abstract
    type: text
    text_id: abstract
    format: body
  - jinja_var: img_bg
    type: image
    file: 背景.png
    format: img_center
  - jinja_var: analysis
    type: docx_insert
    file: 数据分析.docx
```

**变量类型一览**：

| 类型 | 作用 | 关键字段 |
|------|------|----------|
| `text` | 文本（md 文本块 id 或 heading 索引） | `text_id`（可带 `[start:stop:step]` 切片）或 `heading: {level, index}` |
| `image` | 图片（Content/image/ 按文件名） | `file`，样式 `width_mm` / `height_mm` 等 |
| `docx_insert` | 整篇插入 Content/doc/ 下的文档 | `file` |
| `docx_source` | 直接从 .docx 取文本/图片（不必抄进 md） | `kind: text`（`select` 段落 slice / `select_re` 正则）+ `kind: image`（`select` 内嵌图序号，0 起） |
| `pptx_insert` | PPT 模板中标记页替换为子演示文稿页 | `file`（.pptx/.ppt），可选 `start`/`end` 页码（1 起） |
| `docx_table` | 把 .docx 整张表格导出为图片插入 | `file` + `table`（表格序号，1 起） |

- 模板支持 `.doc` / `.docx` / `.ppt` / `.pptx`，`document_type` 缺省按扩展名自动推断，输出扩展名随模板
- 样式零默认：只应用 config 显式声明的属性，未声明属性保留模板原格式
- `outline_level`：大纲级别（文本/图片段落均支持），`1~9` 设为对应标题级（出现在导航窗格），`null` 或不设保持正文
- 可选变量：设置 `"optional": true` 后，对应资源（图片/文档）不存在时自动跳过，不报错（默认 `false`，资源必须存在）
- 表格内图片自动限宽：占位符在表格单元格中时，图片自动等比缩放到单元格宽度内，不会溢出

## 4. 三种生成方式

```bash
# ① 显式传参：模板 + 配置 + Content（-o 为目录，自动命名）
tpl2doc build -t 模板.docx -c 配置.yaml -C ./Content -o output/

# ② 注册 target（推荐）或直接传目录路径
tpl2doc targets add --name research_report --template 模板.docx --config 配置.yaml
tpl2doc targets add --name my_target --dir ./my_target        # 整体目录注册（含多文档）
tpl2doc build research_report -C ./Content -o output/

# ② 备选：不注册，直接传 target 目录路径（多文档一键全部）
tpl2doc build ./my_target -C ./Content -o output/

# ③ 数据 JSON：先导出再生成（调试/批量）
tpl2doc data -t 模板.docx -c 配置.yaml -C ./Content -o data.json
tpl2doc build --data data.json -o 报告.docx

# 跳过校验（仅调试用）
tpl2doc build … --no-validate
```

**输出覆盖策略**（单文件输出已存在时）：`~/.tpl2doc/config.toml` 的 `[defaults].overwrite` 控制：

- `prompt`（默认）：交互询问「是否覆盖？[y/N]」，y 覆盖，其他/回车取消生成
- `always`：直接覆盖不询问
- `never`：报错退出，拒绝覆盖

**输出命名**：`-o` 以 `.docx`/`.doc`/`.pptx`/`.ppt` 结尾=单文件；否则为输出目录（默认 `output/`），文件名按以下优先级自动生成：

- **单文档**：`config.output_name > Content 一级标题 > 单元名 > "output"`
- **多文档**：`config.output_name > 文档单元名 > Content 一级标题 > "output"`（文档单元名天然唯一，避免同名覆盖）

`output_name` 支持变量引用：`$heading.L.I`（第 L 级第 I 个标题）和 `$text.id`（文本块内容）。

**多文档 target**：target 目录下放子目录（每个 = 模板 + config，共享 Content）：

```bash
tpl2doc build my_target -C ./Content -o output/              # 一键产出全部
tpl2doc build my_target -C ./Content --doc 附录 -o output/    # 指定某个单元
```

根单元（单文档）与子单元（多文档）互斥；每个 target 可带 `README.md` 说明 Content 准备方式（可选）。

## 5. 常用命令

| 命令 | 作用 |
|------|------|
| `tpl2doc scan-template 模板.pptx` | 提取模板所有 `{{ var }}`（doc/docx/ppt/pptx 均可） |
| `tpl2doc parse-md 报告.md` | Markdown → 标题/文本块 JSON |
| `tpl2doc data -t … -c … -C … -o d.json` | 仅解析，导出数据 JSON |
| `tpl2doc data -T my_target -C ./Content -o data/` | target 模式（多份 JSON） |
| `tpl2doc validate -T my_target -C ./Content` | target 模式逐文档校验 |
| `tpl2doc build … --no-validate` | 跳过校验直接生成（仅调试用） |
| `tpl2doc targets list / add / remove / update / export` | target 管理 |
| `tpl2doc targets export <name> -o 包.zip` | 一键导出 target 为 zip（`--no-zip` 导出目录） |
| `tpl2doc hardware-table 硬件清单.docx -o 处理后.docx` | 硬件表格预处理 |
| `tpl2doc table-img 数据分析.docx --table 1 -o 表1.png` | 导出 docx 表格为图片 |

推荐流程：先 `validate` 校验 → `data` 看解析 → `build` 出稿。

## 6. 相关 skill

- `make-target`：把一份完整 Word 文档做成 target
- `make-content`：按 config + 示例制作新主题的 Content

## 常见问题

- 校验失败 / 占位符找不到 → `scan-template` 对比变量
- 文本块不存在 / 标题索引越界 → `parse-md` 查看实际结构
- 图片找不到 → 确认文件名与 `file` 精确一致（扩展名自动回退，但不支持模糊匹配）；若该图片为可选，在变量中加 `"optional": true` 即可跳过
- 多个 md 报错 → Content 目录只允许一个 `.md`
- 缩进不对 → `first_line_indent`（0 不缩进，2 缩两字符）。若设为 0 仍显示缩进，检查模板段落是否通过字符单位设置缩进（WPS 中文文档常见），此问题已修复
- 大纲级别 → `outline_level`（`1~9` 标题级，`null`/不设 正文级），文本和图片段落均支持
- 表格内图片溢出 → 占位符在表格单元格中时图片会自动限宽；若仍溢出，检查模板表格列宽是否过小或为自适应布局
- 输出无法覆盖 → 单文件输出会按 `[defaults].overwrite` 策略询问/报错；也可删除目标文件后重新生成
