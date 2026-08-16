# tpl2doc — 低代码 Word / PPT 文档自动化生成平台

以 **docx-auto-toolkit** 为核心引擎，通过「**配置 YAML + Content 资料**」驱动，一键生成研究报告、标书、论文、演示文稿等批量 Word / PPT 文档。

```
配置 YAML（声明变量，支持注释）  +  Content/（image/ doc/ *.md 资料）  ──►  数据 dict  ──►  成品 .docx / .pptx
```

## 特性

- **WPS COM 生成底层**：win32com 驱动 WPS Office 原地生成（文本 / 图片 / 子文档），支持 Word（`.doc/.docx`）与 PPT 演示文稿（`.ppt/.pptx`），需 Windows + 已安装 WPS
- **三种使用方式**：显式传参 / 注册 target / 直接数据 JSON
- **多文档 target**：target 目录下细分文件夹，每个文件夹 = 模板 + config；一键产出全部，或 `--doc` 指定单个；目录路径可直接生成，无需先注册
- **输出自动命名**：`-o` 为输出目录，文件名默认取 Content 一级标题（config `output_name` 可覆盖，支持 `$heading.L.I` / `$text.id` 变量语法）
- **optional 变量**：图片 / 子文档可标记可选，资源缺失时跳过不报错
- **target 导出**：一键导出 zip（或 `--no-zip` 目录），可整体搬运到其他电脑
- **Content 规范**：`image/`（图片，文件名匹配）、`doc/`（文档，文件名匹配）、一个 `.md`（标题 + 文本块匹配）
- **文本块 id 索引**：md 代码块语言标识符即文本索引，支持 Python slice 语法（`abstract[1::2]`）
- **heading 归一**：标题也是 text 变量，用「第几个几级标题」定位
- **三层架构**：CLI 层（只传参）→ 调度层（对外 API）→ 底层（解析 / 生成，互不通信）

## 安装

**环境要求**：Windows 10/11 + 已安装 WPS Office（Word 模板用 WPS 文字，PPT 模板用 WPS 演示，COM 驱动）+ Python 3.9+。

```bash
pip install -e .        # 开发模式（代码改动即时生效）
# 或
pip install .           # 普通安装
```

依赖：python-docx、pywin32、lxml、PyYAML（`pyproject.toml` 自动安装）。

**不想安装 Python 依赖？** 下载发行版（Releases / 发行版）中的 **tpl2doc-skill-pack** zip，解压拷贝到 AI 助手的技能目录即可被识别使用，技能包内含引擎打包副本（`scripts/tpl2doc/`，免安装直接运行）。

## 快速上手

### Content 目录规范

```
Content/
├── image/            # 图片资源，按文件名匹配（支持子目录分层，任意层级）
│   ├── 背景.png
│   ├── 硬件连接图.png
│   └── 硬件/传感器/连接图.png   # 子目录中的图片：file 写 "硬件/传感器/连接图.png"
├── doc/              # 文档资源，按文件名匹配（同样支持子目录）
│   ├── 数据分析.docx
│   └── 硬件清单.docx
└── 作品介绍.md       # 文本资源（唯一 .md）
```

md 文本块语法（语言标识符即文本 id，非标题非文本块内容可作注释）：

```markdown
# 基于Arduino nano的银发老人夜间安全监护的设计与应用

## 摘要

```abstract
第一段摘要文字。

第二段摘要文字。
```

（这里是注释，不参与匹配）
```

### 配置 YAML

```yaml
# 每个 target 目录下必须命名为 config.yaml
template: template.docx          # 模板文件名（.doc/.docx 为 Word，.ppt/.pptx 为 PPT）
# document_type 可不写：按模板扩展名自动推断（doc/docx/ppt/pptx）；也可显式声明
document_type: docx

formats:                          # 命名格式表：变量用 format 引用
  doc_title:
    font_size: 20
    bold: true
    alignment: center
    first_line_indent: 0
  body:
    font_size: 12
    line_spacing: 1.5
    alignment: justify
    first_line_indent: 2

variables:                        # 变量映射：模板 {{ var }} ← Content
  - jinja_var: doc_title
    type: text
    heading: {level: 1, index: 1}
    format: doc_title
  - jinja_var: abstract
    type: text
    text_id: abstract[1::2]
    format: body
  - jinja_var: img_bg
    type: image
    file: 背景.png
    format: img_center
  - jinja_var: analysis
    type: docx_insert
    file: 数据分析.docx
  - jinja_var: survey
    type: docx_source          # 直接从 docx 取文本/图片，不必抄进 md
    kind: text                 # text（缺省）| image
    file: 数据分析.docx
    select: "0:19:6"           # 文本：段落序号 slice（0 起，stop 不包含）
    # select_re: "^\\d+\\."    # 或正则匹配段落（可与 select 组合）
    format: body
```

- `text`：`text_id`（可带 slice，按行切片）或 `heading`（level + index 定位标题）
- `image` / `docx_insert`：`file` 按文件名在 `image/`、`doc/` 中匹配（支持扩展名回退；也支持**子目录相对路径**如 `硬件/连接图.png`，以及完整路径）
- `docx_source`：`file` 指向 `doc/` 下的 `.docx`（仅支持 .docx），`kind: text` 按 `select`（段落 slice）或 `select_re`（正则，可组合：先正则过滤再切片）提取段落文本；`kind: image` 的 `select` 为内嵌图序号（0 起，含表格内图，一次一张）。解析后归一为 text/image 变量，Word 与 PPT 模板均可用；`optional: true` 且文件不存在时跳过
- `pptx_insert`（PPT 版 docx_insert）：`file` 指向 `doc/` 下的子演示文稿（.pptx/.ppt），模板中留一页只放 `{{ var }}` 标记，生成时把子文件的指定页（`start` / `end` 限页码，1 起，缺省全部）插入标记页位置并删除标记页；插入页视为成品，不参与替换与残留检查；`optional: true` 且文件不存在时跳过（标记页一并删除）
- `docx_table`：`file` 指向 `doc/` 下的 `.docx`，`table` 为表格序号（1 起），生成时用 WPS CopyAsPicture 将**整张表格（含单元格内图片/进度条）导出为图片**插入占位符位置（Word/PPT 均支持，样式与 image 一致）；也支持 CLI 单独导出（`tpl2doc table-img 数据分析.docx --table 1 -o 表1.png`）；`optional: true` 且文件/表格不存在时跳过
- 样式合并：`formats[format]` < 变量内联字段；未显式声明的属性不注入默认值（零默认），保留模板原格式；支持 `outline_level`（1~9 标题级）

### PPT 模板（.ppt/.pptx）

模板为 WPS 演示文稿时（`template: template.pptx`，`document_type` 自动推断为 `pptx`）：

- 占位符写在**文本框/占位符形状**中：`{{ 变量名 }}`，文本替换支持多行（段落自动拆分）
- 替换后新文本**继承占位符自身格式**（字号/字体/加粗/颜色/对齐，与 Word 版语义一致），config 显式声明的格式再覆盖
- `image` 变量要求占位符**独占一个形状**（形状内只有 `{{ 变量名 }}`）：图片原位替换该形状（按 `width_mm` / `height_mm` 缩放）
- `pptx_insert` 变量：模板中留一页**独占整页**放 `{{ 变量名 }}` 标记，生成时在标记页位置插入 `Content/doc/` 下子演示文稿的幻灯片（`start` / `end` 限页码），并删除标记页；插入页保留源文件版式，视为成品不参与替换
- `docx_insert` 在 PPT 模式下**不支持**（校验会明确报错，与 Word 不支持 `pptx_insert` 对称）
- PPT 无首行缩进 / 大纲级别 / 行距倍数语义，这些格式字段在 PPT 模式下忽略

### 三种用法

```bash
# 方法一：显式传参（模板 + 配置 + Content）
tpl2doc build -t 模板.docx -c 配置.yaml -C ./Content -o output/

# 方法二：注册 target + Content（target 已含模板与配置）
tpl2doc build research_report -C ./Content -o output/

# 方法三：直接使用数据 JSON
tpl2doc build --data data.json -o 报告.docx
```

> `-o` 以 `.doc/.docx/.ppt/.pptx` 结尾为单文件输出（兼容旧用法）；否则视为**输出目录**（默认 `output/`），文件名按 `config.output_name > Content 一级标题 > 单元名` 自动生成，扩展名由模板格式决定。

### 多文档 target（目录结构）

```
my_target/
├── README.md          # 可选：如何准备 Content + 特殊要求
├── Content/           # 共享资料
└── 子目录 = 文档单元（各含 template.docx/.doc/.pptx/.ppt + config.yaml）
    ├── 报告/          # Word 单元
    ├── 附录/          # Word 单元
    └── 汇报/          # PPT 单元（template.pptx）——Word 与 PPT 单元可混搭
```

```bash
tpl2doc build my_target -C ./Content -o output/              # 一键产出全部
tpl2doc build my_target -C ./Content --doc 附录 -o output/    # 指定某个单元
tpl2doc targets add --name my_target --dir ./my_target        # 整体目录注册
```

### 常用命令

```bash
tpl2doc scan-template 模板.pptx          # 提取模板所有 {{ var }}（doc/docx/ppt/pptx）
tpl2doc parse-md 作品介绍.md -o md.json  # Markdown → 结构化 JSON
tpl2doc data -t … -c … -C … -o d.json   # 仅解析，导出数据 JSON
tpl2doc data -T my_target -C ./Content -o data/   # target 模式（多份 JSON）
tpl2doc validate -T my_target -C ./Content        # target 模式校验
tpl2doc targets list                     # 列出所有 target
tpl2doc targets add --name my --template 模板.docx --config 配置.yaml
tpl2doc targets add --name my --dir ./my_target    # 整体目录注册
tpl2doc targets update --name my --dir ./my_target # 更新仓库中的 target（先删再注册，破坏性操作）
tpl2doc targets remove --name my
tpl2doc targets remove --name my                   # 删除仓库中的 target（均可直接删除）
tpl2doc targets export --name my -o my.zip         # 导出 zip（--no-zip 导出目录）
tpl2doc hardware-table 硬件清单.docx -o 处理后.docx   # 硬件表格处理工具
tpl2doc table-img 数据分析.docx --table 1 -o 表1.png   # 导出 docx 表格为图片（整表含进度条）
```

## target 仓库（外置）

target 无内置，全部来自**外接仓库**，通过 `~/.tpl2doc/config.toml` 配置（本地目录或 git 地址，git 仓库自动 clone/pull 到 `~/.tpl2doc/repos/`）：

```toml
[defaults]
output = "output/"                      # 可选：默认输出目录
overwrite = "prompt"                    # 可选：输出文件已存在时 prompt=询问（默认）/ always=直接覆盖 / never=报错退出

[[repositories]]
name = "local"
url = "C:/path/to/target-repo"          # 本地目录

[[repositories]]
name = "shared"
url = "https://github.com/user/tpl2doc-targets.git"   # git 仓库
```

- `tpl2doc build <target名> -C ./Content -o output/` 与 targets 各子命令均需已配置仓库（检查点），未配置会报错提示
- `tpl2doc build <target目录> -C ...`（目录直读）与方法一不依赖仓库，不配置也能用
- 多仓库按配置顺序合并，同名 target 先配置的仓库优先

## Python API（调度层唯一入口）

```python
from tpl2doc.api import (
    build_data, generate, register_target, register_target_dir,
    generate_target, generate_target_all, export_target,
)

# 方法一
data = build_data("配置.yaml", "./Content")
generate(data, output="报告.docx")

# 方法二（单文档）
register_target("my_target", "模板.docx", "配置.yaml")
generate_target("my_target", "./Content", output="报告.docx")

# 方法二（多文档 target：一键全部 / 指定单个）
register_target_dir("my_target", "./my_target")
generate_target_all("my_target", "./Content", output_dir="output/")
generate_target_all("my_target", "./Content", output_dir="output/", document="附录")

# 方法三
generate("data.json", output="报告.docx")

# 导出 target（zip / 目录）
export_target("my_target", output="my_target.zip")
```

## 目录结构（三层架构）

```
├── pyproject.toml          # 构建配置 + tpl2doc 命令
├── src/
│   ├── cli.py              # CLI 层：只做参数解析/打印，不写逻辑
│   └── tpl2doc/           # 调度层：对外 API 唯一入口
│       ├── api.py          #   对外 API（解析/生成/校验/target 管理/导出）
│       ├── target_manager.py / content_loader.py / hardware_table.py / errors.py
│       ├── ppt_com.py      #   PPT（WPS 演示 COM）通用工具：遍历/定位/常量
│       ├── parser/         #   底层 · 解析模块（data_builder / markdown_parser / ...）
│       └── builder/        #   底层 · 生成模块（WPS COM）
│           ├── document_builder.py   # Word 构建器（KWPS 文字，五阶段）
│           ├── ppt_builder.py        # PPT 构建器（KWPP 演示，五阶段）
│           ├── text_replacer.py / image_renderer.py / docx_composer.py
│           ├── validator.py / wps_utils.py
│       （无 targets/ —— target 全部外置于仓库，见上）
├── examples/               # 示例（本地，不入库）
├── docs/                   # 文档
└── skills/                 # 配套 Skill（本地，不入库）
```

## 文档

- [使用指南](docs/使用指南.md)：从零到出稿的详细教程
- [插件开发指南](docs/插件开发指南.md)：如何做一个新 target / 扩展文档类型
- [更新日志](CHANGELOG.md)：版本变更记录

## 配套 Skill（skills/）

一个可整体移动到**任意电脑**的技能包：内含 3 个 skill + tpl2doc 项目本体打包副本（`scripts/tpl2doc/`，3 个 skill 共享这一个可执行入口，不重复实现脚本）。加载方式：把 `skills/` 内容拷入 AI 助手的技能目录即可被识别。

| Skill | 用途 |
|-------|------|
| `make-target` | 根据完整 Word 文档制作 target（主动询问保留/替换，产出原稿与模板两份文档对比） |
| `make-content` | 根据 config.yaml 与示例制作新主题的 Content |
| `how-to-use` | 本项目使用方法介绍 |

技能包结构、共享机制与移动方式见 [`skills/README.md`](skills/README.md)。也可直接下载发行版（Releases / 发行版）中的 `tpl2doc-skill-pack-<版本>.zip`，解压即用。

## License

MIT
