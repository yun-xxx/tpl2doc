# 更新日志

本项目遵循 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/) 格式，版本号遵循 [Semantic Versioning](https://semver.org/lang/zh-CN/)。

## [1.0.1] - 2026-08-16

### Added

- **docx_table 变量类型 + table-img 命令**：把 `Content/doc/` 下 `.docx` 的整张表格导出为图片插入（含单元格内图片/进度条，WPS `CopyAsPicture` → 剪贴板原生 PNG 直读，零新依赖）——新增 `builder/table_exporter.py`，Word 生成复用现有 KWPS、PPT 生成临时启动；解析层 python-docx 预校验表格序号；导出后清空剪贴板；调度层新增 `api.export_table_image()`，CLI 新增 `tpl2doc table-img <docx> --table N -o out.png`；答辩PPT 页 8/9 接入（页 8 表格+统计图+题目、页 9 三张统计图，`docx_source` + `docx_table`）
- **pptx_insert 变量类型**：PPT 版 docx_insert——模板中留一页独占整页放 `{{ var }}` 标记，生成时用 `Slides.InsertFromFile` 在标记页位置插入 `Content/doc/` 下子演示文稿（.pptx/.ppt）的指定页（`start` / `end` 限页码，1 起，缺省全部），随后删除标记页；插入页保留源文件版式，视为成品（不参与文本替换 / 占位符清理 / 残留检查）；`optional: true` 且文件不存在时跳过（标记页一并删除）；Word 模板校验报错（与 PPT 不支持 `docx_insert` 对称）
- **docx_source 变量类型**：直接从 `Content/doc/` 的 `.docx` 提取文本与图片（不必抄进 md 文本资料）——`kind: text` 按 `select`（段落 slice，0 起）或 `select_re`（正则）提取段落文本（可组合：先正则过滤再切片）；`kind: image` 按内嵌图序号提取图片（含表格内图，一次一张）；解析后归一为 text/image 变量，Word 与 PPT 模板均可用；图片以 `image_blob` 字节流传递，渲染时物化临时文件、插入后删除（无磁盘残留）；仅支持 `.docx`
- **PPT（演示文稿）模板支持**：新增 `builder/ppt_builder.py`（PptBuilder，五阶段）与 `ppt_com.py`（WPS 演示 KWPP 通用工具），模板支持 `.ppt` / `.pptx`；`document_type` 缺省时按模板扩展名自动推断（doc/docx/ppt/pptx）；占位符替换（Characters 子范围 + Text 赋值，多行 `\r` 分段）、图片原位替换（`Shapes.AddPicture`）、占位符自身格式回放（与 Word 版格式继承语义一致）；`docx_insert` 在 PPT 模式校验报错；target / 多文档体系与 Word 共用（Word 与 PPT 单元可混搭一键生成）；`scan-template` 对 PPT 模板走 COM 扫描（零新依赖）
- **.doc 格式模板支持**：config 新增 `document_type` 字段（`"doc"` / `"docx"`，默认 `"docx"`），输出扩展名随模板格式动态确定；`.doc` 表格合并单元格兼容（try/except 跳过）
- **outline_level 大纲级别**：`formats` 与变量内联均支持 `outline_level`（1~9 标题级，出现在导航窗格），文本与图片段落均生效
- **外接 target 仓库**：`~/.tpl2doc/config.toml` 配置 `[[repositories]]`（本地目录或 git 地址，可多个），git 仓库自动 clone/pull 到 `~/.tpl2doc/repos/<仓库名>/`；`targets add/remove/update/export` 直接操作仓库

### Changed

- **配置文件格式 JSON → YAML**：`config.json` 改为 `config.yaml`，支持注释与缩进结构，可读性大幅提升；依赖新增 `PyYAML`；`-c` 参数、target 目录校验、register 均按 `config.yaml` 处理
- **内置 target 改为外接仓库**：删除内置 target（`src/tpl2doc/targets/`）与用户注册机制（`~/.tpl2doc/targets/`）；未配置仓库时使用仓库的操作（build target 名、targets 子命令）报错退出（检查点），目录直读与方法一不受影响；`targets remove --force` 语义移除（仓库 target 均可直接删除）
- **样式合并改为零默认**：不再注入内置全局默认样式，只应用 config 显式声明的属性，未声明属性保留模板原格式
- 图片渲染改为 Find 精确定位占位符（修复段落重建导致的格式继承 bug）；`first_line_indent=0` 双清零（`CharacterUnitFirstLineIndent`）
- `build` 默认输出路径取 `config.toml` 的 `[defaults].output`（未设置时 `output/`）
- 多文档 target 目录直读修复：`build_target_documents` 支持外部传入已解析 target 信息，避免二次查询触发检查点

### Removed

- 内置 target `research_report` / `research_report_multi`（改由外接仓库提供）
- `~/.tpl2doc/targets/` 用户注册机制

## [0.3.0] - 2026-08-07

### Added

- **builder 底层更换为 WPS COM**：生成引擎由 python-docx / docxtpl / docxcompose 改为 win32com 驱动 WPS Office（`KWPS.Application`），拆分 `wps_utils` / `validator` / `text_replacer` / `image_renderer` / `docx_composer` / `document_builder` 六个模块；`DocumentBuilder(template, data, output)` 接口不变，调度层 / api / cli 零改动
- **多文档 target 目录直读**：`TargetManager.read_target_dir()`，`build <目录路径> -C ... -o ...` 无需先 `targets add`
- **output_name 变量语法**：支持 `$heading.L.I`（第 L 级第 I 个标题）、`$text.id`（文本块全文）
- **多文档命名优先级**：`output_name > document > doc_title > output`（document 是子目录名，天然唯一，避免同名覆盖）
- **optional 变量**：`image` / `docx_insert` 支持 `"optional": true`，资源缺失时跳过该变量而非报错
- **target 更新/删除**：新增 `targets update`、`targets remove --force`（删除内置 target 需用户明确批准）
- **内置多文档 target `research_report_multi`**：三单元（开题报告 / 研究报告 / 研究日志）共享一份 Content，研究报告 output_name 用 `$heading.1.1` 演示

### Changed

- 依赖：`pyproject.toml` / 技能包 `requirements.txt` 改为 `python-docx + pywin32 + lxml`，移除不再使用的 `docxtpl` / `docxcompose` / `Pillow`
- 内置 `research_report`：图片重命名清理（去掉 `(1)(2)(3)(4)` 前缀）、3 张可选图（`optional: true`）、修复 `img_make_5/6/8` 重复指向同一图片的脏数据
- `content_loader.find_file` 移除 Jaccard 字符相似度模糊匹配，只保留精确匹配 + 扩展名回退
- 技能包同步至 1.2.0；WPS 方案依赖 **Windows + 已安装 WPS Office**

### Fixed

- 文本替换避开目录 / TOC 中同名占位符导致正文替换丢失（`_find_jinja_paragraph` → `_find_jinja_paragraphs`）
- WPS `SaveAs` 相对路径报错 0x80070002 → 模板与输出路径统一转绝对路径
- WPS 表格单元格内多行文本替换后占位符残留 → 先 `Find` 收窄到占位符本体（排除 `\x07` 单元格标记）再替换
- 表格内占位符被重复替换两遍 → `find_var_paragraphs` 按字符位置去重
- 版本号漂移修复（`__version__` 0.1.0 → 0.3.0）

## [0.2.0] - 2026-08-04

### Added

- **三层架构**：CLI 层（`src/cli.py`，只做参数转发）→ 调度层（`tpl2doc/`，对外 API 唯一入口）→ 底层（`tpl2doc/parser/` 解析模块 + `tpl2doc/builder/` 生成模块，互不通信）；外部无法越过调度层访问底层
- **多文档 target**：target 目录下细分文件夹（每个子目录 = 模板 + config.json），共享同一 Content；根单元（单文档）与子单元（多文档）互斥；一键产出全部或 `--doc <文档名>` 指定单个
- **输出命名规则**：`-o` 支持目录输出，文件名按 `config.output_name > Content 一级标题 > 单元名` 自动生成（兼容 `.docx` 结尾的单文件输出）
- **target 说明文档**：target 目录可带 `README.md`（如何准备 Content + 特殊要求），可选
- **target 导出**：`tpl2doc targets export <name>` 一键导出 zip（`--no-zip` 导出目录），zip 内顶层为 `<name>/` 解压即用；配套 `targets add --dir` 整体目录注册，形成「导出 → 搬运 → 注册」闭环

### Changed

- 目录重组：`docx_auto_toolkit/` 拆分为 `tpl2doc/parser/`（解析）+ `tpl2doc/builder/`（生成），异常统一到 `tpl2doc/errors.py`；`tpl2doc_targets/` → `tpl2doc/targets/`；CLI 移至 `src/cli.py`（`console_scripts` 同步更新）
- 调度层 `api.py` 新增：`register_target_dir` / `build_target_documents` / `generate_documents` / `generate_target_all` / `export_target` / `validate` / `validate_target`
- CLI 新增：`build --doc`、`data -T`、`validate -T`、`targets export`、`targets add --dir`

### Fixed

- 修复文本替换时段落级格式从未生效的问题：`text_replacer._set_para_format` 此前只定义未调用，导致对齐 / 行距 / 首行缩进等配置不生效、文档格式完全取决于模板段落
- 修复 `first_line_indent: 0` 无法取消模板自带缩进的问题：替换时显式移除段落 `w:firstLine` / `w:firstLineChars` 属性（此前模板段落自带的 2 字符首行缩进会一直被保留）

### Changed

- `docs/快速开始.md` 扩充重写为 `docs/使用指南.md`（含端到端详细教程），删除 `架构书-v4.md`，README 文档链接同步更新

## [0.1.0] - 2026-08-02

### Added

- **整体重构为 tpl2doc 低代码平台**：代码统一收拢至 `src/`（核心引擎 `docx_auto_toolkit` + 接入层 `tpl2doc` + 插件层 `tpl2doc_targets`）
- **CLI 全局命令**：通过 `pyproject.toml` 的 `console_scripts` 注册 `tpl2doc`，子命令 `build` / `data` / `scan-template` / `parse-md` / `validate` / `targets` / `hardware-table`
- **三种使用方式**：① 显式传参（`-t` 模板 + `-c` 配置 + `-C` Content）② 注册 target + Content ③ 直接使用数据 JSON
- **target 插件系统**：注册 / 删除 / 列出 API，内置与用户目录（`~/.tpl2doc/targets/`）双源发现
- **Content 规范**：`image/`（图片按文件名匹配）、`doc/`（文档按文件名匹配）、唯一 `.md` 文本资源（标题 + 文本块）
- **markdown_parser**：Markdown → 标题 / 文本块 / 行级索引 / 归属；文本块 id 即代码块语言标识符，支持 Python slice 行切片（如 `abstract[1::2]`）
- **data_builder 解析引擎**：配置 + Content → 数据 dict；heading 归一为 text（`level` + `index` 定位标题）；样式合并（内置默认 < `formats[format]` < 变量内联）
- **document_builder 生成引擎**：只认数据 dict，五阶段生成（文本 → 图片 → 子文档 → 残留检查）
- **内置 target `research_report`**：研究报告类模板（35 变量），`tpl2doc build research_report -C ... -o ...` 一键出稿
- **hardware-table 工具**：硬件清单 docx 预处理（匹配 / 补功能 / 加序号），产物作为普通 `docx_insert` 使用
- **对外 Python API**：`tpl2doc.api`（`build_data` / `generate` / `register_target` / `generate_target` / 内部工具接口）
- **文档**：README、`docs/`（快速开始 / 架构设计 / 插件开发指南）
- **测试**：32 个测试（核心回归、解析器、data_builder、CLI 与 target 管理）全部通过

### Changed

- 代码迁移并更名：
  - `json_extractor` → `markdown_parser`
  - `context_builder` → `data_builder` + `content_loader`
  - `hardware_extractor` → `hardware_table`（参数化，去除配置文件依赖）
  - `main.py` → `tpl2doc/cli.py`
- **文本段范围语义**：由按段 `range` 改为按行 + Python slice 语法（`text_id` 直接带 `[start:stop:step]`）
- **heading 类型**：由独立类型并入 `text`（用 `heading: {level, index}` 定位）
- **数据 JSON 形态**：默认内部 dict 不落盘，`tpl2doc data` 命令可显式导出调试
- 旧目录（`v2/`、`docx-auto-toolkit/`）归档至 `archive/`

### Fixed

- 消除 PIL `DecompressionBombWarning`：图片像素上限提升至 2 亿像素
- 测试在 pytest 模式下自动准备环境（模块级初始化），避免因目录残留导致误判
