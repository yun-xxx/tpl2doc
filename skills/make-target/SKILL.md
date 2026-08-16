---
name: tpl2doc-make-target
description: 根据一份完整的 Word 文档制作 tpl2doc target（模板 template.docx + 配置 config.yaml + 示例 Content）。当用户说"把这份文档做成模板/做一个 target/让这份文档能动态生成"时使用。必须主动询问用户哪些内容保留、哪些替换，最终产出「原稿」与「模板」两份完整文档供对比。
---

# Skill：制作一个 tpl2doc target

本 skill 指导如何把一份**完整的 Word 文档**变成 tpl2doc 的 target——之后只需准备资料（Content），一条命令即可批量生成同结构文档。

**核心原则**：制作前必须与用户逐章确认「哪些保留、哪些替换」，产出**原稿.docx 与 模板.docx 两份完整文档**放同一目录，便于对比检查差异。

**技能包共享入口**：本技能包（make-target / make-content / how-to-use）**不重复实现脚本**，三个 skill 共用同一个可执行入口——`scripts/tpl2doc/` 里打包了 tpl2doc 项目本体：

```bash
python ../scripts/tpl2doc/tpl2doc.py <子命令> ...    # 技能包内副本（免安装，可移植到任意电脑）
tpl2doc <子命令> ...                                # 本机已安装时也可直接用（效果相同）
```

> 本文以下命令统一写作 `tpl2doc`，实际执行时用技能包内副本或已安装的 `tpl2doc` 均可。
> 技能包副本首次使用前：`pip install -r ../scripts/tpl2doc/requirements.txt`。

## 0. 前置

技能包内副本可直接运行（免安装）：

```bash
python ../scripts/tpl2doc/tpl2doc.py --help
```

## 1. target 最终产出文件清单

制作完成后，target 目录的完整结构如下（`↓` 标注的为制作步骤中依次产出的文件）：

```
my_target/                          ← target 根目录（名称自定义，建议英文小写）
│
├── README.md                       ← 可选：本 target 的 Content 准备指南（见第 6 步）
│
├── 原稿.docx                       ← 第 3 步 ↓ 原始文档，一字不改（对照基准）
├── template.docx                   ← 第 3 步 ↓ 模板：替换位置换成 {{ 变量名 }}
├── config.yaml                     ← 第 4 步 ↓ 变量配置：声明每个变量的类型、来源、样式
│
├── Content/                        ← 第 5 步 ↓ 示例资料（规则强制，每个 target 必须包含）
│   ├── image/                      ←   config 中所有 image 变量的图片文件
│   ├── doc/                        ←   config 中所有 docx_insert 变量的文档文件
│   └── 作品介绍.md                  ←   文本资源（唯一 .md，含标题和文本块）
│
└── [子单元目录/]                    ← 可选：多文档 target 时存在（根单元与子单元互斥）
    ├── template.docx
    └── config.yaml
```

**根单元与子单元互斥**：单文档直接在根目录放 template.docx + config.yaml；多文档则在子目录中各放一套，共享同一个 Content。

---

## 2. 收集输入（先问清楚）

向用户确认：

1. **完整文档路径**（必须）
2. **target 名称**（建议英文小写，如 `research_report`）
3. **文档用途 / 主题**（一份文档可用于哪些场景，判断哪些是固定内容）

---

## 3. 逐章询问「保留 / 替换」（必做）

打开完整文档，**逐章/逐段**向用户确认：

| 询问点 | 选项 | 说明 |
|--------|------|------|
| 这段内容？ | 保留 / 替换 | 保留 = 原样固定；替换 = 变成 `{{ 变量 }}` |
| 替换成什么类型？ | 文本 / 图片 / 文档插入 / 取 docx 文本图 / 插子演示文稿 / 表格导出图 | 对应 `text` / `image` / `docx_insert` / `docx_source` / `pptx_insert` / `docx_table` |
| 文本从哪取？ | 文本块 id / 标题索引 | md 中 ` ```id ` 代码块，或「第几个几级标题」 |
| 图片/文档文件名？ | 文件名 | 放 `Content/image/`、`Content/doc/` |
| 样式？ | 字体/字号/加粗/对齐/行距/缩进 | 统一走 `formats` 命名格式 |

把用户的答复整理成一份「变量清单」，生成前给用户过目。

---

## 4. 制作原稿.docx 与 template.docx

在 target 目录下产出两份**完整可打开**的文档：

- **原稿.docx**：原始文档，一字不改（对照基准）
- **template.docx**：动态模板，仅把"替换"位置换成 `{{ 变量名 }}`，其余与原文一致

制作要点：
- 模板只动「替换」位置：删除原文字 → 放 `{{ 变量名 }}`；保留位置不动
- 变量名用字母开头：`{{ doc_title }}`、`{{ abstract }}`、`{{ img_bg }}`
- 完成后**提取模板全部变量**，与变量清单核对：

```bash
python ../scripts/tpl2doc/tpl2doc.py scan-template my_target/template.docx
```

---

## 5. 编写 config.yaml

按「变量清单」编写配置（AI 按下面规范直接生成 JSON，无需脚本）：

```json
{
  "template": "template.docx",
  "output_name": "报告名",
  "formats": {
    "doc_title":  { "font_size": 20, "bold": true, "alignment": "center", "first_line_indent": 0 },
    "h2":         { "font_size": 16, "bold": true, "alignment": "left",  "first_line_indent": 0 },
    "body":       { "font_size": 12, "line_spacing": 1.5, "alignment": "justify", "first_line_indent": 2 },
    "img_center": { "width_mm": 140, "alignment": "center" }
  },
  "variables": [
    { "jinja_var": "doc_title", "type": "text", "heading": { "level": 1, "index": 1 }, "format": "doc_title" },
    { "jinja_var": "abstract",  "type": "text", "text_id": "abstract", "format": "body" },
    { "jinja_var": "img_bg",    "type": "image", "file": "背景图.png", "format": "img_center" },
    { "jinja_var": "img_extra", "type": "image", "file": "额外图.png", "format": "img_center", "optional": true },
    { "jinja_var": "data_table","type": "docx_insert", "file": "数据表.docx" }
  ]
}
```

配置要点：
- `text_id` 可带切片：`abstract[1::2]`（按行）
- `heading` 用「第几个几级标题」定位
- 样式零默认：只应用 config 显式声明的属性，未声明属性保留模板原格式
- `"optional": true`：可选变量，资源（图片/文档）不存在时自动跳过，不报错（默认 `false`）
- config 顶层可加 `"output_name": "报告名"` 覆盖默认输出文件名。支持 `$heading.L.I`（取标题文本）和 `$text.id`（取文本块内容）两种变量引用

---

## 6. 制作示例 Content（规则强制）

**每个 target 必须包含示例 Content 目录**，保证 `tpl2doc build` 开箱可验证。

### 6.1 文本资源（作品介绍.md）

按变量清单写 md，结构必须满足所有 `heading` 索引和 `text_id` 引用：

````markdown
# 文档标题（一级标题，对应 heading: {level:1, index:1}）

## 摘要
```abstract
摘要文本块，对应 text_id: "abstract"。
空行保留为段落分隔。
```
````

- 标题层级满足所有 `heading: {level, index}`：`level` 决定几个 `#`，`index` 决定该级别第几个
- 每个 `text_id` 对应一个 ` ```id ` 代码块
- 切片场景需保证行数足够
- **非标题、非代码块的内容（普通段落、注释、分隔线）一律被解析器忽略**，可放心写备注

### 6.2 图片与文档

- 图片放入 `Content/image/`，文件名（含扩展名）与 config 的 `file` **精确一致**
- 文档放入 `Content/doc/`，同理
- 找不到精确文件时，扩展名会自动回退（`a.png` ↔ `a.jpg`）
- 暂时缺失的资源标记 `"optional": true` 可跳过

### 6.3 README.md（可选但推荐）

在 target 根目录放 `README.md`，向后续使用 `make-content` 的人说明：
- 本 target 的 Content 需要哪些特殊素材
- 图片/文档的命名规范或数量要求
- 注意事项或常见问题

---

## 7. 校验与生成验证

```bash
# 校验（不生成）
python ../scripts/tpl2doc/tpl2doc.py validate -t my_target/template.docx -c my_target/config.yaml -C my_target/Content
python ../scripts/tpl2doc/tpl2doc.py validate -T my_target -C my_target/Content      # 多文档 target 模式

# 出稿验证（-o 为目录自动命名）
python ../scripts/tpl2doc/tpl2doc.py build -t my_target/template.docx -c my_target/config.yaml -C my_target/Content -o my_target/output/
python ../scripts/tpl2doc/tpl2doc.py build my_target -C my_target/Content -o output/   # 多文档一键全部
python ../scripts/tpl2doc/tpl2doc.py build my_target -C my_target/Content --doc 报告 -o output/
```

检查输出：无残留 `{{ }}`、标题/正文/图片/子文档齐全、样式符合预期。

---

## 8. 注册 / 更新 / 导出 target（可选）

```bash
# 整体目录注册（推荐：含 Content / 多文档单元）
python ../scripts/tpl2doc/tpl2doc.py targets add --name my_target --dir my_target
# 或单模板注册
python ../scripts/tpl2doc/tpl2doc.py targets add --name my_target --template my_target/template.docx --config my_target/config.yaml

# 更新 target（覆盖旧内容，含内置 target）
python ../scripts/tpl2doc/tpl2doc.py targets update --name my_target --dir my_target
python ../scripts/tpl2doc/tpl2doc.py targets update --name my_target --template 新模板.docx --config 新配置.json

# 删除 target（内置 target 需加 --force，必须获得用户明确批准）
python ../scripts/tpl2doc/tpl2doc.py targets remove --name my_target
python ../scripts/tpl2doc/tpl2doc.py targets remove --name research_report --force

python ../scripts/tpl2doc/tpl2doc.py build my_target -C my_target/Content -o output/

# 一键导出 zip（可搬运到其他电脑；--no-zip 导出目录）
python ../scripts/tpl2doc/tpl2doc.py targets export --name my_target -o my_target.zip
```

> ⚠ **注意**：`update` 和 `remove --force` 为破坏性操作，不可撤销。对内置 target 执行这些操作前，**必须获得用户的明确口头批准**，AI 不得自行决定执行。

---

## 完成清单

- [ ] 已与用户逐章确认保留 / 替换，变量清单有记录
- [ ] 原稿.docx 与 template.docx 两份完整文档在同一目录，可对比
- [ ] `scan-template` 提取的变量与清单一致
- [ ] config.yaml 变量类型 / 索引 / 样式正确
- [ ] Content/ 示例齐全且与配置对应（规则要求）
- [ ] `validate` 通过，示例输出无残留占位符
