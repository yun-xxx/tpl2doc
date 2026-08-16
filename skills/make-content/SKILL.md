---
name: tpl2doc-make-content
description: 根据已有的 config.yaml 和示例 Content，为新的主题制作 Content 资料目录（image/ 图片、doc/ 文档、*.md 文本资源）。当用户说"按这个配置做一份新内容/换一个主题的内容/如何根据 json 制作 Content"时使用。产出与配置完全对应、可被 tpl2doc 直接消费的 Content。
---

# Skill：根据 json 与示例制作 Content

根据 target 已有的 `config.yaml` 和示例 Content，为**新主题**制作一份 Content 资料目录，让 `tpl2doc build` 直接可用。

## 1. 前置准备

### 1.1 阅读 target 的 README.md（如有）

如果 target 根目录有 `README.md`（由 `make-target` 制作时写入），先阅读——其中可能包含 Content 特有的准备规范、命名要求或注意事项。

> target 支持通过 `targets update` 更新模板和配置（含内置 target），更新后旧 Content 可能不再兼容，请注意检查 config.yaml 的变量变化。

### 1.2 了解输出文件命名规则

生成的文档文件名按以下优先级自动确定：

- **单文档**：`config.output_name > Content 一级标题 > 文档单元名 > "output"`
- **多文档**：`config.output_name > 文档单元名 > Content 一级标题 > "output"`（文档单元名天然唯一，避免同名覆盖）

`output_name` 支持两种变量引用：

| 语法 | 含义 | 示例 |
|------|------|------|
| `$heading.L.I` | 第 L 级标题的第 I 个标题文本 | `"output_name": "$heading.1.1"` → 取一级标题 |
| `$text.id` | 对应 text_id 的文本块全文 | `"output_name": "$text.doc_title"` → 取文本块 |

未匹配的引用保留原样，最终文件名经非法字符清洗后输出。

### 1.3 创建自己的 Content 目录

在 target 目录**之外**新建一个 Content 目录，结构如下：

```
我的Content/
├── image/            # 放入本次主题的图片
├── doc/              # 放入本次主题的文档
└── 作品介绍.md       # 本次主题的文本资源（唯一 .md）
```

### 1.4 解析 config.yaml，列出需求清单

通读 target 的 `config.yaml` → `variables`，列出要准备的资源：

| 变量类型 | 需要准备 | 放在哪 |
|----------|---------|--------|
| `text`（text_id） | md 中对应 id 的代码块 | `作品介绍.md` |
| `text`（heading） | md 中第 index 个 level 级标题 | `作品介绍.md` |
| `image` | 指定 `file` 的图片 | `Content/image/` |
| `docx_insert` | 指定 `file` 的文档 | `Content/doc/` |
| `docx_source` | 指定 `file` 的 .docx（取文本/图片） | `Content/doc/` |
| `pptx_insert` | 指定 `file` 的子演示文稿 | `Content/doc/` |
| `docx_table` | 指定 `file` 的 .docx（导出表格为图片） | `Content/doc/` |

> `"optional": true` 的变量不强制准备，资源不存在时自动跳过。

---

## 2. 制作文本资源（作品介绍.md）

### 2.1 标题：满足 heading 索引

config 中每个 `heading: {level, index}` 对应 md 中一个标题：

- `level=1` → `#`，`level=2` → `##`，依此类推
- `index` 是该级别内的序号（从 1 开始）

标题文本本身会被插入文档，直接写新主题的内容。

### 2.2 文本块：每个 text_id 一个代码块

每个 `text_id`（如 `"abstract"`、`"background"`）对应一个围栏代码块：

````markdown
## 摘要

```abstract
新主题的摘要第一段。

新主题的摘要第二段。
```
````

- 代码块的语言标识符（`abstract`）即 text_id
- 块内空行保留为段落分隔
- 若 config 用了切片（如 `abstract[1::2]`），确保行数足够

### 2.3 其余内容可作注释

md 中**非标题、非代码块的内容（普通段落、注释、分隔线等）一律被解析器忽略**。可以随意在标题之间、代码块前后写备注和草稿，完全不影响最终文档。

---

## 3. 准备图片与文档

- 图片放入 `Content/image/`，文件名（含扩展名）与 config 的 `file` **精确一致**
- 文档放入 `Content/doc/`，同理
- 找不到精确文件时，扩展名会自动回退（如 `a.png` → `a.jpg`），但**不支持模糊匹配**
- 暂时缺失的资源可在 config 中标记 `"optional": true`，校验和生成时不报错
- 硬件清单类文档可用 `tpl2doc hardware-table 源.docx -o 处理后.docx` 预处理后再放入 `doc/`

---

## 4. 校验与生成

```bash
# 查看 md 解析结果（标题序号 / 文本块 id）
python ../scripts/tpl2doc/tpl2doc.py parse-md 我的Content/作品介绍.md

# 校验配置与 Content 是否对应（不生成文档）
python ../scripts/tpl2doc/tpl2doc.py validate -t <target>/template.docx -c <target>/config.yaml -C 我的Content

# 校验通过后生成文档
python ../scripts/tpl2doc/tpl2doc.py build -t <target>/template.docx -c <target>/config.yaml -C 我的Content -o 输出.docx
```

---

## 完成清单

- [ ] 已阅读 target 的 README.md（如有），了解特殊要求
- [ ] 已从 config.yaml 提取全部 text_id / heading / image file / docx file
- [ ] md 标题层级满足所有 heading 索引
- [ ] 每个 text_id 有对应的代码块（含切片场景）
- [ ] 图片/文档文件名与 `file` 精确一致
- [ ] `validate` 通过，输出无残留占位符
