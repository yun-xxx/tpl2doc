# tpl2doc 配套技能包

本文件夹是一个**可整体移动到任意电脑**的技能包：内含 3 个 skill + tpl2doc 项目本体的打包副本（共享脚本），不依赖目标电脑预先安装项目。将 `skills/` 内容拷入 AI 助手的技能目录即可被识别使用。

## 包结构

```
tpl2doc-skill-pack-1.0.1/           ← 技能包根（整体拷贝到目标项目的技能目录）
├── README.md                       # 本说明
├── scripts/
│   └── tpl2doc/                    # ★ tpl2doc 项目打包副本（共享脚本，3 个 skill 共用）
│       ├── tpl2doc.py              #   启动入口：免安装直接运行（python tpl2doc.py <子命令>）
│       ├── src/                    #   项目源码副本（cli.py + tpl2doc/{parser,builder} 三层架构）
│       ├── pyproject.toml          #   对应 tpl2doc 1.0.1
│       └── requirements.txt        #   运行依赖（python-docx / pywin32 / lxml / PyYAML）
├── make-target/SKILL.md            # Skill 1：把完整 Word 文档做成 target
├── make-content/SKILL.md           # Skill 2：根据 config + 示例制作新主题 Content
└── how-to-use/SKILL.md             # Skill 3：项目使用方法介绍
```

## 共享机制（重点）

三个 skill **不重复实现脚本**，共享唯一的可执行入口——技能包内打包的 tpl2doc 副本：

```bash
python ../scripts/tpl2doc/tpl2doc.py <子命令> ...   # 技能包内置副本（免安装，可移植）
tpl2doc <子命令> ...                                # 目标电脑已安装时可直接用，二者等价
```

实现只有一份（`scripts/tpl2doc/`），SKILL.md 只写"怎么调用"，避免多份脚本重复维护。

## 可移植性（放到其他电脑使用）

1. **整包拷贝**：把整个技能包文件夹拷到目标项目的技能目录（AI 助手约定位置）
2. **装依赖**（一次性）：`pip install -r scripts/tpl2doc/requirements.txt`
3. **开箱即用**：3 个 skill 被 AI 助手识别，其命令走技能包内 `tpl2doc.py`，无需安装本项目

> 目标电脑若已有 Python 依赖环境，甚至可跳过第 2 步；若想彻底免 Python 环境，可把 `tpl2doc.py` 用 PyInstaller 打成单文件 exe 替换（可选）。
> 运行前提：Windows + WPS Office（Word/演示组件，COM 驱动）。

## Skill 一览

| Skill | 触发场景 | 核心产出 |
|-------|----------|----------|
| `make-target` | 把一份完整文档做成可动态生成的 target | 原稿 + 模板两份完整文档、config.yaml、示例 Content（支持多文档子单元） |
| `make-content` | 按配置为新主题准备资料 | 与 config 对应的 Content 目录（多文档共享） |
| `how-to-use` | 询问项目使用方法 | 安装、规范、三种生成方式、多文档、导出、常用命令 |

## 版本

- 技能包 `tpl2doc-skill-pack` 1.0.1，对应 tpl2doc **1.0.1**（模板驱动的低代码 Word/PPT 文档自动化生成平台）
