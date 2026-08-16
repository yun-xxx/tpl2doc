#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tpl2doc 技能包内启动封装（技能包共享 script 唯一入口）。

本文件是 tpl2doc 项目在技能包内的打包副本入口，用途：
- 无需 pip install，直接运行本文件即可使用完整 tpl2doc CLI
- 3 个 skill（make-target / make-content / how-to-use）共享本入口

用法:
    python tpl2doc.py <子命令> [参数...]

示例:
    python tpl2doc.py scan-template 模板.docx
    python tpl2doc.py validate -t template.docx -c config.json -C Content
    python tpl2doc.py build -t template.docx -c config.json -C Content -o out.docx

依赖第三方库（随包分发的 src/ 不含依赖）:
    pip install -r requirements.txt
"""
import os
import sys

_HERE = os.path.dirname(os.path.abspath(__file__))
_SRC = os.path.join(_HERE, "src")
if _SRC not in sys.path:
    sys.path.insert(0, _SRC)

# 内置 target 目录（随包复制，三层架构：tpl2doc/targets）
_pkg_targets = os.path.join(_SRC, "tpl2doc", "targets")
if os.path.isdir(_pkg_targets):
    from tpl2doc import target_manager
    target_manager.set_package_targets_dir(_pkg_targets)

from cli import main

if __name__ == "__main__":
    sys.exit(main())
