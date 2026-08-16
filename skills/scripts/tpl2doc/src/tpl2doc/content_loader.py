# -*- coding: utf-8 -*-
"""
content_loader —— Content 资料目录加载器

Content 目录规范：
    Content/
    ├── image/            # 图片资源，按文件名匹配
    ├── doc/              # 文档资源，按文件名匹配
    └── *.md              # 文本资源（唯一一个 .md）
"""

import os
import re

from .errors import ContentError

# 支持的扩展名（按优先级）
_IMG_EXTS = [".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp"]
_DOC_EXTS = [".docx", ".doc"]
_MD_EXTS = [".md", ".markdown"]

# 图片/文档目录的候选名（用于兼容旧规范：图片资料/ 等）
_IMG_DIR_NAMES = ["image", "images", "图片", "图片资料", "图"]
_DOC_DIR_NAMES = ["doc", "docs", "文档", "文档资料", "docx"]


def _abspath(path: str) -> str:
    return os.path.abspath(path)


def find_file(search_dir: str, name: str, exts: list) -> str:
    """在目录中按文件名精确匹配文件。

    name 支持三种写法：
    - 子目录相对路径：如 "硬件/传感器/连接图.png"（相对 search_dir，任意层级）
    - 完整路径：绝对路径或相对 CWD 的路径
    - 纯文件名：如 "背景.png"（平铺在 search_dir 内）

    匹配策略：
    1. 完整路径直接命中
    2. 目录内（含子目录相对路径）精确文件名命中
    3. 扩展名回退（name 无扩展名时尝试 exts，子目录路径同样适用）

    Args:
        search_dir: 搜索目录（绝对路径）
        name:       要查找的文件名
        exts:       候选扩展名列表

    Returns:
        匹配到的绝对路径；找不到返回 None
    """
    if not name:
        return None

    # 1. 完整路径
    abs_name = _abspath(name)
    if os.path.isfile(abs_name):
        return abs_name

    if not search_dir or not os.path.isdir(search_dir):
        return None

    # 2. 目录内精确文件名
    exact = os.path.join(search_dir, name)
    if os.path.isfile(exact):
        return _abspath(exact)

    # 3. 扩展名回退
    stem, ext = os.path.splitext(name)
    if not ext:
        for try_ext in exts:
            alt = os.path.join(search_dir, stem + try_ext)
            if os.path.isfile(alt):
                return _abspath(alt)
    else:
        for try_ext in exts:
            alt = os.path.join(search_dir, stem + try_ext)
            if os.path.isfile(alt) and try_ext.lower() != ext.lower():
                return _abspath(alt)

    return None


def _locate_subdir(content_dir: str, names: list) -> str:
    """在 content_dir 下定位子目录（image/doc）。

    - 精确名称优先（不区分大小写）
    - 否则找第一个非 .md 的目录
    """
    try:
        entries = os.listdir(content_dir)
    except OSError:
        return ""
    for name in names:
        for e in entries:
            if e.lower() == name.lower() and os.path.isdir(os.path.join(content_dir, e)):
                return os.path.join(content_dir, e)
    for e in entries:
        p = os.path.join(content_dir, e)
        if os.path.isdir(p) and not e.startswith("."):
            return p
    return ""


def _find_md(content_dir: str) -> str:
    """找到唯一的 .md 文件。多个时报错。"""
    mds = []
    try:
        entries = os.listdir(content_dir)
    except OSError:
        entries = []
    for e in entries:
        p = os.path.join(content_dir, e)
        if os.path.isfile(p) and any(e.lower().endswith(ext) for ext in _MD_EXTS):
            mds.append(p)
    if len(mds) > 1:
        names = ", ".join(os.path.basename(m) for m in mds)
        raise ContentError(f"Content 目录中存在多个 .md 文件: {names}，仅允许一个文本资源")
    return mds[0] if mds else ""


def probe_content(content_dir: str) -> dict:
    """探测 Content 目录，返回资源路径。

    Returns:
        {
          "root":   Content 绝对路径,
          "md":     .md 文件绝对路径（无则 ""）,
          "image_dir": image 子目录绝对路径（无则 ""）,
          "doc_dir":   doc 子目录绝对路径（无则 ""）,
        }
    """
    root = _abspath(content_dir)
    if not os.path.isdir(root):
        raise ContentError(f"Content 目录不存在: {root}")

    md = _find_md(root)
    image_dir = _locate_subdir(root, _IMG_DIR_NAMES)
    doc_dir = _locate_subdir(root, _DOC_DIR_NAMES)

    return {
        "root": root,
        "md": md,
        "image_dir": image_dir,
        "doc_dir": doc_dir,
    }


def find_image(content_dir: str, name: str) -> str:
    """在 Content/image/ 中查找图片文件（按文件名）"""
    probe = probe_content(content_dir)
    return find_file(probe["image_dir"], name, _IMG_EXTS)


def find_doc(content_dir: str, name: str) -> str:
    """在 Content/doc/ 中查找文档文件（按文件名）"""
    probe = probe_content(content_dir)
    return find_file(probe["doc_dir"], name, _DOC_EXTS)


def resolve_name(path: str) -> str:
    """取文件名（不含扩展名），用于模糊匹配日志"""
    return os.path.splitext(os.path.basename(path))[0]
