# -*- coding: utf-8 -*-
"""
template_scanner —— 模板变量扫描器

提取模板中所有 {{ var }} 占位符。
- .docx：python-docx 解析（段落 + 表格）
- .ppt / .pptx：WPS 演示 COM 扫描（与生成引擎同构，零新依赖），
  遍历 Slides → Shapes → TextFrame 提取
"""

import os
import re
from docx import Document

from ..ppt_com import get_wps_ppt_app, extract_all_ppt_vars, safe_quit

WML = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

JINJA_RE = re.compile(r'\{\{\s*(\w+)\s*\}\}')


def _element_text(elem) -> str:
    """提取 body 子元素（段落/表格）的纯文本"""
    texts = elem.findall('.//{%s}t' % WML)
    return ''.join(t.text or '' for t in texts)


def _scan_ppt_vars(template_path: str) -> list:
    """PPT 模板：WPS 演示 COM 扫描全部形状文本。"""
    app = get_wps_ppt_app(visible=False)
    pres = None
    try:
        pres = app.Presentations.Open(os.path.abspath(template_path))
        return extract_all_ppt_vars(pres)
    finally:
        safe_quit(app, pres)


def scan_template_vars(template_path: str) -> list:
    """提取模板中所有 {{ var }} 变量名。

    Args:
        template_path: 模板 .docx / .pptx 路径

    Returns:
        list: 去重后的变量名列表（按出现顺序）

    Raises:
        FileNotFoundError: 模板不存在
    """
    ext = os.path.splitext(template_path)[1].lower()
    if ext in (".ppt", ".pptx"):
        return _scan_ppt_vars(template_path)

    doc = Document(template_path)
    found = []
    seen = set()

    for child in list(doc.element.body):
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag not in ('p', 'tbl'):
            continue
        for v in JINJA_RE.findall(_element_text(child)):
            if v not in seen:
                seen.add(v)
                found.append(v)
    return found
