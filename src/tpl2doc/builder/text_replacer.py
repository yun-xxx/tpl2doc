# -*- coding: utf-8 -*-
"""
text_replacer —— 文本替换器（WPS COM）

在 WPS 文档中用 Find 定位 {{ var }} 占位符并替换为格式化文本。
支持多行文本（\\n 拆分），保留占位符之外的固定文字（如编号前缀），
设置字体、字号、加粗、颜色、行距、对齐、首行缩进。
"""

import re

from ..errors import TextReplaceError
from .wps_utils import (
    WD_STOP,
    ALIGN_MAP,
    WD_ALIGN_JUSTIFY,
    WD_LINE_SPACE_MULTIPLE,
    find_var_paragraphs,
    parse_color,
)


def replace_text(app, doc, text_vars: list):
    """Phase 2: 替换所有 type=text 变量。

    每处占位符都替换（正文 + 表格内段落）；多行文本自动拆分为新段落。

    Args:
        app:       WPS 应用对象（本阶段未直接使用，保持阶段签名统一）
        doc:       WPS 打开的文档对象
        text_vars: type=text 的变量列表

    Raises:
        TextReplaceError: 找不到占位符段落
    """
    for var in text_vars:
        jinja_var = var["jinja_var"]
        source = var.get("source", "")

        # 先收集匹配段落（从后往前处理，避免索引偏移）
        matches = find_var_paragraphs(doc, jinja_var)
        if not matches:
            raise TextReplaceError(
                jinja_var,
                f"在模板中未找到 {{{{ {jinja_var} }}}} 占位符"
            )

        for para in reversed(matches):
            _replace_in_paragraph(doc, para, jinja_var, source, var)


def _replace_in_paragraph(doc, para, jinja_var, source, var_info):
    """在单个段落中替换占位符，处理多行，应用格式。"""
    para_text = para.Range.Text
    # 单元格最后一段的 Range.Text 以 \x07（单元格结束标记）结尾，且段落标记 \r
    # 在 \x07 之前——需先摘除 \x07 再 rstrip \r；否则 \r 残留在多行文本末尾，
    # WPS 会在最后一行后多生成一个空段
    plain = para_text
    if plain.endswith('\x07'):
        plain = plain[:-1]
    plain = plain.rstrip('\r')

    # 正则替换占位符，保留固定文字（如编号前缀）
    new_text = re.sub(
        r"\{\{\s*" + re.escape(jinja_var) + r"\s*\}\}",
        source,
        plain
    )

    lines = new_text.split('\n')

    if len(lines) == 1:
        # 单行：用 Find 定位占位符 → Range.Text 只替换占位符本身（source），保留列表编号和前缀
        for pattern in ("{{ " + jinja_var + " }}", "{{" + jinja_var + "}}"):
            rng = para.Range
            if rng.Find.Execute(FindText=pattern, Forward=True, Wrap=WD_STOP):
                rng.Text = source  # 用原始 source，不含正则产生的编号前缀
                break
        _apply_format(para.Range, var_info)
        return

    # 多行：先 Find 收窄到占位符本体（排除段落尾的单元格标记 \x07——
    # 直接 para.Range.Text = 多行文本 时 WPS 会把内容插到占位符前，占位符残留）。
    # 记录插入起点，替换后用 doc.Range 圈出插入内容，逐段应用格式。
    rng = para.Range
    matched = False
    for pattern in ("{{ " + jinja_var + " }}", "{{" + jinja_var + "}}"):
        rng = para.Range
        if rng.Find.Execute(FindText=pattern, Forward=True, Wrap=WD_STOP):
            matched = True
            break
    if not matched:
        return  # 占位符已不存在（例如该段被去重前的另一引用处理过）

    start = rng.Start
    # 注意：末尾不能加 '\r'——占位符段落原有的段尾标记会充当最后一段的
    # 结束符，多加一个 '\r' 会在最后一行后产生一个多余的空段落。
    rng.Text = '\r'.join(lines)
    end = rng.End

    fmt_range = doc.Range(start, end)
    for i in range(1, fmt_range.Paragraphs.Count + 1):
        _apply_format(fmt_range.Paragraphs(i).Range, var_info)


def _apply_format(rng, var_info):
    """应用字体 + 段落格式。仅设置 var_info 中显式出现的属性，其余保留模板原样。"""
    font = rng.Font

    if "font_name" in var_info:
        font.Name = var_info["font_name"]

    if "font_size" in var_info:
        font.Size = var_info["font_size"]

    if "bold" in var_info:
        font.Bold = var_info["bold"]

    if "color" in var_info:
        ole_color = parse_color(var_info["color"])
        if ole_color is not None:
            font.Color = ole_color

    # 段落格式
    pf = rng.ParagraphFormat
    if "alignment" in var_info:
        pf.Alignment = ALIGN_MAP.get(var_info["alignment"], WD_ALIGN_JUSTIFY)

    if "line_spacing" in var_info:
        pf.LineSpacingRule = WD_LINE_SPACE_MULTIPLE
        pf.LineSpacing = var_info["line_spacing"] * 12

    if "first_line_indent" in var_info:
        first_line_indent = var_info["first_line_indent"]
        font_size = var_info.get("font_size", 12)
        if first_line_indent > 0:
            pf.FirstLineIndent = first_line_indent * font_size
        elif first_line_indent == 0:
            pf.CharacterUnitFirstLineIndent = 0
            pf.FirstLineIndent = 0

    if "outline_level" in var_info:
        pf.OutlineLevel = var_info["outline_level"]
