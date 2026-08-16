# -*- coding: utf-8 -*-
"""
JSONBuilder —— JSON 构建器

定义每个 {{ var }} 变量是什么类型、填什么内容、有什么样式。
最终输出一份严格的 JSON 文件。
"""

import json
import re
import os
from docx import Document

WML = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

TEXT_DEFAULTS = {
    "font_name": "宋体",
    "font_name_ascii": "Times New Roman",
    "font_size": 12,
    "bold": False,
    "color": None,
    "line_spacing": 1.5,
    "alignment": "justify",
    "first_line_indent": 2,
    "outline_level": None,
}

IMAGE_DEFAULTS = {
    "width_mm": None,
    "height_mm": None,
    "max_px": 1200,
    "wrap_mode": "inline",
    "alignment": "center",
    "outline_level": None,
}


def _extract_jinja_vars(text: str) -> list:
    """从文本中提取所有 {{ var }} 变量名"""
    return re.findall(r'\{\{\s*(\w+)\s*\}\}', text)


def _para_text(elem):
    """提取 body 子元素的纯文本"""
    texts = elem.findall('.//{%s}t' % WML)
    return ''.join(t.text or '' for t in texts)


class JSONBuilder:
    """JSON 构建器。

    用法:
        # 方式1: 手动构建
        jb = JSONBuilder()
        jb.text("abstract", source="摘要内容...")
        jb.image("img_bg", file="图片.png", width_mm=140)
        jb.docx_insert("data", file="数据分析.docx")
        jb.save("变量清单.json")

        # 方式2: 从模板自动探测
        jb = JSONBuilder.from_template("模板.docx")
        jb.text("abstract", source="...")  # 填充自动探测到的变量
        jb.save("变量清单.json")
    """

    def __init__(self):
        self._meta = {
            "version": "1.0",
            "template": "",
        }
        self._variables = []
        self._var_names = set()

    @classmethod
    def from_template(cls, template_path: str) -> "JSONBuilder":
        """从模板自动探测所有 {{ var }} 变量，生成带默认配置的构建器。

        Args:
            template_path: 模板 .docx 文件路径

        Returns:
            预填充了所有变量的 JSONBuilder 实例
        """
        jb = cls()
        jb._meta["template"] = template_path

        doc = Document(template_path)
        body = doc.element.body
        children = list(body)

        found_vars = set()
        for child in children:
            text = _para_text(child)
            vars_in_text = _extract_jinja_vars(text)
            for v in vars_in_text:
                if v not in found_vars:
                    found_vars.add(v)
                    # 默认设为 text 类型（用户后续可改为 image/docx_insert）
                    jb.text(v, source="")

        return jb

    def text(self, jinja_var: str, source: str, **options):
        """添加一个文本变量。

        Args:
            jinja_var: 变量名，对应模板中的 {{ jinja_var }}
            source:    文本内容（纯字符串）
            **options: 样式选项
                font_name           - 东亚字体，默认 "宋体"
                font_name_ascii     - 西文字体，默认 "Times New Roman"
                font_size           - 字号(pt)，默认 12
                bold                - 是否加粗，默认 False
                color               - RGB 颜色如 "#333333"，None 保留默认
                line_spacing        - 行距倍数，默认 1.5
                alignment           - 对齐方式: left/center/right/justify，默认 justify
                first_line_indent   - 首行缩进字符数，默认 2
        """
        self._check_duplicate(jinja_var)
        entry = {
            "jinja_var": jinja_var,
            "type": "text",
            "source": source,
        }
        for key, default in TEXT_DEFAULTS.items():
            entry[key] = options.get(key, default)
        self._variables.append(entry)
        self._var_names.add(jinja_var)

    def image(self, jinja_var: str, file: str, **options):
        """添加一个图片变量。

        Args:
            jinja_var: 变量名，对应模板中的 {{ jinja_var }}
            file:      图片文件路径
            **options: 图片选项
                width_mm    - 显示宽度(mm)，None 则按高度缩放
                height_mm   - 显示高度(mm)，None 则按宽度缩放
                max_px      - 图片最大像素(长边)，超限自动压缩，默认 1200
                wrap_mode   - 环绕模式: inline/square/tight/top_bottom，默认 inline
                alignment   - 对齐方式: left/center/right，默认 center
        """
        self._check_duplicate(jinja_var)
        entry = {
            "jinja_var": jinja_var,
            "type": "image",
            "file": file,
        }
        for key, default in IMAGE_DEFAULTS.items():
            entry[key] = options.get(key, default)
        self._variables.append(entry)
        self._var_names.add(jinja_var)

    def docx_insert(self, jinja_var: str, file: str):
        """添加一个子文档插入变量。

        jinja_var 本身就是模板中的位置标记，DocumentBuilder 会找到
        {{ jinja_var }} 所在段落，在该位置插入子文档。

        Args:
            jinja_var: 变量名，对应模板中的 {{ jinja_var }}
            file:      要插入的子文档 .docx 路径
        """
        self._check_duplicate(jinja_var)
        entry = {
            "jinja_var": jinja_var,
            "type": "docx_insert",
            "file": file,
        }
        self._variables.append(entry)
        self._var_names.add(jinja_var)

    def to_dict(self) -> dict:
        """输出为 Python 字典"""
        return {
            "meta": dict(self._meta),
            "variables": list(self._variables),
        }

    def save(self, output_path: str):
        """保存为 JSON 文件。

        Args:
            output_path: 输出 .json 文件路径
        """
        data = self.to_dict()
        with open(output_path, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)

    def _check_duplicate(self, jinja_var: str):
        """检查变量名是否重复"""
        if jinja_var in self._var_names:
            raise ValueError(
                f"变量名 '{jinja_var}' 已被定义，不可重复"
            )
