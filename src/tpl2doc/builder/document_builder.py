# -*- coding: utf-8 -*-
"""
DocumentBuilder —— 文档构建器（WPS COM 实现）

底层通过 win32com 驱动 WPS Office 原地编辑模板：
校验 JSON + 模板的完整性，执行五阶段生成流程，输出最终文档。
无中间文件，一个 WPS 会话内完成全部处理。

用法:
    builder = DocumentBuilder("模板.docx", "变量清单.json", "生成报告.docx")
    errors = builder.validate()
    if errors:
        print(errors)
    else:
        builder.generate()
"""

import os
import json
import re

from ..errors import ValidationError
from .wps_utils import get_wps_app, safe_quit, WD_STOP
from .validator import validate
from .text_replacer import replace_text
from .image_renderer import render_images
from .docx_composer import insert_documents

_RESIDUAL_PATTERN = re.compile(r'\{\{\s*(\w+)\s*\}\}')


def _check_residuals(doc, optional_var_names=None) -> list:
    """扫描文档全文，确保无 {{ }} 残留（optional_var_names 白名单除外）。"""
    optional_var_names = optional_var_names or set()
    residuals = []

    for i in range(1, doc.Paragraphs.Count + 1):
        text = doc.Paragraphs(i).Range.Text
        for m in _RESIDUAL_PATTERN.finditer(text):
            name = m.group(1)
            if name not in optional_var_names:
                residuals.append(f"段落 {i}: 残留占位符 {{{{ {name} }}}}")

    for t in range(1, doc.Tables.Count + 1):
        table = doc.Tables(t)
        for r in range(1, table.Rows.Count + 1):
            for c in range(1, table.Columns.Count + 1):
                try:
                    text = table.Cell(r, c).Range.Text
                except Exception:
                    continue  # .doc 合并单元格可能不存在 Column c
                for m in _RESIDUAL_PATTERN.finditer(text):
                    name = m.group(1)
                    if name not in optional_var_names:
                        residuals.append(f"表格[{t}]({r},{c}): 残留占位符 {{{{ {name} }}}}")

    return residuals


class DocumentBuilder:
    """文档构建器（WPS COM）。

    用法:
        builder = DocumentBuilder("模板.docx", "变量清单.json", "生成报告.docx")
        errors = builder.validate()
        if errors:
            print(errors)
        else:
            builder.generate()
    """

    def __init__(self, template: str, json_source, output: str,
                 optional_var_names: set = None):
        """初始化构建器。

        Args:
            template:          模板 .docx 文件路径
            json_source:       JSON 文件路径(str) 或 变量字典(dict)
            output:            最终输出 .docx 文件路径
            optional_var_names: 可选变量名集合（模板中有但 JSON 中没有时校验不报错）
        """
        # WPS COM 不解析相对路径（Open / SaveAs 直接抛 3011），统一转绝对路径
        self._template_path = os.path.abspath(template)
        self._output_path = os.path.abspath(output)
        self._optional_var_names = optional_var_names or set()

        # 加载 JSON 数据
        if isinstance(json_source, str):
            with open(json_source, 'r', encoding='utf-8') as f:
                data = json.load(f)
        elif isinstance(json_source, dict):
            data = json_source
        else:
            raise TypeError("json_source 必须是文件路径(str)或字典(dict)")

        self._meta = data.get("meta", {})
        self._variables = data.get("variables", [])

    def validate(self) -> list:
        """严格校验模板与 JSON 的一致性。

        Returns:
            错误信息列表，空列表表示全部通过。
        """
        app = get_wps_app(visible=False)
        doc = None
        try:
            doc = app.Documents.Open(self._template_path)
            return validate(doc, self._variables, self._optional_var_names)
        finally:
            safe_quit(app, doc)

    def generate(self):
        """执行完整生成流程。

        五阶段：
        Phase 1 - 校验：检查模板-JSON 一致性
        Phase 2 - 文本替换：WPS Find 替换 type=text 的变量
        Phase 3 - 图片渲染：WPS InlineShapes 渲染 type=image 的变量
        Phase 4 - 子文档插入：WPS InsertFile 插入 type=docx_insert 的变量
        Phase 5 - 残留检查：扫描全文确保无 {{ }} 残留

        Raises:
            ValidationError:   校验未通过
            TextReplaceError:  文本替换失败
            ImageRenderError:  图片渲染失败
            InsertError:       子文档插入失败
        """
        app = get_wps_app(visible=False)
        doc = None
        try:
            # 打开模板
            doc = app.Documents.Open(self._template_path)

            # Phase 1: 校验
            errors = validate(doc, self._variables, self._optional_var_names)
            if errors:
                raise ValidationError(errors)

            # 分类变量
            text_vars = [v for v in self._variables if v.get("type") == "text"]
            image_vars = [v for v in self._variables if v.get("type") == "image"]
            docx_vars = [v for v in self._variables if v.get("type") == "docx_insert"]
            table_vars = [v for v in self._variables if v.get("type") == "docx_table"]

            # Phase 2: 文本替换
            if text_vars:
                replace_text(app, doc, text_vars)

            # Phase 3: 图片渲染（docx_table 先物化为临时 PNG，复用 image 渲染）
            temp_pngs = []
            try:
                if table_vars:
                    from .table_exporter import export_table_png
                    for var in table_vars:
                        var["file"] = export_table_png(var["file"], var["table"], app=app)
                        temp_pngs.append(var["file"])
                if image_vars or table_vars:
                    render_images(app, doc, image_vars + table_vars)
            finally:
                from .wps_utils import remove_temp_file
                for p in temp_pngs:
                    remove_temp_file(p)

            # Phase 4: 子文档插入
            if docx_vars:
                insert_documents(app, doc, docx_vars)

            # 清除 optional 变量占位符（模板有但 JSON 未定义，原版 Jinja2 渲染为空）
            defined_vars = {v["jinja_var"] for v in self._variables}
            orphan_optional = self._optional_var_names - defined_vars
            for vname in orphan_optional:
                pattern = "{{ " + vname + " }}"
                pattern2 = "{{" + vname + "}}"
                for search in (pattern, pattern2):
                    rng = doc.Content
                    while rng.Find.Execute(FindText=search, Forward=True, Wrap=WD_STOP):
                        rng.Text = ""

            # 保存输出
            output_dir = os.path.dirname(self._output_path)
            if output_dir:
                os.makedirs(output_dir, exist_ok=True)
            doc.SaveAs(self._output_path)

            # Phase 5: 残留检查
            residuals = _check_residuals(doc, self._optional_var_names)
            if residuals:
                raise ValidationError(
                    ["生成后残留检查失败"] + residuals
                )

            print(f"[OK] 文档已生成: {self._output_path}")
            return self._output_path

        finally:
            safe_quit(app, doc)
