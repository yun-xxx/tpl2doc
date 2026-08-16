# -*- coding: utf-8 -*-
"""
docx_composer —— 子文档插入器（WPS COM）

在 WPS 文档中定位 {{ jinja_var }}，用 Range.InsertFile 插入子文档。
从后往前遍历段落，避免 InsertFile 后之前的 COM 引用失效；
占位符在表格单元格内时用 Cell.Range 操作，避免破坏表格结构。
"""

import os

from ..errors import InsertError
from .wps_utils import WD_STOP


def insert_documents(app, doc, docx_vars: list):
    """Phase 4: 逐个插入 type=docx_insert 子文档。

    Args:
        app:      WPS 应用对象（本阶段未直接使用，保持阶段签名统一）
        doc:      WPS 打开的文档对象
        docx_vars: type=docx_insert 的变量列表

    Raises:
        InsertError: 子文档文件不存在
    """
    for var in docx_vars:
        jinja_var = var["jinja_var"]
        file = var.get("file", "")

        if not os.path.isfile(file):
            raise InsertError(jinja_var, f"子文档不存在: {file}")

        i = doc.Paragraphs.Count
        while i >= 1:
            para = doc.Paragraphs(i)
            text = para.Range.Text
            pattern1 = "{{ " + jinja_var + " }}"
            pattern2 = "{{" + jinja_var + "}}"

            if pattern1 in text or pattern2 in text:
                in_table = para.Range.Tables.Count > 0

                if in_table:
                    # 表格单元格内：以 Cell.Range 为搜索范围
                    cell = para.Range.Cells(1)
                    search_rng = cell.Range
                else:
                    search_rng = para.Range

                found = search_rng.Find.Execute(FindText=pattern1, Forward=True, Wrap=WD_STOP)
                if not found:
                    search_rng = para.Range  # 重新获取，避免 Find 后 Range 偏移
                    if in_table:
                        search_rng = para.Range.Cells(1).Range
                    found = search_rng.Find.Execute(FindText=pattern2, Forward=True, Wrap=WD_STOP)
                if found:
                    search_rng.InsertFile(file)
            i -= 1
