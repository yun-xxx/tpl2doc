# -*- coding: utf-8 -*-
"""
validator —— 校验器（WPS COM）

在 WPS 打开的文档上做模板-JSON 变量一致性校验：
全覆盖、不冗余、文本非空、文件存在、类型合法。
"""

import os

from .wps_utils import extract_all_vars


def validate(doc, variables: list, optional_var_names: set = None) -> list:
    """校验模板（doc）与 JSON 变量清单的一致性。

    校验项：
    1. JSON 变量全覆盖模板（模板中每个 {{ var }} 在 JSON 中有定义）
    2. JSON 变量不冗余（JSON 中每个变量在模板中都存在）
    3. type=text 的 source 非空
    4. type=image 的 file 存在（optional=true 除外）
    5. type=docx_insert 的 file 存在（optional=true 除外）
    6. type=pptx_insert 在 Word 模板中不支持（报错，与 PPT 不支持 docx_insert 对称）

    Args:
        doc:               WPS 打开的模板文档对象
        variables:         JSON 中的变量列表
        optional_var_names: 可选变量名集合（模板中有但 JSON 中没有时，不报错）

    Returns:
        错误信息列表，空列表表示全部通过
    """
    errors = []
    optional_var_names = optional_var_names or set()

    # 模板中所有 {{ var }}
    template_vars = set(extract_all_vars(doc))

    # JSON 变量名集合与映射
    json_var_names = set()
    json_var_map = {}
    for var in variables:
        name = var.get("jinja_var", "")
        if not name:
            errors.append("JSON 中存在无 jinja_var 字段的变量条目")
            continue
        if name in json_var_names:
            errors.append(f"JSON 中变量 '{name}' 重复定义")
        json_var_names.add(name)
        json_var_map[name] = var

    # 1. 模板变量是否全在 JSON 中定义
    for tv in template_vars:
        if tv not in json_var_names and tv not in optional_var_names:
            errors.append(
                f"模板中的变量 '{{{{{tv}}}}}' 未在 JSON 中定义"
            )

    # 2. JSON 变量是否全在模板中存在
    for jv in json_var_names:
        if jv not in template_vars:
            errors.append(
                f"JSON 中的变量 '{jv}' 在模板中不存在"
            )

    # 3-5. 各类型具体检查
    for var in variables:
        name = var.get("jinja_var", "?")
        vtype = var.get("type", "")

        if vtype == "text":
            source = var.get("source", "")
            if not source or not source.strip():
                errors.append(f"文本变量 '{name}' 的 source 不能为空")

        elif vtype == "image":
            file = var.get("file", "")
            blob = var.get("image_blob")
            if not file and not blob:
                errors.append(f"图片变量 '{name}' 未指定 file 路径")
            elif not blob and not os.path.isfile(file):
                if not var.get("optional"):
                    errors.append(
                        f"图片变量 '{name}' 的文件不存在: {file}"
                    )

        elif vtype == "docx_insert":
            file = var.get("file", "")
            if not file:
                errors.append(f"子文档变量 '{name}' 未指定 file 路径")
            elif not os.path.isfile(file):
                if not var.get("optional"):
                    errors.append(
                        f"子文档变量 '{name}' 的文件不存在: {file}"
                    )

        elif vtype == "pptx_insert":
            errors.append(f"变量 '{name}' 的类型 pptx_insert 在 Word 模板中不支持")

        elif vtype == "docx_table":
            file = var.get("file", "")
            if not file:
                errors.append(f"表格图片变量 '{name}' 未指定 file 路径")
            elif not os.path.isfile(file):
                if not var.get("optional"):
                    errors.append(
                        f"表格图片变量 '{name}' 的文件不存在: {file}"
                    )

        else:
            errors.append(f"变量 '{name}' 的 type '{vtype}' 不是有效类型 (text/image/docx_insert)")

    return errors
