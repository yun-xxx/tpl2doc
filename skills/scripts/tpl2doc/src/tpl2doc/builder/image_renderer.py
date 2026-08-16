# -*- coding: utf-8 -*-
"""
image_renderer —— 图片渲染器（WPS COM）

在 WPS 文档中定位 {{ var }} 占位符段落，用 InlineShapes.AddPicture
插入图片，按 width_mm / height_mm 设置尺寸，清除自动编号，保留换页符。
"""

import os

from ..errors import ImageRenderError
from .wps_utils import (
    WD_COLLAPSE_START,
    WD_COLLAPSE_END,
    WD_STOP,
    WD_ALIGN_CENTER,
    find_var_paragraphs,
    mm_to_points,
    blob_to_temp_file,
    remove_temp_file,
)


def render_images(app, doc, image_vars: list):
    """Phase 3: 渲染所有 type=image 变量。

    docx_source 归一化的图片变量带 image_blob（内存字节），渲染时
    先物化为临时文件再 AddPicture，插入完成后删除临时文件。

    Args:
        app:       WPS 应用对象（本阶段未直接使用，保持阶段签名统一）
        doc:       WPS 打开的文档对象
        image_vars: type=image 的变量列表

    Raises:
        ImageRenderError: 文件不存在 / 未找到占位符 / 插入失败
    """
    for var in image_vars:
        jinja_var = var["jinja_var"]
        file = var.get("file", "")
        width_mm = var.get("width_mm", None)
        height_mm = var.get("height_mm", None)

        # docx_source 图片：blob → 临时文件，插入后删除
        temp_path = None
        if var.get("image_blob"):
            temp_path = blob_to_temp_file(var["image_blob"])
            file = temp_path

        try:
            if not os.path.isfile(file):
                raise ImageRenderError(jinja_var, var.get("file", ""), "文件不存在")

            paras = find_var_paragraphs(doc, jinja_var)
            if not paras:
                raise ImageRenderError(
                    jinja_var, var.get("file", ""),
                    f"未找到 {{{{ {jinja_var} }}}} 占位符"
                )

            for para in paras:
                # 检查原始段落是否含 \x0c（换页符）
                has_page_break = '\x0c' in para.Range.Text

                # 与文本替换一致：用 Find 精确定位 {{ var }} 占位符
                rng = para.Range
                matched = False
                for pattern in ("{{ " + jinja_var + " }}", "{{" + jinja_var + "}}"):
                    rng = para.Range
                    if rng.Find.Execute(FindText=pattern, Forward=True, Wrap=WD_STOP):
                        matched = True
                        break
                if not matched:
                    continue

                # 删除占位符文本（只删占位符，保留段落其他内容和段落标记）
                rng.Text = ''

                # 在占位符位置插入图片
                rng.Collapse(WD_COLLAPSE_START)

                try:
                    shape = rng.InlineShapes.AddPicture(
                        file, False, True  # LinkToFile=False, SaveWithDocument=True
                    )
                except Exception as e:
                    raise ImageRenderError(
                        jinja_var, var.get("file", ""), f"插入图片失败: {e}"
                    )

                shape.LockAspectRatio = True  # msoTrue = -1
                if width_mm:
                    shape.Width = mm_to_points(width_mm)
                elif height_mm:
                    shape.Height = mm_to_points(height_mm)

                # 表格单元格内限制：图片宽度不得超过单元格可用宽度
                # （占位符在表格中时，图片按配置/原始宽度插入会溢出单元格）
                try:
                    if para.Range.Information(12):  # wdWithInTable = 12
                        cell_w = para.Range.Cells(1).Width  # 单元格宽度（磅）
                        if shape.Width > cell_w - 10:  # 预留单元格左右边距
                            shape.Width = cell_w - 10  # 等比缩放（LockAspectRatio 已开启）
                except Exception:
                    pass  # 非表格或 WPS 不支持查询时保持原尺寸

                # 段落格式设置（与文本的 _apply_format 一致）
                para.Range.ParagraphFormat.Alignment = WD_ALIGN_CENTER

                # 设置图片所在段落的大纲级别
                outline_level = var.get("outline_level")
                if outline_level is not None:
                    para.Range.ParagraphFormat.OutlineLevel = outline_level

                # 清除可能继承的自动编号（避免图片段落占用编号导致后续段落序号错位）
                try:
                    para.Range.ListFormat.RemoveNumbers()
                except Exception:
                    pass

                # 恢复换页符（原版 Jinja2 只替换 {{ }}，不碰 \x0c）
                if has_page_break:
                    rng = para.Range
                    rng.Collapse(WD_COLLAPSE_END)
                    rng.InsertBreak(Type=7)  # wdPageBreak = 7
        finally:
            remove_temp_file(temp_path)
