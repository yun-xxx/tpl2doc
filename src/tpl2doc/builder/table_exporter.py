# -*- coding: utf-8 -*-
"""
table_exporter —— docx 表格转图片（WPS COM + 剪贴板）

用 KWPS 的 Table.Range.CopyAsPicture() 把整张表格（含单元格内图片/进度条）
按图片放入剪贴板，再从剪贴板读取 WPS 原生 'PNG' 注册格式字节，写入系统
临时文件返回路径。docx_table 变量与导出工具命令共用。

要点：
- 零新依赖：pywin32 的 GetClipboardData 对 'PNG' 注册格式直接返回字节串
- 导出完成后清空剪贴板（CopyAsPicture 已覆盖用户剪贴板，用完必须清）
- app 参数可复用调用方已有的 KWPS 实例（Word 生成时复用模板应用）；
  为 None 时自行启动并在结束时退出（PPT 生成 / CLI 导出时）
- 调用方负责删除返回的临时 PNG 文件
"""

import os
import tempfile
import time

from .wps_utils import get_wps_app, safe_quit


def _read_clipboard_png():
    """从剪贴板读取 'PNG' 注册格式的字节；找不到返回 None。

    读取完成后立即清空剪贴板（CopyAsPicture 已覆盖用户剪贴板，
    导出后不留大 PNG 残留）。
    """
    import win32clipboard

    win32clipboard.OpenClipboard()
    try:
        fmt = None
        f = win32clipboard.EnumClipboardFormats(0)
        while f:
            try:
                if win32clipboard.GetClipboardFormatName(f) == "PNG":
                    fmt = f
                    break
            except Exception:
                pass  # 标准格式无名字，跳过
            f = win32clipboard.EnumClipboardFormats(f)
        if fmt is None:
            return None
        data = win32clipboard.GetClipboardData(fmt)
        return data if isinstance(data, (bytes, bytearray)) else None
    finally:
        try:
            win32clipboard.EmptyClipboard()
        except Exception:
            pass
        win32clipboard.CloseClipboard()


def export_table_png(docx_path: str, table_index: int, app=None) -> str:
    """把 docx 第 table_index 张表导出为 PNG 临时文件。

    Args:
        docx_path:   源 .docx 绝对路径
        table_index: 表格序号（1 起，文档顺序）
        app:         可选的 KWPS 应用实例；为 None 时自行启动并在结束时退出

    Returns:
        str: 临时 PNG 绝对路径（调用方负责删除）

    Raises:
        RuntimeError: 打开失败 / 表格不存在 / 导出失败
    """
    own_app = app is None
    if own_app:
        app = get_wps_app(visible=False)

    doc = None
    try:
        try:
            doc = app.Documents.Open(os.path.abspath(docx_path))
        except Exception as e:
            raise RuntimeError(f"打开文档失败: {docx_path}（{e}）")

        try:
            if table_index < 1 or table_index > doc.Tables.Count:
                raise RuntimeError(
                    f"表格序号越界: {table_index}（文档共 {doc.Tables.Count} 张表）"
                )
            doc.Tables(table_index).Range.CopyAsPicture()
            time.sleep(0.3)  # 等待剪贴板数据就绪
            data = _read_clipboard_png()
            if not data:
                raise RuntimeError("剪贴板中未找到 PNG 格式数据（CopyAsPicture 失败？）")
        finally:
            try:
                doc.Close(False)
            except Exception:
                pass

        fd, path = tempfile.mkstemp(suffix=".png", prefix="tpl2doc_tbl_")
        with os.fdopen(fd, "wb") as f:
            f.write(data)
        return path
    finally:
        if own_app:
            safe_quit(app, None)
