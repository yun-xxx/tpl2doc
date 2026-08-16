# -*- coding: utf-8 -*-
"""
wps_utils —— WPS COM 通用工具

应用生命周期（启动/关闭）、WPS/Word 常量、颜色与尺寸换算、
占位符搜索（正文 + 表格）、图片 blob 物化。builder 各模块共用。
"""

import os
import re
import tempfile

import pythoncom
from win32com.client import Dispatch

# ── WPS / Word 常量 ────────────────────────────────────────────

WD_ALIGN_LEFT = 0
WD_ALIGN_CENTER = 1
WD_ALIGN_RIGHT = 2
WD_ALIGN_JUSTIFY = 3
WD_LINE_SPACE_MULTIPLE = 5          # wdLineSpaceMultiple
WD_COLLAPSE_END = 0                 # wdCollapseEnd
WD_COLLAPSE_START = 1               # wdCollapseStart
WD_STOP = 0                         # wdFindStop

ALIGN_MAP = {
    "left": WD_ALIGN_LEFT,
    "center": WD_ALIGN_CENTER,
    "right": WD_ALIGN_RIGHT,
    "justify": WD_ALIGN_JUSTIFY,
}

_VAR_PATTERN = re.compile(r'\{\{\s*(\w+)\s*\}\}')


# ── WPS 进程管理 ───────────────────────────────────────────────

def get_wps_app(visible=False):
    """启动 WPS 应用，优先尝试 KWPS.Application，降级到 WPS.Application。

    Raises:
        RuntimeError: 无法启动 WPS（未安装或注册失败）
    """
    pythoncom.CoInitialize()
    for progid in ("KWPS.Application", "WPS.Application"):
        try:
            app = Dispatch(progid)
            try:
                app.DisplayAlerts = 0  # 抑制弹窗（保存/格式兼容提示等）
            except Exception:
                pass
            app.Visible = visible
            return app
        except Exception:
            pass
    raise RuntimeError(
        "无法启动 WPS，请确认 WPS Office 已安装。\n"
        "可尝试的 ProgID: KWPS.Application / WPS.Application"
    )


def safe_quit(app, doc=None):
    """安全关闭文档和应用（每个异常单独吞掉，保证 finally 不中断）。"""
    try:
        if doc:
            doc.Close(SaveChanges=False)  # 0=wdDoNotSaveChanges
    except Exception:
        pass
    try:
        if app:
            app.Quit()
    except Exception:
        pass
    try:
        pythoncom.CoUninitialize()
    except Exception:
        pass


# ── 颜色 / 尺寸 ───────────────────────────────────────────────

def parse_color(hex_str):
    """#RRGGBB → OLE_COLOR (0xBBGGRR)。

    Returns:
        int 或 None（空串 / 非 6 位十六进制）
    """
    if not hex_str:
        return None
    c = hex_str.lstrip('#')
    if len(c) != 6:
        return None
    try:
        r, g, b = int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16)
        return (b << 16) | (g << 8) | r
    except ValueError:
        return None


def mm_to_points(mm):
    """毫米 → 磅 (1mm = 72/25.4 pt)"""
    return mm * 72.0 / 25.4


# ── 图片 blob 物化 ─────────────────────────────────────────────

def blob_to_temp_file(blob: bytes) -> str:
    """把内存中的图片字节写入系统临时文件（AddPicture 需要磁盘路径）。

    扩展名按文件头推断（PNG/JPEG，其余默认 .png）。
    调用方负责在图片插入完成后删除返回的临时文件。

    Args:
        blob: 图片二进制内容

    Returns:
        str: 临时文件绝对路径
    """
    ext = ".png"
    if blob[:3] == b"\xff\xd8\xff":
        ext = ".jpg"
    fd, path = tempfile.mkstemp(suffix=ext, prefix="tpl2doc_img_")
    with os.fdopen(fd, "wb") as f:
        f.write(blob)
    return path


def remove_temp_file(path):
    """安全删除临时文件（失败静默，保证 finally 不中断）。"""
    if not path:
        return
    try:
        os.remove(path)
    except OSError:
        pass


# ── 占位符搜索 ────────────────────────────────────────────────

def extract_all_vars(doc):
    """扫描文档正文 + 表格，提取所有 {{ var }} 变量名。

    Args:
        doc: WPS 打开的文档对象

    Returns:
        list[str]: 去重后的变量名列表
    """
    found = set()
    for i in range(1, doc.Paragraphs.Count + 1):
        for m in _VAR_PATTERN.finditer(doc.Paragraphs(i).Range.Text):
            found.add(m.group(1))
    for t in range(1, doc.Tables.Count + 1):
        table = doc.Tables(t)
        for r in range(1, table.Rows.Count + 1):
            for c in range(1, table.Columns.Count + 1):
                try:
                    cell_text = table.Cell(r, c).Range.Text
                except Exception:
                    continue  # .doc 合并单元格可能不存在 Column c
                for m in _VAR_PATTERN.finditer(cell_text):
                    found.add(m.group(1))
    return list(found)


def find_var_paragraphs(doc, jinja_var):
    """查找正文 + 表格中包含 {{ jinja_var }} 的段落。

    返回全部匹配段落列表（调用方自行决定遍历/去重顺序）。

    Args:
        doc:       WPS 打开的文档对象
        jinja_var: 变量名（不带花括号）

    Returns:
        list: 匹配的 Paragraph 对象列表
    """
    pattern1 = "{{ " + jinja_var + " }}"
    pattern2 = "{{" + jinja_var + "}}"
    result = []
    seen = set()

    def _collect(para):
        # 表格内段落会被 doc.Paragraphs 全局循环与表格循环各命中一次，
        # 按字符位置去重，避免同一段落被重复替换
        try:
            key = (para.Range.Start, para.Range.End)
        except Exception:
            key = None
        if key is not None and key in seen:
            return
        if key is not None:
            seen.add(key)
        result.append(para)

    # 正文段落（含表格内段落）
    for i in range(1, doc.Paragraphs.Count + 1):
        para = doc.Paragraphs(i)
        text = para.Range.Text
        if pattern1 in text or pattern2 in text:
            _collect(para)

    # 表格中的段落
    for t in range(1, doc.Tables.Count + 1):
        table = doc.Tables(t)
        for r in range(1, table.Rows.Count + 1):
            for c in range(1, table.Columns.Count + 1):
                try:
                    cell = table.Cell(r, c)
                except Exception:
                    continue  # .doc 合并单元格可能不存在 Column c
                for p in range(1, cell.Range.Paragraphs.Count + 1):
                    para = cell.Range.Paragraphs(p)
                    text = para.Range.Text
                    if pattern1 in text or pattern2 in text:
                        _collect(para)

    return result
