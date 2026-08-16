# -*- coding: utf-8 -*-
"""
ppt_com —— WPS 演示组件（PPT COM）通用工具

生成层（builder/ppt_builder.py）与解析层（parser/template_scanner.py）共用：
应用生命周期（启动/关闭）、PPT 常量、形状文本遍历、占位符定位。

与 Word 的关键差异：
- PPT 无 Find/Replace：占位符定位靠遍历 Slides → Shapes → TextFrame.TextRange
- 对齐常量不同：PPT 为 1=左 2=中 3=右 4=两端（Word 为 0/1/2/3）
- 文本替换需用 Characters 子范围定位 + Text 赋值（见 ppt_builder）
"""

import re
import pythoncom
from win32com.client import Dispatch

# ── PPT 常量（WPS 演示与 Microsoft PowerPoint 对象模型一致） ────────────

PP_ALIGN_LEFT = 1
PP_ALIGN_CENTER = 2
PP_ALIGN_RIGHT = 3
PP_ALIGN_JUSTIFY = 4

PP_ALIGN_MAP = {
    "left": PP_ALIGN_LEFT,
    "center": PP_ALIGN_CENTER,
    "right": PP_ALIGN_RIGHT,
    "justify": PP_ALIGN_JUSTIFY,
}

MSO_GROUP = 6      # msoGroup（组合形状）
MSO_TABLE = 18     # msoTable（表格形状）

_PPT_VAR_PATTERN = re.compile(r'\{\{\s*(\w+)\s*\}\}')


# ── WPS 演示进程管理 ───────────────────────────────────────────────

def get_wps_ppt_app(visible=False):
    """启动 WPS 演示应用，优先尝试 KWPP.Application，降级到 WPP.Application。

    注意：WPS 演示组件不支持 Visible=False（与 Word 组件 KWPS 不同，会抛
    "发生意外"），隐藏失败时降级为最小化窗口（WindowState=2）以减少干扰，
    仍失败则保持默认可见。启动后设置 DisplayAlerts=0 抑制弹窗（如保存提示）。

    Raises:
        RuntimeError: 无法启动 WPS 演示（未安装或注册失败）
    """
    pythoncom.CoInitialize()
    for progid in ("KWPP.Application", "WPP.Application"):
        try:
            app = Dispatch(progid)
        except Exception:
            continue
        try:
            app.DisplayAlerts = 0  # 抑制弹窗（另存为/保存提示等）
        except Exception:
            pass
        if visible:
            try:
                app.Visible = True
            except Exception:
                pass
        else:
            try:
                app.Visible = False
            except Exception:
                try:
                    app.WindowState = 2  # ppWindowMinimized
                except Exception:
                    pass
        return app
    raise RuntimeError(
        "无法启动 WPS 演示（PPT），请确认 WPS Office 已安装。\n"
        "可尝试的 ProgID: KWPP.Application / WPP.Application"
    )


def safe_quit(app, pres=None):
    """安全关闭演示文稿和应用（每个异常单独吞掉，保证 finally 不中断）。

    KWPP 的 Close 不接受任何参数（传 SaveChanges 会抛 TypeError），且已修改
    文档未关闭时 Quit 会弹保存提示；因此先标记 Saved=True 再无参 Close，
    配合 DisplayAlerts=0 彻底抑制保存弹窗。
    """
    try:
        if pres:
            try:
                pres.Saved = True  # 标记已保存，抑制 WPS 保存提示
            except Exception:
                pass
            pres.Close()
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


# ── 形状文本遍历 ──────────────────────────────────────────────────

def iter_shape_text_ranges(shape):
    """递归收集形状内所有含文本的 TextRange（含组合形状与表格单元格）。

    - 表格（Type=18）：单元格文本在 Cell.Shape.TextFrame
    - 组合（Type=6）：子项在 GroupItems，递归
    - 普通形状：TextFrame.TextRange（HasTextFrame 且 HasText 时才存在）
    """
    results = []

    # 表格：逐单元格取文本
    try:
        if shape.Type == MSO_TABLE:
            tbl = shape.Table
            for r in range(1, tbl.Rows.Count + 1):
                for c in range(1, tbl.Columns.Count + 1):
                    try:
                        results.append(tbl.Cell(r, c).Shape.TextFrame.TextRange)
                    except Exception:
                        pass  # 合并单元格等边界情况
            return results
    except Exception:
        pass

    # 组合形状：递归子项
    try:
        if shape.Type == MSO_GROUP:
            for i in range(1, shape.GroupItems.Count + 1):
                results.extend(iter_shape_text_ranges(shape.GroupItems(i)))
            return results
    except Exception:
        pass

    # 普通形状
    try:
        if shape.HasTextFrame and shape.TextFrame.HasText:
            results.append(shape.TextFrame.TextRange)
    except Exception:
        pass
    return results


def all_text_ranges(pres):
    """遍历演示文稿全部幻灯片的全部 TextRange。

    Returns:
        list[(slide_index, shape_index, TextRange)]（索引均 1 起）
    """
    result = []
    for i in range(1, pres.Slides.Count + 1):
        slide = pres.Slides(i)
        for j in range(1, slide.Shapes.Count + 1):
            for tr in iter_shape_text_ranges(slide.Shapes(j)):
                result.append((i, j, tr))
    return result


def extract_all_ppt_vars(pres):
    """提取演示文稿所有 {{ var }} 变量名（去重，按出现顺序）。

    Args:
        pres: WPS 演示打开的演示文稿对象

    Returns:
        list[str]: 去重后的变量名列表
    """
    found = []
    seen = set()
    for _, _, tr in all_text_ranges(pres):
        for m in _PPT_VAR_PATTERN.finditer(tr.Text):
            name = m.group(1)
            if name not in seen:
                seen.add(name)
                found.append(name)
    return found


def find_var_text_ranges(pres, jinja_var):
    """查找包含 {{ jinja_var }} 的 TextRange。

    Args:
        pres:      WPS 演示打开的演示文稿对象
        jinja_var: 变量名（不带花括号）

    Returns:
        list[(slide_index, shape_index, TextRange)]：匹配的文本范围
    """
    pattern1 = "{{ " + jinja_var + " }}"
    pattern2 = "{{" + jinja_var + "}}"
    result = []
    for si, ji, tr in all_text_ranges(pres):
        text = tr.Text
        if pattern1 in text or pattern2 in text:
            result.append((si, ji, tr))
    return result
