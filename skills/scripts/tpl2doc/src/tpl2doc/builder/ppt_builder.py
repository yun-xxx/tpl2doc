# -*- coding: utf-8 -*-
"""
PptBuilder —— PPT 构建器（WPS 演示 COM 实现）

与 DocumentBuilder（Word）对应的 PPT 版：win32com 驱动 WPS 演示
（KWPP.Application）原地编辑模板，输出 .pptx / .ppt。

与 Word 的关键差异：
- 无 Find/Replace：占位符定位靠遍历 Slides → Shapes → TextFrame.TextRange，
  替换用 Characters 子范围 + Text 赋值（多行以 \\r 连接，即 PPT 段落分隔）
- 文本替换不继承占位符自身格式（PPT 行为），需先读取占位符格式、替换后显式
  回放，以保持与 Word 版"占位符格式继承"语义一致；var_info 显式声明再覆盖
- 图片为浮动形状：Shapes.AddPicture 原位替换占位符形状
- 子演示文稿插入：Slides.InsertFromFile 插入 type=pptx_insert 的变量
  （标记页独占整页，替换为子文件的指定页/全部页），不支持 docx_insert
  （校验时明确报错，与 Word 不支持 pptx_insert 对称）
- PPT 无首行缩进/大纲级别/行距倍数语义，这些格式字段忽略（零默认语义下
  未声明的属性保留模板原样）

用法:
    builder = PptBuilder("模板.pptx", "数据.json", "生成.pptx")
    errors = builder.validate()
    if errors:
        print(errors)
    else:
        builder.generate()
"""

import os
import re

from ..errors import ValidationError, TextReplaceError, ImageRenderError, InsertError
from ..ppt_com import (
    get_wps_ppt_app,
    safe_quit,
    PP_ALIGN_MAP,
    PP_ALIGN_JUSTIFY,
    MSO_GROUP,
    MSO_TABLE,
    extract_all_ppt_vars,
    find_var_text_ranges,
    all_text_ranges,
)
from .wps_utils import parse_color, mm_to_points, blob_to_temp_file, remove_temp_file

_RESIDUAL_PATTERN = re.compile(r'\{\{\s*(\w+)\s*\}\}')


# ---------- 校验 ----------

def _validate_ppt(pres, variables: list, optional_var_names: set = None) -> list:
    """校验 PPT 模板与数据变量的一致性（对象模型同 Word 版 validator）。

    校验项：模板变量全覆盖 / 数据不冗余 / text source 非空 / image 文件存在 /
    docx_insert 在 PPT 模式不支持。
    """
    errors = []
    optional_var_names = optional_var_names or set()

    template_vars = set(extract_all_ppt_vars(pres))

    json_var_names = set()
    for var in variables:
        name = var.get("jinja_var", "")
        if not name:
            errors.append("数据中存在无 jinja_var 字段的变量条目")
            continue
        if name in json_var_names:
            errors.append(f"数据中变量 '{name}' 重复定义")
        json_var_names.add(name)

    # 1. 模板变量是否全在数据中定义
    for tv in template_vars:
        if tv not in json_var_names and tv not in optional_var_names:
            errors.append(f"模板中的变量 '{{{{{tv}}}}}' 未在数据中定义")

    # 2. 数据变量是否全在模板中存在
    for jv in json_var_names:
        if jv not in template_vars:
            errors.append(f"数据中的变量 '{jv}' 在模板中不存在")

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
                    errors.append(f"图片变量 '{name}' 的文件不存在: {file}")

        elif vtype == "docx_insert":
            errors.append(f"变量 '{name}' 的类型 docx_insert 在 PPT 模板中不支持")

        elif vtype == "pptx_insert":
            file = var.get("file", "")
            if not file:
                errors.append(f"子演示文稿变量 '{name}' 未指定 file 路径")
            elif not os.path.isfile(file):
                if not var.get("optional"):
                    errors.append(
                        f"子演示文稿变量 '{name}' 的文件不存在: {file}"
                    )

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
            errors.append(f"变量 '{name}' 的 type '{vtype}' 不是有效类型 (text/image)")

    return errors


# ---------- 文本替换 ----------

def _read_placeholder_format(ph) -> dict:
    """读取占位符子范围的格式（替换后回放）。

    PPT 的 TextRange.Text 赋值不继承占位符自身格式（而是继承占位符前一个
    字符的格式），因此需先读取占位符格式、替换后显式应用，行为与 Word 版
    （Range.Text 继承占位符起始字符格式）一致。
    """
    fmt = {}
    try:
        fmt["font_name"] = ph.Font.Name
    except Exception:
        pass
    try:
        fmt["font_size"] = ph.Font.Size
    except Exception:
        pass
    try:
        fmt["bold"] = ph.Font.Bold
    except Exception:
        pass
    try:
        fmt["color"] = ph.Font.Color.RGB
    except Exception:
        pass
    try:
        fmt["alignment"] = ph.ParagraphFormat.Alignment
    except Exception:
        pass
    return fmt


def _apply_ppt_format(tr, var_info, inherit=None):
    """应用字体 + 段落格式（PPT 版）。

    优先级：var_info 显式声明 > 占位符原格式（inherit）> 不动（零默认语义）。
    PPT 无首行缩进/大纲级别/行距倍数语义，这些字段忽略。
    """
    inherit = inherit or {}
    font = tr.Font

    if "font_name" in var_info:
        font.Name = var_info["font_name"]
    elif inherit.get("font_name"):
        font.Name = inherit["font_name"]

    if "font_size" in var_info:
        font.Size = var_info["font_size"]
    elif inherit.get("font_size") is not None:
        font.Size = inherit["font_size"]

    if "bold" in var_info:
        font.Bold = var_info["bold"]
    elif inherit.get("bold") in (True, False, -1, 0):
        font.Bold = bool(inherit["bold"])

    if "color" in var_info:
        ole_color = parse_color(var_info["color"])
        if ole_color is not None:
            try:
                font.Color.RGB = ole_color
            except Exception:
                font.Color = ole_color
    elif inherit.get("color") is not None:
        try:
            font.Color.RGB = inherit["color"]
        except Exception:
            pass

    if "alignment" in var_info:
        tr.ParagraphFormat.Alignment = PP_ALIGN_MAP.get(
            var_info["alignment"], PP_ALIGN_JUSTIFY
        )
    elif inherit.get("alignment"):
        tr.ParagraphFormat.Alignment = inherit["alignment"]


def _replace_in_text_range(tr, jinja_var, source, var_info):
    """在单个 TextRange 中替换所有占位符（从后往前，避免位置偏移）。

    多行 source 以 '\\r' 连接（PPT 文本框的段落分隔符）。
    每处替换前读取占位符格式，替换后回放，var_info 显式声明覆盖。
    """
    pattern = re.compile(r'\{\{\s*' + re.escape(jinja_var) + r'\s*\}\}')
    while True:
        matches = list(pattern.finditer(tr.Text))
        if not matches:
            return
        m = matches[-1]  # 最后一处，避免替换后位置偏移
        start = m.start() + 1  # Characters 1-based
        length = m.end() - m.start()
        ph = tr.Characters(start, length)
        inherit = _read_placeholder_format(ph)
        ph.Text = source
        # Text 赋值后 ph 范围扩展为新文本，直接对其应用格式
        _apply_ppt_format(ph, var_info, inherit)


def replace_text(app, pres, text_vars: list):
    """Phase 2: 替换所有 type=text 变量（PPT 版）。

    Args:
        app:  WPS 演示应用对象（保持阶段签名统一）
        pres: WPS 演示打开的演示文稿对象
        text_vars: type=text 的变量列表

    Raises:
        TextReplaceError: 找不到占位符
    """
    for var in text_vars:
        jinja_var = var["jinja_var"]
        source = var.get("source", "")

        matches = find_var_text_ranges(pres, jinja_var)
        if not matches:
            raise TextReplaceError(
                jinja_var,
                f"在模板中未找到 {{{{ {jinja_var} }}}} 占位符"
            )

        for _, _, tr in matches:
            _replace_in_text_range(tr, jinja_var, source, var)


# ---------- 图片渲染 ----------

def _render_image(pres, var):
    """Phase 3: 渲染 type=image 变量（PPT 版）。

    PPT 图片为浮动形状，占位符必须独占一个文本框/占位符形状：
    读取形状位置尺寸 → 删除占位符形状 → AddPicture 原位插入。
    表格/组合形状内的图片占位符不支持（明确报错）。
    docx_source 归一化的图片变量带 image_blob（内存字节），渲染时
    先物化为临时文件再 AddPicture，插入完成后删除临时文件。

    Raises:
        ImageRenderError: 文件不存在 / 占位符未找到 / 占位符不独占
    """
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

        matches = find_var_text_ranges(pres, jinja_var)
        if not matches:
            raise ImageRenderError(
                jinja_var, var.get("file", ""), f"未找到 {{{{ {jinja_var} }}}} 占位符"
            )

        pattern = re.compile(r'\{\{\s*' + re.escape(jinja_var) + r'\s*\}\}')
        for si, ji, tr in matches:
            slide = pres.Slides(si)
            shape = slide.Shapes(ji)

            if shape.Type in (MSO_TABLE, MSO_GROUP):
                raise ImageRenderError(
                    jinja_var, var.get("file", ""),
                    "图片占位符必须在独立的文本框/占位符形状中（表格、组合形状内不支持）"
                )

            # 占位符必须独占形状（去掉占位符后无其他文字）
            remaining = pattern.sub("", tr.Text).strip()
            if remaining:
                raise ImageRenderError(
                    jinja_var, var.get("file", ""),
                    f"图片占位符应独占一个形状，该形状还有其他文字: {remaining[:20]!r}"
                )

            # 读取原位，删除占位符形状，原位插入图片
            left, top, w, h = shape.Left, shape.Top, shape.Width, shape.Height
            shape.Delete()
            # 插入时不带占位框宽高：保持图片原始纵横比（带 w/h 会把图拉伸变形）
            pic = slide.Shapes.AddPicture(file, False, True, left, top)
            pic.LockAspectRatio = True  # 锁定原始纵横比（msoTrue = -1）

            # 尺寸：config 显式指定优先（与 Word 版一致，等比缩放）；
            # 未指定时等比适配占位框（只缩小不放大，避免原始大图超出幻灯片）
            if width_mm:
                pic.Width = mm_to_points(width_mm)
            elif height_mm:
                pic.Height = mm_to_points(height_mm)
            else:
                scale = min(w / pic.Width, h / pic.Height, 1.0)
                if scale < 1.0:
                    pic.Width = pic.Width * scale

            # 适配后框内居中（模板图原本填满框，缩小后视觉上保持居中）
            pic.Left = left + (w - pic.Width) / 2
            pic.Top = top + (h - pic.Height) / 2
    finally:
        remove_temp_file(temp_path)


# ---------- 子演示文稿插入 ----------

def _insert_pptx(pres, var):
    """Phase 4: 插入子演示文稿（pptx_insert 变量，PPT 版 docx_insert）。

    定位含 {{ var }} 的标记页（必须独占整页：该页所有文本去掉占位符后
    无其他内容），Slides.InsertFromFile 在标记页位置插入子文件的指定页
    （start/end 限定页码范围，缺省全部），随后删除标记页。

    Returns:
        tuple: 插入页区间 (first, last)，1 起，供残留检查/占位符清理跳过

    Raises:
        InsertError: 文件不存在 / 标记页未找到 / 标记页不独占 / 插入失败
    """
    jinja_var = var["jinja_var"]
    file = var.get("file", "")
    # 注意：解析层缺省时不写 start/end 键，必须用无默认值形式取值，
    # 否则 get("start", -1) 会得到 -1 并被当成"第 -1 页"传给 COM 报错
    start = var.get("start")
    end = var.get("end")

    if not os.path.isfile(file):
        raise InsertError(jinja_var, f"文件不存在: {file}")

    matches = find_var_text_ranges(pres, jinja_var)
    if not matches:
        raise InsertError(
            jinja_var, f"未找到 {{{{ {jinja_var} }}}} 标记页"
        )

    # 标记页：含占位符的幻灯片序号（1 起，去重），只允许一个
    mark_slides = sorted({si for si, _, _ in matches})
    if len(mark_slides) > 1:
        raise InsertError(
            jinja_var,
            f"标记页不能有多个（幻灯片 {mark_slides} 均含 {{{{ {jinja_var} }}}}），"
            "pptx_insert 只允许一个标记页"
        )
    si = mark_slides[0]

    # 标记页必须独占整页：该页所有形状文本去掉占位符后无其他内容
    pattern = re.compile(r'\{\{\s*' + re.escape(jinja_var) + r'\s*\}\}')
    page_texts = [tr.Text for s, _, tr in all_text_ranges(pres) if s == si]
    remaining = "".join(pattern.sub("", t) for t in page_texts).strip()
    if remaining:
        raise InsertError(
            jinja_var,
            f"标记页应独占整页（页内还有其他内容: {remaining[:20]!r}），"
            "pptx_insert 会整页替换"
        )

    # 在标记页（第 si 页）之后插入子页（WPS InsertFromFile 的 index 是
    # "在第 index 页之后插入"语义），随后删除标记页
    # 注意：win32com 不能传 None 给可选参数（转 int 失败），
    # 缺省页码范围时用两参数形式（全部页）或 end=-1（到末尾）
    try:
        before = pres.Slides.Count
        if start is None and end is None:
            pres.Slides.InsertFromFile(file, si)
        else:
            s = start if start is not None else 1
            e = end if end is not None else -1
            pres.Slides.InsertFromFile(file, si, s, e)
        count = pres.Slides.Count - before
    except Exception as e:
        raise InsertError(jinja_var, f"插入子演示文稿失败: {e}")
    if count < 1:
        raise InsertError(jinja_var, "插入后无幻灯片（页码范围可能超出子文件页数）")
    # 插入发生在标记页之后，标记页仍在第 si 位；删除后插入页前移占据 si..si+count-1
    pres.Slides(si).Delete()

    return (si, si + count - 1)


# ---------- 残留检查 ----------

def _check_residuals(pres, optional_var_names=None, skip_ranges=None) -> list:
    """扫描全部形状文本，确保无 {{ }} 残留（optional_var_names 白名单除外）。

    skip_ranges: 插入的子演示文稿页区间列表 [(first, last), ...]（1 起），
    插入页视为成品，不参与残留检查。
    """
    optional_var_names = optional_var_names or set()
    skip_ranges = skip_ranges or []
    residuals = []
    for si, ji, tr in all_text_ranges(pres):
        if any(a <= si <= b for a, b in skip_ranges):
            continue
        for m in _RESIDUAL_PATTERN.finditer(tr.Text):
            name = m.group(1)
            if name not in optional_var_names:
                residuals.append(
                    f"幻灯片 {si} 形状 {ji}: 残留占位符 {{{{ {name} }}}}"
                )
    return residuals


# ---------- 构建器 ----------

class PptBuilder:
    """PPT 构建器（WPS 演示 COM）。

    用法:
        builder = PptBuilder("模板.pptx", "数据.json", "生成.pptx")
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
            template:           模板 .ppt/.pptx 文件路径
            json_source:        数据 JSON 文件路径(str) 或 变量字典(dict)
            output:             最终输出 .ppt/.pptx 文件路径
            optional_var_names: 可选变量名集合（模板中有但数据中没有时校验不报错）
        """
        # WPS COM 不解析相对路径，统一转绝对路径
        self._template_path = os.path.abspath(template)
        self._output_path = os.path.abspath(output)
        self._optional_var_names = optional_var_names or set()

        # 加载 JSON 数据
        if isinstance(json_source, str):
            import json
            with open(json_source, 'r', encoding='utf-8') as f:
                data = json.load(f)
        elif isinstance(json_source, dict):
            data = json_source
        else:
            raise TypeError("json_source 必须是文件路径(str)或字典(dict)")

        self._meta = data.get("meta", {})
        self._variables = data.get("variables", [])

    def validate(self) -> list:
        """严格校验模板与数据的一致性。

        Returns:
            错误信息列表，空列表表示全部通过。
        """
        app = get_wps_ppt_app(visible=False)
        pres = None
        try:
            pres = app.Presentations.Open(self._template_path)
            return _validate_ppt(pres, self._variables, self._optional_var_names)
        finally:
            safe_quit(app, pres)

    def generate(self):
        """执行完整生成流程（五阶段，同 Word 版）。

        Phase 1 - 校验：检查模板-数据一致性
        Phase 2 - 文本替换：遍历 Shapes 替换 type=text 的变量
        Phase 3 - 图片渲染：原位 AddPicture 渲染 type=image 的变量
        Phase 4 - 子演示文稿插入：InsertFromFile 插入 type=pptx_insert 的变量
                 （插入页视为成品，不参与替换/清理/残留检查）
        Phase 5 - 残留检查：扫描全部形状文本确保无 {{ }} 残留

        Raises:
            ValidationError:   校验未通过
            TextReplaceError:  文本替换失败
            ImageRenderError:  图片渲染失败
            InsertError:       子演示文稿插入失败
        """
        app = get_wps_ppt_app(visible=False)
        pres = None
        try:
            # 打开模板
            pres = app.Presentations.Open(self._template_path)

            # Phase 1: 校验
            errors = _validate_ppt(pres, self._variables, self._optional_var_names)
            if errors:
                raise ValidationError(errors)

            # 分类变量
            text_vars = [v for v in self._variables if v.get("type") == "text"]
            image_vars = [v for v in self._variables if v.get("type") == "image"]
            pptx_vars = [v for v in self._variables if v.get("type") == "pptx_insert"]

            # Phase 2: 文本替换
            if text_vars:
                replace_text(app, pres, text_vars)

            # Phase 3: 图片渲染（docx_table 先物化为临时 PNG，复用 image 渲染；
            # PPT 生成时自启 KWPS 导出表格，用完退出）
            table_vars = [v for v in self._variables if v.get("type") == "docx_table"]
            temp_pngs = []
            wps_app = None
            try:
                if table_vars:
                    from .table_exporter import export_table_png
                    from .wps_utils import get_wps_app as get_word_app
                    from .wps_utils import safe_quit as wps_safe_quit
                    wps_app = get_word_app(visible=False)
                    for var in table_vars:
                        var["file"] = export_table_png(
                            var["file"], var["table"], app=wps_app
                        )
                        temp_pngs.append(var["file"])
                for var in image_vars + table_vars:
                    _render_image(pres, var)
            finally:
                for p in temp_pngs:
                    remove_temp_file(p)
                if wps_app:
                    wps_safe_quit(wps_app, None)

            # Phase 4: 子演示文稿插入（每个变量插入时重新定位标记页，
            # 前面插入造成的页号偏移自动跟随；记录插入区间供后续跳过）
            inserted_ranges = []
            for var in pptx_vars:
                inserted_ranges.append(_insert_pptx(pres, var))

            # 清除 optional 变量占位符（模板有但数据未定义，替换为空；
            # 插入的子演示文稿页视为成品，不清理）
            defined_vars = {v["jinja_var"] for v in self._variables}
            orphan_optional = self._optional_var_names - defined_vars
            for vname in orphan_optional:
                for si, ji, tr in find_var_text_ranges(pres, vname):
                    if any(a <= si <= b for a, b in inserted_ranges):
                        continue
                    _replace_in_text_range(tr, vname, "", {})

            # 保存输出
            output_dir = os.path.dirname(self._output_path)
            if output_dir:
                os.makedirs(output_dir, exist_ok=True)
            pres.SaveAs(self._output_path)

            # Phase 5: 残留检查
            residuals = _check_residuals(pres, self._optional_var_names, inserted_ranges)
            if residuals:
                raise ValidationError(
                    ["生成后残留检查失败"] + residuals
                )

            print(f"[OK] 演示文稿已生成: {self._output_path}")
            return self._output_path

        finally:
            safe_quit(app, pres)
