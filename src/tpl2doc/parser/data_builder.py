# -*- coding: utf-8 -*-
"""
data_builder —— 解析引擎

配置 JSON + Content 资料 → 数据 dict（生成引擎唯一输入）。

数据 dict 结构：
{
  "meta": {
    "template": "C:/abs/模板.docx",
    "content_dir": "C:/abs/Content",
    "generated_at": "..."
  },
  "variables": [
    { "jinja_var": "abstract", "type": "text",
      "source": "第1行\n第2行", "font_name": "宋体", ... },
    { "jinja_var": "img_bg", "type": "image",
      "file": "C:/abs/Content/image/背景.png", "width_mm": 140, ... },
    { "jinja_var": "hw", "type": "docx_insert",
      "file": "C:/abs/Content/doc/硬件表.docx" }
  ]
}

配置 JSON 变量索引方式（text 类型两种）：
1. 文本块 id（可带 slice）：
   { "jinja_var": "abstract", "type": "text", "text_id": "abstract[1::2]" }
   - 无 slice：取全部行
   - 有 slice：按 Python slice 语义对"行"切片后以 \\n 重连
2. 标题索引（heading 归一为 text）：
   { "jinja_var": "doc_title", "type": "text", "heading": { "level": 1, "index": 1 }, "format": "doc_title" }

docx_source 类型（从 Content/doc/ 的 .docx 直接取文本/图片）：
   { "jinja_var": "survey", "type": "docx_source", "kind": "text",
     "file": "数据分析.docx", "select": "0:19:6", "select_re": "^\\d+\\." }
   - kind=text（缺省）：段落定位支持 select（序号 slice，0 起）与 select_re
     （正则），可组合（先正则过滤再切片），多段以 \\n 连接
   - kind=image：select 为内嵌图序号（0 起，含表格内图），一次一张，
     提取字节存 image_blob，渲染时物化为临时文件
   - 仅支持 .docx；optional=true 且文件不存在时跳过

pptx_insert 类型（PPT 版 docx_insert，从 Content/doc/ 插入子演示文稿）：
   { "jinja_var": "insert_1", "type": "pptx_insert", "file": "实验数据.pptx",
     "start": 2, "end": 5 }
   - file 按 .pptx/.ppt 扩展名在 doc 目录查找；start/end 可选（1 起，
     start <= end），限定子文件页码范围，缺省插入全部页
   - 生成时定位独占的标记页（整页只有 {{ var }}），插入子页后删除标记页

docx_table 类型（从 Content/doc/ 的 .docx 导出整张表格为图片）：
   { "jinja_var": "img_t1", "type": "docx_table", "file": "数据分析.docx",
     "table": 1, "width_mm": 130 }
   - table 为表格序号（1 起，文档顺序）；生成时 WPS CopyAsPicture 将
     整张表格（含单元格内图片/进度条）导出为 PNG 插入占位符位置
   - 样式与 image 一致；仅支持 .docx；optional=true 且文件/表格不存在时跳过

样式合并（formats[format] < 变量内联字段）：
  - text：零默认，未声明属性保留模板原格式
  - image：以内置默认（max_px=1200 / wrap_mode=inline / alignment=center 等）
    起步，未声明属性回退内置默认
"""

import os
import re
from datetime import datetime

import yaml

from ..errors import DataBuildError

# 内置默认格式
DEFAULT_TEXT_FORMAT = {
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

DEFAULT_IMAGE_FORMAT = {
    "width_mm": None,
    "height_mm": None,
    "max_px": 1200,
    "wrap_mode": "inline",
    "alignment": "center",
    "outline_level": None,
}

# text_id slice 语法：abstract 或 abstract[1::2]
_TEXT_ID_RE = re.compile(r"^([A-Za-z_]\w*)(?:\[([^\[\]]*)\])?$")

# pptx_insert 查找用扩展名（子演示文稿，同样放 Content/doc/ 下）
_PPT_EXTS = [".pptx", ".ppt"]

# 样式字段白名单
_TEXT_STYLE_KEYS = [
    "font_name", "font_name_ascii", "font_size", "bold", "color",
    "line_spacing", "alignment", "first_line_indent", "outline_level",
]
_IMAGE_STYLE_KEYS = [
    "width_mm", "height_mm", "max_px", "wrap_mode", "alignment", "outline_level",
]


# ---------- slice 解析 ----------

def _parse_slice(spec: str) -> slice:
    """解析 '1::2' / '1:3' / ':5' / '::' 等 Python slice 文本"""
    if spec is None or spec.strip() == "":
        return slice(None)
    parts = spec.split(":")
    if len(parts) > 3:
        raise DataBuildError(f"非法 slice 语法: '{spec}'")

    def conv(s):
        s = s.strip()
        if s == "":
            return None
        try:
            return int(s)
        except ValueError:
            raise DataBuildError(f"非法 slice 数值: '{s}'")

    if len(parts) == 1:
        # 单个数字视为 [n:]
        return slice(conv(parts[0]), None)
    a, b = conv(parts[0]), conv(parts[1])
    c = conv(parts[2]) if len(parts) == 3 else None
    return slice(a, b, c)


def resolve_text_id(block: dict, text_id: str) -> str:
    """按 text_id 从文本块解析出最终文本。

    Args:
        block:   markdown_parser 产出的文本块 dict（含 lines）
        text_id: 如 "abstract" 或 "abstract[1::2]"

    Returns:
        str: 取出的文本（行间以 \\n 连接）
    """
    m = _TEXT_ID_RE.match(text_id)
    if not m:
        raise DataBuildError(
            f"非法的 text_id: '{text_id}'（应为 'id' 或 'id[start:stop:step]'）"
        )
    block_id, slice_spec = m.group(1), m.group(2)
    if block.get("id") != block_id:
        raise DataBuildError(
            f"text_id '{text_id}' 与文本块 id '{block.get('id')}' 不匹配"
        )
    lines = block.get("lines", [])
    sl = _parse_slice(slice_spec)
    return "\n".join(lines[sl])


# ---------- output_name 变量解析 ----------

_OUTPUT_NAME_HEADING_RE = re.compile(r"\$heading\.(\d+)\.(\d+)")
_OUTPUT_NAME_TEXT_RE = re.compile(r"\$text\.([A-Za-z_]\w*)")


def _resolve_output_name_vars(output_name: str, blocks_by_id: dict,
                               headings_by_level: dict) -> str:
    """解析 output_name 中的变量引用。

    支持两种引用语法：
    - $heading.L.I  → 第 L 级标题的第 I 个标题文本
    - $text.id      → 对应 text_id 的文本块全文

    Args:
        output_name:         config 中 output_name 原始字符串
        blocks_by_id:        文本块索引 {id: block_dict}
        headings_by_level:   标题索引 {level: [heading_dict, ...]}

    Returns:
        str: 解析后的 output_name（未匹配的引用保留原样）
    """
    if not output_name:
        return ""

    def _resolve_heading(m):
        level = int(m.group(1))
        index = int(m.group(2))
        h_list = headings_by_level.get(level, [])
        if h_list and 1 <= index <= len(h_list):
            return h_list[index - 1]["text"]
        return m.group(0)

    def _resolve_text(m):
        tid = m.group(1)
        block = blocks_by_id.get(tid)
        if block:
            return block.get("text", "")
        return m.group(0)

    result = _OUTPUT_NAME_HEADING_RE.sub(_resolve_heading, output_name)
    result = _OUTPUT_NAME_TEXT_RE.sub(_resolve_text, result)
    return result


# ---------- 配置加载 ----------

def load_config(config_path: str) -> dict:
    """加载并校验配置 YAML（config.yaml）。"""
    if not os.path.isfile(config_path):
        raise DataBuildError(f"配置文件不存在: {config_path}")
    try:
        with open(config_path, "r", encoding="utf-8") as f:
            cfg = yaml.safe_load(f)
    except yaml.YAMLError as e:
        raise DataBuildError(f"配置文件 YAML 格式错误: {config_path}\n{e}")

    if not isinstance(cfg, dict):
        raise DataBuildError("配置根节点必须是对象")
    if "variables" not in cfg:
        raise DataBuildError("配置中缺少 'variables' 字段")
    return cfg


def resolve_template(cfg: dict, base_dir: str = "") -> str:
    """解析模板路径：优先绝对路径，其次相对于 base_dir（配置所在目录）。"""
    tpl = cfg.get("template", "")
    if not tpl:
        raise DataBuildError("配置中缺少 'template' 字段")
    tpl = tpl.replace("\\", os.sep).replace("/", os.sep)
    if not os.path.isabs(tpl):
        tpl = os.path.join(base_dir, tpl)
    if not os.path.isfile(tpl):
        raise DataBuildError(f"模板文件不存在: {tpl}")
    return os.path.abspath(tpl)


def _resolve_template_for_content(cfg: dict, content_dir: str,
                                  config_dir: str = "") -> str:
    """解析模板路径：绝对路径直接用；相对路径依次尝试 config_dir → content_dir → CWD。"""
    tpl = cfg.get("template", "")
    if not tpl:
        raise DataBuildError("配置中缺少 'template' 字段")
    tpl = tpl.replace("\\", os.sep).replace("/", os.sep)
    candidates = []
    if os.path.isabs(tpl):
        candidates.append(tpl)
    else:
        if config_dir:
            candidates.append(os.path.join(config_dir, tpl))
        candidates.append(os.path.join(content_dir, tpl))
        candidates.append(os.path.abspath(tpl))
    for c in candidates:
        if os.path.isfile(c):
            return os.path.abspath(c)
    raise DataBuildError(
        f"模板文件不存在: {tpl}（已尝试: {', '.join(candidates)}）"
    )


# ---------- 样式合并 ----------

def _merge_format(cfg: dict, var: dict, vtype: str) -> dict:
    """合并样式：仅合并 formats[format] + 变量内联，不注入全局默认值。
    未显式指定的属性将在 _apply_format 中跳过，从而保留模板原有格式。
    """
    formats = cfg.get("formats", {}) or {}
    if vtype == "image":
        merged = dict(DEFAULT_IMAGE_FORMAT)
    else:
        merged = {}

    fmt_name = var.get("format")
    if fmt_name:
        named = formats.get(fmt_name)
        if named:
            merged.update(named)

    keys = _TEXT_STYLE_KEYS if vtype == "text" else _IMAGE_STYLE_KEYS
    for k in keys:
        if k in var and var[k] is not None:
            merged[k] = var[k]
    return merged


# ---------- 变量解析 ----------

def _text_id_of(text_id: str) -> str:
    """取 text_id 的块 id 部分（去掉 slice）"""
    return text_id.split("[")[0]


def _build_text_var(cfg: dict, var: dict, blocks_by_id: dict,
                    headings_by_level: dict) -> dict:
    """解析 text 变量：text_id 或 heading 索引。"""
    jinja_var = var["jinja_var"]
    style = _merge_format(cfg, var, "text")
    entry = {"jinja_var": jinja_var, "type": "text"}

    if var.get("text_id"):
        tid = var["text_id"]
        block = blocks_by_id.get(_text_id_of(tid))
        if block is None:
            raise DataBuildError(
                f"变量 '{jinja_var}' 引用的文本块 '{_text_id_of(tid)}' 在 md 中不存在"
            )
        entry["source"] = resolve_text_id(block, tid)
    elif var.get("heading"):
        hspec = var["heading"]
        level = hspec.get("level", 2)
        index = hspec.get("index", 1)
        h_list = headings_by_level.get(level, [])
        if not h_list or index < 1 or index > len(h_list):
            raise DataBuildError(
                f"变量 '{jinja_var}' 引用的标题不存在: level={level}, index={index}"
            )
        entry["source"] = h_list[index - 1]["text"]
    else:
        raise DataBuildError(
            f"text 变量 '{jinja_var}' 必须指定 'text_id' 或 'heading' 索引"
        )

    entry.update({k: style[k] for k in _TEXT_STYLE_KEYS if k in style})
    return entry


def _build_image_var(cfg: dict, var: dict, probe: dict) -> dict:
    """解析 image 变量：按文件名在 Content/image/ 查找。
    
    若变量标记 optional=true 且文件不存在，返回 None（跳过该变量）。
    """
    jinja_var = var["jinja_var"]
    name = var.get("file", "")
    if not name:
        if var.get("optional"):
            return None
        raise DataBuildError(f"图片变量 '{jinja_var}' 未指定 file 文件名")

    from ..content_loader import find_file, _IMG_EXTS
    file_path = find_file(probe["image_dir"], name, _IMG_EXTS)
    if not file_path:
        if var.get("optional"):
            return None
        raise DataBuildError(
            f"图片变量 '{jinja_var}' 的文件 '{name}' 在 Content/image/ 中未找到"
        )

    style = _merge_format(cfg, var, "image")
    entry = {"jinja_var": jinja_var, "type": "image", "file": file_path}
    entry.update({k: style[k] for k in _IMAGE_STYLE_KEYS if k in style})
    return entry


def _build_docx_var(var: dict, probe: dict) -> dict:
    """解析 docx_insert 变量：按文件名在 Content/doc/ 查找。
    
    若变量标记 optional=true 且文件不存在，返回 None（跳过该变量）。
    """
    jinja_var = var["jinja_var"]
    name = var.get("file", "")
    if not name:
        if var.get("optional"):
            return None
        raise DataBuildError(f"docx_insert 变量 '{jinja_var}' 未指定 file 文件名")

    from ..content_loader import find_file, _DOC_EXTS
    file_path = find_file(probe["doc_dir"], name, _DOC_EXTS)
    if not file_path:
        if var.get("optional"):
            return None
        raise DataBuildError(
            f"docx_insert 变量 '{jinja_var}' 的文件 '{name}' 在 Content/doc/ 中未找到"
        )
    return {"jinja_var": jinja_var, "type": "docx_insert", "file": file_path}


# ---------- docx_source 变量解析 ----------

def _open_docx(file_path: str, jinja_var: str):
    """打开 .docx 文档（python-docx），失败抛 DataBuildError。"""
    from docx import Document
    try:
        return Document(file_path)
    except Exception as e:
        raise DataBuildError(
            f"docx_source 变量 '{jinja_var}' 打开文档失败: {file_path}（{e}）"
        )


def _docx_source_text(cfg: dict, var: dict, file_path: str,
                      jinja_var: str) -> dict:
    """kind=text：从 .docx 提取段落文本，归一为 text 变量。

    段落定位（可组合，先 select_re 过滤再 select 切片）：
    - select_re: 正则匹配段落文本
    - select:    段落序号 Python slice（0 起，如 "0:18:6"）
    多段文本以 \\n 连接（与 md 文本块行语义一致）。
    """
    doc = _open_docx(file_path, jinja_var)
    paras = [p.text for p in doc.paragraphs]

    select_re = var.get("select_re")
    if select_re:
        try:
            rx = re.compile(select_re)
        except re.error as e:
            raise DataBuildError(
                f"docx_source 文本变量 '{jinja_var}' 的 select_re 非法: "
                f"'{select_re}'（{e}）"
            )
        paras = [t for t in paras if rx.search(t)]

    select = var.get("select")
    if select:
        paras = paras[_parse_slice(select)]
    elif not select_re:
        raise DataBuildError(
            f"docx_source 文本变量 '{jinja_var}' 必须指定 'select'"
            f"（段落 slice）或 'select_re'（正则）"
        )

    source = "\n".join(paras)
    if not source.strip():
        raise DataBuildError(
            f"docx_source 文本变量 '{jinja_var}' 未匹配到任何段落"
            f"（{file_path}）"
        )

    style = _merge_format(cfg, var, "text")
    entry = {"jinja_var": jinja_var, "type": "text", "source": source}
    entry.update({k: style[k] for k in _TEXT_STYLE_KEYS if k in style})
    return entry


def _docx_source_image(cfg: dict, var: dict, file_path: str,
                       jinja_var: str) -> dict:
    """kind=image：从 .docx 提取一张内嵌图，归一为 image 变量。

    select 为单序号（0 起，含表格内图）。一次一个变量取一张图，
    多张请拆成多个变量（每张可独立设置尺寸）。
    图片以字节形式存于 entry["image_blob"]，渲染时物化为临时文件。
    """
    doc = _open_docx(file_path, jinja_var)
    select = var.get("select", "")
    if not select:
        if var.get("optional"):
            return None
        raise DataBuildError(
            f"docx_source 图片变量 '{jinja_var}' 必须指定 'select'（内嵌图序号，0 起）"
        )
    try:
        indexes = [int(s.strip()) for s in select.split(",") if s.strip()]
    except ValueError:
        raise DataBuildError(
            f"docx_source 图片变量 '{jinja_var}' 的 select 非法: '{select}'"
            f"（应为内嵌图序号，0 起）"
        )
    if len(indexes) != 1:
        raise DataBuildError(
            f"docx_source 图片变量 '{jinja_var}' 一次取一张图（当前 select 含 "
            f"{len(indexes)} 个序号），多张请拆成多个变量"
        )
    idx = indexes[0]
    shapes = doc.inline_shapes
    if idx < 0 or idx >= len(shapes):
        raise DataBuildError(
            f"docx_source 图片变量 '{jinja_var}' 的序号 {idx} 越界"
            f"（{file_path} 共 {len(shapes)} 张内嵌图）"
        )

    style = _merge_format(cfg, var, "image")
    entry = {
        "jinja_var": jinja_var,
        "type": "image",
        "file": file_path,        # 源 docx（仅用于报错/校验展示）
        "image_blob": _extract_inline_image_blob(doc, idx, jinja_var),
    }
    entry.update({k: style[k] for k in _IMAGE_STYLE_KEYS if k in style})
    return entry


def _extract_inline_image_blob(doc, idx: int, jinja_var: str) -> bytes:
    """提取 docx 第 idx 张内嵌图的原始字节。

    python-docx 的 InlineShape 不直接暴露图片数据，从底层 XML 的
    <a:blip r:embed>（DrawingML）或 <v:imagedata r:id>（VML 兼容）
    取关系 rId，再经 part.related_parts 拿到图片部件字节。
    """
    from docx.oxml.ns import qn

    shape = doc.inline_shapes[idx]
    inline = shape._inline
    r_id = None

    blips = inline.findall(".//" + qn("a:blip"))
    if blips:
        r_id = blips[0].get(qn("r:embed"))
    else:
        imgs = inline.findall(".//" + qn("v:imagedata"))
        if imgs:
            r_id = imgs[0].get(qn("r:id"))

    part = doc.part.related_parts.get(r_id) if r_id else None
    if part is None or not getattr(part, "blob", None):
        raise DataBuildError(
            f"docx_source 图片变量 '{jinja_var}' 无法读取第 {idx} 张内嵌图的图片数据"
        )
    return part.blob


def _build_docx_source_var(cfg: dict, var: dict, probe: dict) -> dict:
    """解析 docx_source 变量：从 Content/doc/ 的 .docx 提取文本或图片。

    kind=text（缺省）→ 归一为 text 变量；kind=image → 归一为 image 变量
    （附加 image_blob 字节，渲染时物化临时文件）。

    仅支持 .docx（python-docx 解析）；.doc 老格式请先另存为 .docx。
    若变量标记 optional=true 且文件不存在，返回 None（跳过该变量）。
    """
    jinja_var = var["jinja_var"]
    name = var.get("file", "")
    if not name:
        if var.get("optional"):
            return None
        raise DataBuildError(f"docx_source 变量 '{jinja_var}' 未指定 file 文件名")

    from ..content_loader import find_file, _DOC_EXTS
    file_path = find_file(probe["doc_dir"], name, _DOC_EXTS)
    if not file_path:
        if var.get("optional"):
            return None
        raise DataBuildError(
            f"docx_source 变量 '{jinja_var}' 的文件 '{name}' 在 Content/doc/ 中未找到"
        )
    if not file_path.lower().endswith(".docx"):
        raise DataBuildError(
            f"docx_source 变量 '{jinja_var}' 仅支持 .docx 文件"
            f"（'{name}' 请另存为 .docx）"
        )

    kind = var.get("kind", "text")
    if kind == "text":
        return _docx_source_text(cfg, var, file_path, jinja_var)
    if kind == "image":
        return _docx_source_image(cfg, var, file_path, jinja_var)
    raise DataBuildError(
        f"docx_source 变量 '{jinja_var}' 的 kind '{kind}' 非法（text/image）"
    )


def _build_pptx_insert_var(var: dict, probe: dict) -> dict:
    """解析 pptx_insert 变量：从 Content/doc/ 查找子演示文稿（.pptx/.ppt）。

    可选 start/end 限定子文件的页码范围（1 起，start <= end），缺省插入全部页。
    若变量标记 optional=true 且文件不存在，返回 None（跳过该变量）。
    """
    jinja_var = var["jinja_var"]
    name = var.get("file", "")
    if not name:
        if var.get("optional"):
            return None
        raise DataBuildError(f"pptx_insert 变量 '{jinja_var}' 未指定 file 文件名")

    from ..content_loader import find_file
    file_path = find_file(probe["doc_dir"], name, _PPT_EXTS)
    if not file_path:
        if var.get("optional"):
            return None
        raise DataBuildError(
            f"pptx_insert 变量 '{jinja_var}' 的文件 '{name}' 在 Content/doc/ 中未找到"
        )

    start, end = None, None
    for key in ("start", "end"):
        val = var.get(key)
        if val is None:
            continue
        try:
            val = int(val)
        except (TypeError, ValueError):
            raise DataBuildError(
                f"pptx_insert 变量 '{jinja_var}' 的 {key} 必须为正整数（1 起）"
            )
        if val < 1:
            raise DataBuildError(
                f"pptx_insert 变量 '{jinja_var}' 的 {key} 必须 ≥ 1"
            )
        if key == "start":
            start = val
        else:
            end = val
    if start is not None and end is not None and start > end:
        raise DataBuildError(
            f"pptx_insert 变量 '{jinja_var}' 的 start({start}) 大于 end({end})"
        )

    entry = {"jinja_var": jinja_var, "type": "pptx_insert", "file": file_path}
    if start is not None:
        entry["start"] = start
    if end is not None:
        entry["end"] = end
    return entry


def _build_docx_table_var(cfg: dict, var: dict, probe: dict) -> dict:
    """解析 docx_table 变量：从 Content/doc/ 的 .docx 导出整张表格为图片。

    table 为表格序号（1 起，文档顺序）。生成时用 WPS CopyAsPicture 将
    整张表格（含单元格内图片/进度条）导出为 PNG 插入占位符位置。
    样式与 image 一致（width_mm / height_mm / alignment 等）。
    仅支持 .docx（python-docx 预校验表格序号）。
    若变量标记 optional=true 且文件/表格不存在，返回 None（跳过该变量）。
    """
    jinja_var = var["jinja_var"]
    name = var.get("file", "")
    if not name:
        if var.get("optional"):
            return None
        raise DataBuildError(f"docx_table 变量 '{jinja_var}' 未指定 file 文件名")

    from ..content_loader import find_file
    file_path = find_file(probe["doc_dir"], name, [".docx"])
    if not file_path:
        if var.get("optional"):
            return None
        raise DataBuildError(
            f"docx_table 变量 '{jinja_var}' 的文件 '{name}' 在 Content/doc/ 中未找到"
        )

    table_idx = var.get("table")
    if table_idx is None:
        raise DataBuildError(
            f"docx_table 变量 '{jinja_var}' 必须指定 'table'（表格序号，1 起）"
        )
    try:
        table_idx = int(table_idx)
    except (TypeError, ValueError):
        raise DataBuildError(
            f"docx_table 变量 '{jinja_var}' 的 table 必须为正整数（1 起）"
        )
    if table_idx < 1:
        raise DataBuildError(f"docx_table 变量 '{jinja_var}' 的 table 必须 ≥ 1")

    # python-docx 预校验表格序号（无需 COM，报错更早）
    doc = _open_docx(file_path, jinja_var)
    if table_idx > len(doc.tables):
        if var.get("optional"):
            return None
        raise DataBuildError(
            f"docx_table 变量 '{jinja_var}' 的 table 序号 {table_idx} 越界"
            f"（{file_path} 共 {len(doc.tables)} 张表）"
        )

    style = _merge_format(cfg, var, "image")
    entry = {
        "jinja_var": jinja_var,
        "type": "docx_table",
        "file": file_path,
        "table": table_idx,
    }
    entry.update({k: style[k] for k in _IMAGE_STYLE_KEYS if k in style})
    return entry


# ---------- 主入口 ----------

# 模板扩展名 → document_type 推断表（键带点号，与 os.path.splitext 返回一致）
_EXT_DOCUMENT_TYPE = {".doc": "doc", ".docx": "docx", ".ppt": "ppt", ".pptx": "pptx"}


def _resolve_document_type(cfg: dict, template_path: str) -> str:
    """document_type：显式配置优先；缺省按模板扩展名推断（doc/docx/ppt/pptx）。"""
    dt = cfg.get("document_type")
    if dt:
        return dt
    ext = os.path.splitext(template_path)[1].lower()
    return _EXT_DOCUMENT_TYPE.get(ext, "docx")

def build_data(config_path: str, content_dir: str, md_data: dict = None) -> dict:
    """解析引擎主入口：配置 JSON + Content → 数据 dict。

    Args:
        config_path: 配置 JSON 文件路径
        content_dir: Content 资料目录路径
        md_data:     可选，预先解析的 markdown 数据（避免重复解析）

    Returns:
        dict: 数据 dict（meta + variables），生成引擎可直接消费
    """
    cfg = load_config(config_path)
    config_dir = os.path.dirname(os.path.abspath(config_path))
    return build_data_cfg(cfg, content_dir, md_data=md_data, config_dir=config_dir)


def build_data_cfg(cfg: dict, content_dir: str, md_data: dict = None,
                   config_dir: str = "") -> dict:
    """解析引擎主入口（接收配置 dict）：配置 + Content → 数据 dict。

    Args:
        cfg:         已加载的配置 dict（含 template / formats / variables）
        content_dir: Content 资料目录路径
        md_data:     可选，预先解析的 markdown 数据（避免重复解析）
        config_dir:  配置所在目录（相对 template 的解析基准，默认用 content_dir/CWD）

    Returns:
        dict: 数据 dict（meta + variables），生成引擎可直接消费
    """
    from ..content_loader import probe_content
    from .markdown_parser import parse as parse_md

    probe = probe_content(content_dir)

    # 解析 Markdown（仅当存在 text/heading 变量时）
    need_md = any(v.get("type") == "text" for v in cfg.get("variables", []))
    if need_md:
        if md_data is None:
            if not probe["md"]:
                raise DataBuildError(
                    f"Content 目录缺少 .md 文本资源: {content_dir}"
                )
            md_data = parse_md(probe["md"])

    # 文本块索引
    blocks_by_id = {}
    headings_by_level = {}
    if md_data:
        for b in md_data.get("text_blocks", []):
            blocks_by_id[b["id"]] = b
        for h in md_data.get("headings", []):
            headings_by_level.setdefault(h["level"], []).append(h)

    # 模板
    template_path = _resolve_template_for_content(cfg, content_dir, config_dir)

    # 逐变量解析
    variables = []
    optional_var_names = []
    for var in cfg.get("variables", []):
        jinja_var = var.get("jinja_var")
        if not jinja_var:
            raise DataBuildError("变量缺少 'jinja_var' 字段")
        vtype = var.get("type", "text")

        if vtype == "text":
            entry = _build_text_var(cfg, var, blocks_by_id, headings_by_level)
        elif vtype == "image":
            entry = _build_image_var(cfg, var, probe)
        elif vtype == "docx_insert":
            entry = _build_docx_var(var, probe)
        elif vtype == "docx_source":
            entry = _build_docx_source_var(cfg, var, probe)
        elif vtype == "pptx_insert":
            entry = _build_pptx_insert_var(var, probe)
        elif vtype == "docx_table":
            entry = _build_docx_table_var(cfg, var, probe)
        else:
            raise DataBuildError(
                f"变量 '{jinja_var}' 的 type '{vtype}' 不是有效类型 (text/image/docx_insert)"
            )

        # optional=true 且资源不存在时返回 None，跳过该变量
        if entry is not None:
            variables.append(entry)
        elif var.get("optional"):
            optional_var_names.append(jinja_var)

    # 输出命名所需字段：doc_title（md 第一个一级标题）+ config.output_name（可覆盖）
    doc_title = md_data.get("doc_title", "") if md_data else ""
    output_name_raw = cfg.get("output_name") or ""
    output_name = _resolve_output_name_vars(output_name_raw, blocks_by_id, headings_by_level)

    return {
        "meta": {
            "template": template_path,
            "content_dir": os.path.abspath(content_dir),
            "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "doc_title": doc_title,
            "output_name": output_name,
            "optional_var_names": optional_var_names,
            "document_type": _resolve_document_type(cfg, template_path),
        },
        "variables": variables,
    }
