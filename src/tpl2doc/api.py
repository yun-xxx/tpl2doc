# -*- coding: utf-8 -*-
"""
tpl2doc 调度层 · 对外 API 唯一入口

三种使用方式：
    # 方法一：显式传参 —— 模板 + 配置 YAML + Content 路径
    data = build_data(config_path="报告.json", content_dir="./Content")
    generate(data, output="报告.docx")          # output 可为目录，自动命名

    # 方法二：注册 target —— 命令行选择 target + Content
    register_target(name="research_report", template="模板.docx", config="报告.json")
    generate_target("research_report", content_dir="./Content", output="报告.docx")

    # 方法二（多文档 target）：调度器一键生成全部 / 指定单个
    generate_target_all("my_target", content_dir="./Content", output_dir="output/")
    generate_target_all("my_target", content_dir="./Content", output_dir="output/", document="附录")

    # 方法三：直接给数据 JSON —— 生成引擎单独使用
    generate("data.json", output="报告.docx")

输出命名规则（output 为目录时）：
    config.output_name > md 第一个一级标题(doc_title) > 文档单元名 > "output"
"""

import os
import json
import re
import shutil
import zipfile
import base64

from .parser.data_builder import build_data as _build_data
from .builder.document_builder import DocumentBuilder
from .parser.template_scanner import scan_template_vars as _scan_template_vars
from .parser.markdown_parser import parse as _parse_markdown
from .target_manager import TargetManager
from .errors import DocgenError, ValidationError


# ---------- 输出命名 ----------

_INVALID_FS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def _sanitize_filename(name: str) -> str:
    """清洗文件名：去非法字符、首尾空白与点。"""
    name = _INVALID_FS.sub("", name).strip().strip(".")
    return name or "output"


def _resolve_output_name(data: dict, multi_doc: bool = False) -> str:
    """按优先级解析输出文件名。

    单文档: output_name > doc_title > document > output
    多文档: output_name > document > doc_title > output（document 是子目录名，天然唯一，避免同名覆盖）
    """
    meta = data.get("meta", {})
    keys = ("output_name", "document", "doc_title") if multi_doc else ("output_name", "doc_title", "document")
    for key in keys:
        v = (meta.get(key) or "").strip()
        if v:
            return _sanitize_filename(v)
    return "output"


# ---------- 方法三 / 生成 ----------

def _make_builder(data: dict, output: str, optional_var_names: set):
    """按 document_type 选择构建器：docx/doc → Word（WPS 文字），pptx/ppt → PPT（WPS 演示）。"""
    doc_type = data.get("meta", {}).get("document_type", "docx")
    if doc_type in ("pptx", "ppt"):
        from .builder.ppt_builder import PptBuilder
        return PptBuilder(data["meta"]["template"], data, output,
                          optional_var_names=optional_var_names)
    return DocumentBuilder(data["meta"]["template"], data, output,
                           optional_var_names=optional_var_names)


def generate(data, output: str, no_validate: bool = False) -> str:
    """生成文档（方法三核心）。

    Args:
        data:        数据 dict，或数据 JSON 文件路径
        output:      输出路径：以 .doc/.docx/.ppt/.pptx 结尾视为文件（直接用）；否则视为目录（自动命名）
        no_validate: 跳过校验（默认 False，严格校验）

    Returns:
        str: 输出文件路径

    Raises:
        DocxAutoToolkitError: 校验或生成失败
    """
    if isinstance(data, dict):
        data_dict = data
    else:
        with open(data, "r", encoding="utf-8") as f:
            data_dict = json.load(f)
    # data 命令导出的 JSON 中 image_blob 为 base64 字符串，还原为字节流
    for var in data_dict.get("variables", []):
        blob = var.get("image_blob")
        if isinstance(blob, str):
            try:
                var["image_blob"] = base64.b64decode(blob)
            except Exception:
                var["image_blob"] = blob.encode("utf-8")

    doc_ext = "." + data_dict.get("meta", {}).get("document_type", "docx")
    if not (output.lower().endswith((".docx", ".doc", ".pptx", ".ppt"))):
        # 目录输出：自动命名
        os.makedirs(output, exist_ok=True)
        output = os.path.join(output, _resolve_output_name(data_dict) + doc_ext)

    optional_var_names = set(data_dict.get("meta", {}).get("optional_var_names", []))
    builder = _make_builder(data_dict, output, optional_var_names)
    if not no_validate:
        errors = builder.validate()
        if errors:
            raise ValidationError(errors)
    builder.generate()
    return output


# ---------- 方法一 / 解析 ----------

def build_data(config_path: str, content_dir: str, **kwargs) -> dict:
    """解析引擎（方法一核心）：配置 YAML + Content → 数据 dict。"""
    return _build_data(config_path, content_dir)


# ---------- 方法二 / target ----------

def register_target(name: str, template: str, config: str) -> dict:
    """注册 target（单模板）。"""
    return TargetManager().register(name, template, config)


def register_target_dir(name: str, source_dir: str) -> dict:
    """整体目录注册 target（根/子单元 + Content + README 一并复制）。"""
    return TargetManager().register_dir(name, source_dir)


def unregister_target(name: str, force: bool = False):
    """删除仓库中的 target（仓库 target 均可直接删除；force 为兼容保留参数）。"""
    return TargetManager().unregister(name, allow_builtin=force)


def read_target_dir(source_dir: str) -> dict:
    """直接读取目录 target（不注册），适用于 build 时直接传目录路径。"""
    return TargetManager().read_target_dir(source_dir)


def update_target(name: str, template: str = None, config: str = None,
                  source_dir: str = None) -> dict:
    """更新仓库中的 target：先删除同名 target，再注册新内容。

    此为破坏性操作，不可撤销。
    """
    return TargetManager().update(name, template=template, config=config, source_dir=source_dir)


def list_targets() -> list:
    """列出所有 target。"""
    return TargetManager().list_targets()


def generate_target(name: str, content_dir: str, output: str,
                    no_validate: bool = False) -> str:
    """使用已注册 target 生成文档（方法二核心，单文档单元）。

    output 为目录时按命名规则自动命名（output_name > doc_title > target 名）。
    """
    tgt = TargetManager().get(name)
    configs = tgt.get("configs") or [{"name": tgt["name"], "config": tgt["config"]}]
    if len(configs) > 1:
        raise DocgenError(
            f"target '{name}' 是多文档 target（{len(configs)} 个文档单元），"
            "请使用 generate_target_all 或指定 document"
        )
    data = _build_data(configs[0]["config"], content_dir)
    data.setdefault("meta", {})["document"] = configs[0]["name"]
    return generate(data, output, no_validate=no_validate)


# ---------- 多文档调度器 ----------

def build_target_documents(name: str, content_dir: str,
                           document: str = None, target_info: dict = None) -> list:
    """调度器（解析侧）：取 target 全部文档单元 → 逐个解析 → 数据 dict 列表。

    Args:
        name:        target 名称
        content_dir: Content 资料目录
        document:    可选，只解析指定文档名；None=全部
        target_info: 可选，外部已解析的 target 信息（目录直读场景传入，
                     避免二次 get 触发仓库检查点）

    Returns:
        list[dict]: 数据 dict 列表，每个 meta.document = 文档名

    Raises:
        DocgenError: target 不存在 / document 名称不存在
    """
    tgt = target_info if target_info is not None else TargetManager().get(name)
    configs = tgt.get("configs") or [{
        "name": tgt["name"], "config": tgt["config"],
    }]

    if document is not None:
        matched = [c for c in configs if c["name"] == document]
        if not matched:
            names = "、".join(c["name"] for c in configs)
            raise DocgenError(
                f"target '{name}' 中没有文档 '{document}'，可用: {names}"
            )
        configs = matched

    datas = []
    for c in configs:
        data = _build_data(c["config"], content_dir)
        data.setdefault("meta", {})["document"] = c["name"]
        if not data["meta"].get("output_name") and c.get("output_name"):
            data["meta"]["output_name"] = c["output_name"]
        datas.append(data)
    return datas


def generate_documents(datas: list, output_dir: str,
                       no_validate: bool = False) -> list:
    """调度器（生成侧）：对数据 dict 列表逐个生成到 output_dir。

    多文档模式下命名优先级：output_name > document > doc_title（document 天然唯一，避免同名覆盖）。
    """
    os.makedirs(output_dir, exist_ok=True)
    outputs = []
    for data in datas:
        doc_ext = "." + data.get("meta", {}).get("document_type", "docx")
        out = os.path.join(output_dir, _resolve_output_name(data, multi_doc=True) + doc_ext)
        outputs.append(generate(data, out, no_validate=no_validate))
    return outputs


def generate_target_all(name: str, content_dir: str, output_dir: str,
                        document: str = None, no_validate: bool = False) -> list:
    """多文档 target 一键生成（调度器合体）。

    - document 为 None：生成全部文档单元到 output_dir
    - document 指定：只生成该文档单元
    """
    datas = build_target_documents(name, content_dir, document=document)
    return generate_documents(datas, output_dir, no_validate=no_validate)


def validate(data: dict) -> list:
    """校验数据 dict，返回错误列表（空 = 通过）。"""
    optional_var_names = set(data.get("meta", {}).get("optional_var_names", []))
    doc_ext = "." + data.get("meta", {}).get("document_type", "docx")
    builder = _make_builder(data, "_validate_." + doc_ext, optional_var_names)
    return builder.validate()


def validate_target(name: str, content_dir: str, document: str = None) -> list:
    """校验 target 全部文档单元，返回 [(文档名, 错误列表)]。"""
    datas = build_target_documents(name, content_dir, document=document)
    return [(d["meta"]["document"], validate(d)) for d in datas]


# ---------- target 导出 ----------

def export_target(name: str, output: str = None, as_zip: bool = True) -> str:
    """导出 target 为 zip 或目录（可搬运到其他电脑）。

    Args:
        name:   target 名称（仓库中的 target）
        output: 输出路径：
                - zip 模式：默认 ./<name>.zip；zip 内顶层为 <name>/（解压即 target 目录）
                - 目录模式：默认 ./<name>/
        as_zip: True=打包 zip；False=复制为目录（不压缩）

    Returns:
        str: 导出路径

    Raises:
        DocgenError: target 不存在 / 导出失败
    """
    tgt = TargetManager().get(name)
    src = tgt["dir"]

    if not as_zip:
        out = output or os.path.join(os.getcwd(), name)
        try:
            shutil.copytree(
                src, out,
                ignore=shutil.ignore_patterns("__pycache__", "*.pyc", ".git"),
            )
        except OSError as e:
            raise DocgenError(f"导出 target 目录失败: {e}")
        return out

    out = output or os.path.join(os.getcwd(), name + ".zip")
    try:
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
            for root, dirs, files in os.walk(src):
                dirs[:] = [d for d in dirs if d not in ("__pycache__", ".git")]
                for f in files:
                    if f.endswith((".pyc", ".pyo")):
                        continue
                    full = os.path.join(root, f)
                    rel = os.path.join(name, os.path.relpath(full, src))
                    zf.write(full, rel)
    except OSError as e:
        raise DocgenError(f"导出 target 失败: {e}")
    return out


# ---------- 内部工具接口 ----------

def scan_template_vars(template_path: str) -> list:
    """① docx 模板解析：提取所有 {{ var }}"""
    return _scan_template_vars(template_path)


def parse_markdown(md_path: str) -> dict:
    """② Markdown 解析：→ 标题/文本块/索引/归属 JSON"""
    return _parse_markdown(md_path)


def load_data(path_or_dict) -> dict:
    """将数据 JSON 文件或 dict 统一为 dict。"""
    if isinstance(path_or_dict, dict):
        return path_or_dict
    with open(path_or_dict, "r", encoding="utf-8") as f:
        return json.load(f)


def export_table_image(docx_path: str, table_index: int, output: str = None) -> str:
    """把 docx 中指定表格导出为 PNG 图片（整表含单元格内图片/进度条）。

    docx_table 变量渲染与 CLI 导出共用此能力：WPS CopyAsPicture 将表格
    按图片放入剪贴板 → 读取原生 PNG 字节 → 写入输出文件。
    导出过程中会短暂占用并清空 Windows 剪贴板。

    Args:
        docx_path:   源 .docx 路径（相对 CWD 或绝对路径）
        table_index: 表格序号（1 起，文档顺序）
        output:      输出 PNG 路径；缺省自动生成 `<源文件名>_表<序号>.png`
                     （当前目录）

    Returns:
        str: 输出 PNG 绝对路径

    Raises:
        DocgenError: 文档不存在 / 导出失败
    """
    import os
    import shutil

    from .builder.table_exporter import export_table_png

    src = os.path.abspath(docx_path)
    if not os.path.isfile(src):
        raise DocgenError(f"文档不存在: {src}")

    try:
        tmp = export_table_png(src, table_index)
    except Exception as e:
        raise DocgenError(f"表格导出失败: {e}")

    if not output:
        stem = os.path.splitext(os.path.basename(src))[0]
        output = f"{stem}_表{table_index}.png"
    output = os.path.abspath(output)
    try:
        os.makedirs(os.path.dirname(output) or ".", exist_ok=True)
        shutil.move(tmp, output)
    except Exception:
        from .builder.wps_utils import remove_temp_file
        remove_temp_file(tmp)
        raise
    return output


__all__ = [
    "generate",
    "build_data",
    "register_target",
    "register_target_dir",
    "unregister_target",
    "read_target_dir",
    "update_target",
    "list_targets",
    "generate_target",
    "generate_target_all",
    "build_target_documents",
    "generate_documents",
    "validate",
    "validate_target",
    "export_target",
    "scan_template_vars",
    "parse_markdown",
    "load_data",
    "export_table_image",
]
