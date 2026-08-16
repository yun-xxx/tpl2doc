# -*- coding: utf-8 -*-
"""tpl2doc 公共异常体系（调度层 + 底层解析/生成共用）"""

# ---------- 底层 · 生成/解析基础异常 ----------

class DocxAutoToolkitError(Exception):
    """工具包基础异常"""
    pass


class TagNotFoundError(DocxAutoToolkitError):
    """哈希标签未找到（TemplateMaker）"""
    def __init__(self, message: str, missing_tag: str = None):
        super().__init__(message)
        self.missing_tag = missing_tag


class DuplicateVariableError(DocxAutoToolkitError):
    """变量名重复（TemplateMaker）"""
    def __init__(self, jinja_var: str):
        super().__init__(f"变量名 '{jinja_var}' 已被使用，不可重复标记")
        self.jinja_var = jinja_var


class ValidationError(DocxAutoToolkitError):
    """校验失败，含所有错误的列表"""
    def __init__(self, errors: list):
        super().__init__(
            f"校验失败，共 {len(errors)} 个错误:\n" +
            "\n".join(f"  - {e}" for e in errors)
        )
        self.errors = errors


class TextReplaceError(DocxAutoToolkitError):
    """文本替换失败（占位符找不到等）"""
    def __init__(self, jinja_var: str, message: str = ""):
        detail = f"文本替换失败：变量 '{jinja_var}'"
        if message:
            detail += f" — {message}"
        super().__init__(detail)
        self.jinja_var = jinja_var


class ImageRenderError(DocxAutoToolkitError):
    """图片渲染失败（文件损坏、格式不支持等）"""
    def __init__(self, jinja_var: str, file: str, message: str = ""):
        detail = f"图片渲染失败：变量 '{jinja_var}'，文件 '{file}'"
        if message:
            detail += f" — {message}"
        super().__init__(detail)
        self.jinja_var = jinja_var
        self.file = file


class InsertError(DocxAutoToolkitError):
    """子文档插入失败（占位符未找到等）"""
    def __init__(self, jinja_var: str, message: str = ""):
        detail = f"子文档插入失败：变量 '{jinja_var}'"
        if message:
            detail += f" — {message}"
        super().__init__(detail)
        self.jinja_var = jinja_var


# ---------- 调度层异常 ----------

class DocgenError(Exception):
    """tpl2doc 基础异常"""
    pass


class ContentError(DocgenError):
    """Content 资料目录异常（结构不符、文件缺失等）"""
    pass


class ConfigError(DocgenError):
    """配置 JSON 异常（格式错误、字段缺失等）"""
    pass


class DataBuildError(DocgenError):
    """解析引擎异常（变量无法解析等）"""
    pass


class TargetError(DocgenError):
    """target 管理异常（重复注册、未找到、单元规则冲突等）"""
    pass


class FatalError(DocgenError):
    """致命错误（CLI 层统一捕获输出）"""
    pass
