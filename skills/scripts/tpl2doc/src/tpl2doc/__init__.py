"""tpl2doc —— tpl2doc 调度层

三层架构：
    CLI 层（src/cli.py） → 调度层（本包，对外 API 唯一入口） → 底层（parser 解析 / builder 生成）

对外 API：
    from tpl2doc.api import build_data, generate, register_target, generate_target, ...
"""

from .target_manager import TargetManager
from .errors import (
    DocgenError,
    ContentError,
    ConfigError,
    DataBuildError,
    TargetError,
    FatalError,
    DocxAutoToolkitError,
    ValidationError,
    TextReplaceError,
    ImageRenderError,
    InsertError,
    TagNotFoundError,
    DuplicateVariableError,
)

__version__ = "2.0.1"
__all__ = [
    "TargetManager",
    "DocgenError",
    "ContentError",
    "ConfigError",
    "DataBuildError",
    "TargetError",
    "FatalError",
    "DocxAutoToolkitError",
    "ValidationError",
    "TextReplaceError",
    "ImageRenderError",
    "InsertError",
    "TagNotFoundError",
    "DuplicateVariableError",
    "update_target",
]
