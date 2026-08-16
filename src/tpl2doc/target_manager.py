# -*- coding: utf-8 -*-
"""
target_manager —— target 管理

target 定义：一个可复用的"模板 + 配置 JSON"组合，可配合任意 Content 目录一键生成。

target 来源（唯一）：外接 target 仓库
- 仓库列表在 ~/.tpl2doc/config.toml 的 [[repositories]] 中配置
- 本地目录仓库：直接扫描该目录
- git 仓库：自动 clone / pull 到 ~/.tpl2doc/repos/<仓库名>/ 后扫描
- 多仓库按配置顺序合并发现，同名 target 先配置的仓库优先

未配置仓库（config.toml 不存在或没有 repositories）是合法状态：
使用仓库的操作（list / get / register / unregister / update / export）会抛出
TargetError（检查点）；目录直读（read_target_dir）与方法一（显式传参）不受影响。

target 目录结构：
    <name>/
    ├── template.docx  （或 template.doc，见 config.yaml 的 document_type）
    └── config.yaml

API：
    TargetManager().register(name, template, config)
    TargetManager().unregister(name)
    TargetManager().list_targets()
    TargetManager().get(name)
    TargetManager().read_target_dir(path)
"""

import os
import shutil
import subprocess
import sys

import yaml

try:
    import tomllib
except ImportError:  # Python < 3.11
    import tomli as tomllib

from .errors import TargetError

_CONFIG_PATH = os.path.join(os.path.expanduser("~"), ".tpl2doc", "config.toml")
_REPOS_CACHE_ROOT = os.path.join(os.path.expanduser("~"), ".tpl2doc", "repos")

# 旧版配置目录（项目曾用名 docx-gen），首次使用时自动迁移到新路径
_LEGACY_CONFIG_DIR = os.path.join(os.path.expanduser("~"), ".docx-gen")


def _migrate_legacy_config() -> None:
    """旧版 ~/.docx-gen/ 配置迁移到 ~/.tpl2doc/（文件/目录复制，旧目录保留）。

    仅当新路径不存在且旧路径存在时执行；失败静默（不阻塞使用，下次再试）。
    """
    try:
        if os.path.exists(_CONFIG_PATH) or not os.path.isdir(_LEGACY_CONFIG_DIR):
            return
        import shutil
        new_dir = os.path.dirname(_CONFIG_PATH)
        os.makedirs(new_dir, exist_ok=True)
        for name in os.listdir(_LEGACY_CONFIG_DIR):
            src = os.path.join(_LEGACY_CONFIG_DIR, name)
            dst = os.path.join(new_dir, name)
            if not os.path.exists(dst):
                if os.path.isdir(src):
                    shutil.copytree(src, dst)
                else:
                    shutil.copy2(src, dst)
        print(f"[tpl2doc] 已迁移旧配置 ~/.docx-gen/ → {new_dir}（旧目录保留，可手动删除）")
    except Exception:
        pass  # 迁移失败不阻塞，下次读取时再试


def load_config() -> dict:
    """读取 ~/.tpl2doc/config.toml；文件不存在时返回空 dict。

    TOML 解析失败抛 TargetError（配置属于用户写错的场景，明确报错）。
    """
    _migrate_legacy_config()
    if not os.path.isfile(_CONFIG_PATH):
        return {}
    try:
        with open(_CONFIG_PATH, "rb") as f:
            return tomllib.load(f)
    except (OSError, ValueError) as e:
        raise TargetError(f"读取配置文件失败: {_CONFIG_PATH}\n  {e}")


def _is_git_url(url: str) -> bool:
    return url.startswith(("https://", "http://", "git@", "ssh://", "git://", "file://"))


class TargetManager:
    """target 管理器：仓库管理 / 注册 / 删除 / 列出 / 获取。"""

    def __init__(self, config_path: str = None, cache_root: str = None):
        self._config_path = config_path or _CONFIG_PATH
        self._cache_root = cache_root or _REPOS_CACHE_ROOT

    # ---------- 仓库 ----------

    def _load_repos(self) -> list:
        """解析配置中的仓库列表：[{name, url, path, is_git}, ...]；未配置返回 []。"""
        cfg = self._read_cfg()
        repos = []
        for i, r in enumerate(cfg.get("repositories", [])):
            url = str(r.get("url", "")).strip()
            if not url:
                continue
            name = str(r.get("name", "")).strip() or f"repo-{i + 1}"
            if _is_git_url(url):
                repos.append({
                    "name": name, "url": url,
                    "path": os.path.join(self._cache_root, name),
                    "is_git": True,
                })
            else:
                repos.append({
                    "name": name, "url": url,
                    "path": os.path.abspath(url),
                    "is_git": False,
                })
        return repos

    def _read_cfg(self) -> dict:
        """读取配置文件（使用实例注入的路径）。"""
        if not os.path.isfile(self._config_path):
            return {}
        try:
            with open(self._config_path, "rb") as f:
                return tomllib.load(f)
        except (OSError, ValueError) as e:
            raise TargetError(f"读取配置文件失败: {self._config_path}\n  {e}")

    def _ensure_repo(self, repo: dict) -> str:
        """确保仓库可用，返回仓库本地目录。

        - 本地目录：直接返回（目录不存在则报错）
        - git 仓库：不存在则 clone；已存在则 pull（失败仅警告，用本地缓存）
        """
        if not repo["is_git"]:
            if not os.path.isdir(repo["path"]):
                raise TargetError(f"target 仓库目录不存在: {repo['path']}")
            return repo["path"]

        git_dir = os.path.join(repo["path"], ".git")
        if not os.path.isdir(git_dir):
            os.makedirs(self._cache_root, exist_ok=True)
            if not self._git(["clone", repo["url"], repo["path"]]):
                raise TargetError(f"git clone 失败: {repo['url']}")
        else:
            if not self._git(["pull", "--ff-only"], cwd=repo["path"]):
                print(f"[warn] git pull 失败（{repo['url']}），使用本地缓存", file=sys.stderr)
        return repo["path"]

    @staticmethod
    def _git(args: list, cwd: str = None) -> bool:
        try:
            proc = subprocess.run(
                ["git", *args], cwd=cwd,
                capture_output=True, text=True, timeout=120,
            )
            return proc.returncode == 0
        except (OSError, subprocess.SubprocessError):
            return False

    def _require_repos(self) -> list:
        """检查点：获取所有可用仓库的本地目录；未配置仓库时抛 TargetError。

        所有依赖仓库的操作（list / get / register / unregister / update /
        export）必须经过此守卫；目录直读与方法一不经过这里。
        """
        repos = self._load_repos()
        if not repos:
            raise TargetError(
                "未配置 target 仓库：请在 ~/.tpl2doc/config.toml 中设置 [[repositories]]，"
                "或改用方法一（-t/-c/-C）与目录直读（build <目录>）"
            )
        dirs = []
        for repo in repos:
            try:
                dirs.append(self._ensure_repo(repo))
            except TargetError as e:
                raise TargetError(f"仓库 '{repo['name']}': {e}")
        return dirs

    # ---------- 发现 ----------

    def list_targets(self) -> list:
        """列出所有可用 target（扫描全部仓库，同名先配置的仓库优先）。"""
        result = []
        seen = set()
        for repo_dir in self._require_repos():
            if not os.path.isdir(repo_dir):
                continue
            for name in sorted(os.listdir(repo_dir)):
                d = os.path.join(repo_dir, name)
                if not os.path.isdir(d):
                    continue
                if name in seen:
                    continue
                info = self._safe_read(d, name)
                if info:
                    info["source"] = "repository"
                    result.append(info)
                    seen.add(name)
        return result

    def _safe_read(self, target_dir: str, name: str) -> dict:
        """读取 target，单元规则冲突时返回带 error 的 info（不抛异常）。"""
        try:
            return self._read_target_dir(target_dir, name)
        except TargetError as e:
            return {"name": name, "error": str(e), "dir": os.path.abspath(target_dir)}

    def get(self, name: str) -> dict:
        """获取单个 target 信息（按仓库配置顺序查找）。

        Returns:
            {"name", "template", "config", "source", "dir"}
        """
        for repo_dir in self._require_repos():
            tdir = os.path.join(repo_dir, name)
            if os.path.isdir(tdir):
                info = self._read_target_dir(tdir, name)
                if info:
                    info["source"] = "repository"
                    return info
        raise TargetError(f"target '{name}' 不存在（仓库中没有）")

    # ---------- 文档单元发现 ----------

    _SKIP_DIRS = {"Content", "content", "图片资料", "image", "doc", "docs"}
    # 模板文件候选名（按优先级）：.docx / .doc（Word），.pptx / .ppt（PPT）
    _TEMPLATE_FILES = ("template.docx", "template.doc", "template.pptx", "template.ppt")

    def _template_of_config(self, cfg_path: str, base_dir: str) -> str:
        """从 config 解析 template 并解析为绝对路径；失败返回空串。"""
        try:
            with open(cfg_path, "r", encoding="utf-8") as f:
                cfg = yaml.safe_load(f) or {}
            tpl = cfg.get("template", "")
            if not tpl:
                return ""
            tpl = tpl.replace("\\", os.sep).replace("/", os.sep)
            if os.path.isabs(tpl):
                return os.path.abspath(tpl)
            for b in (base_dir, os.getcwd()):
                p = os.path.join(b, tpl)
                if os.path.isfile(p):
                    return os.path.abspath(p)
            return os.path.abspath(os.path.join(base_dir, tpl))
        except (OSError, ValueError, yaml.YAMLError):
            return ""

    def _output_name_of_config(self, cfg_path: str) -> str:
        """config 顶层可选 output_name（输出文件名，不含扩展名）。"""
        try:
            with open(cfg_path, "r", encoding="utf-8") as f:
                cfg = yaml.safe_load(f) or {}
            return cfg.get("output_name") or ""
        except (OSError, ValueError, yaml.YAMLError):
            return ""

    def _make_unit(self, unit_name: str, cfg_path: str) -> dict:
        """构造一个文档单元。"""
        cfg_dir = os.path.dirname(cfg_path)
        return {
            "name": unit_name,
            "config": os.path.abspath(cfg_path),
            "template": self._template_of_config(cfg_path, cfg_dir),
            "output_name": self._output_name_of_config(cfg_path),
        }

    def _find_readme(self, target_dir: str):
        """target 说明文档（README.md 或 说明.md），可选。"""
        for f in ("README.md", "说明.md"):
            p = os.path.join(target_dir, f)
            if os.path.isfile(p):
                return p
        return None

    def _read_target_dir(self, target_dir: str, name: str) -> dict:
        """读取 target 目录，返回 {name, configs, template, config, dir, readme}。

        文档单元规则（根单元 XOR 子单元，互斥）：
        - 根单元：target_dir/template.docx|.doc|.pptx|.ppt + config.yaml → 单文档，文档名 = target 名
        - 子单元：target_dir/<子目录>/template.docx|.doc|.pptx|.ppt + config.yaml → 多文档，文档名 = 子目录名
        - 同时存在根单元与子单元 → TargetError

        configs: [ {name, config, template, output_name}, ... ]（单文档时 1 项）
        """
        root_tpl = next(
            (os.path.join(target_dir, f) for f in self._TEMPLATE_FILES
             if os.path.isfile(os.path.join(target_dir, f))),
            None,
        )
        root_cfg = os.path.join(target_dir, "config.yaml")
        root_unit = root_tpl is not None and os.path.isfile(root_cfg)

        sub_units = []
        try:
            entries = sorted(os.listdir(target_dir))
        except OSError:
            return None
        for e in entries:
            if e in self._SKIP_DIRS or e.startswith("."):
                continue
            d = os.path.join(target_dir, e)
            if not os.path.isdir(d):
                continue
            sub_tpl = next(
                (os.path.join(d, f) for f in self._TEMPLATE_FILES
                 if os.path.isfile(os.path.join(d, f))),
                None,
            )
            if (sub_tpl is not None
                    and os.path.isfile(os.path.join(d, "config.yaml"))):
                sub_units.append(e)

        if root_unit and sub_units:
            raise TargetError(
                f"target '{name}' 的根单元（template.doc/docx+config.yaml）与子单元"
                f"（{sub_units}）同时存在，请二选一：根单元=单文档，子单元=多文档"
            )
        if not root_unit and not sub_units:
            return None

        configs = []
        if root_unit:
            configs.append(self._make_unit(name, root_cfg))
        for sub in sub_units:
            configs.append(self._make_unit(sub, os.path.join(target_dir, sub, "config.yaml")))

        first = configs[0]
        return {
            "name": name,
            "configs": configs,
            "template": first["template"],
            "config": first["config"],
            "dir": os.path.abspath(target_dir),
            "readme": self._find_readme(target_dir),
        }

    # ---------- 注册 / 删除 ----------

    def _first_repo_dir(self) -> str:
        """检查点 + 取第一个仓库目录（add/remove/update 的写入目标）。"""
        dirs = self._require_repos()
        return dirs[0]

    def register(self, name: str, template: str, config: str) -> dict:
        """注册一个 target：复制 template + config 到仓库目录（第一个仓库）。

        template 按源扩展名命名为 template.docx / template.doc / template.pptx /
        template.ppt（与 config 中 template 字段的约定一致）。

        Args:
            name:     target 名称（目录名，安全字符校验）
            template: 模板 .doc/.docx/.ppt/.pptx 路径
            config:   配置 .json 路径

        Returns:
            dict: 注册后的 target 信息

        Raises:
            TargetError: 名称非法 / 文件不存在 / 仓库未配置 / 同名已存在
        """
        self._validate_name(name)

        if not os.path.isfile(template):
            raise TargetError(f"模板文件不存在: {template}")
        if not os.path.isfile(config):
            raise TargetError(f"配置文件不存在: {config}")

        repo_dir = self._first_repo_dir()
        dest = os.path.join(repo_dir, name)
        if os.path.isdir(dest):
            raise TargetError(f"target '{name}' 已在仓库中，请先删除再注册")

        ext = os.path.splitext(template)[1].lower()
        if ext not in (".doc", ".docx", ".ppt", ".pptx"):
            ext = ".docx"
        os.makedirs(dest, exist_ok=True)
        try:
            shutil.copy(template, os.path.join(dest, "template" + ext))
            shutil.copy(config, os.path.join(dest, "config.yaml"))
        except OSError as e:
            raise TargetError(f"复制 target 文件失败: {e}")

        return self.get(name)

    def register_dir(self, name: str, source_dir: str) -> dict:
        """整体目录注册：复制整个 target 目录（根/子单元 + Content + README）到仓库。

        Args:
            name:       target 名称（安全字符校验）
            source_dir: 源 target 目录

        Returns:
            dict: 注册后的 target 信息

        Raises:
            TargetError: 名称非法 / 目录不存在 / 仓库未配置 / 同名已存在 / 非有效 target
        """
        self._validate_name(name)

        if not os.path.isdir(source_dir):
            raise TargetError(f"target 目录不存在: {source_dir}")

        repo_dir = self._first_repo_dir()
        dest = os.path.join(repo_dir, name)
        if os.path.isdir(dest):
            raise TargetError(f"target '{name}' 已在仓库中，请先删除再注册")

        try:
            shutil.copytree(
                source_dir, dest,
                ignore=shutil.ignore_patterns("__pycache__", "*.pyc", ".git"),
            )
        except OSError as e:
            raise TargetError(f"复制 target 目录失败: {e}")

        if not self._read_target_dir(dest, name):
            shutil.rmtree(dest, ignore_errors=True)
            raise TargetError(f"目录 '{source_dir}' 不是有效的 target（缺少 template.doc/docx+config.yaml）")

        return self.get(name)

    def unregister(self, name: str, allow_builtin: bool = False) -> None:
        """从仓库中删除 target。

        target 仓库为唯一来源，无内置保护概念；allow_builtin 参数为兼容保留
        （旧版"删除内置需授权"语义已移除）。

        Args:
            name:          target 名称
            allow_builtin: 兼容保留，无实际作用

        Raises:
            TargetError: target 不存在 / 删除失败
        """
        self._validate_name(name)
        for repo_dir in self._require_repos():
            dest = os.path.join(repo_dir, name)
            if os.path.isdir(dest):
                try:
                    shutil.rmtree(dest)
                except OSError as e:
                    raise TargetError(f"删除 target 失败: {e}")
                return
        raise TargetError(f"target '{name}' 不存在（仓库中没有）")

    def update(self, name: str, template: str = None, config: str = None,
               source_dir: str = None) -> dict:
        """更新 target：先删除仓库中的同名 target，再注册新内容。

        此操作为破坏性操作，会覆盖同名 target 的全部内容。

        Args:
            name:       target 名称
            template:   新模板路径（与 config 配合）
            config:     新配置路径（与 template 配合）
            source_dir: 新 target 目录（整体目录模式，与 template+config 二选一）

        Returns:
            dict: 更新后的 target 信息

        Raises:
            TargetError: target 不存在 / 注册失败
        """
        self._validate_name(name)

        if not self._require_repos():
            raise TargetError(
                "未配置 target 仓库：请在 ~/.tpl2doc/config.toml 中设置 [[repositories]]"
            )

        existed = False
        for repo_dir in self._require_repos():
            if os.path.isdir(os.path.join(repo_dir, name)):
                self.unregister(name)
                existed = True
                break
        if not existed:
            raise TargetError(f"target '{name}' 不存在，无法更新（请使用 add 注册）")

        # 注册新内容
        if source_dir:
            return self.register_dir(name, source_dir)
        elif template and config:
            return self.register(name, template, config)
        else:
            raise TargetError("update 需要 --dir 或 --template + --config")

    def read_target_dir(self, source_dir: str) -> dict:
        """直接读取目录作为 target（不注册，不走仓库检查点）。

        适用于未注册的多文档 target 目录，直接以路径方式使用。
        """
        name = os.path.basename(os.path.abspath(source_dir))
        info = self._read_target_dir(source_dir, name)
        if not info:
            raise TargetError(
                f"目录 '{source_dir}' 不是有效的 target（缺少 template.doc/docx+config.yaml）"
            )
        info["source"] = "directory"
        return info

    @staticmethod
    def _validate_name(name: str):
        if not name or not name.strip():
            raise TargetError("target 名称不能为空")
        if any(c in name for c in r'\/:*?"<>|'):
            raise TargetError(f"target 名称包含非法字符: {name}")
