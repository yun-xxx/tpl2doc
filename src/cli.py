# -*- coding: utf-8 -*-
"""
tpl2doc CLI 入口（三层架构 · CLI 层）

职责：只做参数解析、打印与退出码，不写业务逻辑。
所有能力都通过调度层（tpl2doc.api）调用，不直接 import 底层模块。

命令一览：
    tpl2doc build -t 模板.docx -c 配置.json -C ./Content -o out.docx    # 方法一：显式传参
    tpl2doc build <target> -C ./Content -o output/                      # 方法二：target（-o 可为目录）
    tpl2doc build <target> -C ./Content --doc 附录 -o output/           #      多文档指定单个
    tpl2doc build --data data.json -o out.docx                          # 方法三：直接给数据 JSON
    tpl2doc data -t 模板.docx -c 配置.json -C ./Content -o data.json    # 仅解析，输出数据 JSON
    tpl2doc data -T <target> -C ./Content -o data/                      #       target 模式（多份）
    tpl2doc scan-template 模板.pptx                                     # 提取模板所有变量（doc/docx/ppt/pptx）
    tpl2doc parse-md 作品介绍.md -o md.json                             # Markdown → 结构化 JSON
    tpl2doc targets list / add / remove / export                        # target 管理
    tpl2doc validate -t 模板.docx -c 配置.json -C ./Content             # 校验，不生成
    tpl2doc hardware-table <源> -o <输出>                                # 硬件表格处理工具
    tpl2doc table-img 数据分析.docx --table 1 -o 表1.png                  # 导出 docx 表格为图片
"""

import os
import sys
import json
import base64
import argparse

# 保证以源码方式运行时 src 在路径中（src/cli.py 所在目录即 src）
_SRC = os.path.dirname(os.path.abspath(__file__))
if _SRC not in sys.path:
    sys.path.insert(0, _SRC)

from tpl2doc import target_manager
from tpl2doc import api
from tpl2doc.errors import DocgenError


def _banner():
    print("tpl2doc — 低代码 Word 文档生成平台\n")


def _default_output() -> str:
    """默认输出路径：~/.tpl2doc/config.toml 的 [defaults].output，未设置回退哨兵值。"""
    cfg = target_manager.load_config()
    out = (cfg.get("defaults") or {}).get("output")
    return str(out).strip() or "output.docx"


def _default_overwrite() -> str:
    """默认覆盖策略：~/.tpl2doc/config.toml 的 [defaults].overwrite。

    取值：prompt（存在时询问，默认）/ always（直接覆盖）/ never（存在时报错），
    未设置或非法时回退 prompt。
    """
    cfg = target_manager.load_config()
    policy = str((cfg.get("defaults") or {}).get("overwrite", "prompt")).strip().lower()
    return policy if policy in ("prompt", "always", "never") else "prompt"


def _ensure_overwrite(output: str) -> None:
    """单文件输出覆盖策略：输出文件已存在时按配置处理。

    - prompt：交互询问（y 覆盖，其他/回车 放弃生成）
    - always：直接覆盖，不询问
    - never：报错退出，拒绝覆盖
    目录输出（多文档）不询问，保持直接覆盖。
    """
    if not output.lower().endswith((".docx", ".doc", ".pptx", ".ppt")):
        return
    if not os.path.isfile(output):
        return
    policy = _default_overwrite()
    if policy == "always":
        return
    if policy == "never":
        raise DocgenError(
            f"输出文件已存在: {output}\n"
            f"（[defaults].overwrite = never，拒绝覆盖；"
            f"可删除该文件或修改 ~/.tpl2doc/config.toml）"
        )
    # prompt：交互询问
    try:
        ans = input(f"输出文件已存在: {output}\n是否覆盖？[y/N] ")
    except EOFError:
        ans = ""
    if ans.strip().lower() not in ("y", "yes"):
        raise DocgenError("已取消生成（不覆盖现有文件）")


def _generate(data, output, no_validate=False):
    """统一生成入口（经调度层）。"""
    print(f"[meta] 模板: {data['meta']['template']}")
    print(f"[meta] 变量数: {len(data['variables'])}")
    _ensure_overwrite(output)
    out = api.generate(data, output, no_validate=no_validate)
    print(f"[OK] 生成完成: {out}")
    return out


# ============================================================
# build 子命令
# ============================================================

def cmd_build(args):
    _banner()
    if args.output is None:
        args.output = _default_output()
    if args.data:
        print("==> 方法三：直接使用数据 JSON")
        return _generate(api.load_data(args.data), args.output,
                         no_validate=args.no_validate)

    if args.template or args.config:
        print("==> 方法一：显式传参（模板 + 配置 + Content）")
        if not args.template:
            raise DocgenError("方法一需要 --template")
        if not args.config:
            raise DocgenError("方法一需要 --config")
        if not args.content:
            raise DocgenError("方法一需要 --content（Content 资料目录）")
        data = api.build_data(args.config, args.content)
        return _generate(data, args.output, no_validate=args.no_validate)

    if args.target:
        print("==> 方法二：注册 target + Content")
        if not args.content:
            raise DocgenError("方法二需要 --content（Content 资料目录）")
        return _build_from_target(
            args.target, args.content, args.output, document=args.doc,
            no_validate=args.no_validate,
        )

    raise DocgenError("缺少生成方式：请使用 --data / -t+-c / target 三者之一")


def _build_from_target(name, content_dir, output, document=None, no_validate=False):
    """方法二（经调度层）：target + Content → 生成。

    支持已注册的 target 名和未注册的目录路径。
    - document 指定 → 只生成该文档单元（-o 可为文件或目录）
    - target 含多个文档单元且未指定 → 一键生成全部（-o 为目录）
    - 单文档单元且未指定 → 原单文档逻辑
    """
    tgt_mgr = target_manager.TargetManager()
    try:
        tgt = tgt_mgr.get(name)
    except DocgenError:
        # 未注册，尝试作为目录路径直接读取
        if os.path.isdir(name):
            tgt = tgt_mgr.read_target_dir(name)
        else:
            raise
    print(f"[target] {tgt['name']} (source={tgt['source']})")
    configs = tgt.get("configs") or [{"name": tgt["name"], "config": tgt["config"]}]

    if document is not None:
        datas = api.build_target_documents(name, content_dir, document=document, target_info=tgt)
        return _generate(datas[0], output, no_validate=no_validate)

    if len(configs) > 1:
        datas = api.build_target_documents(name, content_dir, target_info=tgt)
        out_dir = output if output != "output.docx" else "output"
        print(f"[meta] 文档单元: {len(datas)} 个 → 输出目录: {out_dir}")
        return api.generate_documents(datas, out_dir, no_validate=no_validate)

    data = api.build_data(tgt["config"], content_dir)
    return _generate(data, output, no_validate=no_validate)


# ============================================================
# data / validate / scan-template / parse-md
# ============================================================

def _export_data(data: dict) -> dict:
    """导出数据 JSON 前把 image_blob 字节流转 base64（JSON 不可序列化 bytes）。

    api.generate 从 JSON 读入时会自动还原为字节流，导出 → build --data 闭环可用。
    """
    for var in data.get("variables", []):
        blob = var.get("image_blob")
        if isinstance(blob, (bytes, bytearray)):
            var["image_blob"] = base64.b64encode(bytes(blob)).decode("ascii")
    return data


def cmd_data(args):
    """仅解析：配置 + Content → 数据 JSON（调试用）。"""
    _banner()
    if args.target:
        datas = api.build_target_documents(args.target, args.content, document=args.doc)
        out_dir = args.output if args.output != "data.json" else "data"
        os.makedirs(out_dir, exist_ok=True)
        for data in datas:
            doc = data["meta"]["document"]
            p = os.path.join(out_dir, doc + ".json")
            with open(p, "w", encoding="utf-8") as f:
                json.dump(_export_data(data), f, ensure_ascii=False, indent=2)
            print(f"[OK] 数据 JSON 已导出: {p}")
        print(f"[meta] 文档单元: {len(datas)} 个")
        return
    if not args.template or not args.config or not args.content:
        raise DocgenError("data 命令需要 -t / -c / -C 三个参数（或 -T <target> + -C）")
    data = api.build_data(args.config, args.content)
    with open(args.output, "w", encoding="utf-8") as f:
        json.dump(_export_data(data), f, ensure_ascii=False, indent=2)
    print(f"[OK] 数据 JSON 已导出: {args.output}")
    print(f"[meta] 模板: {data['meta']['template']}")
    print(f"[meta] 变量数: {len(data['variables'])}")


def cmd_validate(args):
    _banner()
    if args.target:
        results = api.validate_target(args.target, args.content, document=args.doc)
        failed = 0
        for doc, errors in results:
            if errors:
                failed += 1
                print(f"[FAIL] 文档 '{doc}' 校验发现 {len(errors)} 个错误:")
                for e in errors:
                    print(f"  - {e}")
            else:
                print(f"[OK] 文档 '{doc}' 校验通过")
        if failed:
            raise SystemExit(1)
        return
    if not args.template or not args.config or not args.content:
        raise DocgenError("validate 命令需要 -t / -c / -C 三个参数（或 -T <target> + -C）")
    data = api.build_data(args.config, args.content)
    errors = api.validate(data)
    if errors:
        print(f"[FAIL] 校验发现 {len(errors)} 个错误:")
        for e in errors:
            print(f"  - {e}")
        raise SystemExit(1)
    print("[OK] 校验通过")


def cmd_scan_template(args):
    _banner()
    vars_ = api.scan_template_vars(args.template)
    if not vars_:
        print("[OK] 模板中无 {{ }} 变量")
        return
    print(f"[OK] 模板变量共 {len(vars_)} 个:")
    for v in vars_:
        print(f"  {{{{ {v} }}}}")


def cmd_parse_md(args):
    _banner()
    if not os.path.isfile(args.md):
        raise DocgenError(f"Markdown 文件不存在: {args.md}")
    data = api.parse_markdown(args.md)
    if args.output:
        with open(args.output, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
        print(f"[OK] 已导出: {args.output}")
    print(f"[meta] doc_title: {data['doc_title']}")
    print(f"[meta] headings: {len(data['headings'])} 个, text_blocks: {len(data['text_blocks'])} 个")


# ============================================================
# targets
# ============================================================

def cmd_targets(args):
    _banner()

    if args.action == "list":
        targets = api.list_targets()
        if not targets:
            print("(无 target)")
            return
        print(f"共 {len(targets)} 个 target:")
        for t in targets:
            if "error" in t:
                print(f"  [{t.get('source', '?')}] {t['name']}  [ERROR] {t['error']}")
                continue
            configs = t.get("configs") or [{"name": t["name"]}]
            docs = "、".join(c["name"] for c in configs)
            print(f"  [{t['source']}] {t['name']}")
            print(f"      文档: {docs}（{len(configs)} 个）")
            print(f"      配置: {t['config']}")
            if t.get("readme"):
                print(f"      说明: {t['readme']}")
        return

    if args.action == "add":
        if args.dir:
            if not args.name:
                raise DocgenError("targets add --dir 需要 --name")
            info = api.register_target_dir(args.name, args.dir)
            print(f"[OK] target 已整体注册: {info['name']} (source={info['source']})")
            print(f"     目录: {info['dir']}")
            return
        if not args.name or not args.template or not args.config:
            raise DocgenError("targets add 需要 --name / --template / --config，或 --name / --dir")
        info = api.register_target(args.name, args.template, args.config)
        print(f"[OK] target 已注册: {info['name']} (source={info['source']})")
        print(f"     目录: {info['dir']}")
        return

    if args.action == "remove":
        if not args.name:
            raise DocgenError("targets remove 需要 --name")
        api.unregister_target(args.name)
        print(f"[OK] target 已删除: {args.name}")
        return

    if args.action == "update":
        if not args.name:
            raise DocgenError("targets update 需要 --name")
        if args.dir:
            info = api.update_target(args.name, source_dir=args.dir)
        elif args.template and args.config:
            info = api.update_target(args.name, template=args.template, config=args.config)
        else:
            raise DocgenError("targets update 需要 --dir 或 --template + --config")
        print(f"[OK] target 已更新: {info['name']} (source={info['source']})")
        print(f"     目录: {info['dir']}")
        return

    if args.action == "export":
        if not args.name:
            raise DocgenError("targets export 需要 --name")
        p = api.export_target(args.name, output=args.output, as_zip=not args.no_zip)
        print(f"[OK] target 已导出: {p}")
        return

    raise DocgenError(f"未知 targets 子命令: {args.action}")


def cmd_hardware_table(args):
    _banner()
    from tpl2doc.hardware_table import process_hardware_table
    n = process_hardware_table(args.source, args.output)
    print(f"[OK] 硬件表格处理完成: {args.output}（匹配 {n} 项）")


def cmd_table_image(args):
    """导出 docx 指定表格为 PNG 图片（整表含单元格内图片/进度条）。"""
    _banner()
    print(f"[table] 导出表格: {args.source} 第 {args.table} 张表")
    out = api.export_table_image(args.source, args.table, output=args.output)
    print(f"[OK] 已导出: {out}")


# ============================================================
# argparse
# ============================================================

def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="tpl2doc",
        description="低代码 Word 文档生成平台（tpl2doc）",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    # build
    p_build = sub.add_parser("build", help="生成文档（三种方式）")
    p_build.add_argument("target", nargs="?", default=None, help="已注册的 target 名（方法二）")
    p_build.add_argument("-t", "--template", default=None, help="模板 .doc/.docx/.ppt/.pptx 路径（方法一）")
    p_build.add_argument("-c", "--config", default=None, help="配置 YAML 路径（方法一）")
    p_build.add_argument("-C", "--content", default=None, help="Content 资料目录路径")
    p_build.add_argument("--data", default=None, help="数据 JSON 路径（方法三）")
    p_build.add_argument("-o", "--output", default=None,
                         help="输出路径：以 .doc/.docx/.ppt/.pptx 结尾为文件；否则为输出目录（默认取 ~/.tpl2doc/config.toml 的 defaults.output，未设置则 output/，自动命名）")
    p_build.add_argument("--doc", default=None, help="（多文档 target）指定只生成某个文档单元")
    p_build.add_argument("--no-validate", action="store_true", help="跳过校验")
    p_build.set_defaults(func=cmd_build)

    # data
    p_data = sub.add_parser("data", help="仅解析：配置 + Content → 数据 JSON")
    p_data.add_argument("-T", "--target", default=None, help="target 名（target 模式，遍历全部文档单元）")
    p_data.add_argument("-t", "--template", default=None, help="模板 .doc/.docx/.ppt/.pptx 路径")
    p_data.add_argument("-c", "--config", default=None, help="配置 YAML 路径")
    p_data.add_argument("-C", "--content", default=None, help="Content 资料目录路径")
    p_data.add_argument("-o", "--output", default="data.json",
                        help="输出路径：单份为 .json；target 模式为目录（默认 data/）")
    p_data.add_argument("--doc", default=None, help="（target 模式）只导出某个文档单元")
    p_data.set_defaults(func=cmd_data)

    # scan-template
    p_scan = sub.add_parser("scan-template", help="提取模板中所有 {{ var }}")
    p_scan.add_argument("template", help="模板 .doc/.docx/.ppt/.pptx 路径")
    p_scan.set_defaults(func=cmd_scan_template)

    # parse-md
    p_md = sub.add_parser("parse-md", help="Markdown → 结构化 JSON")
    p_md.add_argument("md", help=".md 文件路径")
    p_md.add_argument("-o", "--output", default=None, help="输出 JSON 路径")
    p_md.set_defaults(func=cmd_parse_md)

    # validate
    p_val = sub.add_parser("validate", help="校验配置与 Content，不生成")
    p_val.add_argument("-T", "--target", default=None, help="target 名（target 模式，逐文档单元校验）")
    p_val.add_argument("-t", "--template", default=None, help="模板 .doc/.docx/.ppt/.pptx 路径")
    p_val.add_argument("-c", "--config", default=None, help="配置 YAML 路径")
    p_val.add_argument("-C", "--content", default=None, help="Content 资料目录路径")
    p_val.add_argument("-o", "--output", default=None, help="（占位）")
    p_val.add_argument("--doc", default=None, help="（target 模式）只校验某个文档单元")
    p_val.set_defaults(func=cmd_validate)

    # targets
    p_tg = sub.add_parser("targets", help="target 管理（list / add / remove / update / export）")
    p_tg.add_argument("action", choices=["list", "add", "remove", "update", "export"])
    p_tg.add_argument("--name", default=None, help="target 名称")
    p_tg.add_argument("--template", default=None, help="模板 .doc/.docx/.ppt/.pptx 路径（add/update）")
    p_tg.add_argument("--config", default=None, help="配置 YAML 路径（add/update）")
    p_tg.add_argument("--dir", default=None, help="target 目录（add/update 整体注册）")
    p_tg.add_argument("--force", action="store_true", help="（remove）兼容保留；仓库 target 均可直接删除，无需 --force")
    p_tg.add_argument("--no-zip", action="store_true", help="（export）不压缩，导出为目录")
    p_tg.add_argument("-o", "--output", default=None, help="（export）输出路径（默认 ./<name>.zip 或 ./<name>/）")
    p_tg.set_defaults(func=cmd_targets)

    # hardware-table
    p_hw = sub.add_parser("hardware-table", help="硬件表格处理工具")
    p_hw.add_argument("source", help="源硬件清单 .docx 路径")
    p_hw.add_argument("-o", "--output", required=True, help="输出 .docx 路径")
    p_hw.set_defaults(func=cmd_hardware_table)

    # table-img
    p_ti = sub.add_parser("table-img", help="导出 docx 指定表格为 PNG 图片（整表含进度条）")
    p_ti.add_argument("source", help="源 .docx 路径")
    p_ti.add_argument("--table", type=int, required=True, help="表格序号（1 起，文档顺序）")
    p_ti.add_argument("-o", "--output", default=None,
                      help="输出 PNG 路径（缺省 <源文件名>_表<N>.png，当前目录）")
    p_ti.set_defaults(func=cmd_table_image)

    return parser


def main(argv=None):
    parser = build_parser()
    args = parser.parse_args(argv)

    try:
        args.func(args)
        return 0
    except (DocgenError, FileNotFoundError) as e:
        print(f"\n[ERROR] {e}", file=sys.stderr)
        return 1
    except Exception as e:
        print(f"\n[ERROR] 未知错误: {type(e).__name__}: {e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
