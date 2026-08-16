# -*- coding: utf-8 -*-
"""
hardware_table —— 硬件表格处理工具

从硬件清单 docx 中复制表格，筛选目标硬件行、更新名称与功能描述、插入序号列。
保留原格式与图片。输出为"处理好的表格 docx"，供用户放入 Content/doc/ 后
作为普通 docx_insert 插入。

用法（独立工具）：
    python -m tpl2doc.hardware_table <源硬件清单.docx> -o <输出.docx> \
        [--target "ArduinoNano单片机" ...] [--map 原名=目标名 ...] [--func 名称=功能描述 ...]

默认目标/映射/功能更新参考 config：
    --map "红外感应模块=红外感应模块" "MPU-6050陀螺仪=MPU-6050六轴陀螺仪" ...
"""

import os
import re
import shutil
import argparse

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# 默认目标硬件（未用 --target 指定时全部保留？不：仅保留匹配行）
DEFAULT_TARGETS = [
    "ArduinoNano单片机", "ArduinoNano扩展板",
    "天问ASRPRO2.0语音识别模块", "MPU-6050六轴陀螺仪",
    "红外感应模块", "物理按钮", "WS2812RGBLED灯带",
    "继电器", "4G报警模块",
]

# 默认名称映射：原始表格名称 → 目标名称
DEFAULT_NAME_MAPPING = {
    "ArduinoNano单片机": "ArduinoNano单片机",
    "ArduinoNano扩展板": "ArduinoNano扩展板",
    "红外感应模块": "红外感应模块",
    "MPU-6050陀螺仪": "MPU-6050六轴陀螺仪",
    "继电器": "继电器",
    "4G模块": "4G报警模块",
    "ASR语音识别模块+扬声器": "天问ASRPRO2.0语音识别模块",
    "按键": "物理按钮",
    "LED灯带": "WS2812RGBLED灯带",
}

# 默认功能描述更新：原始表格名称 → 新功能描述
DEFAULT_FUNCTION_UPDATES = {
    "红外感应模块": "检测老人起夜时是否靠近，触发LED灯带自动照明",
    "MPU-6050陀螺仪": "实时监测老人身体加速度变化，检测跌倒事件",
    "继电器": "控制4G报警模块的触发，实现远程报警通知",
    "4G模块": "向预设的家人手机号拨打电话或发送短信通知，实现远程报警",
    "ASR语音识别模块+扬声器": "通过UART串口与Arduino通信，实现语音识别（\"救命\"呼救识别、\"打开/关闭辅助灯光\"）与语音播报安抚功能",
    "按键": "床头或易触及位置安装，老人按下后立即触发报警",
    "LED灯带": "根据主控信号实现辅助灯光开启和关闭，提供暖黄色夜间照明",
}


def _clean(s: str) -> str:
    return re.sub(r"\s+", "", s.strip())


def _set_cell_text(cell, new_text: str):
    """替换单元格内第一段的文字，保留原有格式"""
    for p in cell.paragraphs:
        for r in p.runs:
            r.text = ""
        if p.runs:
            p.runs[0].text = new_text
        else:
            p.add_run(new_text)
        break


def _make_seq_cell(text: str):
    """创建序号列的单元格 XML 元素，含居中段落"""
    tc = OxmlElement("w:tc")

    tcPr = OxmlElement("w:tcPr")
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), "900")
    tcW.set(qn("w:type"), "dxa")
    tcPr.append(tcW)
    tc.append(tcPr)

    p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    pPr.append(jc)
    p.append(pPr)

    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "24")  # 12pt
    rPr.append(sz)
    r.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    r.append(t)
    p.append(r)
    tc.append(p)

    return tc


def process_hardware_table(source_docx: str, output_path: str,
                           targets: list = None,
                           name_mapping: dict = None,
                           function_updates: dict = None) -> int:
    """处理硬件清单表格。

    Args:
        source_docx:     源硬件清单 .docx
        output_path:     输出 .docx 路径
        targets:         目标硬件列表（用于日志，实际匹配以 name_mapping 为准）
        name_mapping:    原始名称 → 目标名称 映射
        function_updates: 原始名称 → 新功能描述 映射

    Returns:
        int: 匹配到的硬件数量

    Raises:
        FileNotFoundError: 源文件不存在
        ValueError:        表格为空
    """
    if not os.path.isfile(source_docx):
        raise FileNotFoundError(f"硬件清单文件不存在: {source_docx}")

    mapping = dict(DEFAULT_NAME_MAPPING if name_mapping is None else name_mapping)
    updates = dict(DEFAULT_FUNCTION_UPDATES if function_updates is None else function_updates)

    src = Document(source_docx)
    if not src.tables:
        raise ValueError(f"文档中无表格: {source_docx}")
    table = src.tables[0]

    # 1. 确定列索引
    header = [_clean(c.text) for c in table.rows[0].cells]
    name_col = func_col = 0
    for ci, h in enumerate(header):
        if "名称" in h:
            name_col = ci
        elif "功能" in h or "用途" in h or "作用" in h:
            func_col = ci

    # 2. 解析所有数据行
    items = []
    for row_idx, row in enumerate(table.rows[1:], 1):
        cells = row.cells
        if len(cells) <= max(name_col, func_col):
            continue
        name = cells[name_col].text.strip()
        if not name:
            continue
        items.append({
            "row_idx": row_idx,
            "name": name,
            "name_clean": _clean(name),
            "function": cells[func_col].text.strip(),
        })

    # 3. 匹配目标硬件（按 name_mapping 的 key）
    matched_item_map = {}  # row_idx -> {matched_name, function}
    for item in items:
        for orig, target in mapping.items():
            if _clean(orig) == item["name_clean"]:
                info = {"matched_name": target, "function": item["function"]}
                for fk, fv in updates.items():
                    if _clean(fk) == item["name_clean"]:
                        info["function"] = fv
                        break
                matched_item_map[item["row_idx"]] = info
                break

    if not matched_item_map:
        # 无匹配项，创建仅含表头的空文档
        doc = Document()
        doc.add_paragraph("（无匹配硬件）")
        doc.save(output_path)
        return 0

    # 4. 更新匹配行的名称和功能文本
    for row_idx, info in matched_item_map.items():
        row = table.rows[row_idx]
        _set_cell_text(row.cells[name_col], info["matched_name"])
        _set_cell_text(row.cells[func_col], info["function"])

    # 5. 删除不匹配的行（从后往前，避免索引偏移）
    for row_idx in range(len(table.rows) - 1, 0, -1):
        if row_idx not in matched_item_map:
            table._tbl.remove(table.rows[row_idx]._tr)

    # 6. 为每行插入序号列
    seq_num = 0
    for row in table.rows:
        tc = _make_seq_cell("序号" if seq_num == 0 else str(seq_num))
        row._tr.insert(0, tc)
        seq_num += 1

    src.save(output_path)
    return len(matched_item_map)


def main(argv=None):
    parser = argparse.ArgumentParser(
        prog="tpl2doc hardware-table",
        description="处理硬件清单表格：目标匹配 + 功能更新 + 序号列",
    )
    parser.add_argument("source", help="源硬件清单 .docx 路径")
    parser.add_argument("-o", "--output", required=True, help="输出 .docx 路径")
    parser.add_argument("--target", action="append", default=None,
                        help="目标硬件名（可多次，仅日志用途）")
    parser.add_argument("--map", action="append", default=None,
                        help="名称映射 原名=目标名（可多次，默认内置映射）")
    parser.add_argument("--func", action="append", default=None,
                        help="功能更新 名称=功能描述（可多次，默认内置更新）")
    args = parser.parse_args(argv)

    mapping = {}
    for item in (args.map or []):
        if "=" in item:
            k, v = item.split("=", 1)
            mapping[k] = v
    updates = {}
    for item in (args.func or []):
        if "=" in item:
            k, v = item.split("=", 1)
            updates[k] = v

    try:
        n = process_hardware_table(
            args.source, args.output,
            targets=args.target, name_mapping=mapping, function_updates=updates,
        )
        print(f"[OK] 硬件表格处理完成: {args.output}（匹配 {n} 项）")
    except Exception as e:
        raise SystemExit(f"[ERROR] {e}")


if __name__ == "__main__":
    main()
