# -*- coding: utf-8 -*-
"""
markdown_parser —— Markdown 文本资源解析器

将 Content 目录中的 .md 文件解析为结构化 dict/JSON：
- headings:    全部标题（text / level / index），index 为同一 level 内的序号（1 起）
- text_blocks: 全部文本块（id / lines / text / 归属标题），id 即代码块语言标识符
- 非标题、非文本块的内容一律忽略（可用作注释）

文本块语法：
    ```abstract
    第一行
    第二行
    ```
语言标识符 `abstract` 即文本索引 id，文本内容在代码块内部。

解析产物：
{
  "meta": {...},
  "doc_title": "第一个一级标题",
  "headings": [ {"text": "...", "level": 2, "index": 1}, ... ],
  "text_blocks": [
    { "id": "abstract", "lines": ["第一行", "第二行"],
      "text": "第一行\n第二行",
      "heading": "摘要", "heading_level": 2, "heading_index": 1 },
    ...
  ]
}
"""

import os
import re
from datetime import datetime

HEADING_RE = re.compile(r"^(#{1,6})\s+(.+?)\s*$")
FENCE_OPEN_RE = re.compile(r"^```([A-Za-z_]\w*)\s*$")


def parse(md_path: str) -> dict:
    """解析 Markdown 文件为结构化 dict。

    Args:
        md_path: .md 文件路径

    Returns:
        dict: {meta, doc_title, headings, text_blocks}

    Raises:
        FileNotFoundError: 文件不存在
    """
    if not os.path.exists(md_path):
        raise FileNotFoundError(f"Markdown 文件不存在: {md_path}")

    with open(md_path, "r", encoding="utf-8") as f:
        content = f.read()
    lines = content.split("\n")

    doc_title = None
    headings = []
    text_blocks = []
    level_counts = {}

    current_heading = None  # 最近出现的标题（文本块归属）
    block_id = None         # 当前正在收集的文本块 id
    block_lines = []        # 当前文本块的原始行

    def flush_block():
        nonlocal block_id, block_lines
        if block_id is None:
            return
        # 去掉块首尾的空行（格式噪音）
        while block_lines and not block_lines[0].strip():
            block_lines.pop(0)
        while block_lines and not block_lines[-1].strip():
            block_lines.pop()
        if block_lines:
            text_blocks.append({
                "id": block_id,
                "lines": list(block_lines),
                "text": "\n".join(block_lines),
                "heading": current_heading["text"] if current_heading else None,
                "heading_level": current_heading["level"] if current_heading else None,
                "heading_index": current_heading["index"] if current_heading else None,
            })
        block_id = None
        block_lines = []

    for raw_line in lines:
        line = raw_line.rstrip("\r")

        # 正在收集文本块
        if block_id is not None:
            if line.strip() == "```":
                flush_block()
            else:
                block_lines.append(line)
            continue

        # 标题行
        m = HEADING_RE.match(line)
        if m:
            level = len(m.group(1))
            text = m.group(2).strip()
            level_counts[level] = level_counts.get(level, 0) + 1
            entry = {"text": text, "level": level, "index": level_counts[level]}
            headings.append(entry)
            current_heading = entry
            if level == 1 and doc_title is None:
                doc_title = text
            continue

        # 文本块开始
        m = FENCE_OPEN_RE.match(line)
        if m:
            block_id = m.group(1)
            block_lines = []
            continue

        # 其余内容忽略（注释/普通段落/分隔线）

    flush_block()

    # 无 h1 时回退：优先首个长度>10 的 h2，否则用文件名
    if doc_title is None:
        for h in headings:
            if h["level"] == 2 and len(h["text"]) > 10:
                doc_title = h["text"]
                break
        if doc_title is None:
            doc_title = os.path.splitext(os.path.basename(md_path))[0]

    return {
        "meta": {
            "source": os.path.basename(md_path),
            "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        },
        "doc_title": doc_title,
        "headings": headings,
        "text_blocks": text_blocks,
    }


def parse_str(text: str, source_name: str = "<string>") -> dict:
    """从字符串解析（测试/内存场景），免落盘。"""
    import tempfile
    import uuid

    tmp = os.path.join(tempfile.gettempdir(), f"tpl2doc_{uuid.uuid4().hex}.md")
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            f.write(text)
        return parse(tmp)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
