# -*- coding: utf-8 -*-
"""
TemplateMaker —— 模板制作器

基于 body 子元素遍历，将含哈希标签的章节内容替换为 {{ jinja_var }} 占位符。
只决定变量名，不关心后续填文本还是图片还是子文档。
"""

from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy
import re

from ..errors import TagNotFoundError, DuplicateVariableError

WML = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'


def _child_text(child):
    """提取 body 子元素的纯文本。支持 <w:p>（含子run）和 <w:tbl>（简略表格文本）。"""
    texts = child.findall('.//{%s}t' % WML)
    return ''.join(t.text or '' for t in texts).strip()


def _is_p(child):
    """判断是否是段落标签"""
    tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
    return tag == 'p'


def _is_tbl(child):
    """判断是否是表格标签"""
    tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
    return tag == 'tbl'


def _set_para_text_from_element(para_elem, new_text):
    """替换段落元素的全部文字，保留样式。直接操作 lxml 元素。"""
    # 删除所有 <w:r>
    for r in para_elem.findall('.//{%s}r' % WML):
        para_elem.remove(r)
    # 获取 <w:pPr> 如果有
    pPr = para_elem.find('{%s}pPr' % WML)
    # 创建新 run
    new_r = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    # 设置基本格式
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:eastAsia'), '宋体')
    rFonts.set(qn('w:ascii'), 'Times New Roman')
    rPr.append(rFonts)
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '24')  # 12pt
    rPr.append(sz)
    new_r.append(rPr)
    t = OxmlElement('w:t')
    t.text = new_text
    t.set(qn('xml:space'), 'preserve')
    new_r.append(t)
    # 插入到 pPr 之后（如果有），否则在开头
    if pPr is not None:
        pPr.addnext(new_r)
    else:
        para_elem.insert(0, new_r)


class TemplateMaker:
    """模板制作器。

    从原始文档中用哈希标签圈定章节范围，删除中间内容后插入 {{ jinja_var }} 占位符。

    用法:
        maker = TemplateMaker("原始文档.docx")
        maker.mark_section("#abstract_start#", "#abstract_end#", "abstract")
        maker.mark_section("#methods_start#", "#methods_end#", "methods")
        maker.save("模板.docx")
    """

    def __init__(self, source_path: str):
        """加载原始文档。

        Args:
            source_path: 原始 .docx 文件路径
        """
        self._doc = Document(source_path)
        self._source_path = source_path
        self._tags = []  # [{jinja_var, start_tag, end_tag}]
        self._used_vars = set()

    def mark_section(self, start_tag: str, end_tag: str, jinja_var: str):
        """标记一个章节为变量。

        在文档 body 子元素中找到 start_tag 和 end_tag 所在的段落，
        删除两者之间的全部内容（段落、图片、表格等），
        将 start_tag 段落替换为 {{ jinja_var }} 占位符，删除 end_tag 段落。

        Args:
            start_tag: 起始哈希标签，如 "#abstract_start#"
            end_tag:   结束哈希标签，如 "#abstract_end#"
            jinja_var: 变量名，模板中将生成 {{ jinja_var }}

        Raises:
            DuplicateVariableError: 变量名已被使用
            TagNotFoundError: 哈希标签未找到
        """
        # 检查变量重名
        if jinja_var in self._used_vars:
            raise DuplicateVariableError(jinja_var)

        body = self._doc.element.body
        children = list(body)

        # 找到 start_tag 和 end_tag 的位置
        idx_start = None
        idx_end = None

        for i, child in enumerate(children):
            if not _is_p(child):
                continue
            text = _child_text(child)
            if text == start_tag and idx_start is None:
                idx_start = i
            elif text == end_tag and idx_end is None and idx_start is not None:
                idx_end = i
                break

        # 错误检查
        if idx_start is None:
            raise TagNotFoundError(
                f"未找到起始标签 '{start_tag}'，请确认该段落内容精确等于此文本",
                missing_tag=start_tag
            )
        if idx_end is None:
            raise TagNotFoundError(
                f"未找到结束标签 '{end_tag}'。" +
                ("起始标签在位置 {0}，但其后未找到结束标签".format(idx_start) if idx_start is not None else ""),
                missing_tag=end_tag
            )

        # 收集中间要删除的子元素（idx_start+1 到 idx_end-1）
        to_remove = []
        for i in range(idx_start + 1, idx_end):
            tag = children[i].tag.split('}')[-1] if '}' in children[i].tag else children[i].tag
            if tag in ('p', 'tbl'):
                to_remove.append(children[i])

        # 从下到上删除中间元素
        for elem in reversed(to_remove):
            body.remove(elem)

        # 重新获取 children（删除后索引变化），定位 start_tag 和 end_tag 段落
        children = list(body)
        idx_start_new = None
        idx_end_new = None
        for i, child in enumerate(children):
            if not _is_p(child):
                continue
            text = _child_text(child)
            if text == start_tag and idx_start_new is None:
                idx_start_new = i
            elif text == end_tag and idx_end_new is None:
                idx_end_new = i

        if idx_start_new is None or idx_end_new is None:
            raise TagNotFoundError(
                f"删除中间内容后无法重新定位标签",
                missing_tag=start_tag if idx_start_new is None else end_tag
            )

        # 替换 start_tag 段落为 {{ jinja_var }}
        placeholder = "{{ %s }}" % jinja_var
        _set_para_text_from_element(children[idx_start_new], placeholder)

        # 删除 end_tag 段落
        body.remove(children[idx_end_new])

        # 记录
        self._tags.append({
            "jinja_var": jinja_var,
            "start_tag": start_tag,
            "end_tag": end_tag,
        })
        self._used_vars.add(jinja_var)

    def list_all_tags(self) -> list:
        """列出模板中所有已标记的变量。

        Returns:
            变量信息列表，每项含 jinja_var, start_tag, end_tag
        """
        return list(self._tags)

    def save(self, output_path: str):
        """保存模板文件。

        Args:
            output_path: 输出 .docx 路径
        """
        self._doc.save(output_path)
