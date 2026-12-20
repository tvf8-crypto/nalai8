#!/usr/bin/env python3
"""把公众号图文草稿 Markdown 渲染成一份可直接交付的 Word 文档（.docx），图文排好版。

用法:
    python build_draft_docx.py --in draft.md --out 公众号草稿.docx [--accent #E64A19] [--img-width 15]

与 render_wechat_html.py 的分工：
    - 本脚本渲染**整份草稿**（标题、摘要、封面方案、正文、配图清单、合规备注、排版提示、发布前检查），
      用于交付给用户归档、走审、留底；
    - render_wechat_html.py 只取正文，用于粘贴进公众号后台。

支持的标记:
    # 文档标题             -> 居中大标题
    ## 一、章节 / ## 小标题  -> 一级小标题（带色块）
    ### 二级小标题
    > 导语 / 提示块        -> 灰底提示块
    - 列表项
    | a | b | 表格（第二行是 |---|---| 分隔行）
    ![配图建议：说明]      -> 灰色配图占位块
    ![说明](图片路径)      -> 插入实际图片（相对路径按草稿所在目录解析）
    ---                    -> 分隔线
    **加粗**               -> 强调色加粗
    其余非空行             -> 正文段落

依赖: python-docx（缺失时脚本会提示 pip install python-docx）
"""

import argparse
import os
import re
import sys

try:
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt, RGBColor
except ImportError:
    sys.exit('缺少依赖：请先执行  pip install python-docx  再运行本脚本。')

BODY_FONT = '微软雅黑'
HEAD_FONT = '微软雅黑'


def set_run(run, size=12, bold=False, color=None, font=BODY_FONT):
    run.font.name = font
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color.replace('#', '').upper())
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = OxmlElement('w:rFonts')
        rpr.append(rfonts)
    rfonts.set(qn('w:eastAsia'), font)
    rfonts.set(qn('w:ascii'), font)
    rfonts.set(qn('w:hAnsi'), font)


def shade(paragraph, fill):
    ppr = paragraph._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill)
    ppr.append(shd)


def left_border(paragraph, color='07C160', size=18):
    ppr = paragraph._p.get_or_add_pPr()
    borders = OxmlElement('w:pBdr')
    left = OxmlElement('w:left')
    left.set(qn('w:val'), 'single')
    left.set(qn('w:sz'), str(size))
    left.set(qn('w:space'), '8')
    left.set(qn('w:color'), color)
    borders.append(left)
    ppr.append(borders)


def bottom_rule(paragraph, color='DDDDDD'):
    ppr = paragraph._p.get_or_add_pPr()
    borders = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'dashed')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), color)
    borders.append(bottom)
    ppr.append(borders)


def add_inline(paragraph, text, accent, size=12):
    """解析 **加粗**、[文字](链接)、`行内代码`。"""
    text = text.replace('`', '')
    text = re.sub(r'\[([^\]]+)\]\(([^)]+)\)', lambda m: '%s（%s）' % (m.group(1), m.group(2)), text)
    for i, seg in enumerate(re.split(r'\*\*(.+?)\*\*', text)):
        if not seg:
            continue
        if i % 2 == 1:
            set_run(paragraph.add_run(seg), size=size, bold=True, color=accent)
        else:
            set_run(paragraph.add_run(seg), size=size)


def new_para(doc, before=0, after=8, line=1.6, align=None, indent=0):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if indent:
        pf.left_indent = Cm(indent)
    if align:
        p.alignment = align
    return p


def cell_text(cell, text, accent, bold=False, size=10.5, fill=None):
    cell.text = ''
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.25
    if bold:
        set_run(p.add_run(text), size=size, bold=True, color=accent)
    else:
        add_inline(p, text, accent, size=size)
    if fill:
        tcpr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement('w:shd')
        shd.set(qn('w:val'), 'clear')
        shd.set(qn('w:fill'), fill)
        tcpr.append(shd)


def add_table(doc, rows, accent):
    header, body = rows[0], rows[1:]
    cols = max(len(r) for r in rows)
    table = doc.add_table(rows=0, cols=cols)
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    r = table.add_row()
    for i in range(cols):
        cell_text(r.cells[i], header[i] if i < len(header) else '', accent, bold=True, fill='F2F2F2')
    for row in body:
        r = table.add_row()
        for i in range(cols):
            cell_text(r.cells[i], row[i] if i < len(row) else '', accent)
    doc.add_paragraph()


def add_image_or_placeholder(doc, desc, path, doc_dir, width_cm):
    if path:
        full = path if os.path.isabs(path) else os.path.join(doc_dir, path)
        if os.path.exists(full):
            p = new_para(doc, before=6, after=4, line=1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
            p.add_run().add_picture(full, width=Cm(width_cm))
            if desc:
                cap = new_para(doc, before=0, after=10, line=1.2, align=WD_ALIGN_PARAGRAPH.CENTER)
                set_run(cap.add_run(desc), size=9, color='999999')
            return True
        print('  ! 图片不存在，已用占位块代替：%s' % full)

    p = new_para(doc, before=6, after=10, line=1.4, align=WD_ALIGN_PARAGRAPH.CENTER)
    shade(p, 'FAFAFA')
    set_run(p.add_run('［配图位］%s' % (desc or '待补图片')), size=10, color='8A8A8A')
    p.add_run().add_break()
    set_run(p.add_run('（此处插入实际图片，建议宽度 %dcm）' % int(width_cm)), size=8.5, color='B0B0B0')
    return False


def parse_table_row(line):
    line = line.strip()
    if line.startswith('|'):
        line = line[1:]
    if line.endswith('|'):
        line = line[:-1]
    return [c.strip() for c in line.split('|')]


def build(src, dst, accent, width_cm, title):
    with open(src, encoding='utf-8') as f:
        lines = f.read().splitlines()
    doc_dir = os.path.dirname(os.path.abspath(src))

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin = sec.right_margin = Cm(2.6)
    sec.top_margin = cm = Cm(2.4)
    sec.bottom_margin = Cm(2.4)

    style = doc.styles['Normal']
    style.font.name = BODY_FONT
    style.font.size = Pt(12)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), BODY_FONT)

    para_buf, quote_buf, items, table_rows = [], [], [], []
    fig_no = 0
    in_body_title = False

    def flush():
        if para_buf:
            p = new_para(doc, after=10, line=1.7)
            add_inline(p, ''.join(para_buf), accent)
            para_buf.clear()
        if quote_buf:
            p = new_para(doc, before=4, after=14, line=1.6, indent=0.2)
            shade(p, 'F7F7F7')
            left_border(p, accent.replace('#', ''))
            add_inline(p, ''.join(quote_buf), accent, size=11)
            quote_buf.clear()
        if items:
            for it in items:
                p = new_para(doc, after=6, line=1.6, indent=0.5)
                set_run(p.add_run('· '), size=12, color=accent)
                add_inline(p, it, accent)
            items.clear()
        if table_rows:
            add_table(doc, table_rows, accent)
            table_rows.clear()

    for raw in lines:
        s = raw.strip()
        if not s:
            flush()
            continue
        if s.startswith('|') and s.count('|') >= 2:
            if para_buf or quote_buf or items:
                flush()
            if re.match(r'^\|[\s:\-|]+\|?$', s):
                continue
            table_rows.append(parse_table_row(s))
            continue
        if table_rows:
            flush()
        if s == '---':
            flush()
            p = new_para(doc, before=8, after=12, line=1.0)
            bottom_rule(p)
        elif s.startswith('# '):
            flush()
            p = new_para(doc, before=0, after=6, line=1.4, align=WD_ALIGN_PARAGRAPH.CENTER)
            set_run(p.add_run(s[2:]), size=19, bold=True, font=HEAD_FONT)
            if title:
                p2 = new_para(doc, after=16, line=1.2, align=WD_ALIGN_PARAGRAPH.CENTER)
                set_run(p2.add_run(title), size=9.5, color='999999')
        elif s.startswith('### '):
            flush()
            p = new_para(doc, before=10, after=6, line=1.4)
            set_run(p.add_run(s[4:]), size=13.5, bold=True, font=HEAD_FONT)
        elif s.startswith('## '):
            flush()
            p = new_para(doc, before=16, after=8, line=1.4, indent=0.0)
            left_border(p, accent.replace('#', ''))
            set_run(p.add_run(s[3:]), size=16, bold=True, color=accent, font=HEAD_FONT)
        elif s.startswith('!['):
            flush()
            fig_no += 1
            m = re.match(r'!\[(.*?)\]\((.*?)\)', s)
            if m:
                add_image_or_placeholder(doc, m.group(1), m.group(2), doc_dir, width_cm)
            else:
                desc = s[2:s.rfind(']')] if ']' in s else s[2:]
                desc = re.sub(r'^配图建议[:：]\s*', '', desc)
                add_image_or_placeholder(doc, desc, '', doc_dir, width_cm)
        elif s.startswith('> '):
            if para_buf or items:
                flush()
            quote_buf.append(s[2:])
        elif s == '>':
            flush()
        elif re.match(r'^\d+[.、)．]\s', s):
            flush()
            p = new_para(doc, after=6, line=1.6, indent=0.5)
            add_inline(p, s, accent)
        elif s.startswith('- '):
            if para_buf or quote_buf:
                flush()
            items.append(s[2:])
        else:
            if quote_buf or items:
                flush()
            para_buf.append(s)
    flush()

    doc.save(dst)
    return fig_no


def check(src):
    """轻量排版体检，复用与 HTML 版一致的规则。"""
    with open(src, encoding='utf-8') as f:
        text = f.read()
    paras = [p for p in re.split(r'\n\s*\n', text) if p.strip()
             and not p.strip().startswith(('#', '|', '!', '>', '-'))]
    warns = []
    for p in paras:
        n = len(re.sub(r'\s', '', p))
        if n > 250:
            warns.append('段落过长（%d 字），建议拆段：%s……' % (n, p[:20]))
        elif n > 150:
            warns.append('段落偏长（%d 字）：%s……' % (n, p[:20]))
    for phrase in ('在当今社会', '首先，', '其次，', '综上所述', '值得注意的是', '让我们一起'):
        if phrase in text:
            warns.append('疑似 AI 套话「%s」' % phrase)
    return warns


def main():
    ap = argparse.ArgumentParser(description='公众号草稿 -> 图文排版 Word 文档')
    ap.add_argument('--in', dest='src', required=True, help='草稿 Markdown 路径')
    ap.add_argument('--out', dest='dst', required=True, help='输出 .docx 路径')
    ap.add_argument('--accent', default='#E64A19', help='强调色，默认 #E64A19')
    ap.add_argument('--img-width', type=float, default=15.0, help='图片宽度（厘米），默认 15')
    ap.add_argument('--title', default='公众号图文草稿', help='标题下方的小字说明')
    args = ap.parse_args()
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass

    figs = build(args.src, args.dst, args.accent, args.img_width, args.title)
    print('已生成文档：%s（配图/占位 %d 处）' % (args.dst, figs))
    warns = check(args.src)
    if warns:
        print('排版体检 %d 条：' % len(warns))
        for w in warns:
            print('  - ' + w)


if __name__ == '__main__':
    main()
