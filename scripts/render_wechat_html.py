#!/usr/bin/env python3
"""把公众号草稿 Markdown 渲染成可直接粘贴到公众号后台的内联样式 HTML，并输出排版体检报告。

用法:
    python render_wechat_html.py --in draft.md --out draft.html [--title "标题"] [--accent #E64A19] [--no-check]

支持的标记（公众号后台不认 class，本脚本全部输出内联 style）:
    ## 小标题            -> 带左侧色条的小标题
    ### 二级小标题
    > 导语/提醒块        -> 连续多行合并为一个块
    - 列表项
    ![配图建议：...]     -> 灰色配图占位块
    ---                  -> 虚分隔线
    **加粗**             -> 强调色加粗
    其余非空行           -> 正文段落（连续行合并为一段）

只取草稿里的正文部分：若存在 "## 三、正文"（或 "## 正文"）则只渲染该标题之后到下一个二级标题之前的内容；
否则渲染全文并跳过一级标题。
"""

import argparse
import base64
import os
import re
import sys
from html import escape

AI_PHRASES = [
    '在当今社会', '随着社会', '随着时代', '首先，', '其次，', '再次，', '最后，',
    '综上所述', '总而言之', '值得注意的是', '不难发现', '不仅', '让我们一起',
    '深入贯彻', '全面提升', '有效促进', '具有重要意义', '接下来我们来看', '下面进入',
]
EXTREME_WORDS = ['最好', '最佳', '唯一', '独家', '顶级', '国家级', '100%', '绝对',
                 '彻底解决', '保证', '根治', '包治', '万能', '永久有效', '史无前例', '前所未有']
EXTREME_REGEX = [(r'第[一二]品牌', '第一/第二品牌'),
                 (r'排名第[一二]', '排名第一'),
                 (r'(行业|全国|全球|全省|全市|全县)第[一二]', '行业/全国第一')]
BODY_HEADINGS = ('## 三、正文', '## 正文', '## 正文内容')
END_SECTIONS = ('配图', '合规', '排版', '发布')


def _section_name(line):
    """识别「## 四、配图清单」这类带中文序号的文档章节标题，返回章节名。"""
    m = re.match(r'^##\s*[一二三四五六七八九十]+\s*[、.．]\s*(.+)$', line)
    return m.group(1).strip() if m else None


def split_body(text):
    lines = text.splitlines()
    start, end = None, len(lines)
    for i, line in enumerate(lines):
        s = line.strip()
        if s in BODY_HEADINGS or (s.startswith('## ') and s[3:].strip().startswith('正文')):
            start = i + 1
            break
    if start is not None:
        for j in range(start, len(lines)):
            name = _section_name(lines[j])
            if name and name.startswith(END_SECTIONS):
                end = j
                break
        return lines[start:end]
    return [l for l in lines if not l.startswith('# ')]


def inline(text, accent):
    out = escape(text).replace('&#x27;', "'").replace('`', '')
    out = re.sub(r'\*\*(.+?)\*\*',
                 lambda m: '<strong style="color:%s;font-weight:bold;">%s</strong>' % (accent, m.group(1)),
                 out)
    return out


def prepare_image(full, max_width=1080, quality=82):
    """为内嵌做准备：超宽或过大的图先压一版（仅内存，不改原文件）。返回 (bytes, mime, 说明)。"""
    try:
        from PIL import Image
    except ImportError:
        with open(full, 'rb') as f:
            return f.read(), None, ''
    import io
    img = Image.open(full)
    w, h = img.size
    need = w > max_width
    has_alpha = img.mode in ('RGBA', 'LA') or (img.mode == 'P' and 'transparency' in img.info)
    if not need:
        with open(full, 'rb') as f:
            raw = f.read()
        if len(raw) <= 700 * 1024:
            return raw, None, ''
    if need:
        h = int(h * max_width / w)
        img = img.resize((max_width, h), Image.LANCZOS)
    buf = io.BytesIO()
    if has_alpha:
        img.convert('RGBA').save(buf, format='PNG', optimize=True)
        mime = 'image/png'
    else:
        img.convert('RGB').save(buf, format='JPEG', quality=quality, optimize=True, progressive=True)
        mime = 'image/jpeg'
    return buf.getvalue(), mime, '已压缩至 %dpx 宽、%.0f KB' % (min(max_width, w), len(buf.getvalue()) / 1024.0)


def render(lines, accent, base_dir='.', embed=True, img_max_width=1080):
    body_style = 'font-size:16px;line-height:1.75;letter-spacing:0.5px;color:#3f3f3f;margin:0 0 20px;text-align:justify;'
    h2_style = ('font-size:18px;font-weight:bold;color:#1a1a1a;margin:36px 0 18px;padding-left:12px;'
                'border-left:4px solid %s;line-height:1.4;' % accent)
    h3_style = 'font-size:17px;font-weight:bold;color:#1a1a1a;margin:28px 0 14px;line-height:1.4;'
    quote_style = ('background:#F7F7F7;border-left:3px solid %s;padding:14px 16px;margin:0 0 24px;'
                   'font-size:15px;line-height:1.75;color:#5a5a5a;' % accent)
    ul_style = 'margin:0 0 20px;padding-left:22px;'
    li_style = 'font-size:16px;line-height:1.75;color:#3f3f3f;margin:0 0 10px;'
    fig_style = ('border:1px dashed #c8c8c8;background:#FAFAFA;color:#8a8a8a;font-size:14px;'
                 'line-height:1.7;padding:26px 18px;margin:24px 0;text-align:center;')
    img_wrap = 'margin:24px 0;text-align:center;'
    img_style = 'width:100%;display:block;border:0;border-radius:2px;'
    cap_style = 'font-size:13px;color:#999999;text-align:center;margin:8px 0 24px;line-height:1.6;'
    hr_style = 'border:none;border-top:1px dashed #dcdcdc;margin:32px 0;'

    out, para, quote, items = [], [], [], []
    fig_no = 0

    def flush():
        if para:
            out.append('<p style="%s">%s</p>' % (body_style, inline(''.join(para), accent)))
            para.clear()
        if quote:
            out.append('<section style="%s">%s</section>' % (quote_style, inline(''.join(quote), accent)))
            quote.clear()
        if items:
            lis = ''.join('<li style="%s">%s</li>' % (li_style, inline(t, accent)) for t in items)
            out.append('<ul style="%s">%s</ul>' % (ul_style, lis))
            items.clear()

    for raw in lines:
        line = raw.rstrip()
        s = line.strip()
        if not s:
            flush()
            continue
        if s == '---':
            flush()
            out.append('<hr style="%s">' % hr_style)
        elif s.startswith('### '):
            flush()
            out.append('<h3 style="%s">%s</h3>' % (h3_style, inline(s[4:], accent)))
        elif s.startswith('## '):
            flush()
            out.append('<h2 style="%s">%s</h2>' % (h2_style, inline(s[3:], accent)))
        elif s.startswith('!['):
            flush()
            fig_no += 1
            m = re.match(r'!\[(.*?)\]\((.*?)\)', s)
            if m:
                desc, path = m.group(1), m.group(2)
            else:
                desc, path = (s[2:s.rfind(']')] if ']' in s else s[2:]), ''
            desc = re.sub(r'^配图建议[:：]\s*', '', desc)
            full = path if os.path.isabs(path) else os.path.join(base_dir, path) if path else ''
            if path and embed and full and os.path.isfile(full):
                raw, mime_override, note = prepare_image(full, max_width=img_max_width)
                ext = os.path.splitext(full)[1].lower().lstrip('.') or 'png'
                mime = mime_override or ('image/jpeg' if ext in ('jpg', 'jpeg') else 'image/%s' % ext)
                b64 = base64.b64encode(raw).decode('ascii')
                if note:
                    print('  · %s %s' % (os.path.basename(full), note))
                out.append('<section style="%s"><img src="data:%s;base64,%s" style="%s"></section>'
                           % (img_wrap, mime, b64, img_style))
                if desc:
                    out.append('<p style="%s">%s</p>' % (cap_style, escape(desc)))
            else:
                out.append(
                    '<section style="%s">【配图 %d】%s<br><span style="font-size:12px;color:#b0b0b0;">'
                    '（此处替换为实际图片，宽度 100%%）</span></section>'
                    % (fig_style, fig_no, escape(desc)))
        elif re.match(r'^\d+[.、)．]\s', s):
            flush()
            out.append('<p style="%s">%s</p>' % (body_style, inline(s, accent)))
        elif s.startswith('> '):
            if para or items:
                flush()
            quote.append(s[2:])
        elif s == '>':
            flush()
        elif s.startswith('- '):
            if para or quote:
                flush()
            items.append(s[2:])
        else:
            if quote or items:
                flush()
            para.append(s)
    flush()

    return ('<section style="font-family:-apple-system,BlinkMacSystemFont,\'Helvetica Neue\',\'PingFang SC\','
            '\'Microsoft YaHei\',sans-serif;padding:0 2px;">\n' + '\n'.join(out) + '\n</section>\n')


def check(lines):
    paras, cur = [], []
    for raw in lines:
        s = raw.strip()
        if not s or s == '---' or s.startswith('#') or s.startswith('![') or s.startswith('- '):
            if cur:
                paras.append(''.join(cur))
                cur = []
            continue
        s = re.sub(r'^>\s?', '', s)
        if s:
            cur.append(s)
    if cur:
        paras.append(''.join(cur))

    total = sum(len(p) for p in paras)
    warn = []
    for p in paras:
        n = len(p)
        if n > 250:
            warn.append('段落过长（%d 字）：%s……' % (n, p[:22]))
        elif n > 150:
            warn.append('段落偏长（%d 字），建议拆成两段：%s……' % (n, p[:22]))
    long_tail = 0
    for p in paras:
        long_tail = long_tail + 1 if len(p) > 120 else 0
        if long_tail >= 4:
            warn.append('连续 4 段都超过 120 字，建议插入小标题或配图')
            long_tail = 0
    for phrase in AI_PHRASES:
        for p in paras:
            if phrase in p:
                warn.append('疑似 AI 套话「%s」：%s……' % (phrase, p[:18]))
                break
    hits = [w for w in EXTREME_WORDS if any(w in p for p in paras)]
    for pat, label in EXTREME_REGEX:
        if any(re.search(pat, p) for p in paras):
            hits.append(label)
    if hits:
        warn.append('疑似极限词/绝对化表述：%s（合规自查再确认）' % '、'.join(hits))
    bangs = sum(p.count('！') + p.count('!') for p in paras)
    if bangs > 2:
        warn.append('感叹号 %d 个，偏多' % bangs)
    figs = sum(1 for l in lines if l.strip().startswith('!['))
    per = total / figs if figs else 0
    if figs == 0:
        warn.append('全文没有配图位，建议每 300–500 字安排一张')
    elif per > 700:
        warn.append('平均每 %d 字才一张图，偏疏' % int(per))
    return total, len(paras), figs, warn


def main():
    ap = argparse.ArgumentParser(description='公众号草稿 -> 内联样式 HTML')
    ap.add_argument('--in', dest='src', required=True, help='草稿 Markdown 路径')
    ap.add_argument('--out', dest='dst', required=True, help='输出 HTML 路径')
    ap.add_argument('--title', default='', help='文章标题（写入 HTML 注释，便于核对）')
    ap.add_argument('--accent', default='#E64A19', help='强调色，默认 #E64A19')
    ap.add_argument('--no-check', dest='check', action='store_false', help='跳过排版体检')
    ap.add_argument('--no-embed-images', dest='no_embed', action='store_true',
                    help='不内嵌图片，只输出灰底配图位')
    ap.add_argument('--img-max-width', type=int, default=1080,
                    help='内嵌图片的最大宽度（像素），默认 1080')
    args = ap.parse_args()

    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass

    with open(args.src, encoding='utf-8') as f:
        text = f.read()
    lines = split_body(text)
    base_dir = os.path.dirname(os.path.abspath(args.src))
    html = render(lines, args.accent, base_dir, not args.no_embed, args.img_max_width)
    head = ('<!-- 公众号图文草稿：%s\n     使用方式：用浏览器打开本文件 → 全选正文 → 复制 → 粘贴到公众号编辑器正文区，'
            '图片会随剪贴板一并带过去；标题、摘要、封面在后台单独填写。 -->\n' % (args.title or '未命名'))
    with open(args.dst, 'w', encoding='utf-8') as f:
        f.write(head + html)

    print('已生成：%s' % args.dst)
    if args.check:
        total, npar, figs, warn = check(lines)
        print('字数约 %d，段落 %d，配图位 %d' % (total, npar, figs))
        if warn:
            print('排版体检发现 %d 条建议：' % len(warn))
            for w in warn:
                print('  - ' + w)
        else:
            print('排版体检通过，未见明显问题。')


if __name__ == '__main__':
    main()
