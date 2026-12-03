# -*- coding: utf-8 -*-
"""从 .drawio 文件自身的几何坐标渲染一张预览图。

注意：这不是 draw.io 的官方导出，只是按 XML 里的 x/y/width/height、填色与连线端点
逐项重画的排版预览，便于评审不装 draw.io 也能看清结构；正式图形请用 draw.io 打开源文件。
"""
import math
import os
import re
import xml.etree.ElementTree as ET

from PIL import Image, ImageDraw, ImageFont

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(BASE, 'deliverables', 'data-flow-template.drawio')
OUT = os.path.join(BASE, 'docs', 'screenshots', '06-data-flow-preview.png')
FONT = r'C:\Windows\Fonts\msyh.ttc'
FONT_B = r'C:\Windows\Fonts\msyhbd.ttc'
SCALE = 1.0
PAD = 24


def style_map(style):
    kv = {}
    for part in (style or '').split(';'):
        if '=' in part:
            k, v = part.split('=', 1)
            kv[k] = v
    return kv


def strip_html(val):
    val = (val or '').replace('<br>', chr(10))
    val = re.sub(r'<[^>]+>', '', val)
    return val.replace('&amp;', '&').replace('&lt;', '<').replace('&gt;', '>')


def main():
    root = ET.parse(SRC).getroot()
    all_cells = root.findall('.//mxCell')
    by_id = {c.get('id'): c for c in all_cells}

    def rel_geom(cell):
        g = cell.find('mxGeometry')
        if g is None:
            return None
        return (float(g.get('x', 0)), float(g.get('y', 0)),
                float(g.get('width', 80)), float(g.get('height', 40)))

    def abs_geom(cell):
        """沿 parent 链累加相对坐标，得到画布绝对坐标。"""
        g = rel_geom(cell)
        if g is None:
            return None
        x, y, w, h = g
        pid = cell.get('parent')
        while pid and pid in by_id:
            pg = rel_geom(by_id[pid])
            if pg is None:
                break
            x += pg[0]
            y += pg[1]
            pid = by_id[pid].get('parent')
        return (x, y, w, h)

    W = int(1660 * SCALE) + PAD * 2
    H = int(1030 * SCALE) + PAD * 2
    img = Image.new('RGB', (W, H), 'white')
    d = ImageDraw.Draw(img)
    f_title = ImageFont.truetype(FONT_B, 24)
    f_lane = ImageFont.truetype(FONT_B, 14)
    f_node = ImageFont.truetype(FONT, 13)
    f_small = ImageFont.truetype(FONT, 11)

    def px(x, y):
        return (PAD + x * SCALE, PAD + y * SCALE)

    # 泳道
    for c in all_cells:
        st = style_map(c.get('style'))
        if 'swimlane' not in st:
            continue
        g = abs_geom(c)
        x0, y0 = px(g[0], g[1])
        x1, y1 = px(g[0] + g[2], g[1] + g[3])
        d.rectangle([x0, y0, x1, y1], fill='#EEF3F9', outline='#B7C4D4')
        d.text((x0 + 10, y0 + 6), strip_html(c.get('value')), font=f_lane, fill='#1F3A5F')

    # 节点（含图例色块）
    skip = {'title', 'legend-title', 'legend-solid', 'legend-dash'}
    for c in all_cells:
        if c.get('vertex') != '1' or c.get('id') in skip:
            continue
        st = style_map(c.get('style'))
        if 'swimlane' in st:
            continue
        g = abs_geom(c)
        if g is None:
            continue
        x0, y0 = px(g[0], g[1])
        x1, y1 = px(g[0] + g[2], g[1] + g[3])
        fill = st.get('fillColor')
        stroke = st.get('strokeColor') or 'B7C4D4'
        fc = '#' + fill.lstrip('#') if fill else 'white'
        d.rounded_rectangle([x0, y0, x1, y1], radius=6, fill=fc, outline='#' + stroke.lstrip('#'))
        color = '#' + (st.get('fontColor') or '1F3A5F').lstrip('#')
        maxw = (x1 - x0) - 18
        lines = []
        for i, raw in enumerate(strip_html(c.get('value')).split(chr(10))):
            font = f_node if i == 0 else f_small
            buf = ''
            for ch in raw:
                if d.textlength(buf + ch, font=font) > maxw and buf:
                    lines.append((buf, font))
                    buf = ch
                else:
                    buf += ch
            if buf:
                lines.append((buf, font))
        ty = y0 + 7
        for ln, font in lines:
            if ty + 14 > y1:
                break
            d.text((x0 + 9, ty), ln, font=font, fill=color)
            ty += 20 if font is f_node else 16

    # 连线
    for c in all_cells:
        if c.get('edge') != '1':
            continue
        s, t = by_id.get(c.get('source')), by_id.get(c.get('target'))
        if s is None or t is None:
            continue
        gs, gt = abs_geom(s), abs_geom(t)
        sc = px(gs[0] + gs[2] / 2, gs[1] + gs[3] / 2)
        tc = px(gt[0] + gt[2] / 2, gt[1] + gt[3] / 2)
        dashed = 'dashed=1' in (c.get('style') or '')
        mid_y = (sc[1] + tc[1]) / 2
        path = [sc, (sc[0], mid_y), (tc[0], mid_y), tc]
        for a, b in zip(path, path[1:]):
            dx, dy = b[0] - a[0], b[1] - a[1]
            dist = math.hypot(dx, dy)
            if dist == 0:
                continue
            if dashed:
                for k in range(0, int(dist), 14):
                    e = min(k + 7, dist)
                    d.line([(a[0] + dx * k / dist, a[1] + dy * k / dist),
                            (a[0] + dx * e / dist, a[1] + dy * e / dist)],
                           fill='#5B6B7C', width=2)
            else:
                d.line([a, b], fill='#5B6B7C', width=2)
        label = strip_html(c.get('value'))
        # 标签放在最长的那一段折线上，避免压住节点文字
        segs = list(zip(path, path[1:]))
        a, b = max(segs, key=lambda s: math.hypot(s[1][0] - s[0][0], s[1][1] - s[0][1]))
        mx, my = (a[0] + b[0]) / 2, (a[1] + b[1]) / 2
        tw = d.textlength(label, font=f_small)
        if abs(a[0] - b[0]) < 2:
            # 竖直段：标签放到线右侧，避免压线
            lx = mx + 8
            d.rectangle([lx - 3, my - 9, lx + tw + 3, my + 9], fill='white')
            d.text((lx, my - 7), label, font=f_small, fill='#33475B')
        else:
            # 水平段：标签靠源端 22% 处，避免多条线的标签在同一条泳道边界上撞在一起
            lx = a[0] + (b[0] - a[0]) * 0.22 - tw / 2
            d.rectangle([lx - 4, my - 17, lx + tw + 4, my + 1], fill='white')
            d.text((lx, my - 15), label, font=f_small, fill='#33475B')

    d.text(px(44, 24), '在用系统与工具 · 数据流向图模板（按 .drawio 坐标重画的预览）',
           font=f_title, fill='#1F3A5F')
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    img.save(OUT)
    print('saved', OUT, img.size)


if __name__ == '__main__':
    main()