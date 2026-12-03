# -*- coding: utf-8 -*-
"""把模板工作簿渲染成截图：LibreOffice 转 PDF，再用 PyMuPDF 按实际内容范围裁成 PNG。"""
import os
import subprocess

import pymupdf

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, 'deliverables', 'it-inventory-template.xlsx')
SHOTS = os.path.join(BASE, 'docs', 'screenshots')
SOFFICE = r'E:\AI接单\tools\lo\program\soffice.exe'


def to_pdf():
    out_dir = os.path.join(BASE, 'docs', '_pdf')
    os.makedirs(out_dir, exist_ok=True)
    subprocess.run([SOFFICE, '--headless', '--norestore', '--convert-to', 'pdf',
                    '--outdir', out_dir, XLSX],
                   check=True, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
    pdf = os.path.join(out_dir, 'it-inventory-template.pdf')
    if not os.path.exists(pdf):
        raise SystemExit('PDF 未生成')
    return pdf


def content_rect(page, pad=10):
    """取页面实际内容（文字块 + 矢量填充）的外接矩形，去掉右侧/下方的空白。"""
    xs0, ys0, xs1, ys1 = [], [], [], []
    for b in page.get_text('blocks'):
        xs0.append(b[0]); ys0.append(b[1]); xs1.append(b[2]); ys1.append(b[3])
    for d in page.get_drawings():
        r = d['rect']
        if r.width < 1 and r.height < 1:
            continue
        xs0.append(r.x0); ys0.append(r.y0); xs1.append(r.x1); ys1.append(r.y1)
    if not xs0:
        return page.rect
    return pymupdf.Rect(min(xs0) - pad, min(ys0) - pad, min(max(xs1) + pad, page.rect.x1),
                        min(max(ys1) + pad, page.rect.y1))


def save(page, clip, zoom, name):
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip, alpha=False)
    path = os.path.join(SHOTS, name)
    pix.save(path)
    return (name, pix.width, pix.height, os.path.getsize(path))


def render(pdf):
    os.makedirs(SHOTS, exist_ok=True)
    doc = pymupdf.open(pdf)
    made = []
    p0, p1, p2 = doc[0], doc[1], doc[2]

    made.append(save(p0, content_rect(p0), 2.4, '01-inventory-sheet-colors.png'))

    # 风险列放大：从「账号归属」表头左边界到「可否导出及格式」表头右边界，含 3 行示例
    hdr_start = p0.search_for('账号归属')[0]
    hdr_end = p0.search_for('可否导出及格式')[0]
    zoom_clip = pymupdf.Rect(hdr_start.x0 - 10, hdr_start.y0 - 12,
                             hdr_end.x1 + 10, hdr_start.y0 + 104)
    made.append(save(p0, zoom_clip, 4.6, '02-risk-columns-zoom.png'))

    made.append(save(p1, content_rect(p1), 2.2, '03-dictionary-sheet.png'))
    made.append(save(p2, content_rect(p2), 2.0, '04-instructions-sheet.png'))
    return made, len(doc)


if __name__ == '__main__':
    pdf = to_pdf()
    made, pages = render(pdf)
    print('pdf_pages', pages)
    for name, w, h, size in made:
        print(f'{name} {w}x{h} {size}B')