# -*- coding: utf-8 -*-
"""渲染 demo 工作簿：证明在全新填写的数据行上条件格式同样自动生效。"""
import os
import subprocess

import pymupdf

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, 'deliverables', 'it-inventory-demo-filled.xlsx')
OUT = os.path.join(BASE, 'docs', 'screenshots', '05-demo-rows-conditional-format.png')
SOFFICE = r'E:\AI接单\tools\lo\program\soffice.exe'


def main():
    tmp = os.path.join(BASE, 'docs', '_pdf')
    os.makedirs(tmp, exist_ok=True)
    subprocess.run([SOFFICE, '--headless', '--norestore', '--convert-to', 'pdf',
                    '--outdir', tmp, XLSX], check=True, stdout=subprocess.PIPE,
                   stderr=subprocess.STDOUT)
    doc = pymupdf.open(os.path.join(tmp, 'it-inventory-demo-filled.pdf'))
    page = doc[0]
    hdr = page.search_for('系统编号')[0]
    clip = pymupdf.Rect(hdr.x0 - 6, hdr.y0 - 6, page.rect.x1 * 0.80, hdr.y0 + 205)
    pix = page.get_pixmap(matrix=pymupdf.Matrix(3.0, 3.0), clip=clip, alpha=False)
    pix.save(OUT)
    print('saved', OUT, pix.width, pix.height, os.path.getsize(OUT))


if __name__ == '__main__':
    main()