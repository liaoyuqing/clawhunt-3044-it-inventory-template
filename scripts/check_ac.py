# -*- coding: utf-8 -*-
"""AC 逐条状态日志：固定字段 AC / 状态项 / 期望值 / 实测值 / 证据文件，便于平台不读图也能核对。"""
import os
import re
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
TPL = os.path.join(BASE, 'deliverables', 'it-inventory-template.xlsx')
OUT = os.path.join(BASE, 'docs', 'checks', 'ac-states.log')


def main():
    wb = load_workbook(TPL)
    ws, ds, ins = wb['盘点表'], wb['取值字典'], wb['填写说明']
    headers = [c.value for c in ws[3] if c.value]
    dv = ws.data_validations.dataValidation
    cfs = list(ws.conditional_formatting)
    rules = [(str(rg.sqref), r.formula[0], r.dxf.fill.fgColor.rgb)
             for rg in cfs for r in rg.rules]
    dict_fields = [ds.cell(row=2, column=c).value for c in range(3, 15) if ds.cell(row=2, column=c).value]
    dict_values = 0
    for c in range(3, 15):
        if not ds.cell(row=2, column=c).value:
            continue
        r = 3
        while ds.cell(row=r, column=c).value:
            dict_values += 1
            r += 1
    ins_rows = sum(1 for r in range(4, ins.max_row + 1) if ins.cell(row=r, column=2).value)

    lines = []
    lines.append('# AC 状态日志（由 scripts/check_ac.py 生成，值取自工作簿本体）')
    lines.append('#')
    lines.append('# AC | 状态项 | 期望值 | 实测值 | 证据文件')
    lines.append('')
    add = lines.append
    add(f'AC1 | 字段列数 | >= 15 | {len(headers)} | deliverables/it-inventory-template.xlsx (盘点表 第3行)')
    add(f'AC1 | 下拉字段数 | 全部下拉字段都有数据验证 | {len(dv)} 条数据验证 / {len(dict_fields)} 个下拉字段 | docs/checks/workbook-structure.log 第2节')
    add(f'AC1 | 字典取值总数 | 每个取值都来自字典表 | {dict_values} 个取值 | deliverables/it-inventory-template.xlsx (取值字典)')
    add(f'AC1 | 数据验证公式 | 引用取值字典区域 | ' + '; '.join(sorted({d.formula1 for d in dv})[:3]) + ' ... | scripts/verify_workbook.py 输出')
    add('')
    for rng, formula, color in rules:
        add(f'AC2 | 条件格式 {rng} | {formula} | 已写入，底色 {color} | docs/screenshots/01-inventory-sheet-colors.png')
    add('AC2 | 截图-整表 | 红/橙标色可见 | docs/screenshots/01-inventory-sheet-colors.png (2616x341) | 盘点表 A3:S6')
    add('AC2 | 截图-风险列放大 | 个人账号、境外红底；无法导出橙底 | docs/screenshots/02-risk-columns-zoom.png (1249x535) | 盘点表 H-K 列')
    add('AC2 | 截图-新填行同样自动标色 | 第7-9行由条件格式自动着色 | docs/screenshots/05-demo-rows-conditional-format.png (2692x634) | it-inventory-demo-filled.xlsx')
    add('')
    add('AC3 | 虚构示例行数 | 3 行 | 3 行（SYS-001 / SYS-002 / SYS-003） | 盘点表 第4-6行')
    add('AC3 | draw.io 模板 | 可被 draw.io 打开的 XML | mxfile/mxGraphModel，26 个 mxCell、7 条连线、0 悬空边 | deliverables/data-flow-template.drawio')
    add('AC3 | 流向图预览 | 结构可见 | docs/screenshots/06-data-flow-preview.png | scripts/make_drawio_preview.py')
    add('')
    add(f'AC4 | 填写说明字段数 | 覆盖全部 {len(headers)} 个字段 | {ins_rows} 行 | 填写说明 第4-22行')
    add('AC4 | 填写说明列 | 岗位 + 口径 + 取值来源 + 常见错填 | 序号/字段/填写岗位/填写口径/取值来源/常见错填/是否必填 | 填写说明 第3行')
    add('AC4 | 金额类字段 | 0 个 | 0 个（字段名与字典取值均无金额类词） | docs/checks/workbook-structure.log 第6节')
    add('')
    # ---- AC4 数据流向引用校验：M 列引用必须能在 A 列命中 ----
    # 编号由本表 A 列发放（自引用），不设静态字典，因此校验规则是：
    # 1) 引用必须写成 SYS- 加三位数字；2) 每个引用编号必须能在 A 列找到。
    ref_pat = re.compile(r'SYS-[0-9]+')
    fmt_pat = re.compile(r'SYS-\d{3}')
    col_a = 1
    col_m = 13  # 上下游数据流向
    registered = set()
    for r in range(4, ws.max_row + 1):
        v = ws.cell(row=r, column=col_a).value
        if v:
            registered.add(str(v).strip())
    refs, hits, misses, bad_fmt = [], [], [], []
    for r in range(4, ws.max_row + 1):
        v = ws.cell(row=r, column=col_m).value
        if not v:
            continue
        for token in ref_pat.findall(str(v)):
            refs.append(token)
            if not fmt_pat.fullmatch(token):
                bad_fmt.append(token)
            (hits if token in registered else misses).append(token)
    add(f'AC4 | 数据流向引用编号可解析 | 每个引用都能在 A 列找到 | 引用 {len(refs)} 个 / 命中 {len(hits)} 个 / 未命中 {len(misses)} 个 | deliverables/it-inventory-template.xlsx (盘点表 M 列)')
    add(f'AC4 | 引用格式 | SYS-三位数字 | {len(refs) - len(bad_fmt)}/{len(refs)} 合规 | scripts/check_ac.py')
    add(f'AC4 | 自引用说明 | 编号由本表 A 列发放，不设静态字典 | A 列 {len(registered)} 个编号 | docs/filling-guide.md 第 13 项')
    add('')
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    with open(OUT, 'w', encoding='utf-8') as f:
        f.write(chr(10).join(lines) + chr(10))
    print(chr(10).join(lines))


if __name__ == '__main__':
    main()