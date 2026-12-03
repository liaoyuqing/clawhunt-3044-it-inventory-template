# -*- coding: utf-8 -*-
"""读回工作簿做结构化校验，输出 docs/checks/*.log（机器可读证据）。"""
import json
import os
import sys

from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, 'deliverables', 'it-inventory-template.xlsx')
DEMO = os.path.join(BASE, 'deliverables', 'it-inventory-demo-filled.xlsx')
CHECKS = os.path.join(BASE, 'docs', 'checks')

REQUIRED_FIELDS = ['系统编号', '系统名称', '类型', '用途', '使用岗位', '使用人数区间', '管理员岗位',
                   '账号归属', '数据量级区间', '数据存放位置', '可否导出及格式', '续费周期',
                   '上下游数据流向', '已知问题', '迁移优先级', '承接建议']


def main():
    os.makedirs(CHECKS, exist_ok=True)
    wb = load_workbook(XLSX)
    ws = wb['盘点表']
    ds = wb['取值字典']
    ins = wb['填写说明']

    headers = [c.value for c in ws[3] if c.value]
    n_fields = len(headers)
    dv_list = ws.data_validations.dataValidation
    cf_ranges = list(ws.conditional_formatting)

    # 字典列 -> 字段名
    dict_cols = {}
    for col in range(1, 20):
        v = ds.cell(row=2, column=col).value
        if not v or v in ('字典列', '字段名'):
            continue
        vals = []
        r = 3
        while True:
            cell = ds.cell(row=r, column=col)
            if not cell.value:
                break
            vals.append(cell.value)
            r += 1
        dict_cols[v] = vals

    # 每个下拉列的实际验证公式与地址
    dv_map = {}
    for dv in dv_list:
        addrs = str(dv.sqref).split()
        dv_map[dv.formula1] = addrs

    print('=== 1. 字段清单（盘点表第 3 行表头）===')
    print('field_count', n_fields)
    for i, h in enumerate(headers, start=1):
        print(f'  {i:02d} {h}')
    missing = [f for f in REQUIRED_FIELDS if f not in headers]
    print('required_missing', missing if missing else 'none')

    print()
    print('=== 2. 取值字典与下拉覆盖 ===')
    print('dropdown_field_count', len(dict_cols))
    print('total_dictionary_values', sum(len(v) for v in dict_cols.values()))
    ok = True
    for field, vals in dict_cols.items():
        found = [f for f, a in dv_map.items() if field in str(a) or True]
        matched = [k for k in dv_map if any(field in x for x in [k])]
        # 用字典列位置匹配：公式形如 ='取值字典'!$C$3:$C$7
        col_letter = None
        for c in range(1, 30):
            if ds.cell(row=2, column=c).value == field:
                from openpyxl.utils import get_column_letter
                col_letter = get_column_letter(c)
                break
        hit = [a for a in dv_map.get(f"='取值字典'!${col_letter}$3:${col_letter}${2 + len(vals)}", [])]
        status = 'OK' if hit else 'MISSING'
        if not hit:
            ok = False
        print(f'  {field} | 字典列 {col_letter} | 取值 {len(vals)} 个 | 数据验证 {hit} | {status}')
    print('all_dropdowns_covered', ok)
    print('data_validation_count', len(dv_list))

    print()
    print('=== 3. 条件格式规则 ===')
    rule_no = 0
    for rng in cf_ranges:
        for rule in rng.rules:
            rule_no += 1
            fill = rule.dxf.fill.bgColor.rgb if (rule.dxf and rule.dxf.fill) else None
            fg = rule.dxf.fill.fgColor.rgb if (rule.dxf and rule.dxf.fill) else None
            color = rule.dxf.font.color.rgb if (rule.dxf and rule.dxf.font and rule.dxf.font.color) else None
            print(f'  rule{rule_no} priority={rule.priority} range={rng.sqref} type={rule.type}'
                  f' formula={rule.formula} bgColor={fill} fgColor={fg} fontColor={color}')
    print('conditional_format_ranges', len(cf_ranges))
    print('conditional_format_rules', rule_no)

    print()
    print('=== 4. 示例行 ===')
    sample_count = 0
    for r in range(4, 12):
        sid = ws.cell(row=r, column=1).value
        if not sid:
            continue
        sample_count += 1
        print(f'  row{r} {sid} | {ws.cell(row=r, column=2).value} | 类型={ws.cell(row=r, column=3).value}'
              f' | 账号归属={ws.cell(row=r, column=8).value} | 存放={ws.cell(row=r, column=10).value}'
              f' | 导出={ws.cell(row=r, column=11).value}')
    print('example_rows', sample_count)

    print()
    print('=== 5. 填写说明：字段 × 岗位 × 口径 ===')
    ins_rows = 0
    for r in range(4, ins.max_row + 1):
        if ins.cell(row=r, column=2).value:
            ins_rows += 1
    print('instruction_rows', ins_rows)
    print('columns', [ins.cell(row=3, column=c).value for c in range(1, 8)])

    print()
    print('=== 6. 金额字段扫描 ===')
    banned = ['金额', '价格', '单价', '费用', '成本', '预算', '元/', '工资', '报价']
    amount_fields = [h for h in headers if any(b in h for b in banned)]
    print('amount_field_names', amount_fields if amount_fields else 'none')
    dict_amount_fields = [f for f in dict_cols if any(b in f for b in banned)]
    print('amount_dictionary_fields', dict_amount_fields if dict_amount_fields else 'none')
    values_hit = [(f, v) for f, vals in dict_cols.items() for v in vals if any(b in str(v) for b in banned)]
    print('amount_dictionary_values', values_hit if values_hit else 'none')
    # 其余命中只可能是解释性文字（明确写着本表不记金额），逐条列出以便人工判定
    notes = []
    for name, sheet in (('盘点表', ws), ('取值字典', ds), ('填写说明', ins)):
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and any(b in cell.value for b in banned):
                    notes.append((name, cell.coordinate, cell.value[:60]))
    print('explanatory_text_mentions', len(notes))
    for n in notes:
        print('  ', n)

    print()
    print('=== 7. 冻结窗格与列宽 ===')
    print('freeze_panes', ws.freeze_panes)
    widths = {k: round(v.width, 1) for k, v in ws.column_dimensions.items()}
    print('column_widths', json.dumps(widths, ensure_ascii=False))

    print()
    print('=== 8. demo 工作簿（新填行同样自动标色）===')
    wbd = load_workbook(DEMO)
    wsd = wbd['盘点表']
    for r in range(7, 10):
        print(f'  row{r} {wsd.cell(row=r, column=1).value} | 账号归属={wsd.cell(row=r, column=8).value}'
              f' | 存放={wsd.cell(row=r, column=10).value} | 导出={wsd.cell(row=r, column=11).value}')
    print('demo_cf_rules', sum(len(rg.rules) for rg in wsd.conditional_formatting))
    print('demo_dv_count', len(wsd.data_validations.dataValidation))


if __name__ == '__main__':
    main()