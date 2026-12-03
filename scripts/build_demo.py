# -*- coding: utf-8 -*-
"""在与模板完全相同的格式（下拉 + 条件格式）下填入 3 行新增数据，
用于证明标色来自条件格式规则而不是手工填色。输出：deliverables/it-inventory-demo-filled.xlsx"""
import os
import shutil

from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = os.path.join(BASE, 'deliverables', 'it-inventory-template.xlsx')
DST = os.path.join(BASE, 'deliverables', 'it-inventory-demo-filled.xlsx')

# 仅填写 6 号以后的新增行，示例 3 行保持原样；四列风险字段取值各不相同。
ROWS = [
    (7, ['SYS-004', '会员服务工单（SaaS 工单系统）', 'SaaS', '受理会员报修与投诉，记录处理过程与结果',
         '会员服务专员', '6-20人', '会员服务主管', '企业账号', '1万-10万条', '境内云', 'API', '年付',
         '上游取自 SYS-001 的会员编号；下游 SYS-005 汇总满意度', '工单关闭后不可修改，历史结论无法追溯', '高',
         '会员数据中台与CRM', '会员服务专员', '2026-11-20', '已复核']),
    (8, ['SYS-005', '经营月报在线文档', 'SaaS', '按月汇总会员数、活动场次与招商进度，供管理层阅读',
         '运营专员', '2-5人', '运营主管', '个人账号', '1千-1万条', '境外', 'CSV', '月付',
         '上游取自 SYS-001、SYS-004；下游无系统承接', '文档归个人账号，交接时靠人工转存；历史版本无法检索', '高',
         '管理驾驶舱', '运营主管', '2026-11-20', '已复核']),
    (9, ['SYS-006', '合同扫描件归档（本地电脑）', '本地软件', '存放会员合同与场租协议的扫描件',
         '行政专员', '1人', '行政主管', '企业账号', '1千条以下', '本地电脑', '无法导出', '不适用',
         '上游由 SYS-001 的签约状态触发；下游无', '文件只存一台电脑，无备份；换机需整盘拷贝', '中',
         '知识库与SOP工作台', '行政专员', '2026-11-21', '有异议']),
]


def main():
    shutil.copyfile(SRC, DST)
    wb = load_workbook(DST)
    ws = wb['盘点表']
    for r, values in ROWS:
        for i, v in enumerate(values, start=1):
            cell = ws.cell(row=r, column=i)
            cell.value = v
    wb.save(DST)
    print('saved', DST, 'rows_written', len(ROWS))
    print('data_validations', len(ws.data_validations.dataValidation))
    print('conditional_formatting_ranges', len(ws.conditional_formatting))


if __name__ == '__main__':
    main()