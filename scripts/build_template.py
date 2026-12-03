# -*- coding: utf-8 -*-
"""生成《在用系统与工具清单盘点表》Excel 模板（含下拉取值字典与条件格式）。"""
import os
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(BASE, 'deliverables', 'it-inventory-template.xlsx')

# ---------- 字段定义 ----------
# (列字母由顺序决定) 字段名, 列宽, 是否下拉, 字典列(在取值字典表中)
FIELDS = [
    ('系统编号', 12, False, None),
    ('系统名称', 24, False, None),
    ('类型', 12, True, 'C'),
    ('用途', 26, False, None),
    ('使用岗位', 16, True, 'D'),
    ('使用人数区间', 14, True, 'E'),
    ('管理员岗位', 16, True, 'F'),
    ('账号归属', 12, True, 'G'),
    ('数据量级区间', 16, True, 'H'),
    ('数据存放位置', 16, True, 'I'),
    ('可否导出及格式', 18, True, 'J'),
    ('续费周期', 12, True, 'K'),
    ('上下游数据流向', 30, False, None),
    ('已知问题', 34, False, None),
    ('迁移优先级', 12, True, 'L'),
    ('承接建议', 26, True, 'M'),
    ('盘点人岗位', 16, True, 'D'),
    ('盘点日期', 14, False, None),
    ('复核状态', 12, True, 'N'),
]

DICT = [
    ('类型', 'C', '盘点对象类别', ['SaaS', '本地软件', '共享表格', '微信群', '纸质台账']),
    ('使用岗位', 'D', '主要使用岗位（多岗位时选主责岗位）',
     ['招商专员', '招商主管', '会员服务专员', '运营专员', '市场专员', '财务专员', '行政专员', '管理层', 'IT/系统管理员']),
    ('使用人数区间', 'E', '按当前实际在用的账号数或人数归档',
     ['1人', '2-5人', '6-20人', '21-50人', '50人以上']),
    ('管理员岗位', 'F', '对该系统有最高管理权限的岗位',
     ['招商主管', '会员服务主管', '运营主管', '市场主管', '财务主管', '行政主管', 'IT/系统管理员', '无固定管理员']),
    ('账号归属', 'G', '承载业务数据的账号是谁的', ['企业账号', '个人账号', '不适用']),
    ('数据量级区间', 'H', '按记录条数或文件数量级归档',
     ['1千条以下', '1千-1万条', '1万-10万条', '10万条以上', '无法估计']),
    ('数据存放位置', 'I', '数据物理落点；境外含境外云与境外在线文档服务',
     ['境内云', '境外', '本地电脑', '个人手机', '纸质原件']),
    ('可否导出及格式', 'J', '当前实际可用的导出方式，多选时选最低可用的那一种',
     ['CSV', 'Excel', 'API', '无法导出']),
    ('续费周期', 'K', '只记周期，不记金额',
     ['月付', '季付', '年付', '多年一签', '一次性买断', '不适用']),
    ('迁移优先级', 'L', '结合风险与业务依赖度评定', ['高', '中', '低']),
    ('承接建议', 'M', '由会员空间平台哪个模块承接，或保留、停用',
     ['会员数据中台与CRM', '知识库与SOP工作台', '资源对接与商机流转', '招商业务员工作台',
      '微信小程序会员端', '官网', '管理驾驶舱', 'AI辅助工具', '保留现状', '停用']),
    ('复核状态', 'N', '本行数据是否已由盘点负责人复核', ['待复核', '已复核', '有异议']),
]

EXAMPLES = [
    ['SYS-001', '会员台账共享表格', '共享表格', '登记会员企业基础信息、联系人与跟进状态，是招商日常主表',
     '招商专员', '6-20人', '招商主管', '个人账号', '1千-1万条', '境外', 'Excel', '月付',
     '上游 SYS-003 导入企业名录；下游 SYS-002、SYS-004 取用联系人',
     '表头改过三次，会员状态口径不统一；无变更留痕，误删无法恢复', '高', '会员数据中台与CRM', '招商主管',
     '2026-11-18', '已复核'],
    ['SYS-002', '招商客户沟通（个人微信）', '微信群', '招商专员与会员企业联系人日常沟通、发送资料与政策说明',
     '招商专员', '2-5人', '无固定管理员', '个人账号', '1千条以下', '个人手机', '无法导出', '不适用',
     '上游取自 SYS-001 的联系人；下游无系统承接，沟通结论靠人工回填',
     '沟通记录与文件留在个人手机，人员变动即断档；群成员进出无记录', '高', '资源对接与商机流转', '招商主管',
     '2026-11-18', '已复核'],
    ['SYS-003', '场地使用与活动登记（纸质台账）', '纸质台账', '登记场地预约、活动排期与到场人数，用于月度统计',
     '运营专员', '2-5人', '运营主管', '不适用', '1千条以下', '纸质原件', '无法导出', '不适用',
     '上游无系统来源；下游由人工誊抄进 SYS-005 后再汇总',
     '纸质唯一原件，无电子备份；月度统计靠人工誊抄，易错行漏行', '中', '保留现状', '运营专员',
     '2026-11-19', '待复核'],
]

HEADER_FILL = PatternFill('solid', start_color='FF1F3A5F', end_color='FF1F3A5F')
HEADER_FONT = Font(name='微软雅黑', size=10, bold=True, color='FFFFFFFF')
BODY_FONT = Font(name='微软雅黑', size=10)
TITLE_FONT = Font(name='微软雅黑', size=15, bold=True, color='FF1F3A5F')
SUB_FONT = Font(name='微软雅黑', size=9, color='FF595959')
RED_FILL = PatternFill('solid', start_color='FFFFC7CE', end_color='FFFFC7CE')
RED_CELL = PatternFill('solid', start_color='FFFF0000', end_color='FFFF0000')
ORANGE_FILL = PatternFill('solid', start_color='FFFFC000', end_color='FFFFC000')
THIN = Side(style='thin', color='FFB7C4D4')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
SAMPLE_FILL = PatternFill('solid', start_color='FFF2F7FB', end_color='FFF2F7FB')


def build():
    wb = Workbook()
    ws = wb.active
    ws.title = '盘点表'
    ncol = len(FIELDS)
    last_col = get_column_letter(ncol)

    # 标题与图例
    ws.merge_cells(f'A1:{last_col}1')
    c = ws['A1']
    c.value = '会员空间平台 · 在用系统与工具清单盘点表（模板 v1）'
    c.font = TITLE_FONT
    c.alignment = Alignment(horizontal='left', vertical='center')
    ws.row_dimensions[1].height = 30

    ws['A2'] = '标色图例：'
    ws['A2'].font = Font(name='微软雅黑', size=9, bold=True)
    ws['A2'].alignment = Alignment(horizontal='left', vertical='center')
    ws.merge_cells('B2:C2')
    ws['B2'] = '个人账号 / 境外存储'
    ws['B2'].fill = PatternFill('solid', start_color='FFFF0000', end_color='FFFF0000')
    ws['B2'].font = Font(name='微软雅黑', size=9, color='FFFFFFFF', bold=True)
    ws['B2'].alignment = Alignment(horizontal='center', vertical='center')
    ws.merge_cells('D2:E2')
    ws['D2'] = '无法导出'
    ws['D2'].fill = PatternFill('solid', start_color='FFED7D31', end_color='FFED7D31')
    ws['D2'].font = Font(name='微软雅黑', size=9, color='FF000000', bold=True)
    ws['D2'].alignment = Alignment(horizontal='center', vertical='center')
    ws.merge_cells(f'F2:{last_col}2')
    ws['F2'] = '说明：红底＝账号归属为个人账号，或数据存放位置为境外；橙底＝无法导出。两色由条件格式自动套用，不需要手工填色。本表不含任何金额字段。'
    ws['F2'].font = SUB_FONT
    ws['F2'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=False)
    ws.row_dimensions[2].height = 20

    # 表头
    hrow = 3
    for i, (name, width, _dd, _dc) in enumerate(FIELDS, start=1):
        col = get_column_letter(i)
        cell = ws[f'{col}{hrow}']
        cell.value = name
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = BORDER
        ws.column_dimensions[col].width = width
    ws.row_dimensions[hrow].height = 32

    # 示例行 + 空白行
    first_data = hrow + 1
    last_example = first_data + len(EXAMPLES) - 1
    last_row = 204
    for r, row in enumerate(EXAMPLES, start=first_data):
        for i, val in enumerate(row, start=1):
            cell = ws.cell(row=r, column=i, value=val)
            cell.font = BODY_FONT
            cell.fill = SAMPLE_FILL
            cell.border = BORDER
            cell.alignment = Alignment(vertical='center', wrap_text=(i in (4, 13, 14)),
                                       horizontal='center' if i in (1, 3, 5, 6, 7, 8, 9, 10, 11, 12, 15, 17, 18, 19) else 'left')
        ws.row_dimensions[r].height = 46

    for r in range(last_example + 1, last_row + 1):
        for i in range(1, ncol + 1):
            cell = ws.cell(row=r, column=i)
            cell.font = BODY_FONT
            cell.border = BORDER
            cell.alignment = Alignment(vertical='center', horizontal='center' if i in (1, 3, 5, 6, 7, 8, 9, 10, 11, 12, 15, 17, 18, 19) else 'left')
        ws.row_dimensions[r].height = 22

    # 冻结窗格与筛选
    ws.freeze_panes = f'A{first_data}'
    ws.auto_filter.ref = f'A{hrow}:{last_col}{last_row}'

    # ---------- 取值字典表 ----------
    ds = wb.create_sheet('取值字典')
    ds['A1'] = '下拉取值字典（每个字段一列；新增取值请追加在该列末尾，并把“盘点表”的数据验证范围一并扩大）'
    ds.merge_cells('A1:N1')
    ds['A1'].font = Font(name='微软雅黑', size=12, bold=True, color='FF1F3A5F')
    ds.row_dimensions[1].height = 26
    ds['A2'] = '字典列'
    ds['B2'] = '字段名'
    ds['B2'].font = Font(name='微软雅黑', size=10, bold=True)
    ds.merge_cells('C2:C2')
    for name, col, note, values in DICT:
        ds[f'{col}2'] = name
        ds[f'{col}2'].fill = HEADER_FILL
        ds[f'{col}2'].font = Font(name='微软雅黑', size=10, bold=True, color='FFFFFFFF')
        ds[f'{col}2'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ds[f'{col}2'].border = BORDER
        ds.column_dimensions[col].width = max(12, min(24, max(len(v) for v in values) * 2 + 4))
        for k, v in enumerate(values, start=3):
            cell = ds[f'{col}{k}']
            cell.value = v
            cell.font = BODY_FONT
            cell.border = BORDER
            cell.alignment = Alignment(vertical='center')
    ds.column_dimensions['A'].width = 10
    ds.column_dimensions['B'].width = 16
    ds.column_dimensions['C'].width = 14
    dict_last = 3 + max(len(v) for _n, _c, _no, v in DICT) - 1
    ds.row_dimensions[2].height = 28

    # 字典表下半部分：字段口径速查 + 风险规则
    start = dict_last + 3
    ds[f'A{start}'] = '条件格式规则（在“盘点表”上自动生效，规则可按本表口径复核）'
    ds.merge_cells(f'A{start}:N{start}')
    ds[f'A{start}'].font = Font(name='微软雅黑', size=12, bold=True, color='FF1F3A5F')
    hdr = start + 1
    heads = ['规则编号', '触发字段', '触发条件', '标色', '单元格底色', '设置依据']
    for i, h in enumerate(heads, start=1):
        cell = ds.cell(row=hdr, column=i, value=h)
        cell.fill = HEADER_FILL
        cell.font = Font(name='微软雅黑', size=10, bold=True, color='FFFFFFFF')
        cell.border = BORDER
        cell.alignment = Alignment(horizontal='center', vertical='center')
    rules = [
        ['CF-01', '账号归属（H 列）', '等于“个人账号”', '该格红底 + 白字加粗；整行淡红底', '红 FFFF0000 / 行 FFFFC7CE', '个人账号承载企业业务数据，人员变动即失去数据控制权'],
        ['CF-02', '数据存放位置（J 列）', '等于“境外”', '该格红底 + 白字加粗；整行淡红底', '红 FFFF0000 / 行 FFFFC7CE', '业务数据出境，与数据主权归客户的要求冲突'],
        ['CF-03', '可否导出及格式（K 列）', '等于“无法导出”', '该格橙底 + 黑字加粗；整行淡橙底', '橙 FFED7D31 / 行 FFFCE4D6', '无法导出即无法迁移，退出代价与停服风险高'],
    ]
    for j, row in enumerate(rules, start=hdr + 1):
        for i, v in enumerate(row, start=1):
            cell = ds.cell(row=j, column=i, value=v)
            cell.font = BODY_FONT
            cell.border = BORDER
            cell.alignment = Alignment(vertical='center', wrap_text=True)
        ds.row_dimensions[j].height = 34
        if j == hdr + 1:
            ds.cell(row=j, column=5).fill = PatternFill('solid', start_color='FFFF0000', end_color='FFFF0000')
        elif j == hdr + 2:
            ds.cell(row=j, column=5).fill = PatternFill('solid', start_color='FFFF0000', end_color='FFFF0000')
        else:
            ds.cell(row=j, column=5).fill = PatternFill('solid', start_color='FFED7D31', end_color='FFED7D31')

    # ---------- 填写说明表 ----------
    ins = wb.create_sheet('填写说明')
    ins['A1'] = '填写说明：每个字段的填写岗位与口径'
    ins.merge_cells('A1:G1')
    ins['A1'].font = Font(name='微软雅黑', size=14, bold=True, color='FF1F3A5F')
    ins.row_dimensions[1].height = 30
    ins['A2'] = '本表不含任何金额字段：续费周期只填写付周期本身，不填写价格、单价、费用、成本或预算；如遇未列字段，先向盘点负责人报备再补列。'
    ins.merge_cells('A2:G2')
    ins['A2'].font = Font(name='微软雅黑', size=9, color='FF9C0006', bold=True)
    ins.row_dimensions[2].height = 24
    heads = ['序号', '字段', '填写岗位', '填写口径（怎么填）', '取值来源', '常见错填', '是否必填']
    for i, h in enumerate(heads, start=1):
        cell = ins.cell(row=3, column=i, value=h)
        cell.fill = HEADER_FILL
        cell.font = Font(name='微软雅黑', size=10, bold=True, color='FFFFFFFF')
        cell.border = BORDER
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    rows = [
        ['1', '系统编号', 'IT/系统管理员', '格式 SYS-三位序号，按盘点表登记顺序发放；全表唯一，用作上下游引用键', '盘点负责人统一发放', '重号、跳号、按类型分段编号', '是'],
        ['2', '系统名称', '盘点人（各岗位本人）', '写团队内部实际叫法，不写厂商全称；同名系统加限定，如“会员台账（招商组）”', '本人岗位日常称谓', '只写厂商品牌名，导致后续对不上', '是'],
        ['3', '类型', '盘点人（各岗位本人）', '五选一：SaaS、本地软件、共享表格、微信群、纸质台账', '取值字典', '把“共享表格”填成 SAAS', '是'],
        ['4', '用途', '盘点人（各岗位本人）', '一句话说清这张表/这个系统承载什么业务数据，不超过 40 字；不写优缺点', '本人岗位职责', '写成功能清单或评价', '是'],
        ['5', '使用岗位', '盘点人（各岗位本人）', '选主责使用岗位；多个岗位都用时填主责岗位，其余写进“已知问题”备注', '取值字典', '把协作岗位都填上，导致无法归口', '是'],
        ['6', '使用人数区间', '盘点人（各岗位本人）', '按当前实际在用的账号数归档，不按部门总人数', '取值字典', '按部门编制人数填', '是'],
        ['7', '管理员岗位', '盘点人（各岗位本人）', '对该系统有最高管理权限的岗位；无人负责时选“无固定管理员”', '取值字典', '默认填 IT，实际由业务自管', '是'],
        ['8', '账号归属', 'IT/系统管理员', '判定业务数据所在账号的归属：企业账号、个人账号、不适用（纸质或无需账号）', '取值字典', '看到有企业邮箱就填企业账号', '是'],
        ['9', '数据量级区间', '盘点人（各岗位本人）', '按记录条数或文件数量级归档；确实无法估算时选“无法估计”', '取值字典', '写精确条数（随时变化，无意义）', '是'],
        ['10', '数据存放位置', 'IT/系统管理员', '数据物理落点：境内云、境外、本地电脑、个人手机、纸质原件；不确定时按服务商注册地判定', '取值字典', '把“用浏览器打开”当成境内云', '是'],
        ['11', '可否导出及格式', 'IT/系统管理员', '填当前实际可用的导出方式；多种可用时填最低可用的那一种；完全不能导出选“无法导出”', '取值字典', '把“能截图”当成能导出', '是'],
        ['12', '续费周期', '行政专员', '只填付周期：月付、季付、年付、多年一签、一次性买断、不适用；本列不记录金额', '取值字典', '把付费信息写进本列（本列只记周期）', '是'],
        ['13', '上下游数据流向', '盘点人（各岗位本人）', '写成“上游 SYS-三位序号；下游 SYS-三位序号”，只引用系统编号并说明传的是什么数据', '盘点表内其他行', '写系统名称导致引用失效', '否'],
        ['14', '已知问题', '盘点人（各岗位本人）', '客观描述现状缺陷，如口径不一、无留痕、无备份；不写改进方案', '本人岗位实际体验', '写成抱怨或改进建议', '否'],
        ['15', '迁移优先级', '盘点负责人', '结合风险标色与业务依赖度评定：红底且无法导出一般评“高”', '取值字典 + 风险标色', '全部评“高”，失去排序意义', '是'],
        ['16', '承接建议', '盘点负责人', '选会员空间平台承接模块，或“保留现状”“停用”；一个系统只能选一个主承接方', '取值字典', '同时选多个承接模块', '是'],
        ['17', '盘点人岗位', '盘点人（各岗位本人）', '填写实际填报人的岗位，用于回溯与复核分派', '取值字典', '填姓名', '是'],
        ['18', '盘点日期', '盘点人（各岗位本人）', '填写本行信息录入完毕的当天日期，格式 YYYY-MM-DD', '填写当天日期', '填成计划日期', '是'],
        ['19', '复核状态', '盘点负责人', '本行是否已复核：待复核、已复核、有异议；有异议需在“已知问题”写明', '取值字典', '自行改成已复核', '是'],
    ]
    for j, row in enumerate(rows, start=4):
        for i, v in enumerate(row, start=1):
            cell = ins.cell(row=j, column=i, value=v)
            cell.font = BODY_FONT
            cell.border = BORDER
            cell.alignment = Alignment(vertical='center', wrap_text=True,
                                       horizontal='center' if i in (1, 7) else 'left')
        ins.row_dimensions[j].height = 40
    for col, w in (('A', 6), ('B', 18), ('C', 22), ('D', 58), ('E', 18), ('F', 26), ('G', 10)):
        ins.column_dimensions[col].width = w
    ins.freeze_panes = 'A4'

    # ---------- 数据验证 ----------
    for name, col, _note, values in DICT:
        idx = [i for i, f in enumerate(FIELDS, start=1) if f[0] == name][0]
        target_col = get_column_letter(idx)
        dv = DataValidation(
            type='list',
            formula1=f"='取值字典'!${col}$3:${col}${2 + len(values)}",
            allow_blank=True,
            showDropDown=False,
            showErrorMessage=True,
            errorTitle='取值不在字典内',
            error='请从下拉列表中选择取值；如确需新增取值，先在“取值字典”表追加并同步扩大数据验证范围。',
            promptTitle=name,
            prompt='从下拉列表选择，口径见“填写说明”表。',
            showInputMessage=True,
        )
        ws.add_data_validation(dv)
        dv.add(f'{target_col}{first_data}:{target_col}{last_row}')

    # ---------- 条件格式 ----------
    # 每条风险规则两层：整行淡色提示 + 触发单元格强色标记；红（个人账号 / 境外）优先于橙（无法导出）。
    red_cell = PatternFill('solid', start_color='FFFF0000', end_color='FFFF0000')
    red_row = PatternFill('solid', start_color='FFFFC7CE', end_color='FFFFC7CE')
    orange_cell = PatternFill('solid', start_color='FFED7D31', end_color='FFED7D31')
    orange_row = PatternFill('solid', start_color='FFFCE4D6', end_color='FFFCE4D6')
    # 单元格强色规则先加，优先级高于整行淡色规则（openpyxl 按添加顺序生成 priority）
    ws.conditional_formatting.add(
        f'H{first_data}:H{last_row}',
        FormulaRule(formula=[f'$H{first_data}="个人账号"'], fill=red_cell,
                    font=Font(color='FFFFFFFF', bold=True), stopIfTrue=True),
    )
    ws.conditional_formatting.add(
        f'J{first_data}:J{last_row}',
        FormulaRule(formula=[f'$J{first_data}="境外"'], fill=red_cell,
                    font=Font(color='FFFFFFFF', bold=True), stopIfTrue=True),
    )
    ws.conditional_formatting.add(
        f'K{first_data}:K{last_row}',
        FormulaRule(formula=[f'$K{first_data}="无法导出"'], fill=orange_cell,
                    font=Font(color='FF000000', bold=True), stopIfTrue=True),
    )
    ws.conditional_formatting.add(
        f'A{first_data}:{last_col}{last_row}',
        FormulaRule(formula=[f'OR($H{first_data}="个人账号",$J{first_data}="境外")'], fill=red_row, stopIfTrue=True),
    )
    ws.conditional_formatting.add(
        f'A{first_data}:{last_col}{last_row}',
        FormulaRule(formula=[f'$K{first_data}="无法导出"'], fill=orange_row, stopIfTrue=True),
    )

    # ---------- 打印与视图 ----------
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = '3:3'
    for extra in (ds, ins):
        extra.page_setup.orientation = 'landscape'
        extra.page_setup.paperSize = extra.PAPERSIZE_A3
        extra.sheet_properties.pageSetUpPr.fitToPage = True
        extra.page_setup.fitToWidth = 1
        extra.page_setup.fitToHeight = 1
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = 'FF1F3A5F'
    ds.sheet_properties.tabColor = 'FF2E7D32'
    ins.sheet_properties.tabColor = 'FFB26B00'

    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    wb.save(OUT)
    print('saved', OUT)
    print('fields', ncol, 'dropdown_fields', len(DICT), 'dict_values', sum(len(v) for _n, _c, _no, v in DICT))
    return OUT


if __name__ == '__main__':
    build()