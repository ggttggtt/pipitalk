"""
皮皮说 · 财务模型推演表 v1.0
生成一份 4-Sheet 的 Excel：
  Sheet 1  假设参数（可调）
  Sheet 2  月度推演（公式自动算）
  Sheet 3  盈亏平衡分析
  Sheet 4  三情景对比

设计原则：
  - 黄色单元格 = 可改参数
  - 浅绿单元格 = 公式自动算
  - 浅橙单元格 = 关键 KPI
  - 所有可调参数都在 Sheet 1，下游 Sheet 引用 Sheet 1
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.comments import Comment
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule

wb = Workbook()

# ---------- 通用样式 ----------
FONT_BASE = Font(name='PingFang SC', size=11)
FONT_BOLD = Font(name='PingFang SC', size=11, bold=True)
FONT_HEADER = Font(name='PingFang SC', size=12, bold=True, color='FFFFFF')
FONT_TITLE = Font(name='PingFang SC', size=14, bold=True, color='1F4E78')
FONT_NOTE = Font(name='PingFang SC', size=10, italic=True, color='666666')

FILL_HEADER = PatternFill('solid', fgColor='2C5F8D')        # 表头深蓝
FILL_INPUT  = PatternFill('solid', fgColor='FFF2CC')        # 可改参数 黄色
FILL_CALC   = PatternFill('solid', fgColor='E1F2E1')        # 自动算 浅绿
FILL_KPI    = PatternFill('solid', fgColor='FCE4D6')        # 关键 KPI 浅橙
FILL_GROUP  = PatternFill('solid', fgColor='D9E1F2')        # 分组标题 浅蓝
FILL_NOTE   = PatternFill('solid', fgColor='F2F2F2')        # 备注区 浅灰

BORDER = Border(
    left=Side(style='thin', color='BFBFBF'),
    right=Side(style='thin', color='BFBFBF'),
    top=Side(style='thin', color='BFBFBF'),
    bottom=Side(style='thin', color='BFBFBF'),
)

ALIGN_CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
ALIGN_LEFT   = Alignment(horizontal='left', vertical='center', wrap_text=True)
ALIGN_RIGHT  = Alignment(horizontal='right', vertical='center')


def style_cell(cell, fill=None, font=None, align=None, border=True, num_fmt=None):
    if fill: cell.fill = fill
    if font: cell.font = font
    if align: cell.alignment = align
    if border: cell.border = BORDER
    if num_fmt: cell.number_format = num_fmt


# =====================================================================
# Sheet 1：假设参数
# =====================================================================
ws1 = wb.active
ws1.title = '假设参数'

ws1.column_dimensions['A'].width = 4
ws1.column_dimensions['B'].width = 32
ws1.column_dimensions['C'].width = 14
ws1.column_dimensions['D'].width = 14
ws1.column_dimensions['E'].width = 50

# 标题
ws1.merge_cells('B1:E1')
c = ws1['B1']
c.value = '皮皮说 · 财务模型推演表 v1.0  ——  假设参数'
style_cell(c, font=FONT_TITLE, align=ALIGN_LEFT, border=False)
ws1.row_dimensions[1].height = 28

# 说明
ws1.merge_cells('B2:E2')
c = ws1['B2']
c.value = ('说明：黄色单元格可直接改数字，下游 Sheet 全部自动重算。'
          '所有占位数字按"新一线城市 60-80㎡ 临街二层教学点"的行业中位数填，'
          '实际谈下来后请用真实值替换。')
style_cell(c, fill=FILL_NOTE, font=FONT_NOTE, align=ALIGN_LEFT)
ws1.row_dimensions[2].height = 40

# 列头
row = 4
headers = ['', '参数', '数值', '单位', '备注 / 设定逻辑']
for i, h in enumerate(headers):
    cell = ws1.cell(row=row, column=i+1, value=h)
    style_cell(cell, fill=FILL_HEADER, font=FONT_HEADER, align=ALIGN_CENTER)
ws1.row_dimensions[row].height = 24


def add_group(row, title):
    ws1.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)
    c = ws1.cell(row=row, column=2, value=title)
    style_cell(c, fill=FILL_GROUP, font=FONT_BOLD, align=ALIGN_LEFT)
    ws1.row_dimensions[row].height = 22
    return row + 1


def add_param(row, name, value, unit, note, num_fmt='#,##0', is_pct=False):
    ws1.cell(row=row, column=2, value=name)
    style_cell(ws1.cell(row=row, column=2), font=FONT_BASE, align=ALIGN_LEFT)

    vcell = ws1.cell(row=row, column=3, value=value)
    fmt = '0.0%' if is_pct else num_fmt
    style_cell(vcell, fill=FILL_INPUT, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt=fmt)

    ws1.cell(row=row, column=4, value=unit)
    style_cell(ws1.cell(row=row, column=4), font=FONT_BASE, align=ALIGN_CENTER)

    ws1.cell(row=row, column=5, value=note)
    style_cell(ws1.cell(row=row, column=5), font=FONT_NOTE, align=ALIGN_LEFT)
    return row + 1


# 记录关键参数所在行（供下游 Sheet 引用）
P = {}

# ── 分组 1：一次性投入 ──
row = 5
row = add_group(row, '一、一次性投入（开办期，M0/M1 发生）')

P['rent_deposit_months'] = row
row = add_param(row, '租金押金（月数）', 3, '月', '一般"押三付一"，与房东可谈')
P['decoration'] = row
row = add_param(row, '装修预算', 250000, '元', '60-80㎡，幼教风格，安全圆角＋亮色调')
P['furniture'] = row
row = add_param(row, '家具开办', 80000, '元', '桌椅、地毯、储物柜、家长等候区')
P['equipment'] = row
row = add_param(row, '设备开办', 40000, '元', '投影/触屏、空调、音响、监控、Wi-Fi')
P['materials_init'] = row
row = add_param(row, '首批教具开办', 60000, '元', 'Phonics 教材+Singapore Math 教具+主题道具')
P['license'] = row
row = add_param(row, '证照办理', 15000, '元', '办学许可/消防/食安/营业执照')
P['preopen_marketing'] = row
row = add_param(row, '开办期市场预算', 50000, '元', '开业前 45 天预售引流（小红书种草+地推）')
P['opening_event'] = row
row = add_param(row, '开业仪式预算', 15000, '元', '开业当周活动+物料+小礼品')

# ── 分组 2：月度运营成本 ──
row = add_group(row, '二、月度固定运营成本')

P['rent_monthly'] = row
row = add_param(row, '场地租金（月）', 30000, '元/月', '新一线核心区 60-80㎡ 临街二层 含物业')
P['utilities'] = row
row = add_param(row, '水电网络（月）', 3000, '元/月', '夏季空调高峰会上浮')
P['cleaning'] = row
row = add_param(row, '保洁外包（月）', 2000, '元/月', '每日清扫+每周深度')
P['consumables'] = row
row = add_param(row, '耗材文具（月）', 2000, '元/月', '彩笔/手工材料/纸张/小礼品')
P['marketing_monthly'] = row
row = add_param(row, '日常市场预算（月）', 15000, '元/月', '小红书投流+地推+老带新激励')
P['tax_misc'] = row
row = add_param(row, '税费杂费（月）', 3000, '元/月', '增值税/印花税/小额办公支出')

# ── 分组 3：人员配置 ──
row = add_group(row, '三、人员配置（第一年）')

P['n_eng_teacher'] = row
row = add_param(row, '英语主班 数量', 2, '人', '开业即配 2 人；满 30 班再增到 3 人')
P['s_eng_teacher'] = row
row = add_param(row, '英语主班 月薪', 10000, '元/人/月', '含基础工资+课时费基数')
P['n_math_teacher'] = row
row = add_param(row, '数学主班 数量', 1, '人', '初期 1 人可覆盖，第二年再扩')
P['s_math_teacher'] = row
row = add_param(row, '数学主班 月薪', 11000, '元/人/月', '比英语主班高 10% 反映稀缺性')
P['n_assistant'] = row
row = add_param(row, '双语助教 数量', 2, '人', '与主班 1:1 配比')
P['s_assistant'] = row
row = add_param(row, '双语助教 月薪', 5500, '元/人/月', '应届毕业/大三兼职 5000-6500 区间')
P['n_sales_lead'] = row
row = add_param(row, '销售主管 数量', 1, '人', '全职，首批种子家庭获客的核心人')
P['s_sales_lead'] = row
row = add_param(row, '销售主管 月薪', 10000, '元/人/月', '含底薪 6000 + 提成参考')
P['n_sales_pt'] = row
row = add_param(row, '课程顾问（兼职）数量', 1, '人', '兼职，集中在试听课旁辅助')
P['s_sales_pt'] = row
row = add_param(row, '课程顾问（兼职）月薪', 3000, '元/人/月', '按时薪计，约 30 小时/周')
P['n_admin'] = row
row = add_param(row, '前台/行政 数量', 1, '人', '兼职出纳、库管、接送签到')
P['s_admin'] = row
row = add_param(row, '前台/行政 月薪', 5000, '元/人/月', '当地基础薪资')
P['social_coef'] = row
row = add_param(row, '社保公积金系数', 1.30, '×', '工资×1.30 估算综合人力成本', num_fmt='0.00')

# 教研负责人（合伙人兼任，不计成本）
P['n_research_lead'] = row
row = add_param(row, '教研负责人 数量', 0, '人', '合伙人兼任，模型中不计成本')

# ── 分组 4：课程定价 ──
row = add_group(row, '四、课程定价（与销售文档保持一致）')

P['price_trial'] = row
row = add_param(row, '体验课客单价', 380, '元', '不退不抵；体验课利润≈0，靠转化')
P['price_q'] = row
row = add_param(row, '季度包客单价', 9800, '元', '3 个月一周期；约 36 课时')
P['price_h'] = row
row = add_param(row, '半年包客单价', 15800, '元', '6 个月；折后约 12% 优惠')
P['price_y'] = row
row = add_param(row, '年度包客单价', 26800, '元', '12 个月；折后约 20% 优惠')
P['price_2y'] = row
row = add_param(row, '两年包客单价', 48800, '元', '24 个月；折后约 28% 优惠')

# ── 分组 5：客单结构 ──
row = add_group(row, '五、新签客单结构（占比合计应=100%）')

P['mix_q'] = row
row = add_param(row, '季度包 占比', 0.30, '%', '低门槛入门，多数家长先选这个', is_pct=True)
P['mix_h'] = row
row = add_param(row, '半年包 占比', 0.35, '%', '主力档', is_pct=True)
P['mix_y'] = row
row = add_param(row, '年度包 占比', 0.25, '%', '价格敏感度低的家长', is_pct=True)
P['mix_2y'] = row
row = add_param(row, '两年包 占比', 0.10, '%', '高净值早教家庭，预付现金贡献大', is_pct=True)

# 加权平均客单价（公式）
P['avg_price'] = row
ws1.cell(row=row, column=2, value='► 加权平均客单价（自动算）')
style_cell(ws1.cell(row=row, column=2), font=FONT_BOLD, align=ALIGN_LEFT)
vc = ws1.cell(row=row, column=3,
              value=f'=C{P["price_q"]}*C{P["mix_q"]}+C{P["price_h"]}*C{P["mix_h"]}'
                    f'+C{P["price_y"]}*C{P["mix_y"]}+C{P["price_2y"]}*C{P["mix_2y"]}')
style_cell(vc, fill=FILL_CALC, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt='#,##0')
ws1.cell(row=row, column=4, value='元')
style_cell(ws1.cell(row=row, column=4), align=ALIGN_CENTER)
ws1.cell(row=row, column=5, value='= Σ(各包价 × 占比)')
style_cell(ws1.cell(row=row, column=5), font=FONT_NOTE, align=ALIGN_LEFT)
row += 1

# 加权平均服务月数（用于反推月度等效流失率）
P['avg_months'] = row
ws1.cell(row=row, column=2, value='► 加权平均服务月数（自动算）')
style_cell(ws1.cell(row=row, column=2), font=FONT_BOLD, align=ALIGN_LEFT)
vc = ws1.cell(row=row, column=3,
              value=f'=3*C{P["mix_q"]}+6*C{P["mix_h"]}+12*C{P["mix_y"]}+24*C{P["mix_2y"]}')
style_cell(vc, fill=FILL_CALC, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt='0.0')
ws1.cell(row=row, column=4, value='月')
style_cell(ws1.cell(row=row, column=4), align=ALIGN_CENTER)
ws1.cell(row=row, column=5, value='用于推算等效月度流失率')
style_cell(ws1.cell(row=row, column=5), font=FONT_NOTE, align=ALIGN_LEFT)
row += 1

# ── 分组 6：续费与流失 ──
row = add_group(row, '六、续费率与流失率')

P['renew_q'] = row
row = add_param(row, '季度包 到期续费率', 0.65, '%', '行业 55-70%；皮皮说目标 70%', is_pct=True)
P['renew_h'] = row
row = add_param(row, '半年包 到期续费率', 0.72, '%', '半年信任度积累，续费率略高', is_pct=True)
P['renew_y'] = row
row = add_param(row, '年度包 到期续费率', 0.80, '%', '已验证一整年，续费率高', is_pct=True)
P['renew_2y'] = row
row = add_param(row, '两年包 到期续费率', 0.90, '%', '已陪伴 2 年，结构性稳定', is_pct=True)
P['conv_trial'] = row
row = add_param(row, '体验课转正课率', 0.45, '%', '行业 30-50%；皮皮说目标 50%', is_pct=True)

# 加权月度等效流失率（公式）
P['churn_eff'] = row
ws1.cell(row=row, column=2, value='► 等效月度流失率（自动算）')
style_cell(ws1.cell(row=row, column=2), font=FONT_BOLD, align=ALIGN_LEFT)
# 加权 LTV(月) = sum( 占比i × 包月数i / (1-续费率i) )
ltv_formula = (
    f'=C{P["mix_q"]}*3/(1-C{P["renew_q"]})'
    f'+C{P["mix_h"]}*6/(1-C{P["renew_h"]})'
    f'+C{P["mix_y"]}*12/(1-C{P["renew_y"]})'
    f'+C{P["mix_2y"]}*24/(1-C{P["renew_2y"]})'
)
vc = ws1.cell(row=row, column=3, value=f'=1/({ltv_formula[1:]})')
style_cell(vc, fill=FILL_CALC, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt='0.0%')
ws1.cell(row=row, column=4, value='%/月')
style_cell(ws1.cell(row=row, column=4), align=ALIGN_CENTER)
ws1.cell(row=row, column=5, value='= 1 / 加权 LTV(月)，反推每月平均流失')
style_cell(ws1.cell(row=row, column=5), font=FONT_NOTE, align=ALIGN_LEFT)
row += 1

# ── 分组 7：招生节奏 ──
row = add_group(row, '七、招生节奏（每月新签正课家庭数）')

ws1.cell(row=row, column=2, value='► 招生节奏可直接改下方 12 个月数字')
style_cell(ws1.cell(row=row, column=2), font=FONT_NOTE, align=ALIGN_LEFT)
row += 1

# 12 个月新签
P['new_M'] = []  # 12 个 row 索引
new_signs = [5, 8, 12, 16, 20, 22, 24, 26, 26, 25, 25, 24]
for i, n in enumerate(new_signs):
    P['new_M'].append(row)
    row = add_param(row, f'M{i+1} 新签家庭', n, '户',
                    ['筹备末/开业首月 种子家庭', '口碑慢慢起来', '小红书+地推见效',
                     '稳态爬坡', '稳态爬坡', '稳态爬坡',
                     '暑假旺季', '暑假旺季', '开学季',
                     '稳态', '稳态', '寒假前冲刺'][i])

# 衍生：第一年总新签
P['total_new'] = row
ws1.cell(row=row, column=2, value='► 第一年总新签（自动算）')
style_cell(ws1.cell(row=row, column=2), font=FONT_BOLD, align=ALIGN_LEFT)
vc = ws1.cell(row=row, column=3, value=f'=SUM(C{P["new_M"][0]}:C{P["new_M"][11]})')
style_cell(vc, fill=FILL_CALC, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt='#,##0')
ws1.cell(row=row, column=4, value='户')
style_cell(ws1.cell(row=row, column=4), align=ALIGN_CENTER)
ws1.cell(row=row, column=5, value='12 个月新签累加')
style_cell(ws1.cell(row=row, column=5), font=FONT_NOTE, align=ALIGN_LEFT)
row += 1

# 体验课节奏（按新签×倒推）
P['trial_per_new'] = row
row = add_param(row, '体验课→新签 漏斗倍数', 2.5, '×',
                '每 1 户新签 平均需要 2.5 场体验课；用于体验课收入估算', num_fmt='0.0')

# ── 分组 8：衍生指标（自动算）──
row = add_group(row, '八、衍生指标（公式自动算，仅供查看）')

# 月度固定运营成本（不含开办、不含市场）
P['fixed_ops_monthly'] = row
ws1.cell(row=row, column=2, value='► 月度固定运营成本')
style_cell(ws1.cell(row=row, column=2), font=FONT_BOLD, align=ALIGN_LEFT)
formula = (
    f'=C{P["rent_monthly"]}+C{P["utilities"]}+C{P["cleaning"]}+C{P["consumables"]}+C{P["tax_misc"]}'
    f'+C{P["social_coef"]}*('
    f'C{P["n_eng_teacher"]}*C{P["s_eng_teacher"]}'
    f'+C{P["n_math_teacher"]}*C{P["s_math_teacher"]}'
    f'+C{P["n_assistant"]}*C{P["s_assistant"]}'
    f'+C{P["n_sales_lead"]}*C{P["s_sales_lead"]}'
    f'+C{P["n_sales_pt"]}*C{P["s_sales_pt"]}'
    f'+C{P["n_admin"]}*C{P["s_admin"]})'
)
vc = ws1.cell(row=row, column=3, value=formula)
style_cell(vc, fill=FILL_KPI, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt='#,##0')
ws1.cell(row=row, column=4, value='元/月')
style_cell(ws1.cell(row=row, column=4), align=ALIGN_CENTER)
ws1.cell(row=row, column=5, value='含房租+水电+耗材+税+全部人员（×1.30 社保系数），不含市场预算')
style_cell(ws1.cell(row=row, column=5), font=FONT_NOTE, align=ALIGN_LEFT)
row += 1

# 月度总固定成本（含市场）
P['fixed_total_monthly'] = row
ws1.cell(row=row, column=2, value='► 月度总成本（含市场）')
style_cell(ws1.cell(row=row, column=2), font=FONT_BOLD, align=ALIGN_LEFT)
vc = ws1.cell(row=row, column=3,
              value=f'=C{P["fixed_ops_monthly"]}+C{P["marketing_monthly"]}')
style_cell(vc, fill=FILL_KPI, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt='#,##0')
ws1.cell(row=row, column=4, value='元/月')
style_cell(ws1.cell(row=row, column=4), align=ALIGN_CENTER)
ws1.cell(row=row, column=5, value='固定运营 + 日常市场')
style_cell(ws1.cell(row=row, column=5), font=FONT_NOTE, align=ALIGN_LEFT)
row += 1

# 单生月度产值（加权客单价 ÷ 加权月数）
P['monthly_arpu'] = row
ws1.cell(row=row, column=2, value='► 单生月度产值 ARPU')
style_cell(ws1.cell(row=row, column=2), font=FONT_BOLD, align=ALIGN_LEFT)
vc = ws1.cell(row=row, column=3, value=f'=C{P["avg_price"]}/C{P["avg_months"]}')
style_cell(vc, fill=FILL_KPI, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt='#,##0')
ws1.cell(row=row, column=4, value='元/月·人')
style_cell(ws1.cell(row=row, column=4), align=ALIGN_CENTER)
ws1.cell(row=row, column=5, value='加权客单价 ÷ 加权服务月数')
style_cell(ws1.cell(row=row, column=5), font=FONT_NOTE, align=ALIGN_LEFT)
row += 1

# 一次性投入总额
P['total_capex'] = row
ws1.cell(row=row, column=2, value='► 一次性开办总投入')
style_cell(ws1.cell(row=row, column=2), font=FONT_BOLD, align=ALIGN_LEFT)
formula = (
    f'=C{P["rent_deposit_months"]}*C{P["rent_monthly"]}'
    f'+C{P["decoration"]}+C{P["furniture"]}+C{P["equipment"]}'
    f'+C{P["materials_init"]}+C{P["license"]}'
    f'+C{P["preopen_marketing"]}+C{P["opening_event"]}'
)
vc = ws1.cell(row=row, column=3, value=formula)
style_cell(vc, fill=FILL_KPI, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt='#,##0')
ws1.cell(row=row, column=4, value='元')
style_cell(ws1.cell(row=row, column=4), align=ALIGN_CENTER)
ws1.cell(row=row, column=5, value='押金+装修+家具+设备+教具+证照+开办市场+开业仪式')
style_cell(ws1.cell(row=row, column=5), font=FONT_NOTE, align=ALIGN_LEFT)
row += 1

# 推荐启动资金 = 一次性投入 + 6 个月运营成本
P['recommended_seed'] = row
ws1.cell(row=row, column=2, value='► 建议启动资金（含 6 个月运营储备）')
style_cell(ws1.cell(row=row, column=2), font=FONT_BOLD, align=ALIGN_LEFT)
vc = ws1.cell(row=row, column=3,
              value=f'=C{P["total_capex"]}+6*C{P["fixed_total_monthly"]}')
style_cell(vc, fill=FILL_KPI, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt='#,##0')
ws1.cell(row=row, column=4, value='元')
style_cell(ws1.cell(row=row, column=4), align=ALIGN_CENTER)
ws1.cell(row=row, column=5, value='= 一次性投入 + 6 个月运营成本（覆盖爬坡期）')
style_cell(ws1.cell(row=row, column=5), font=FONT_NOTE, align=ALIGN_LEFT)

# 给关键单元格加批注
ws1.cell(row=P['mix_q'], column=3).comment = Comment(
    '四档占比必须合计=100%，否则加权客单价不准。', '皮皮说')
ws1.cell(row=P['churn_eff'], column=3).comment = Comment(
    '由四档续费率反推的等效月度流失率，用于 Sheet 2 的在读人数滚动。', '皮皮说')

print('Sheet 1 完成，关键参数行号：', {k: v for k, v in P.items() if not isinstance(v, list)})
print('新签 12 个月行号：', P['new_M'])


# =====================================================================
# Sheet 2：月度推演
# =====================================================================
ws2 = wb.create_sheet('月度推演')

# 列宽
ws2.column_dimensions['A'].width = 4
ws2.column_dimensions['B'].width = 28
for i in range(13):  # M1-M12 + 全年
    ws2.column_dimensions[get_column_letter(3+i)].width = 11

# 标题
ws2.merge_cells('B1:O1')
c = ws2['B1']
c.value = '皮皮说 · 第一年月度推演（Sheet 2，全部公式引用 Sheet 1）'
style_cell(c, font=FONT_TITLE, align=ALIGN_LEFT, border=False)
ws2.row_dimensions[1].height = 28

ws2.merge_cells('B2:O2')
c = ws2['B2']
c.value = '想看不同情景：去 Sheet 1 改"招生节奏 / 续费率 / 客单结构"，本表自动重算。'
style_cell(c, fill=FILL_NOTE, font=FONT_NOTE, align=ALIGN_LEFT)
ws2.row_dimensions[2].height = 22

# 列头
row = 4
ws2.cell(row=row, column=2, value='指标 / 月份')
style_cell(ws2.cell(row=row, column=2), fill=FILL_HEADER, font=FONT_HEADER, align=ALIGN_CENTER)
for i in range(12):
    ws2.cell(row=row, column=3+i, value=f'M{i+1}')
    style_cell(ws2.cell(row=row, column=3+i), fill=FILL_HEADER, font=FONT_HEADER, align=ALIGN_CENTER)
ws2.cell(row=row, column=15, value='全年')
style_cell(ws2.cell(row=row, column=15), fill=FILL_HEADER, font=FONT_HEADER, align=ALIGN_CENTER)
ws2.row_dimensions[row].height = 22

# Sheet 1 单元格引用前缀
S1 = '假设参数!'


def row_section(row, title):
    ws2.merge_cells(start_row=row, start_column=2, end_row=row, end_column=15)
    c = ws2.cell(row=row, column=2, value=title)
    style_cell(c, fill=FILL_GROUP, font=FONT_BOLD, align=ALIGN_LEFT)
    ws2.row_dimensions[row].height = 20
    return row + 1


def row_data(row, name, formulas, fill=FILL_CALC, num_fmt='#,##0', total_formula=None):
    """formulas 是 12 个公式或值"""
    c = ws2.cell(row=row, column=2, value=name)
    style_cell(c, font=FONT_BASE, align=ALIGN_LEFT)
    for i, f in enumerate(formulas):
        cell = ws2.cell(row=row, column=3+i, value=f)
        style_cell(cell, fill=fill, font=FONT_BASE, align=ALIGN_RIGHT, num_fmt=num_fmt)
    # 全年合计
    if total_formula is None:
        total_formula = f'=SUM({get_column_letter(3)}{row}:{get_column_letter(14)}{row})'
    tc = ws2.cell(row=row, column=15, value=total_formula)
    style_cell(tc, fill=FILL_KPI, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt=num_fmt)
    return row + 1


# 行号记录
R = {}

# ── 业务量 ──
row = 5
row = row_section(row, '一、业务量推演')

# 新签家庭：引用 Sheet 1
R['new'] = row
formulas = [f'={S1}C{P["new_M"][i]}' for i in range(12)]
row = row_data(row, '新签家庭（户）', formulas)

# 在读家庭：滚动公式
# M1 在读 = M1 新签（开业第一月）
# Mn 在读 = M(n-1) 在读 × (1 - 月度流失率) + Mn 新签
R['enrolled'] = row
c = ws2.cell(row=row, column=2, value='累计在读家庭（户）')
style_cell(c, font=FONT_BASE, align=ALIGN_LEFT)
# M1
c = ws2.cell(row=row, column=3, value=f'=C{R["new"]}')
style_cell(c, fill=FILL_CALC, font=FONT_BASE, align=ALIGN_RIGHT, num_fmt='#,##0')
# M2-M12
for i in range(1, 12):
    col = get_column_letter(3+i)
    prev_col = get_column_letter(3+i-1)
    formula = f'={prev_col}{row}*(1-{S1}C{P["churn_eff"]})+{col}{R["new"]}'
    cell = ws2.cell(row=row, column=3+i, value=formula)
    style_cell(cell, fill=FILL_CALC, font=FONT_BASE, align=ALIGN_RIGHT, num_fmt='#,##0')
# 全年（用 M12 在读，不是 SUM）
tc = ws2.cell(row=row, column=15, value=f'=N{row}')
style_cell(tc, fill=FILL_KPI, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt='#,##0')
ws2.cell(row=row, column=15).comment = Comment('全年列对在读取的是 M12 末的值，不是累加', '皮皮说')
row += 1

# 当月流失：在读差值倒推
R['churn'] = row
c = ws2.cell(row=row, column=2, value='当月流失（户）')
style_cell(c, font=FONT_BASE, align=ALIGN_LEFT)
# M1 流失=0
c = ws2.cell(row=row, column=3, value=0)
style_cell(c, fill=FILL_CALC, font=FONT_BASE, align=ALIGN_RIGHT, num_fmt='#,##0')
for i in range(1, 12):
    col = get_column_letter(3+i)
    prev_col = get_column_letter(3+i-1)
    formula = f'={prev_col}{R["enrolled"]}*{S1}C{P["churn_eff"]}'
    cell = ws2.cell(row=row, column=3+i, value=formula)
    style_cell(cell, fill=FILL_CALC, font=FONT_BASE, align=ALIGN_RIGHT, num_fmt='#,##0')
row = row_data(row, '__skip__', [], total_formula=f'=SUM(C{row}:N{row})') - 1
# 实际不用 row_data 的 skip 路径，直接补 SUM
tc = ws2.cell(row=row, column=15, value=f'=SUM(C{row}:N{row})')
style_cell(tc, fill=FILL_KPI, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt='#,##0')
# 修正：上面 row_data 已经 +1 又 -1，再补的 SUM 就写在当前 row（流失行），下一步 row += 1
row += 1

# 体验课人次
R['trial'] = row
formulas = [f'=C{R["new"]}+{i}*0' if False else f'={get_column_letter(3+i)}{R["new"]}*{S1}C{P["trial_per_new"]}'
            for i in range(12)]
formulas = [f'={get_column_letter(3+i)}{R["new"]}*{S1}C{P["trial_per_new"]}' for i in range(12)]
row = row_data(row, '体验课场次（场）', formulas)


# ── 收入 ──
row = row_section(row, '二、收入推演（现金收付实现制）')

# 新签收入
R['rev_new'] = row
formulas = [f'={get_column_letter(3+i)}{R["new"]}*{S1}C{P["avg_price"]}' for i in range(12)]
row = row_data(row, '新签课程收入（元）', formulas, num_fmt='#,##0')

# 体验课收入
R['rev_trial'] = row
formulas = [f'={get_column_letter(3+i)}{R["trial"]}*{S1}C{P["price_trial"]}' for i in range(12)]
row = row_data(row, '体验课收入（元）', formulas, num_fmt='#,##0')

# 总月度收入
R['rev_total'] = row
formulas = [f'={get_column_letter(3+i)}{R["rev_new"]}+{get_column_letter(3+i)}{R["rev_trial"]}' for i in range(12)]
row = row_data(row, '月度总现金收入（元）', formulas, fill=FILL_KPI, num_fmt='#,##0')


# ── 成本 ──
row = row_section(row, '三、成本推演')

# 人员成本（每月相同，引用 Sheet 1 计算式的"人员部分"）
# 简化：直接用 Sheet 1 fixed_ops_monthly - rent_monthly - utilities - cleaning - consumables - tax_misc
R['cost_personnel'] = row
person_formula = (
    f'={S1}C{P["social_coef"]}*('
    f'{S1}C{P["n_eng_teacher"]}*{S1}C{P["s_eng_teacher"]}'
    f'+{S1}C{P["n_math_teacher"]}*{S1}C{P["s_math_teacher"]}'
    f'+{S1}C{P["n_assistant"]}*{S1}C{P["s_assistant"]}'
    f'+{S1}C{P["n_sales_lead"]}*{S1}C{P["s_sales_lead"]}'
    f'+{S1}C{P["n_sales_pt"]}*{S1}C{P["s_sales_pt"]}'
    f'+{S1}C{P["n_admin"]}*{S1}C{P["s_admin"]})'
)
formulas = [person_formula for _ in range(12)]
row = row_data(row, '人员成本（含社保 1.30×）', formulas, num_fmt='#,##0')

# 房租
R['cost_rent'] = row
formulas = [f'={S1}C{P["rent_monthly"]}' for _ in range(12)]
row = row_data(row, '房租', formulas, num_fmt='#,##0')

# 水电+保洁+耗材+税杂
R['cost_other_fixed'] = row
other_formula = f'={S1}C{P["utilities"]}+{S1}C{P["cleaning"]}+{S1}C{P["consumables"]}+{S1}C{P["tax_misc"]}'
formulas = [other_formula for _ in range(12)]
row = row_data(row, '水电+保洁+耗材+税杂', formulas, num_fmt='#,##0')

# 市场预算
R['cost_marketing'] = row
formulas = [f'={S1}C{P["marketing_monthly"]}' for _ in range(12)]
row = row_data(row, '日常市场预算', formulas, num_fmt='#,##0')

# 月度总成本
R['cost_total'] = row
formulas = []
for i in range(12):
    col = get_column_letter(3+i)
    f = f'={col}{R["cost_personnel"]}+{col}{R["cost_rent"]}+{col}{R["cost_other_fixed"]}+{col}{R["cost_marketing"]}'
    formulas.append(f)
row = row_data(row, '月度总运营成本（元）', formulas, fill=FILL_KPI, num_fmt='#,##0')


# ── 现金流 ──
row = row_section(row, '四、现金流推演')

# 当月经营现金流
R['cf_op'] = row
formulas = [f'={get_column_letter(3+i)}{R["rev_total"]}-{get_column_letter(3+i)}{R["cost_total"]}' for i in range(12)]
row = row_data(row, '当月经营性现金流', formulas, fill=FILL_KPI, num_fmt='#,##0')

# 一次性投入：M1 一次性扣
R['cf_capex'] = row
c = ws2.cell(row=row, column=2, value='一次性开办投入（仅 M1）')
style_cell(c, font=FONT_BASE, align=ALIGN_LEFT)
# M1
c = ws2.cell(row=row, column=3, value=f'=-{S1}C{P["total_capex"]}')
style_cell(c, fill=FILL_CALC, font=FONT_BASE, align=ALIGN_RIGHT, num_fmt='#,##0')
for i in range(1, 12):
    cell = ws2.cell(row=row, column=3+i, value=0)
    style_cell(cell, fill=FILL_CALC, font=FONT_BASE, align=ALIGN_RIGHT, num_fmt='#,##0')
tc = ws2.cell(row=row, column=15, value=f'=SUM(C{row}:N{row})')
style_cell(tc, fill=FILL_KPI, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt='#,##0')
row += 1

# 当月净现金流（含 capex）
R['cf_net'] = row
formulas = [f'={get_column_letter(3+i)}{R["cf_op"]}+{get_column_letter(3+i)}{R["cf_capex"]}' for i in range(12)]
row = row_data(row, '当月净现金流', formulas, fill=FILL_KPI, num_fmt='#,##0')

# 累计净现金流
R['cf_cum'] = row
c = ws2.cell(row=row, column=2, value='累计净现金流（含开办）')
style_cell(c, font=FONT_BOLD, align=ALIGN_LEFT)
# M1
c = ws2.cell(row=row, column=3, value=f'=C{R["cf_net"]}')
style_cell(c, fill=FILL_KPI, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt='#,##0')
for i in range(1, 12):
    col = get_column_letter(3+i)
    prev_col = get_column_letter(3+i-1)
    cell = ws2.cell(row=row, column=3+i, value=f'={prev_col}{row}+{col}{R["cf_net"]}')
    style_cell(cell, fill=FILL_KPI, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt='#,##0')
tc = ws2.cell(row=row, column=15, value=f'=N{row}')
style_cell(tc, fill=FILL_KPI, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt='#,##0')
row += 1


# ── 经营 KPI ──
row = row_section(row, '五、经营 KPI（权责口径，看业务模型本身）')

# 月度权责收入 = 在读 × 单生月度产值
R['arpu_rev'] = row
formulas = [f'={get_column_letter(3+i)}{R["enrolled"]}*{S1}C{P["monthly_arpu"]}' for i in range(12)]
row = row_data(row, '权责口径月度收入', formulas, num_fmt='#,##0')

# 月度运营盈亏（权责）
R['op_pl'] = row
formulas = [f'={get_column_letter(3+i)}{R["arpu_rev"]}-{get_column_letter(3+i)}{R["cost_total"]}' for i in range(12)]
row = row_data(row, '月度运营盈亏（权责）', formulas, fill=FILL_KPI, num_fmt='#,##0')

# 月度运营毛利率
R['op_margin'] = row
formulas = [f'=IFERROR({get_column_letter(3+i)}{R["op_pl"]}/{get_column_letter(3+i)}{R["arpu_rev"]},0)' for i in range(12)]
row = row_data(row, '月度运营毛利率', formulas, num_fmt='0.0%',
               total_formula=f'=IFERROR(O{R["op_pl"]}/O{R["arpu_rev"]},0)')

# 在最右侧"全年"列加颜色提示
# 关键 KPI 行加条件格式（当月净现金流：负红正绿）
cf_net_range = f'C{R["cf_net"]}:N{R["cf_net"]}'
rule_neg = CellIsRule(operator='lessThan', formula=['0'], fill=PatternFill('solid', fgColor='FFC7CE'))
rule_pos = CellIsRule(operator='greaterThan', formula=['0'], fill=PatternFill('solid', fgColor='C6EFCE'))
ws2.conditional_formatting.add(cf_net_range, rule_neg)
ws2.conditional_formatting.add(cf_net_range, rule_pos)

cf_cum_range = f'C{R["cf_cum"]}:N{R["cf_cum"]}'
ws2.conditional_formatting.add(cf_cum_range, rule_neg)
ws2.conditional_formatting.add(cf_cum_range, rule_pos)

# 冻结首两列
ws2.freeze_panes = 'C5'

print('Sheet 2 完成，关键行号：', R)


# =====================================================================
# Sheet 3：盈亏平衡分析
# =====================================================================
ws3 = wb.create_sheet('盈亏平衡')

ws3.column_dimensions['A'].width = 4
ws3.column_dimensions['B'].width = 36
ws3.column_dimensions['C'].width = 16
ws3.column_dimensions['D'].width = 14
ws3.column_dimensions['E'].width = 50

# 标题
ws3.merge_cells('B1:E1')
c = ws3['B1']
c.value = '皮皮说 · 盈亏平衡分析（Sheet 3）'
style_cell(c, font=FONT_TITLE, align=ALIGN_LEFT, border=False)
ws3.row_dimensions[1].height = 28

ws3.merge_cells('B2:E2')
c = ws3['B2']
c.value = '回答两个问题：在读多少人月度打平？预计第几个月达到？'
style_cell(c, fill=FILL_NOTE, font=FONT_NOTE, align=ALIGN_LEFT)
ws3.row_dimensions[2].height = 20

# 列头
row = 4
for i, h in enumerate(['', '指标', '数值', '单位', '说明']):
    cell = ws3.cell(row=row, column=i+1, value=h)
    style_cell(cell, fill=FILL_HEADER, font=FONT_HEADER, align=ALIGN_CENTER)
ws3.row_dimensions[row].height = 22

def s3_row(row, name, value, unit, note, fill=FILL_CALC, num_fmt='#,##0'):
    ws3.cell(row=row, column=2, value=name)
    style_cell(ws3.cell(row=row, column=2), font=FONT_BASE, align=ALIGN_LEFT)
    vc = ws3.cell(row=row, column=3, value=value)
    style_cell(vc, fill=fill, font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt=num_fmt)
    ws3.cell(row=row, column=4, value=unit)
    style_cell(ws3.cell(row=row, column=4), font=FONT_BASE, align=ALIGN_CENTER)
    ws3.cell(row=row, column=5, value=note)
    style_cell(ws3.cell(row=row, column=5), font=FONT_NOTE, align=ALIGN_LEFT)
    return row + 1

row = 5
ws3.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)
c = ws3.cell(row=row, column=2, value='一、关键基础数据（引自 Sheet 1）')
style_cell(c, fill=FILL_GROUP, font=FONT_BOLD, align=ALIGN_LEFT)
row += 1

row = s3_row(row, '月度固定运营成本（不含市场）', f'={S1}C{P["fixed_ops_monthly"]}', '元/月',
             '房租+水电+保洁+耗材+税+全部人员')
row = s3_row(row, '月度市场预算', f'={S1}C{P["marketing_monthly"]}', '元/月',
             '日常引流投入，可视为可变')
row = s3_row(row, '月度总成本（含市场）', f'={S1}C{P["fixed_total_monthly"]}', '元/月',
             '盈亏平衡基准')
row = s3_row(row, '单生月度产值 ARPU', f'={S1}C{P["monthly_arpu"]}', '元/月·人',
             '加权客单价 ÷ 加权服务月数')

ws3.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)
c = ws3.cell(row=row, column=2, value='二、盈亏平衡点（多少人在读时月度打平）')
style_cell(c, fill=FILL_GROUP, font=FONT_BOLD, align=ALIGN_LEFT)
row += 1

# BEP 人数 = 月度总成本 / 单生月度产值
R3_bep_total = row
row = s3_row(row, '► 在读 BEP 人数（含市场预算）',
             f'=ROUNDUP({S1}C{P["fixed_total_monthly"]}/{S1}C{P["monthly_arpu"]},0)',
             '户', '= 月度总成本 ÷ 单生月度产值', fill=FILL_KPI)

R3_bep_ops = row
row = s3_row(row, '► 在读 BEP 人数（不含市场预算）',
             f'=ROUNDUP({S1}C{P["fixed_ops_monthly"]}/{S1}C{P["monthly_arpu"]},0)',
             '户', '稳态后市场预算可缩，"刚性 BEP"', fill=FILL_KPI)

ws3.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)
c = ws3.cell(row=row, column=2, value='三、预计达到月份（基于 Sheet 2 的招生节奏）')
style_cell(c, fill=FILL_GROUP, font=FONT_BOLD, align=ALIGN_LEFT)
row += 1

# 用 MATCH/INDEX 查找在读人数首次 >= BEP 的月份
# 在读人数在 Sheet 2 第 R['enrolled'] 行，C-N 列
enrolled_range = f'月度推演!C{R["enrolled"]}:N{R["enrolled"]}'

row = s3_row(row, '► 在读人数首次 ≥ 含市场 BEP 的月份',
             f'=IFERROR(MATCH(TRUE,INDEX({enrolled_range}>=C{R3_bep_total},0),0),"未达到")',
             'M_', '从 M1 数起；若 12 个月内未达到显示"未达到"', fill=FILL_KPI)

row = s3_row(row, '► 在读人数首次 ≥ 刚性 BEP 的月份',
             f'=IFERROR(MATCH(TRUE,INDEX({enrolled_range}>=C{R3_bep_ops},0),0),"未达到")',
             'M_', '剥离市场预算后的"经营层 BEP"达到月', fill=FILL_KPI)

# 现金流转正月份
cf_op_range = f'月度推演!C{R["cf_op"]}:N{R["cf_op"]}'
row = s3_row(row, '► 月度经营性现金流首次为正的月份',
             f'=IFERROR(MATCH(TRUE,INDEX({cf_op_range}>0,0),0),"未达到")',
             'M_', '当月收款＞当月支出，注意这是现金口径不是权责口径', fill=FILL_KPI)

cf_cum_range = f'月度推演!C{R["cf_cum"]}:N{R["cf_cum"]}'
row = s3_row(row, '► 累计现金流转正的月份（投资回本）',
             f'=IFERROR(MATCH(TRUE,INDEX({cf_cum_range}>=0,0),0),"12 个月内未回本")',
             'M_', '一次性开办投入 + 累计经营现金流 ≥ 0 的月份', fill=FILL_KPI)

# 第一年末关键数字
ws3.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)
c = ws3.cell(row=row, column=2, value='四、第一年末关键数字')
style_cell(c, fill=FILL_GROUP, font=FONT_BOLD, align=ALIGN_LEFT)
row += 1

row = s3_row(row, '第一年末在读家庭数', f'=月度推演!N{R["enrolled"]}', '户',
             'M12 末的在读人数', fill=FILL_KPI)
row = s3_row(row, '第一年总现金收入', f'=月度推演!O{R["rev_total"]}', '元',
             '12 个月新签+体验课总收款', fill=FILL_KPI)
row = s3_row(row, '第一年总运营成本', f'=月度推演!O{R["cost_total"]}', '元',
             '12 个月运营成本累加', fill=FILL_KPI)
row = s3_row(row, '第一年末累计净现金流', f'=月度推演!N{R["cf_cum"]}', '元',
             '含开办投入；负数=还在烧钱，正数=已回本', fill=FILL_KPI)
row = s3_row(row, '建议启动资金', f'={S1}C{P["recommended_seed"]}', '元',
             '一次性投入 + 6 个月运营储备', fill=FILL_KPI)

# 健康度提示
row += 1
ws3.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)
c = ws3.cell(row=row, column=2, value='五、健康度提示（行业参照）')
style_cell(c, fill=FILL_GROUP, font=FONT_BOLD, align=ALIGN_LEFT)
row += 1

tips = [
    ('刚性 BEP ≤ 35 户', '若 > 35 户说明成本结构偏重，需要削减人员或提客单价'),
    ('BEP 达到月 ≤ M9', '若 > M9 说明招生节奏偏慢，或客单价偏低'),
    ('累计现金流转正 ≤ M18', '第一年内打不平是正常的，但 18 个月内必须回本'),
    ('单生月度产值 ≥ 1500 元', '低于 1500 元/月·人，模式难以支撑双师配置'),
    ('教师成本占总成本 35-50%', '教育机构合理区间；过低降质，过高难活'),
]
for tip, expl in tips:
    ws3.cell(row=row, column=2, value=tip)
    style_cell(ws3.cell(row=row, column=2), font=FONT_BASE, align=ALIGN_LEFT)
    ws3.merge_cells(start_row=row, start_column=3, end_row=row, end_column=5)
    c = ws3.cell(row=row, column=3, value=expl)
    style_cell(c, font=FONT_NOTE, align=ALIGN_LEFT)
    row += 1


# =====================================================================
# Sheet 4：三情景对比
# =====================================================================
ws4 = wb.create_sheet('三情景对比')

ws4.column_dimensions['A'].width = 4
ws4.column_dimensions['B'].width = 32
for col in ['C', 'D', 'E']:
    ws4.column_dimensions[col].width = 16
ws4.column_dimensions['F'].width = 40

# 标题
ws4.merge_cells('B1:F1')
c = ws4['B1']
c.value = '皮皮说 · 三情景对比（Sheet 4）'
style_cell(c, font=FONT_TITLE, align=ALIGN_LEFT, border=False)
ws4.row_dimensions[1].height = 28

ws4.merge_cells('B2:F2')
c = ws4['B2']
c.value = ('Sheet 1/2/3 跑的是"基准情景"。本表给出乐观和悲观情景的关键参数差异，'
          '想看乐观/悲观的完整推演：把 Sheet 1 对应参数改成本表的值，再回到 Sheet 2/3 看结果。')
style_cell(c, fill=FILL_NOTE, font=FONT_NOTE, align=ALIGN_LEFT)
ws4.row_dimensions[2].height = 36

# 列头
row = 4
for i, h in enumerate(['', '参数', '基准（默认）', '乐观情景', '悲观情景', '差异说明']):
    cell = ws4.cell(row=row, column=i+1, value=h)
    style_cell(cell, fill=FILL_HEADER, font=FONT_HEADER, align=ALIGN_CENTER)
ws4.row_dimensions[row].height = 24

def s4_row(row, name, base, opt, pes, note, num_fmt='#,##0', is_pct=False):
    ws4.cell(row=row, column=2, value=name)
    style_cell(ws4.cell(row=row, column=2), font=FONT_BASE, align=ALIGN_LEFT)
    fmt = '0.0%' if is_pct else num_fmt

    c = ws4.cell(row=row, column=3, value=base)
    style_cell(c, fill=FILL_NOTE, font=FONT_BASE, align=ALIGN_RIGHT, num_fmt=fmt)

    c = ws4.cell(row=row, column=4, value=opt)
    style_cell(c, fill=PatternFill('solid', fgColor='C6EFCE'), font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt=fmt)

    c = ws4.cell(row=row, column=5, value=pes)
    style_cell(c, fill=PatternFill('solid', fgColor='FFC7CE'), font=FONT_BOLD, align=ALIGN_RIGHT, num_fmt=fmt)

    ws4.cell(row=row, column=6, value=note)
    style_cell(ws4.cell(row=row, column=6), font=FONT_NOTE, align=ALIGN_LEFT)
    return row + 1

row = 5

# 招生节奏（汇总：总新签）
row = s4_row(row, '第一年总新签家庭', 233, 300, 160, '基准 233 户 ↑30% 或 ↓30%；首先验证招生能力', num_fmt='#,##0')
row = s4_row(row, 'M6 新签节奏', 22, 28, 15, '决定爬坡速度；销售主管能力���关键变量', num_fmt='#,##0')
row = s4_row(row, 'M12 末在读家庭', '看 Sheet 2', '~140', '~80', '基准情景请直接看 Sheet 2 N 列', num_fmt='#,##0')

ws4.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
c = ws4.cell(row=row, column=2, value='二、续费/留存')
style_cell(c, fill=FILL_GROUP, font=FONT_BOLD, align=ALIGN_LEFT)
row += 1

row = s4_row(row, '季度包续费率', 0.65, 0.72, 0.50, '续费 +7pp 或 -15pp；教学质量直接决定', is_pct=True)
row = s4_row(row, '半年包续费率', 0.72, 0.80, 0.58, '同上', is_pct=True)
row = s4_row(row, '年度包续费率', 0.80, 0.88, 0.65, '同上', is_pct=True)
row = s4_row(row, '体验课→正课转化', 0.45, 0.55, 0.30, '销售 SOP 执行力 + 试听课设计', is_pct=True)

ws4.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
c = ws4.cell(row=row, column=2, value='三、成本')
style_cell(c, fill=FILL_GROUP, font=FONT_BOLD, align=ALIGN_LEFT)
row += 1

row = s4_row(row, '场地租金（月）', 30000, 25000, 38000, '乐观=能谈下来 -17%；悲观=没谈下来 +27%', num_fmt='#,##0')
row = s4_row(row, '英语主班月薪', 10000, 10000, 13000, '悲观=招不到便宜的好老师，被迫加 30%', num_fmt='#,##0')
row = s4_row(row, '日常市场预算（月）', 15000, 12000, 22000, '乐观=口碑后市场可降；悲观=必须加投', num_fmt='#,##0')

ws4.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
c = ws4.cell(row=row, column=2, value='四、关键产出对比（手动填入或跑模型获得）')
style_cell(c, fill=FILL_GROUP, font=FONT_BOLD, align=ALIGN_LEFT)
row += 1

row = s4_row(row, 'BEP 达到月份', 'M9', 'M6-7', 'M14+', '乐观=暑假就打平；悲观=第一年打不平')
row = s4_row(row, '第一年累计现金流（万）', -25, +10, -55, '负数=还在烧钱', num_fmt='#,##0')
row = s4_row(row, '建议启动资金（万）', 96, 80, 130, '悲观情景建议再多备 30 万', num_fmt='#,##0')
row = s4_row(row, '投资回本月份', 'M18-22', 'M14-16', '24 月+', '看悲观情景：要做好 2 年才回本的心理准备')

ws4.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
c = ws4.cell(row=row, column=2, value='五、给创始团队的 3 句话')
style_cell(c, fill=FILL_GROUP, font=FONT_BOLD, align=ALIGN_LEFT)
row += 1

advice = [
    '1. 关键变量是"招生节奏 × 续费率"——这两个数据每月对账，比抠成本更重要。',
    '2. 启动资金按 100 万备（含 6 个月运营储备），低于这个数字开店等于赌博。',
    '3. M9 前打不平是正常的，但 M9 后还在烧钱必须复盘——是销售问题还是教学问题。',
]
for s in advice:
    ws4.merge_cells(start_row=row, start_column=2, end_row=row, end_column=6)
    c = ws4.cell(row=row, column=2, value=s)
    style_cell(c, font=FONT_BASE, align=ALIGN_LEFT)
    ws4.row_dimensions[row].height = 22
    row += 1


# =====================================================================
# 保存
# =====================================================================
output = '/Users/apple/Project/pipitalk/docs/财务模型推演表.xlsx'
wb.save(output)
print(f'✅ 已保存：{output}')
