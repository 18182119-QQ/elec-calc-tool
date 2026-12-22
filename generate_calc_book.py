"""
电气设计计算书 Word 模板生成器
生成完整的电气设计计算书（负荷计算、电缆选型、变压器选型、短路计算、光伏收益）
"""
from docx import Document
from docx.shared import Pt, Inches, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
import math

doc = Document()

# Set default font
style = doc.styles['Normal']
font = style.font
font.name = '微软雅黑'
font.size = Pt(11)
style.element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')

def add_heading(text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.name = '微软雅黑'
        run.font.color.rgb = RGBColor(0x1A, 0x3A, 0x5C)
        run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    return h

def add_para(text, bold=False, size=11, align=WD_ALIGN_PARAGRAPH.LEFT):
    p = doc.add_paragraph()
    p.alignment = align
    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    run.font.name = '微软雅黑'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '微软雅黑')
    return p

def add_table(headers, rows, col_widths=None):
    table = doc.add_table(rows=1+len(rows), cols=len(headers))
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    # Header
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ''
        run = cell.paragraphs[0].add_run(h)
        run.bold = True
        run.font.size = Pt(10)
        run.font.color.rgb = RGBColor(255,255,255)
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        # Dark blue background
        shd = cell._element.get_or_add_tcPr()
        shd_xml = f'<w:shd xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:val="clear" w:fill="1A3A5C"/>'
        shd.append(shd_xml.__class__(shd_xml) if False else __import__('lxml.etree', fromlist=['etree']).fromstring(shd_xml))
    # Data
    for r, row in enumerate(rows, 1):
        for c, val in enumerate(row):
            cell = table.rows[r].cells[c]
            cell.text = str(val)
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in cell.paragraphs[0].runs:
                run.font.size = Pt(10)
    return table

# ============ 封面 ============
for _ in range(6):
    doc.add_paragraph()
add_para("XX项目", bold=True, size=22, align=WD_ALIGN_PARAGRAPH.CENTER)
add_para("电气设计计算书", bold=True, size=28, align=WD_ALIGN_PARAGRAPH.CENTER)
doc.add_paragraph()
add_para("(含负荷计算、电缆选型、变压器选型、短路计算、光伏收益测算)", size=14, align=WD_ALIGN_PARAGRAPH.CENTER)
for _ in range(8):
    doc.add_paragraph()
add_para("设计单位：___________", size=14, align=WD_ALIGN_PARAGRAPH.CENTER)
add_para("设计人：___________  日期：____年__月", size=14, align=WD_ALIGN_PARAGRAPH.CENTER)
doc.add_page_break()

# ============ 目录占位 ============
add_heading("目录", level=1)
add_para("(请在Word中使用 引用→目录 自动生成)")
for t in ["1. 工程概况","2. 负荷计算","3. 电缆选型","4. 变压器选型","5. 短路电流计算","6. 光伏系统测算","7. 结论与建议"]:
    add_para(f"  {t}", size=12)
doc.add_page_break()

# ============ 1. 工程概况 ============
add_heading("1. 工程概况", level=1)
add_para("本项目位于重庆市，为一栋办公楼改造项目，建筑面积12,000m²，共5层，主要功能为办公及配套用房。")
add_para("本项目改造范围包括：照明系统、空调电气系统、动力配电系统、弱电系统及光伏发电系统。")
add_para("供电电源：由附近10kV市政电源引入，经变压器降压至380/220V供给各用电负荷。")

# ============ 2. 负荷计算 ============
add_heading("2. 负荷计算", level=1)
add_para("依据 GB 50052-2009《供配电系统设计规范》采用需要系数法。", size=10)

loads = [
    ["照明-1F", 30, 0.90, 0.90],
    ["照明-2F~5F", 80, 0.90, 0.90],
    ["空调机组", 120, 0.75, 0.80],
    ["电梯×2", 30, 0.55, 0.70],
    ["水泵房", 15, 0.75, 0.80],
    ["弱电/IT", 10, 0.80, 0.85],
]

rows = []
total_p = 0; total_q = 0
for name, pe, kx, cos in loads:
    p30 = pe*kx
    q30 = p30*math.tan(math.acos(cos))
    total_p += p30; total_q += q30
    rows.append([name, pe, kx, cos, round(p30,2), round(q30,2)])

add_table(
    ["回路名称","Pe(kW)","Kx","cosφ","P30(kW)","Q30(kvar)"],
    rows
)
doc.add_paragraph()

ksum = 0.90
p30_total = round(total_p*ksum, 1)
q30_total = round(total_q*ksum, 1)
s30_total = round(math.sqrt(p30_total**2+q30_total**2), 1)
cos_total = round(p30_total/s30_total, 3)
i30_total = round(s30_total*1000/(math.sqrt(3)*380), 0)

add_para(f"同时系数 KΣ = {ksum}")
add_para(f"P30 = {p30_total} kW")
add_para(f"Q30 = {q30_total} kvar")
add_para(f"S30 = √({p30_total}² + {q30_total}²) = {s30_total} kVA", bold=True)
add_para(f"cosφ总 = {cos_total}")
add_para(f"I30 = {s30_total}×1000/(√3×380) = {i30_total} A", bold=True)

# ============ 3. 电缆选型 ============
add_heading("3. 电缆选型", level=1)
add_para("依据 GB/T 16895 及 GB 50054 载流量数据选择电缆截面。", size=10)

cu_xlpe = {16:102, 25:134, 35:166, 50:202, 70:256, 95:310, 120:358, 150:408, 185:474, 240:558}
cable_rows = []
ijs = i30_total
selected_size = None
for s, amp in sorted(cu_xlpe.items()):
    if amp >= ijs:
        selected_size = s
        break

cable_rows = [["照明干线","85","桥架","Cu-XLPE","1.0","25","134"],
              ["空调干线", str(int(i30_total)), "桥架", "Cu-XLPE", "1.0", str(selected_size), str(cu_xlpe[selected_size])],
              ["水泵回路","30","直埋","Al-PVC","0.9","16","52"]]

add_table(
    ["回路","Ijs(A)","敷设","导体","修正系数","截面(mm²)","载流量(A)"],
    cable_rows
)
doc.add_paragraph()
add_para(f"空调干线计算电流 {i30_total}A，选用 {selected_size}mm² 铜芯XLPE电缆，载流量{cu_xlpe[selected_size]}A > {i30_total}A，满足要求。")

# ============ 4. 变压器选型 ============
add_heading("4. 变压器选型", level=1)
beta = 0.85
per_tr = s30_total/beta
std = [200,250,315,400,500,630,800,1000,1250,1600,2000,2500]
rec = next((v for v in std if v >= per_tr), None)

add_para(f"总计算视在功率 S30 = {s30_total} kVA")
add_para(f"负荷率 β = {beta}")
add_para(f"单台需容量 = {s30_total}/{beta} = {per_tr:.0f} kVA")
add_para(f"选用标准容量：{rec} kVA", bold=True)
add_para(f"推荐型号：SCB14-{rec}/10/0.4 干式变压器（F级绝缘，IP30外壳）")
add_para(f"实际负荷率 = {s30_total}/{rec}×100% = {s30_total/rec*100:.1f}%，在经济运行范围内。")

# ============ 5. 短路电流计算 ============
add_heading("5. 短路电流计算（简化）", level=1)
add_para("按无限大容量系统考虑，忽略线路阻抗，计算变压器低压侧三相短路电流。", size=10)

sn = rec  # kVA
uk = 4.5  # %
ss = 100  # MVA
kv = 0.4  # kV
xt = uk/100*kv**2/(sn/1000)  # ohm
xs = kv**2/ss  # ohm (ss in MVA -> kv²/ss)
zt = xt + xs
ik = kv*1000/(math.sqrt(3)*zt)  # A

add_para(f"变压器阻抗 X_T = Uk% × U²/S = {uk}/100 × {kv}² / {sn/1000} = {xt:.4f} Ω")
add_para(f"系统阻抗 X_S = U²/S_S = {kv}²/{ss} = {xs:.5f} Ω")
add_para(f"总阻抗 Z_T = {xt+xs:.4f} Ω")
add_para(f"三相短路电流 Ik(3) = U/(√3×Z_T) = {kv}×1000/(√3×{zt:.4f}) = {ik:.0f} A = {ik/1000:.1f} kA", bold=True)
add_para(f"短路容量 Sk = √3 × U × Ik = {math.sqrt(3)*kv*ik/1000:.1f} MVA")
add_para("注：本计算为简化估算，精确计算应包含线路阻抗、电动机反馈等。")

# ============ 6. 光伏系统测算 ============
add_heading("6. 光伏系统测算", level=1)
add_para("在建筑屋顶设置分布式光伏发电系统，装机容量100kWp。", size=10)

pv_cap = 100
pv_hours = 1000
pv_eff = 0.80
pv_price = 0.65
pv_grid = 0.39
pv_self = 0.80
pv_cost = 40  # 万元
pv_life = 25
pv_deg = 0.006
pv_opm = 15  # 元/kWp/年

e1 = pv_cap*pv_hours*pv_eff
annual_opm = pv_cap*pv_opm

total_income = 0; total_opm = 0; total_gen = 0
for y in range(1, pv_life+1):
    gen = e1*(1-pv_deg)**(y-1)
    income = gen*pv_self*pv_price + gen*(1-pv_self)*pv_grid
    total_income += income; total_opm += annual_opm; total_gen += gen

carbon = total_gen*0.000581
payback = pv_cost*10000/(e1*pv_self*pv_price+e1*(1-pv_self)*pv_grid-annual_opm)
roi = (total_income-total_opm)/(pv_cost*10000)*100/pv_life

add_para(f"装机容量：{pv_cap} kWp")
add_para(f"年有效利用小时数：{pv_hours} h")
add_para(f"系统效率：{pv_eff}")
add_para(f"首年发电量 = {pv_cap}×{pv_hours}×{pv_eff} = {e1:.0f} kWh", bold=True)
add_para(f"寿命期总发电量（含年衰减0.6%）≈ {total_gen:.0f} kWh")
add_para(f"总电费收益 ≈ {total_income:.0f} 元")
add_para(f"总运维成本 ≈ {total_opm:.0f} 元")
add_para(f"总碳减排 ≈ {carbon:.0f} 吨CO₂")
add_para(f"静态回收期 ≈ {payback:.1f} 年", bold=True)
add_para(f"年化收益率 ≈ {roi:.1f}%", bold=True)

# ============ 7. 结论 ============
add_heading("7. 结论与建议", level=1)
add_para(f"1. 总计算负荷 {p30_total}kW / {s30_total}kVA，计算电流 {i30_total:.0f}A。")
add_para(f"2. 选用 {rec}kVA 干式变压器，负荷率 {s30_total/rec*100:.1f}%，满足要求。")
add_para(f"3. 空调干线选用 {selected_size}mm² 铜芯XLPE电缆，满足载流量要求。")
add_para(f"4. 光伏系统 100kWp，回收期 {payback:.1f} 年，年化ROI {roi:.1f}%，经济可行。")
add_para("5. 建议设置无功补偿装置，将功率因数补偿至0.95以上。")
add_para("6. 光伏系统余电上网需与当地电网公司签订接入协议。")

doc.save("电气设计计算书_模板.docx")
print("Generated: 电气设计计算书_模板.docx")
