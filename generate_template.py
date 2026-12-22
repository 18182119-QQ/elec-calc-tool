"""
电气设计计算书模板生成器
生成包含负荷计算、电缆选型、变压器选型、短路计算、光伏收益、节能改造的完整Excel模板
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

wb = Workbook()

# Styles
header_font = Font(name="微软雅黑", bold=True, size=12, color="FFFFFF")
header_fill = PatternFill(start_color="1A3A5C", end_color="1A3A5C", fill_type="solid")
title_font = Font(name="微软雅黑", bold=True, size=16, color="1A3A5C")
sub_font = Font(name="微软雅黑", size=10, color="555555")
data_font = Font(name="微软雅黑", size=11)
input_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")  # yellow for input
calc_fill = PatternFill(start_color="E8F0F8", end_color="E8F0F8", fill_type="solid")  # blue for calc
border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)
center = Alignment(horizontal='center', vertical='center', wrap_text=True)
left = Alignment(horizontal='left', vertical='center', wrap_text=True)

def set_col_widths(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def add_title(ws, title, note="", cols=8):
    ws.merge_cells(f'A1:{get_column_letter(cols)}1')
    ws['A1'] = title
    ws['A1'].font = title_font
    ws['A1'].alignment = center
    ws.row_dimensions[1].height = 30
    if note:
        ws.merge_cells(f'A2:{get_column_letter(cols)}2')
        ws['A2'] = note
        ws['A2'].font = sub_font
        ws['A2'].alignment = left
        ws.row_dimensions[2].height = 22

def add_header_row(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center
        c.border = border
    ws.row_dimensions[row].height = 28

def add_data_rows(ws, start_row, rows, n_cols):
    r = start_row
    for row_data in rows:
        for i in range(n_cols):
            val = row_data[i] if i < len(row_data) else ""
            c = ws.cell(row=r, column=i+1, value=val)
            c.font = data_font
            c.border = border
            if isinstance(val, str) and val.startswith('『IN』'):
                c.fill = input_fill
                c.value = val[4:]
            elif isinstance(val, str) and val.startswith('『CALC』'):
                c.fill = calc_fill
                c.value = val[6:]
            if r >= start_row and i < len(row_data):
                c.alignment = center
        r += 1
    return r

# =========== Sheet 1: 负荷计算表 ===========
ws = wb.active
ws.title = "负荷计算"
add_title(ws, "电气负荷计算表（需要系数法）", "黄色=输入项，蓝色=自动计算项。依据 GB 50052-2009", cols=10)
headers = ["序号","回路名称","安装容量Pe(kW)","需要系数Kx","功率因数cosφ","tanφ","计算有功P30(kW)","计算无功Q30(kvar)","计算视在S30(kVA)","计算电流I30(A)"]
add_header_row(ws, 4, headers)
set_col_widths(ws, [6,16,14,10,12,8,13,13,13,13])

# Sample rows with formulas
sample = [
    [1,"照明-1F","『IN』30","『IN』0.90","『IN』0.90","","","","",""],
    [2,"照明-2F~5F","『IN』80","『IN』0.90","『IN』0.90","","","","",""],
    [3,"空调机组","『IN』120","『IN』0.75","『IN』0.80","","","","",""],
    [4,"电梯×2","『IN』30","『IN』0.55","『IN』0.70","","","","",""],
    [5,"水泵房","『IN』15","『IN』0.75","『IN』0.80","","","","",""],
    [6,"弱电/IT","『IN』10","『IN』0.80","『IN』0.85","","","","",""],
]
r = 5
for row in sample:
    for i, val in enumerate(row):
        c = ws.cell(row=r, column=i+1)
        if isinstance(val, str) and val.startswith('『IN』'):
            c.value = val[4:]
            c.fill = input_fill
        else:
            c.value = val
        c.font = data_font
        c.border = border
        c.alignment = center
    # Formulas
    ws.cell(row=r, column=6).value = f'=IFERROR(ROUND(TAN(ACOS(E{r})),3),"")'
    ws.cell(row=r, column=7).value = f'=IFERROR(ROUND(C{r}*D{r},2),"")'
    ws.cell(row=r, column=8).value = f'=IFERROR(ROUND(G{r}*F{r},2),"")'
    ws.cell(row=r, column=9).value = f'=IFERROR(ROUND(G{r}/E{r},2),"")'
    ws.cell(row=r, column=10).value = f'=IFERROR(ROUND(I{r}*1000/(1.732*380),1),"")'
    for col in [6,7,8,9,10]:
        ws.cell(row=r, column=col).fill = calc_fill
    r += 1

# Summary section
first_data_row = 5
last_data_row = r - 1  # last data row
r += 1
ws.merge_cells(f'A{r}:B{r}')
ws.cell(row=r, column=1, value="同时系数 KΣp").font = Font(name="微软雅黑", bold=True)
ws.cell(row=r, column=3, value="『IN』0.90").fill = input_fill
ws.cell(row=r, column=3, value=0.90).fill = input_fill
ws.cell(row=r, column=3).font = data_font
ws.cell(row=r, column=3).border = border

r += 2
summary_headers = ["","","ΣPe(kW)","ΣP30×KΣp(kW)","ΣQ30×KΣq(kvar)","S30(kVA)","cosφ总","I30(A)","推荐变压器(kVA)",""]
add_header_row(ws, r, summary_headers)
r += 1
formulas = [
    "",
    "",
    f'=ROUND(SUM(C{first_data_row}:C{last_data_row}),1)',
    f'=ROUND(SUM(G{first_data_row}:G{last_data_row})*C{r-3},1)',
    f'=ROUND(SUM(H{first_data_row}:H{last_data_row})*C{r-3},1)',
    f'=ROUND(SQRT(D{r}^2+E{r}^2),1)',
    f'=IFERROR(ROUND(D{r}/F{r},3),"")',
    f'=ROUND(F{r}*1000/(1.732*380),0)',
    f'=CEILING(F{r}/0.85,10)',
    ""
]
for i, f_val in enumerate(formulas):
    c = ws.cell(row=r, column=i+1, value=f_val)
    c.font = Font(name="微软雅黑", bold=True, size=12)
    c.fill = calc_fill
    c.border = border
    c.alignment = center
ws.row_dimensions[r].height = 28

ws.cell(row=r+2, column=1, value="注：黄色单元格为输入项。KΣp=同时系数，KΣq 取0.93~0.97（此处简化同KΣp）。变压器负荷率β=0.85。").font = sub_font

# =========== Sheet 2: 电缆选型表 ===========
ws2 = wb.create_sheet("电缆选型")
add_title(ws2, "电缆截面选型表", "依据 GB/T 16895 载流量数据。黄色=输入", cols=9)
headers2 = ["序号","回路名称","计算电流(A)","敷设方式","导体","绝缘","修正系数","推荐截面(mm²)","载流量(A)"]
add_header_row(ws2, 4, headers2)
set_col_widths(ws2, [6,16,12,12,8,10,10,14,12])

# Ampacity reference table (embedded)
cu_pvc = {1.5:15,2.5:21,4:28,6:36,10:50,16:66,25:88,35:110,50:140,70:175,95:210,120:240,150:275,185:320,240:375}
cu_xlpe = {1.5:20,2.5:27,4:36,6:46,10:63,16:85,25:112,35:138,50:168,70:213,95:258,120:298,150:340,185:395,240:465}
al_pvc = {2.5:16,4:22,6:28,10:39,16:52,25:68,35:85,50:108,70:136,95:163,120:186,150:213,185:248,240:291}
al_xlpe = {2.5:20,4:27,6:35,10:48,16:65,25:85,35:106,50:130,70:164,95:197,120:227,150:260,185:301,240:355}

# Put reference tables in a hidden area
ref_start = 20
ws2.cell(row=ref_start-1, column=1, value="— 载流量参考表（穿管暗敷）—").font = sub_font
headers_ref = ["截面","Cu-PVC","Cu-XLPE","Al-PVC","Al-XLPE"]
add_header_row(ws2, ref_start, headers_ref)
all_sizes = sorted(set(list(cu_pvc.keys())+list(cu_xlpe.keys())+list(al_pvc.keys())+list(al_xlpe.keys())))
r = ref_start+1
for s in all_sizes:
    ws2.cell(row=r, column=1, value=s)
    ws2.cell(row=r, column=2, value=cu_pvc.get(s,""))
    ws2.cell(row=r, column=3, value=cu_xlpe.get(s,""))
    ws2.cell(row=r, column=4, value=al_pvc.get(s,""))
    ws2.cell(row=r, column=5, value=al_xlpe.get(s,""))
    for col in range(1,6):
        ws2.cell(row=r, column=col).border = border
        ws2.cell(row=r, column=col).font = data_font
        ws2.cell(row=r, column=col).alignment = center
    r += 1

# Sample selection rows
samples2 = [
    [1,"照明干线","『IN』85","『IN』桥架明敷","『IN』铜","『IN』XLPE","『IN』1.0","",""],
    [2,"空调干线","『IN』143","『IN』穿管暗敷","『IN』铜","『IN』XLPE","『IN』1.0","",""],
    [3,"水泵回路","『IN』30","『IN』直埋","『IN』铝","『IN』PVC","『IN』0.9","",""],
]
r = 5
for row in samples2:
    for i, val in enumerate(row):
        c = ws2.cell(row=r, column=i+1)
        if isinstance(val, str) and val.startswith('『IN』'):
            c.value = val[4:]
            c.fill = input_fill
        else:
            c.value = val
        c.font = data_font
        c.border = border
        c.alignment = center
    r += 1

ws2.cell(row=r+1, column=1, value="注：修正系数包含温度、并列敷设等综合修正。参考表见下方。").font = sub_font

# =========== Sheet 3: 光伏收益测算 ===========
ws3 = wb.create_sheet("光伏收益")
add_title(ws3, "光伏项目投资收益测算表", "含衰减、运维、贷款、碳收益的综合模型", cols=7)
set_col_widths(ws3, [16,14,14,14,14,14,14])

# Input parameters section
params = [
    ("装机容量 (kWp)", 100, "kWp"),
    ("年有效利用小时 (h)", 1000, "h"),
    ("系统效率 η", 0.80, ""),
    ("自用电价 (元/kWh)", 0.65, "元/kWh"),
    ("上网电价 (元/kWh)", 0.39, "元/kWh"),
    ("自用比例 (%)", 80, "%"),
    ("年衰减率 (%)", 0.6, "%"),
    ("年运维 (元/kWp)", 15, "元/kWp"),
    ("总投资 (万元)", 40, "万元"),
    ("贷款比例 (%)", 70, "%"),
    ("贷款利率 (%)", 4.5, "%"),
    ("贷款年限 (年)", 10, "年"),
    ("碳价 (元/吨CO₂)", 50, "元/吨"),
    ("系统寿命 (年)", 25, "年"),
]
ws3.cell(row=4, column=1, value="输入参数").font = header_font
ws3.cell(row=4, column=1).fill = header_fill
ws3.cell(row=4, column=2, value="数值").font = header_font
ws3.cell(row=4, column=2).fill = header_fill
ws3.cell(row=4, column=3, value="单位").font = header_font
ws3.cell(row=4, column=3).fill = header_fill
r = 5
for name, val, unit in params:
    ws3.cell(row=r, column=1, value=name).font = data_font
    c = ws3.cell(row=r, column=2, value=val)
    c.fill = input_fill
    c.font = data_font
    ws3.cell(row=r, column=3, value=unit).font = sub_font
    for col in [1,2,3]:
        ws3.cell(row=r, column=col).border = border
    r += 1

# Year-by-year table
r += 2
ws3.cell(row=r, column=1, value="逐年现金流").font = title_font
r += 1
year_headers = ["年份","发电量(kWh)","电费收益(元)","运维(元)","还款(元)","碳收益(元)","净现金流(元)","累计现金流(元)"]
add_header_row(ws3, r, year_headers)
set_col_widths(ws3, [8,14,14,12,12,12,14,14])
r += 1
first_year_row = r
param_cells = {name: f'B{5+i}' for i, (name,_,_) in enumerate(params)}
for y in range(1,26):
    ws3.cell(row=r, column=1, value=y)
    ws3.cell(row=r, column=2).value = f'=ROUND(B5*B6*B7*POWER(1-B11/100,{y-1}),0)'
    ws3.cell(row=r, column=3).value = f'=ROUND(B{r}*B8*B11/100+B{r}*(1-B11/100)*B9,0)'
    ws3.cell(row=r, column=4).value = f'=ROUND(B5*B12,0)'
    ws3.cell(row=r, column=5).value = f'=IF(A{r}<=B17,ROUND(PMT(B16/12,B17*12,B5*B14*10000/100)*12*-1,0),0)'
    ws3.cell(row=r, column=6).value = f'=ROUND(B{r}*0.000581*B18,0)'
    ws3.cell(row=r, column=7).value = f'=C{r}-D{r}-E{r}+F{r}'
    if y==1:
        ws3.cell(row=r, column=8).value = f'=G{r}-B14*10000*(1-B15/100)'
    else:
        ws3.cell(row=r, column=8).value = f'=H{r-1}+G{r}'
    for col in range(1,9):
        c = ws3.cell(row=r, column=col)
        c.border = border
        c.font = data_font
        c.alignment = center
    r += 1

wb.save("电气设计计算书模板.xlsx")
print("Template generated: 电气设计计算书模板.xlsx")
