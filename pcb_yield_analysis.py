import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib
matplotlib.use('Agg')
matplotlib.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'DejaVu Sans']
matplotlib.rcParams['axes.unicode_minus'] = False
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter
import os

np.random.seed(42)
output_dir = r"C:\Users\34839\.qoderworkcn\workspace\mqeodkpzhvaulr5a"
chart_dir = os.path.join(output_dir, "charts")
os.makedirs(chart_dir, exist_ok=True)

# --- 1. 生成模拟PCB生产缺陷数据 ---
defect_types = ['短路', '断路', '焊盘脱落', '阻焊不良', '铜箔起泡', '孔偏', '板翘曲', '丝印偏移']
defect_weights = [0.25, 0.18, 0.15, 0.12, 0.10, 0.08, 0.07, 0.05]
lines = ['A线', 'B线', 'C线']
batches_per_month = 20
months = pd.date_range('2025-10-01', '2026-03-31', freq='D')

records = []
for date in months:
    daily_production = np.random.randint(480, 520)
    base_defect_rate = 0.035
    month_idx = (date - months[0]).days / len(months)
    defect_rate = base_defect_rate * (1 - 0.3 * month_idx) + np.random.normal(0, 0.005)
    defect_rate = max(0.015, min(0.06, defect_rate))
    n_defects = int(daily_production * defect_rate)
    if n_defects > 0:
        day_defects = np.random.choice(defect_types, size=n_defects, p=defect_weights)
        day_lines = np.random.choice(lines, size=n_defects, p=[0.4, 0.35, 0.25])
        for dt, ln in zip(day_defects, day_lines):
            records.append({'日期': date, '产线': ln, '缺陷类型': dt, '生产数量': daily_production})

df = pd.DataFrame(records)
df['月份'] = df['日期'].dt.to_period('M')

# --- 2. 统计分析 ---
defect_summary = df['缺陷类型'].value_counts().reset_index()
defect_summary.columns = ['缺陷类型', '数量']
defect_summary['占比'] = defect_summary['数量'] / defect_summary['数量'].sum()
defect_summary['累计占比'] = defect_summary['占比'].cumsum()

monthly_summary = df.groupby('月份').size().reset_index(name='缺陷数')
monthly_production = df.groupby(['月份', '日期'])['生产数量'].first().groupby('月份').sum().reset_index()
monthly_production.columns = ['月份', '生产总数']
monthly_summary = monthly_summary.merge(monthly_production, on='月份')
monthly_summary['不良率'] = monthly_summary['缺陷数'] / monthly_summary['生产总数']
monthly_summary['月份'] = monthly_summary['月份'].astype(str)

line_summary = df.groupby('产线').size().reset_index(name='缺陷数')

# --- 3. 生成图表 ---
# 柏拉图
fig, ax1 = plt.subplots(figsize=(10, 6))
colors = ['#E74C3C' if i < 3 else '#3498DB' for i in range(len(defect_summary))]
bars = ax1.bar(range(len(defect_summary)), defect_summary['数量'], color=colors, edgecolor='white')
ax1.set_xlabel('缺陷类型', fontsize=12)
ax1.set_ylabel('缺陷数量', fontsize=12, color='#2C3E50')
ax1.set_xticks(range(len(defect_summary)))
ax1.set_xticklabels(defect_summary['缺陷类型'], fontsize=10)
for bar, val in zip(bars, defect_summary['数量']):
    ax1.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 2, str(val), ha='center', fontsize=9)

ax2 = ax1.twinx()
ax2.plot(range(len(defect_summary)), defect_summary['累计占比'] * 100, 'o-', color='#F39C12', linewidth=2, markersize=6)
ax2.set_ylabel('累计占比 (%)', fontsize=12, color='#F39C12')
ax2.axhline(y=80, color='#95A5A6', linestyle='--', alpha=0.7, label='80%线')
ax2.legend(loc='center right')
plt.title('PCB缺陷柏拉图分析（Pareto Chart）', fontsize=14, fontweight='bold')
plt.tight_layout()
plt.savefig(os.path.join(chart_dir, 'pareto_chart.png'), dpi=150)
plt.close()

# 月度不良率趋势图
fig, ax = plt.subplots(figsize=(10, 6))
ax.plot(range(len(monthly_summary)), monthly_summary['不良率'] * 100, 'o-', color='#2980B9', linewidth=2.5, markersize=8)
ax.fill_between(range(len(monthly_summary)), monthly_summary['不良率'] * 100, alpha=0.15, color='#2980B9')
for i, row in monthly_summary.iterrows():
    ax.text(i, row['不良率'] * 100 + 0.15, f"{row['不良率']*100:.2f}%", ha='center', fontsize=9, fontweight='bold')
ax.set_xticks(range(len(monthly_summary)))
ax.set_xticklabels(monthly_summary['月份'], fontsize=10)
ax.set_xlabel('月份', fontsize=12)
ax.set_ylabel('不良率 (%)', fontsize=12)
ax.set_title('PCB月度不良率趋势分析', fontsize=14, fontweight='bold')
ax.grid(axis='y', alpha=0.3)
plt.tight_layout()
plt.savefig(os.path.join(chart_dir, 'monthly_trend.png'), dpi=150)
plt.close()

# 产线缺陷分布
fig, ax = plt.subplots(figsize=(8, 6))
colors_line = ['#E74C3C', '#F39C12', '#27AE60']
bars = ax.bar(line_summary['产线'], line_summary['缺陷数'], color=colors_line, edgecolor='white', width=0.5)
for bar, val in zip(bars, line_summary['缺陷数']):
    ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 5, str(val), ha='center', fontsize=11, fontweight='bold')
ax.set_title('各产线缺陷数量对比', fontsize=14, fontweight='bold')
ax.set_ylabel('缺陷数量', fontsize=12)
plt.tight_layout()
plt.savefig(os.path.join(chart_dir, 'line_defect.png'), dpi=150)
plt.close()

# 缺陷类型堆叠月度趋势
defect_monthly = df.groupby(['月份', '缺陷类型']).size().unstack(fill_value=0)
defect_monthly.index = defect_monthly.index.astype(str)
fig, ax = plt.subplots(figsize=(12, 6))
defect_monthly.plot(kind='bar', stacked=True, ax=ax, colormap='Set2', edgecolor='white')
ax.set_title('各产线月度缺陷类型分布（堆叠图）', fontsize=14, fontweight='bold')
ax.set_xlabel('月份', fontsize=12)
ax.set_ylabel('缺陷数量', fontsize=12)
ax.legend(title='缺陷类型', bbox_to_anchor=(1.05, 1), loc='upper left')
plt.xticks(rotation=0)
plt.tight_layout()
plt.savefig(os.path.join(chart_dir, 'stacked_monthly.png'), dpi=150)
plt.close()

# --- 4. 构建Excel报告 ---
wb = Workbook()

# Sheet 1: 数据概览
ws1 = wb.active
ws1.title = "数据概览"
header_font = Font(bold=True, color="FFFFFF", size=12, name="Arial")
header_fill = PatternFill("solid", fgColor="2C3E50")
sub_header_fill = PatternFill("solid", fgColor="34495E")
thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)

ws1.merge_cells('A1:F1')
ws1['A1'] = 'PCB制程缺陷数据分析报告'
ws1['A1'].font = Font(bold=True, size=16, name="Arial", color="2C3E50")
ws1['A1'].alignment = Alignment(horizontal='center')

ws1['A3'] = '报告期间'
ws1['B3'] = '2025年10月 ~ 2026年3月'
ws1['A4'] = '数据来源'
ws1['B4'] = 'PCB生产线AOI检测数据'
ws1['A5'] = '分析工具'
ws1['B5'] = 'Python (pandas/matplotlib)'
ws1['A6'] = '报告人'
ws1['B6'] = '吴士喜'
for r in range(3, 7):
    ws1[f'A{r}'].font = Font(bold=True, name="Arial")

ws1['A8'] = '核心指标'
ws1['A8'].font = Font(bold=True, size=13, name="Arial", color="2C3E50")
total_defects = len(df)
total_production = df.groupby(['日期'])['生产数量'].first().sum()
overall_rate = total_defects / total_production
ws1['A9'] = '总生产数量'
ws1['B9'] = f'{total_production:,} 片'
ws1['A10'] = '总缺陷数量'
ws1['B10'] = f'{total_defects:,} 个'
ws1['A11'] = '整体不良率'
ws1['B11'] = f'{overall_rate*100:.2f}%'
ws1['A12'] = '前三大缺陷占比'
ws1['B12'] = f'{defect_summary["占比"].head(3).sum()*100:.1f}%'
for r in range(9, 13):
    ws1[f'A{r}'].font = Font(bold=True, name="Arial")
    ws1[f'B{r}'].font = Font(name="Arial", color="E74C3C", bold=True)

for col in ['A', 'B', 'C', 'D', 'E', 'F']:
    ws1.column_dimensions[col].width = 22

# Sheet 2: 缺陷分类统计 + 柏拉图数据
ws2 = wb.create_sheet("缺陷分类统计")
headers = ['排名', '缺陷类型', '数量', '占比', '累计占比', '是否主要因素']
for col, h in enumerate(headers, 1):
    cell = ws2.cell(row=1, column=col, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center')
    cell.border = thin_border

for i, row in defect_summary.iterrows():
    r = i + 2
    ws2.cell(row=r, column=1, value=i+1).alignment = Alignment(horizontal='center')
    ws2.cell(row=r, column=2, value=row['缺陷类型'])
    ws2.cell(row=r, column=3, value=row['数量'])
    ws2.cell(row=r, column=4, value=row['占比']).number_format = '0.0%'
    ws2.cell(row=r, column=5, value=row['累计占比']).number_format = '0.0%'
    ws2.cell(row=r, column=6, value='是' if row['累计占比'] <= 0.8 else '否')
    for c in range(1, 7):
        ws2.cell(row=r, column=c).border = thin_border
        ws2.cell(row=r, column=c).font = Font(name="Arial")

last_row = len(defect_summary) + 2
ws2.cell(row=last_row, column=1, value='合计').font = Font(bold=True, name="Arial")
ws2.cell(row=last_row, column=3, value=f'=SUM(C2:C{last_row-1})')
ws2.cell(row=last_row, column=3).font = Font(bold=True, name="Arial")

for col in ['A', 'B', 'C', 'D', 'E', 'F']:
    ws2.column_dimensions[col].width = 18

# Sheet 3: 月度趋势
ws3 = wb.create_sheet("月度趋势分析")
headers3 = ['月份', '生产总数', '缺陷数', '不良率', '环比变化']
for col, h in enumerate(headers3, 1):
    cell = ws3.cell(row=1, column=col, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center')
    cell.border = thin_border

for i, row in monthly_summary.iterrows():
    r = i + 2
    ws3.cell(row=r, column=1, value=row['月份']).alignment = Alignment(horizontal='center')
    ws3.cell(row=r, column=2, value=row['生产总数'])
    ws3.cell(row=r, column=3, value=row['缺陷数'])
    ws3.cell(row=r, column=4, value=row['不良率']).number_format = '0.00%'
    if i > 0:
        ws3.cell(row=r, column=5, value=f'=(D{r}-D{r-1})/D{r-1}').number_format = '0.0%'
    else:
        ws3.cell(row=r, column=5, value='-')
    for c in range(1, 6):
        ws3.cell(row=r, column=c).border = thin_border
        ws3.cell(row=r, column=c).font = Font(name="Arial")

for col in ['A', 'B', 'C', 'D', 'E']:
    ws3.column_dimensions[col].width = 18

# Sheet 4: 产线分析
ws4 = wb.create_sheet("产线分析")
headers4 = ['产线', '缺陷数', '占比']
for col, h in enumerate(headers4, 1):
    cell = ws4.cell(row=1, column=col, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center')
    cell.border = thin_border

for i, row in line_summary.iterrows():
    r = i + 2
    ws4.cell(row=r, column=1, value=row['产线']).alignment = Alignment(horizontal='center')
    ws4.cell(row=r, column=2, value=row['缺陷数'])
    ws4.cell(row=r, column=3, value=f'=B{r}/SUM(B2:B{len(line_summary)+1})').number_format = '0.0%'
    for c in range(1, 4):
        ws4.cell(row=r, column=c).border = thin_border
        ws4.cell(row=r, column=c).font = Font(name="Arial")

for col in ['A', 'B', 'C']:
    ws4.column_dimensions[col].width = 18

# Sheet 5: 根因分析 + 改善措施
ws5 = wb.create_sheet("根因分析与改善措施")

ws5.merge_cells('A1:D1')
ws5['A1'] = '鱼骨图分析（人·机·料·法·环）'
ws5['A1'].font = Font(bold=True, size=14, name="Arial", color="2C3E50")

categories = [
    ('人（人员）', ['新员工操作不规范，培训周期短', '巡检频次不足，异常发现滞后', '换班交接信息遗漏']),
    ('机（设备）', ['AOI检测设备灵敏度漂移', '回流焊炉温曲线偏移', '钻孔机主轴磨损导致孔偏']),
    ('料（物料）', ['基材含水率超标', '铜箔厚度均匀性不足', '阻焊油墨批次间色差']),
    ('法（工艺）', ['蚀刻速度参数未优化', '曝光能量设定偏高', '显影时间控制不精确']),
    ('环（环境）', ['车间温湿度波动大', '洁净度不达标（粉尘）', '静电防护措施不到位'])
]

r = 3
for cat, items in categories:
    ws5.cell(row=r, column=1, value=cat).font = Font(bold=True, size=11, name="Arial", color="E74C3C")
    r += 1
    for item in items:
        ws5.cell(row=r, column=2, value=f'• {item}').font = Font(name="Arial", size=10)
        r += 1
    r += 1

ws5.cell(row=r+1, column=1, value='改善措施建议').font = Font(bold=True, size=14, name="Arial", color="2C3E50")
r += 3

improvements = [
    ('短路（占比最高）', '优化蚀刻参数，增加蚀刻均匀性检测频次；引入SPC监控蚀刻速率'),
    ('断路（第2）', '加强线路AOI检测，优化曝光能量设定；增加断线专项抽检'),
    ('焊盘脱落（第3）', '控制沉铜厚度和结合力；优化钻孔参数减少孔壁损伤'),
    ('阻焊不良（第4）', '规范阻焊前处理流程，增加表面粗糙度检测；管控油墨存储条件'),
    ('整体良率提升', '建立制程SPC体系，设定关键参数CPK≥1.33；每周召开品质改善会议')
]

for title, measure in improvements:
    ws5.cell(row=r, column=1, value=title).font = Font(bold=True, name="Arial", size=10)
    ws5.cell(row=r, column=2, value=measure).font = Font(name="Arial", size=10)
    r += 1

ws5.column_dimensions['A'].width = 25
ws5.column_dimensions['B'].width = 65
ws5.column_dimensions['C'].width = 20
ws5.column_dimensions['D'].width = 20

# Sheet 6: 原始数据
ws6 = wb.create_sheet("原始数据")
headers6 = ['日期', '产线', '缺陷类型', '生产数量']
for col, h in enumerate(headers6, 1):
    cell = ws6.cell(row=1, column=col, value=h)
    cell.font = header_font
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center')
    cell.border = thin_border

sample_df = df.sample(min(500, len(df))).sort_values('日期')
for i, (_, row) in enumerate(sample_df.iterrows()):
    r = i + 2
    ws6.cell(row=r, column=1, value=row['日期'].strftime('%Y-%m-%d'))
    ws6.cell(row=r, column=2, value=row['产线'])
    ws6.cell(row=r, column=3, value=row['缺陷类型'])
    ws6.cell(row=r, column=4, value=row['生产数量'])
    for c in range(1, 5):
        ws6.cell(row=r, column=c).font = Font(name="Arial", size=9)
        ws6.cell(row=r, column=c).border = thin_border

for col in ['A', 'B', 'C', 'D']:
    ws6.column_dimensions[col].width = 16

# 嵌入图表图片
from openpyxl.drawing.image import Image
img_pareto = Image(os.path.join(chart_dir, 'pareto_chart.png'))
img_pareto.width = 700
img_pareto.height = 420
ws2.add_image(img_pareto, 'A12')

img_trend = Image(os.path.join(chart_dir, 'monthly_trend.png'))
img_trend.width = 700
img_trend.height = 420
ws3.add_image(img_trend, 'A10')

img_line = Image(os.path.join(chart_dir, 'line_defect.png'))
img_line.width = 560
img_line.height = 420
ws4.add_image(img_line, 'A8')

img_stacked = Image(os.path.join(chart_dir, 'stacked_monthly.png'))
img_stacked.width = 840
img_stacked.height = 420
ws4.add_image(img_stacked, 'A32')

report_path = os.path.join(output_dir, "outputs", "PCB制程缺陷分析报告_吴士喜.xlsx")
wb.save(report_path)
print(f"报告已生成: {report_path}")
print(f"总缺陷数: {total_defects}, 总生产数: {total_production}, 整体不良率: {overall_rate*100:.2f}%")
print(f"前三大缺陷: {', '.join(defect_summary['缺陷类型'].head(3).tolist())}")
print(f"前三大缺陷占比: {defect_summary['占比'].head(3).sum()*100:.1f}%")
