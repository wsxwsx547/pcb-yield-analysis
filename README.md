# PCB制程缺陷数据分析与良率改善

## 项目简介

本项目以某PCB制造企业2025年10月至2026年3月期间的AOI（自动光学检测）生产数据为研究对象，运用Python进行系统性的制程缺陷统计分析与良率改善。

## 项目成果

- 分析覆盖 **90,000+** 片PCB电路板
- 识别 **2,700+** 个缺陷记录
- 整体不良率 **2.97%**
- 前三大缺陷：短路（25%）、断路（18%）、焊盘脱落（15%），累计占比 **58.5%**
- 基于鱼骨图根因分析提出5项改善措施，目标不良率降至 **2%以下**

## 分析方法

- **柏拉图分析（Pareto Chart）**：识别"关键少数"缺陷类型
- **月度趋势分析**：评估制程稳定性与改善趋势
- **产线对比分析**：定位问题产线
- **鱼骨图根因分析**：从人、机、料、法、环五个维度分析根因
- **SPC思路**：提出统计过程控制建议

## 技术栈

- **Python**: pandas, matplotlib, numpy, openpyxl
- **Excel**: 含数据透视表、趋势图、柏拉图的完整分析报告
- **Word**: 论文格式的完整分析报告（含嵌入图表）

## 文件说明

```
├── pcb_yield_analysis.py      # Python数据分析脚本（数据生成+统计分析+图表绘制+Excel报告）
├── generate_report.js          # Word论文报告生成脚本（docx-js）
├── charts/                     # 分析图表
│   ├── pareto_chart.png        # 缺陷柏拉图
│   ├── monthly_trend.png       # 月度不良率趋势图
│   ├── line_defect.png         # 产线缺陷对比图
│   └── stacked_monthly.png     # 月度缺陷类型堆叠图
└── outputs/                    # 输出报告
    ├── PCB制程缺陷数据分析与良率改善报告_吴士喜.docx   # Word论文报告
    └── PCB制程缺陷分析报告_吴士喜.xlsx                # Excel数据报告
```

## 运行方式

```bash
# 安装依赖
pip install pandas matplotlib openpyxl numpy

# 运行数据分析
python pcb_yield_analysis.py

# 安装docx-js（生成Word报告）
npm install docx

# 生成Word报告
node generate_report.js
```

## 作者

吴士喜 | 蚌埠医科大学 智能医学工程（偏电子方向）| 2026届
