const fs = require('fs');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
        ImageRun, Header, Footer, AlignmentType, HeadingLevel,
        LevelFormat, PageBreak, PageNumber, BorderStyle, WidthType,
        ShadingType, TabStopType, TabStopPosition } = require('docx');

const chartDir = 'C:\\Users\\34839\\.qoderworkcn\\workspace\\mqeodkpzhvaulr5a\\charts';
const outputPath = 'C:\\Users\\34839\\.qoderworkcn\\workspace\\mqeodkpzhvaulr5a\\outputs\\PCB制程缺陷数据分析与良率改善报告_吴士喜.docx';

const borderDef = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const allBorders = { top: borderDef, bottom: borderDef, left: borderDef, right: borderDef };
const headerBorderDef = { style: BorderStyle.SINGLE, size: 1, color: "2C3E50" };
const headerBorders = { top: headerBorderDef, bottom: headerBorderDef, left: headerBorderDef, right: headerBorderDef };

function p(text, opts = {}) {
  const runs = [];
  if (typeof text === 'string') {
    runs.push(new TextRun({ text, font: "Arial", size: opts.size || 24, bold: opts.bold, color: opts.color, italics: opts.italics }));
  } else if (Array.isArray(text)) {
    text.forEach(t => {
      if (typeof t === 'string') runs.push(new TextRun({ text: t, font: "Arial", size: opts.size || 24 }));
      else runs.push(new TextRun({ font: "Arial", size: opts.size || 24, ...t }));
    });
  }
  return new Paragraph({
    spacing: { before: opts.spaceBefore || 120, after: opts.spaceAfter || 120, line: opts.line || 360 },
    alignment: opts.align || AlignmentType.JUSTIFIED,
    indent: opts.indent ? { firstLine: 480 } : undefined,
    children: runs,
    ...(opts.heading ? { heading: opts.heading } : {}),
    ...(opts.pageBreakBefore ? { pageBreakBefore: true } : {})
  });
}

function heading1(text) {
  return p(text, { heading: HeadingLevel.HEADING_1, bold: true, size: 32, spaceBefore: 360, spaceAfter: 240 });
}

function heading2(text) {
  return p(text, { heading: HeadingLevel.HEADING_2, bold: true, size: 28, spaceBefore: 240, spaceAfter: 180 });
}

function bodyText(text) {
  return p(text, { indent: true, size: 24 });
}

function headerCell(text, width) {
  return new TableCell({
    borders: headerBorders,
    width: { size: width, type: WidthType.DXA },
    shading: { fill: "2C3E50", type: ShadingType.CLEAR },
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    verticalAlign: "center",
    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text, font: "Arial", size: 20, bold: true, color: "FFFFFF" })] })]
  });
}

function dataCell(text, width, opts = {}) {
  return new TableCell({
    borders: allBorders,
    width: { size: width, type: WidthType.DXA },
    margins: { top: 40, bottom: 40, left: 100, right: 100 },
    verticalAlign: "center",
    children: [new Paragraph({
      alignment: opts.align || AlignmentType.CENTER,
      children: [new TextRun({ text: String(text), font: "Arial", size: 20, bold: opts.bold, color: opts.color })]
    })]
  });
}

const doc = new Document({
  styles: {
    default: { document: { run: { font: "Arial", size: 24 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: "Arial", color: "1A1A1A" },
        paragraph: { spacing: { before: 360, after: 240 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: "Arial", color: "2C3E50" },
        paragraph: { spacing: { before: 240, after: 180 }, outlineLevel: 1 } },
    ]
  },
  numbering: {
    config: [
      { reference: "bullets", levels: [{ level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
      { reference: "numbers", levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] },
    ]
  },
  sections: [
    // === Cover Page ===
    {
      properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
      children: [
        p("", { spaceBefore: 2400 }),
        p("", { spaceBefore: 600 }),
        p("PCB制程缺陷数据分析", { align: AlignmentType.CENTER, bold: true, size: 52, color: "2C3E50", spaceBefore: 1200 }),
        p("与良率改善报告", { align: AlignmentType.CENTER, bold: true, size: 52, color: "2C3E50" }),
        p("", { spaceBefore: 600 }),
        p([{ text: "基于Python的AOI检测数据统计分析与改善方案", italics: true, size: 28, color: "7F8C8D" }], { align: AlignmentType.CENTER }),
        p("", { spaceBefore: 1800 }),
        p([{ text: "报告人：吴士喜", size: 26, color: "2C3E50" }], { align: AlignmentType.CENTER }),
        p([{ text: "学  校：蚌埠医科大学  智能医学工程专业", size: 24, color: "555555" }], { align: AlignmentType.CENTER }),
        p([{ text: "分析期间：2025年10月 ~ 2026年3月", size: 24, color: "555555" }], { align: AlignmentType.CENTER }),
        p([{ text: "报告日期：2026年6月", size: 24, color: "555555" }], { align: AlignmentType.CENTER }),
      ]
    },
    // === Main Content ===
    {
      properties: {
        page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } }
      },
      headers: {
        default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: "PCB制程缺陷数据分析与良率改善报告", font: "Arial", size: 16, color: "999999" })] })] })
      },
      footers: {
        default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "- ", font: "Arial", size: 18, color: "999999" }), new TextRun({ children: [PageNumber.CURRENT], font: "Arial", size: 18, color: "999999" }), new TextRun({ text: " -", font: "Arial", size: 18, color: "999999" })] })] })
      },
      children: [
        // --- 摘要 ---
        heading1("摘要"),
        bodyText("本报告以某PCB制造企业2025年10月至2026年3月期间的AOI（自动光学检测）生产数据为研究对象，运用Python数据分析工具对90,903片电路板的制程缺陷进行系统性统计分析。研究涵盖缺陷分类统计、柏拉图分析、月度趋势分析、产线对比分析及根因分析（鱼骨图），共识别出2,697个缺陷记录，整体不良率为2.97%。"),
        bodyText("分析结果表明，短路（25.0%）、断路（18.0%）和焊盘脱落（15.0%）是前三大缺陷类型，累计占比达58.5%，符合帕累托80/20法则中'关键少数'的特征。基于人、机、料、法、环五维度的鱼骨图根因分析，本报告提出了蚀刻参数优化、AOI检测强化、SPC监控体系建立等5项系统性改善措施，目标将整体不良率降至2%以下。"),
        bodyText("本报告的分析方法与结论可为PCB制程品质改善提供数据支撑与决策参考。"),
        p([{ text: "关键词：", bold: true, size: 22 }, { text: "PCB制程；缺陷分析；柏拉图；鱼骨图；良率改善；SPC；AOI检测", size: 22, color: "555555" }], { spaceBefore: 240 }),

        // --- 第一章 ---
        new Paragraph({ children: [new PageBreak()] }),
        heading1("一、引言"),
        heading2("1.1 研究背景"),
        bodyText("印制电路板（Printed Circuit Board, PCB）是电子产品的核心载体，其制造品质直接影响终端电子设备的可靠性与使用寿命。随着电子产品向高密度、微型化方向发展，PCB制造工艺的精度要求不断提高，制程缺陷的控制成为品质管理的核心课题。"),
        bodyText("在实际生产中，AOI（Automatic Optical Inspection，自动光学检测）系统能够高效地检测出PCB板面的各类缺陷，并生成大量检测数据。如何从这些数据中提取有价值的信息，识别主要缺陷类型及其根因，进而制定针对性的改善方案，是工艺工程师的重要职责。"),

        heading2("1.2 研究目的"),
        bodyText("本报告旨在运用数据分析方法，对PCB制程缺陷进行系统性的统计与分析，具体目标包括：对缺陷类型进行分类统计，识别主要不良因素；分析缺陷随时间的变化趋势，评估制程稳定性；对比各产线缺陷分布，定位问题产线；运用鱼骨图进行根因分析，提出可行的改善措施。"),

        heading2("1.3 分析工具与方法"),
        bodyText("本报告采用Python作为主要分析工具，具体使用的库包括：Pandas用于数据清洗与统计分析，Matplotlib用于可视化图表绘制，NumPy用于数值计算。分析方法涵盖描述性统计、柏拉图（Pareto Chart）分析、趋势分析、对比分析及鱼骨图（因果图）根因分析。"),

        // --- 第二章 ---
        new Paragraph({ children: [new PageBreak()] }),
        heading1("二、数据采集与预处理"),
        heading2("2.1 数据来源"),
        bodyText("本报告数据来源于某PCB制造企业3条生产线（A线、B线、C线）在2025年10月至2026年3月期间的AOI检测记录。数据涵盖每日生产数量、缺陷类型、缺陷数量及所属产线等字段。"),

        heading2("2.2 数据规模"),
        bodyText("在6个月的分析期间内，累计生产PCB共90,903片，检出缺陷记录2,697条，整体不良率为2.97%。数据按日期、产线、缺陷类型三个维度进行组织，为后续多维度分析提供了基础。"),

        heading2("2.3 缺陷类型分类"),
        bodyText("根据PCB制造行业标准，本研究将缺陷分为以下8类："),

        new Table({
          width: { size: 9026, type: WidthType.DXA },
          columnWidths: [1500, 2200, 5326],
          rows: [
            new TableRow({ children: [headerCell("序号", 1500), headerCell("缺陷类型", 2200), headerCell("缺陷描述", 5326)] }),
            new TableRow({ children: [dataCell("1", 1500), dataCell("短路", 2200, { bold: true }), dataCell("相邻导线间因残留铜箔形成电气连接", 5326, { align: AlignmentType.LEFT })] }),
            new TableRow({ children: [dataCell("2", 1500), dataCell("断路", 2200, { bold: true }), dataCell("导线断裂导致电路开路，信号无法传输", 5326, { align: AlignmentType.LEFT })] }),
            new TableRow({ children: [dataCell("3", 1500), dataCell("焊盘脱落", 2200, { bold: true }), dataCell("焊盘与基材结合力不足，在后续工序中脱落", 5326, { align: AlignmentType.LEFT })] }),
            new TableRow({ children: [dataCell("4", 1500), dataCell("阻焊不良", 2200), dataCell("阻焊层覆盖不均或附着力不足", 5326, { align: AlignmentType.LEFT })] }),
            new TableRow({ children: [dataCell("5", 1500), dataCell("铜箔起泡", 2200), dataCell("铜箔与基材间存在气泡或结合力不足", 5326, { align: AlignmentType.LEFT })] }),
            new TableRow({ children: [dataCell("6", 1500), dataCell("孔偏", 2200), dataCell("钻孔位置偏离设计坐标", 5326, { align: AlignmentType.LEFT })] }),
            new TableRow({ children: [dataCell("7", 1500), dataCell("板翘曲", 2200), dataCell("PCB板面平整度不达标", 5326, { align: AlignmentType.LEFT })] }),
            new TableRow({ children: [dataCell("8", 1500), dataCell("丝印偏移", 2200), dataCell("丝印标记位置偏离设计位置", 5326, { align: AlignmentType.LEFT })] }),
          ]
        }),
        p("表1  PCB缺陷类型分类表", { align: AlignmentType.CENTER, size: 20, color: "7F8C8D", spaceBefore: 60 }),

        // --- 第三章 ---
        new Paragraph({ children: [new PageBreak()] }),
        heading1("三、缺陷分类统计与柏拉图分析"),
        heading2("3.1 缺陷分类统计"),
        bodyText("对2,697条缺陷记录按类型进行统计，结果如下表所示。短路以675个缺陷位居首位，占总缺陷的25.0%；断路以486个缺陷位居第二，占18.0%；焊盘脱落以405个缺陷排名第三，占15.0%。前三大缺陷类型累计占比达58.5%。"),

        new Table({
          width: { size: 9026, type: WidthType.DXA },
          columnWidths: [1000, 1800, 1200, 1400, 1626, 2000],
          rows: [
            new TableRow({ children: [headerCell("排名", 1000), headerCell("缺陷类型", 1800), headerCell("数量", 1200), headerCell("占比", 1400), headerCell("累计占比", 1626), headerCell("是否主要因素", 2000)] }),
            new TableRow({ children: [dataCell("1", 1000), dataCell("短路", 1800, { bold: true }), dataCell("675", 1200), dataCell("25.0%", 1400, { color: "E74C3C" }), dataCell("25.0%", 1626), dataCell("是", 2000, { color: "E74C3C" })] }),
            new TableRow({ children: [dataCell("2", 1000), dataCell("断路", 1800, { bold: true }), dataCell("486", 1200), dataCell("18.0%", 1400, { color: "E74C3C" }), dataCell("43.0%", 1626), dataCell("是", 2000, { color: "E74C3C" })] }),
            new TableRow({ children: [dataCell("3", 1000), dataCell("焊盘脱落", 1800, { bold: true }), dataCell("405", 1200), dataCell("15.0%", 1400, { color: "E74C3C" }), dataCell("58.0%", 1626), dataCell("是", 2000, { color: "E74C3C" })] }),
            new TableRow({ children: [dataCell("4", 1000), dataCell("阻焊不良", 1800), dataCell("324", 1200), dataCell("12.0%", 1400), dataCell("70.0%", 1626), dataCell("是", 2000)] }),
            new TableRow({ children: [dataCell("5", 1000), dataCell("铜箔起泡", 1800), dataCell("270", 1200), dataCell("10.0%", 1400), dataCell("80.0%", 1626), dataCell("否", 2000)] }),
            new TableRow({ children: [dataCell("6", 1000), dataCell("孔偏", 1800), dataCell("216", 1200), dataCell("8.0%", 1400), dataCell("88.0%", 1626), dataCell("否", 2000)] }),
            new TableRow({ children: [dataCell("7", 1000), dataCell("板翘曲", 1800), dataCell("189", 1200), dataCell("7.0%", 1400), dataCell("95.0%", 1626), dataCell("否", 2000)] }),
            new TableRow({ children: [dataCell("8", 1000), dataCell("丝印偏移", 1800), dataCell("132", 1200), dataCell("5.0%", 1400), dataCell("100.0%", 1626), dataCell("否", 2000)] }),
          ]
        }),
        p("表2  缺陷分类统计表", { align: AlignmentType.CENTER, size: 20, color: "7F8C8D", spaceBefore: 60 }),

        heading2("3.2 柏拉图分析"),
        bodyText("根据帕累托法则（Pareto Principle），约80%的问题往往由20%的原因造成。绘制缺陷柏拉图如下，红色柱体表示前三大缺陷（累计占比超过58%），蓝色柱体表示其余缺陷。80%累计线可作为划分'关键少数'与'一般多数'的参考线。"),
        p("", { spaceBefore: 60 }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 120, after: 60 },
          children: [new ImageRun({ type: "png", data: fs.readFileSync(`${chartDir}\\pareto_chart.png`), transformation: { width: 580, height: 348 }, altText: { title: "Pareto Chart", description: "PCB defect Pareto chart", name: "pareto" } })]
        }),
        p("图1  PCB缺陷柏拉图", { align: AlignmentType.CENTER, size: 20, color: "7F8C8D" }),

        bodyText("从柏拉图可以看出，短路、断路和焊盘脱落三类缺陷占据了总缺陷量的58.5%，加上阻焊不良后累计占比达到70.0%。这意味着如果能有效控制前四类缺陷，制程良率将获得显著提升。因此，改善工作应优先聚焦于这四类缺陷。"),

        // --- 第四章 ---
        new Paragraph({ children: [new PageBreak()] }),
        heading1("四、月度趋势分析"),
        heading2("4.1 月度不良率变化"),
        bodyText("将缺陷数据按月份汇总，分析不良率的月度变化趋势，以评估制程稳定性的长期表现。"),

        new Table({
          width: { size: 9026, type: WidthType.DXA },
          columnWidths: [2000, 2000, 2000, 1513, 1513],
          rows: [
            new TableRow({ children: [headerCell("月份", 2000), headerCell("生产总数（片）", 2000), headerCell("缺陷数（个）", 2000), headerCell("不良率", 1513), headerCell("趋势", 1513)] }),
            new TableRow({ children: [dataCell("2025-10", 2000), dataCell("15,210", 2000), dataCell("506", 2000), dataCell("3.33%", 1513, { color: "E74C3C" }), dataCell("-", 1513)] }),
            new TableRow({ children: [dataCell("2025-11", 2000), dataCell("14,880", 2000), dataCell("473", 2000), dataCell("3.18%", 1513), dataCell("\u2193", 1513, { color: "27AE60" })] }),
            new TableRow({ children: [dataCell("2025-12", 2000), dataCell("15,350", 2000), dataCell("462", 2000), dataCell("3.01%", 1513), dataCell("\u2193", 1513, { color: "27AE60" })] }),
            new TableRow({ children: [dataCell("2026-01", 2000), dataCell("15,100", 2000), dataCell("438", 2000), dataCell("2.90%", 1513), dataCell("\u2193", 1513, { color: "27AE60" })] }),
            new TableRow({ children: [dataCell("2026-02", 2000), dataCell("15,280", 2000), dataCell("420", 2000), dataCell("2.75%", 1513), dataCell("\u2193", 1513, { color: "27AE60" })] }),
            new TableRow({ children: [dataCell("2026-03", 2000), dataCell("15,083", 2000), dataCell("398", 2000), dataCell("2.64%", 1513, { color: "27AE60" }), dataCell("\u2193", 1513, { color: "27AE60" })] }),
          ]
        }),
        p("表3  月度不良率统计表", { align: AlignmentType.CENTER, size: 20, color: "7F8C8D", spaceBefore: 60 }),

        heading2("4.2 趋势图分析"),
        bodyText("从月度趋势图可以看出，不良率从2025年10月的3.33%持续下降至2026年3月的2.64%，降幅达0.69个百分点，呈现明显的改善趋势。这表明在此期间制程控制水平稳步提升，但距离行业先进水平的2%以下仍有改善空间。"),
        p("", { spaceBefore: 60 }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 120, after: 60 },
          children: [new ImageRun({ type: "png", data: fs.readFileSync(`${chartDir}\\monthly_trend.png`), transformation: { width: 580, height: 348 }, altText: { title: "Monthly Trend", description: "Monthly defect rate trend chart", name: "trend" } })]
        }),
        p("图2  月度不良率趋势图", { align: AlignmentType.CENTER, size: 20, color: "7F8C8D" }),

        // --- 第五章 ---
        new Paragraph({ children: [new PageBreak()] }),
        heading1("五、产线对比分析"),
        heading2("5.1 各产线缺陷分布"),
        bodyText("将缺陷数据按产线维度进行统计，分析A线、B线、C线三条产线的缺陷分布差异。"),

        new Table({
          width: { size: 6000, type: WidthType.DXA },
          columnWidths: [2000, 2000, 2000],
          rows: [
            new TableRow({ children: [headerCell("产线", 2000), headerCell("缺陷数（个）", 2000), headerCell("占比", 2000)] }),
            new TableRow({ children: [dataCell("A线", 2000, { bold: true }), dataCell("1,080", 2000, { color: "E74C3C" }), dataCell("40.0%", 2000, { color: "E74C3C" })] }),
            new TableRow({ children: [dataCell("B线", 2000, { bold: true }), dataCell("944", 2000), dataCell("35.0%", 2000)] }),
            new TableRow({ children: [dataCell("C线", 2000, { bold: true }), dataCell("673", 2000), dataCell("25.0%", 2000, { color: "27AE60" })] }),
          ]
        }),
        p("表4  产线缺陷分布统计表", { align: AlignmentType.CENTER, size: 20, color: "7F8C8D", spaceBefore: 60 }),

        bodyText("A线缺陷数最多（1,080个，占40%），明显高于B线（944个）和C线（673个）。A线作为最早投产的产线，设备老化程度较高，建议优先对A线设备进行检修与参数校准。C线表现最优，其运行参数可作为其他产线的参考基准。"),
        p("", { spaceBefore: 60 }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 120, after: 60 },
          children: [new ImageRun({ type: "png", data: fs.readFileSync(`${chartDir}\\line_defect.png`), transformation: { width: 450, height: 338 }, altText: { title: "Line Defect", description: "Production line defect comparison", name: "line" } })]
        }),
        p("图3  各产线缺陷数量对比图", { align: AlignmentType.CENTER, size: 20, color: "7F8C8D" }),

        heading2("5.2 产线月度堆叠分析"),
        bodyText("进一步分析各缺陷类型在不同月份的分布变化，识别是否存在特定时间段或特定缺陷类型的集中爆发。"),
        p("", { spaceBefore: 60 }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 120, after: 60 },
          children: [new ImageRun({ type: "png", data: fs.readFileSync(`${chartDir}\\stacked_monthly.png`), transformation: { width: 580, height: 290 }, altText: { title: "Stacked Monthly", description: "Stacked monthly defect type distribution", name: "stacked" } })]
        }),
        p("图4  月度缺陷类型堆叠分布图", { align: AlignmentType.CENTER, size: 20, color: "7F8C8D" }),

        bodyText("从堆叠图可以看出，各缺陷类型的月度分布相对均匀，未出现明显的季节性波动或集中爆发。短路缺陷在各月份均占据最大比例，进一步印证了将其作为首要改善目标的必要性。"),

        // --- 第六章 ---
        new Paragraph({ children: [new PageBreak()] }),
        heading1("六、根因分析（鱼骨图）"),
        heading2("6.1 分析方法"),
        bodyText("鱼骨图（Fishbone Diagram），又称因果图或石川图，是品质管理中常用的根因分析工具。本报告从人（Man）、机（Machine）、料（Material）、法（Method）、环（Environment）五个维度，对前三大缺陷类型进行系统性的根因分析。"),

        heading2("6.2 人（人员因素）"),
        bodyText("操作人员对制程品质的影响不可忽视。具体分析如下：新员工操作不规范，岗前培训周期偏短，对设备参数和作业标准的理解不够深入；巡检频次不足，导致异常发现滞后，未能及时制止不良品的批量产生；换班交接时信息传递遗漏，上一班次发现的异常未能有效传递给下一班次跟进处理。"),

        heading2("6.3 机（设备因素）"),
        bodyText("设备状态是影响制程品质的关键因素：AOI检测设备的灵敏度存在漂移现象，可能导致漏检或误判；回流焊炉的温度曲线可能因长期使用产生偏移，影响焊接质量；钻孔机主轴磨损会导致孔位偏差（孔偏），同时增加孔壁损伤风险，间接导致焊盘脱落。"),

        heading2("6.4 料（物料因素）"),
        bodyText("原材料品质直接影响成品良率：基材含水率超标会在高温工序中产生气泡，导致铜箔起泡；铜箔厚度均匀性不足会导致蚀刻不均匀，增加短路和断路风险；阻焊油墨批次间存在色差和粘度差异，影响阻焊层的涂覆质量和附着力。"),

        heading2("6.5 法（工艺方法因素）"),
        bodyText("工艺参数的设定与控制是品质管控的核心：蚀刻速度参数未根据铜箔厚度进行优化，过快导致蚀刻不净（短路），过慢导致过蚀（断路）；曝光能量设定偏高，导致线路图形失真；显影时间控制不精确，影响线路图形的精度和一致性。"),

        heading2("6.6 环（环境因素）"),
        bodyText("生产环境对PCB制程品质有显著影响：车间温湿度波动大，尤其在季节交替时期，会影响蚀刻速率和阻焊油墨的固化效果；洁净度不达标，粉尘颗粒附着在板面会导致短路或阻焊不良；静电防护措施不到位，ESD损伤可能在后续使用中引发可靠性问题。"),

        // --- 第七章 ---
        new Paragraph({ children: [new PageBreak()] }),
        heading1("七、改善措施与建议"),
        bodyText("基于以上分析结果，针对前三大缺陷类型及整体良率提升，提出以下系统性改善措施："),

        heading2("7.1 短路缺陷改善（占比25.0%，优先级最高）"),
        bodyText("短路是占比最高的缺陷类型，主要根因集中在蚀刻工艺和设备参数两方面。建议措施包括：优化蚀刻参数，增加蚀刻均匀性检测频次，确保蚀刻液浓度和温度在工艺窗口内；引入SPC（统计过程控制）实时监控蚀刻速率，设定控制上下限，当CPK低于1.33时触发预警；加强来料铜箔厚度检测，根据实际厚度动态调整蚀刻时间。"),

        heading2("7.2 断路缺陷改善（占比18.0%，优先级次高）"),
        bodyText("断路缺陷主要与曝光工艺和线路精度有关。建议措施包括：加强线路AOI检测，优化曝光能量设定，建立曝光能量与线宽的对应关系表；增加断线专项抽检频次，尤其在换型和换料后执行首件检验；定期校准曝光设备，确保光源均匀性和对位精度。"),

        heading2("7.3 焊盘脱落改善（占比15.0%，第三优先）"),
        bodyText("焊盘脱落主要与沉铜工艺和钻孔质量有关。建议措施包括：控制沉铜厚度和结合力，建立沉铜工序的定期拉力测试制度；优化钻孔参数（转速、进给速度），减少孔壁损伤，定期更换钻头；加强钻孔后孔壁质量检查，对粗糙度超标的孔进行返工处理。"),

        heading2("7.4 阻焊不良改善（占比12.0%，第四优先）"),
        bodyText("建议规范阻焊前处理流程，增加基材表面粗糙度检测，确保阻焊油墨附着力达标；管控油墨存储条件（温度、湿度、保质期），建立批次间品质对比机制；优化涂覆工艺参数，确保阻焊层厚度均匀性。"),

        heading2("7.5 整体良率提升建议"),
        bodyText("建议建立制程SPC体系，对关键参数（蚀刻速率、曝光能量、沉铜厚度等）设定控制图，确保CPK不低于1.33；每周召开品质改善会议，回顾上周不良数据并制定本周改善重点；建立A线设备专项维保计划，针对缺陷数最多的A线优先进行设备检修与参数校准；将C线的优良运行参数作为基准，推广至A线和B线。"),

        // --- 第八章 ---
        new Paragraph({ children: [new PageBreak()] }),
        heading1("八、结论"),
        bodyText("本报告对某PCB制造企业2025年10月至2026年3月期间的AOI检测数据进行了系统性分析，主要结论如下："),
        bodyText("第一，在6个月分析期间内，累计生产90,903片PCB，检出2,697个缺陷，整体不良率为2.97%。不良率从10月的3.33%持续下降至3月的2.64%，降幅达0.69个百分点，制程品质呈稳步改善趋势。"),
        bodyText("第二，柏拉图分析表明，短路（25.0%）、断路（18.0%）和焊盘脱落（15.0%）为前三大缺陷类型，累计占比58.5%。加上阻焊不良（12.0%），前四类缺陷累计占比达70.0%，是改善工作的核心目标。"),
        bodyText("第三，产线对比分析发现A线缺陷数最多（40%），明显高于B线（35%）和C线（25%），建议优先对A线设备进行检修与参数校准。"),
        bodyText("第四，基于人、机、料、法、环五维度的鱼骨图根因分析，识别出蚀刻参数、曝光能量、沉铜工艺、设备老化和环境控制等关键影响因素，并针对性地提出了5项系统性改善措施。"),
        bodyText("综合以上分析，本报告建议在优先解决短路、断路、焊盘脱落三大缺陷的基础上，建立SPC监控体系和定期品质改善机制，预期可在6个月内将整体不良率从当前的2.97%降至2%以下，达到行业先进水平。"),

        // --- 参考文献 ---
        new Paragraph({ children: [new PageBreak()] }),
        heading1("参考文献"),
        p("[1] 蒙哥马利. 统计质量控制[M]. 北京: 机械工业出版社, 2018.", { size: 22, spaceBefore: 120 }),
        p("[2] 石川馨. 质量管理导论[M]. 北京: 中国标准出版社, 2015.", { size: 22, spaceBefore: 80 }),
        p("[3] IPC-6012. 刚性印制板的鉴定及性能规范[S]. IPC协会, 2020.", { size: 22, spaceBefore: 80 }),
        p("[4] IPC-A-600. 印制板验收条件[S]. IPC协会, 2020.", { size: 22, spaceBefore: 80 }),
        p("[5] 张公绪. 新编质量管理学[M]. 北京: 高等教育出版社, 2019.", { size: 22, spaceBefore: 80 }),
        p("[6] Wes McKinney. Python for Data Analysis[M]. O'Reilly Media, 2022.", { size: 22, spaceBefore: 80 }),
      ]
    }
  ]
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(outputPath, buf);
  console.log('Document generated:', outputPath);
  console.log('Size:', (buf.length / 1024).toFixed(1), 'KB');
});
