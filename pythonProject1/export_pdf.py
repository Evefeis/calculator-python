import os
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, KeepTogether, HRFlowable
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

# 注册 Windows 系统自带的中文字体（微软雅黑 / 黑体）
font_candidates = [
    r"C:\Windows\Fonts\msyh.ttc",  # 微软雅黑
    r"C:\Windows\Fonts\msyhl.ttc",  # 微软雅黑细体
    r"C:\Windows\Fonts\simsun.ttc",  # 宋体
    r"C:\Windows\Fonts\simhei.ttf"  # 黑体
]

font_name = "Helvetica"
for f_path in font_candidates:
    if os.path.exists(f_path):
        try:
            pdfmetrics.registerFont(TTFont("WinChineseFont", f_path))
            font_name = "WinChineseFont"
            break
        except Exception:
            pass


class NumberedCanvas(canvas.Canvas):
    """用于动态生成 '第 X 页 / 共 Y 页' 及页眉横线的画板类"""

    def __init__(self, *args, **kwargs):
        super(NumberedCanvas, self).__init__(*args, **kwargs)
        self._saved_page_states = []

    def showPage(self):
        self._saved_page_states.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        num_pages = len(self._saved_page_states)
        for state in self._saved_page_states:
            self.__dict__.update(state)
            self.draw_page_decorations(num_pages)
            super(NumberedCanvas, self).showPage()
        super(NumberedCanvas, self).save()

    def draw_page_decorations(self, page_count):
        self.saveState()
        self.setFont(font_name, 8.5)
        self.setFillColor(colors.HexColor("#64748B"))

        # 页眉
        self.drawString(45, A4[1] - 30, "派能科技 · BOM 智能成本核算工作台 (v2.8.1) 用户使用说明书")
        self.setStrokeColor(colors.HexColor("#CBD5E1"))
        self.setLineWidth(0.6)
        self.line(45, A4[1] - 34, A4[0] - 45, A4[1] - 34)

        # 页脚
        page_text = f"第 {self._pageNumber} 页 / 共 {page_count} 页"
        self.drawRightString(A4[0] - 45, 24, page_text)
        self.drawString(45, 24, "内部技术规范 · 仅供研发 / 供应链成本核算业务协同使用")
        self.setStrokeColor(colors.HexColor("#CBD5E1"))
        self.setLineWidth(0.6)
        self.line(45, 34, A4[0] - 45, 34)

        self.restoreState()


output_pdf = "派能科技_BOM智能成本核算工作台_使用说明书(v2.8.1).pdf"
doc = SimpleDocTemplate(
    output_pdf,
    pagesize=A4,
    leftMargin=45,
    rightMargin=45,
    topMargin=46,
    bottomMargin=46
)

# 排版样式
styles = getSampleStyleSheet()

title_style = ParagraphStyle(
    'DocTitle',
    fontName=font_name,
    fontSize=18,
    leading=24,
    textColor=colors.HexColor("#0F172A"),
    spaceAfter=4
)

subtitle_style = ParagraphStyle(
    'DocSubtitle',
    fontName=font_name,
    fontSize=9.5,
    leading=14,
    textColor=colors.HexColor("#64748B"),
    spaceAfter=8
)

h1_style = ParagraphStyle(
    'H1',
    fontName=font_name,
    fontSize=13,
    leading=17,
    textColor=colors.HexColor("#0284C7"),
    spaceBefore=11,
    spaceAfter=5,
    keepWithNext=True
)

h2_style = ParagraphStyle(
    'H2',
    fontName=font_name,
    fontSize=10,
    leading=14,
    textColor=colors.HexColor("#1E293B"),
    spaceBefore=6,
    spaceAfter=3,
    keepWithNext=True
)

body_style = ParagraphStyle(
    'Body',
    fontName=font_name,
    fontSize=9,
    leading=14,
    textColor=colors.HexColor("#334155"),
    spaceAfter=4
)

bullet_style = ParagraphStyle(
    'Bullet',
    fontName=font_name,
    fontSize=9,
    leading=14,
    textColor=colors.HexColor("#334155"),
    leftIndent=14,
    firstLineIndent=-10,
    spaceAfter=3
)

tbl_header_style = ParagraphStyle(
    'TblHeader',
    fontName=font_name,
    fontSize=9,
    leading=12,
    textColor=colors.HexColor("#FFFFFF"),
    alignment=1
)

tbl_cell_style = ParagraphStyle(
    'TblCell',
    fontName=font_name,
    fontSize=8.5,
    leading=12.5,
    textColor=colors.HexColor("#1E293B")
)

callout_style = ParagraphStyle(
    'Callout',
    fontName=font_name,
    fontSize=8.5,
    leading=12.5,
    textColor=colors.HexColor("#0369A1")
)

story = []

# 1. 标题横幅
story.append(Paragraph("<b>派能科技 · BOM 智能成本核算工作台 (v2.8.1)</b>", title_style))
story.append(Paragraph(
    "<b>标准化操作规程与业务逻辑规范 (SOP)</b> &nbsp;|&nbsp; 编制日期：2026年9月 &nbsp;|&nbsp; 软件架构：Release v2.8.1",
    subtitle_style))
story.append(HRFlowable(width="100%", thickness=1.5, color=colors.HexColor("#0284C7"), spaceBefore=0, spaceAfter=8))

# 2. 一、 软件定位与业务概述
story.append(Paragraph("<b>一、 软件定位与业务目标</b>", h1_style))
story.append(Paragraph(
    "<b>派能科技 · BOM 智能成本核算工作台</b> 是针对储能系统研发、采购与核算业务流程专门研发的自动化数据处理系统。旨在解决复杂多层级 BOM 结构中定制件与标准模组混杂、多套历史订单价格匹配繁复以及人工复核漏核错核等痛点，提供一站式、穿透式、零误报的自动化清洗与核算支撑。",
    body_style))

# 3. 二、 核心业务逻辑
story.append(Paragraph("<b>二、 核心业务处理逻辑</b>", h1_style))
story.append(Paragraph(
    "• <b>多区域独立拖拽挂载</b>：采用 Win32 消息级放行与原生窗口句柄双重绑定，待核算卡片与价格库卡片支持文件/文件夹直接拖拽注入，免去繁琐的路径寻找。",
    bullet_style))
story.append(Paragraph(
    "• <b>“4-前缀 / 数字前缀”模组物料保留规则</b>：若子物料编码以<b>数字开头</b>（如标准电池模组/电气总成），系统识别为标准模组，全额保留其下属子件明细及原核定单价；若子物料以<b>非数字/字母开头</b>（非标定制结构件），系统启动穿透式清空子件及价格，杜绝虚高分摊价格干扰。",
    bullet_style))
story.append(Paragraph(
    "• <b>依赖项清空无干扰过滤（Zero-False-Positive）</b>：所有被前置规则识别并清空的物料项，自动从价格缺失监控链中移除，不再显示二次橙色警示，复核视图纯净准确。",
    bullet_style))
story.append(Paragraph(
    "• <b>价格参考库多级穿透矩阵</b>：支持载入多份历史订单/采购库，系统自上而下逐层优先穿透匹配。命中有效价格即刻收敛，并支持动态字段微调与样本数据透视核验。",
    bullet_style))
story.append(Paragraph(
    "• <b>基准汇率实时看板折算</b>：内置美元汇率（USD/CNY）实时折算看板（默认基准 7.20），外币单价在核算流中自动转换为基准本币汇总。",
    bullet_style))

# 4. 三、 界面模块与操作指引
story.append(Paragraph("<b>三、 界面模块与操作指引</b>", h1_style))
story.append(Paragraph("<b>1. 待核算 BOM 任务中心</b>", h2_style))
story.append(Paragraph(
    "点击【浏览文件...】或直接将 Excel 拖入卡片区域。系统解析所有 Sheet 页签，支持按需勾选待处理工作表（默认只核算第 1 个）。支持手动覆盖料号列、单价列、金额列标签。",
    body_style))

story.append(Paragraph("<b>2. 输出保存位置与汇率看板</b>", h2_style))
story.append(Paragraph(
    "默认输出位置为桌面或历史记忆路径，支持点击【更改文件夹...】自定义。核算完成后点击【打开输出目录】可直接在 Windows 文件资源管理器中唤起并定位结果。",
    body_style))

story.append(Paragraph("<b>3. 订单价格参考库矩阵</b>", h2_style))
story.append(Paragraph(
    "点击【+ 添加参考库】或直接拖入多个订单 Excel。选中表格中的参考库行，在下方微调料号列与价格列，并在下方透视视窗实时核对样本数据校验映射精准度。",
    body_style))

# 5. 四、 单元格高亮着色规范 (Table)
story.append(Paragraph("<b>四、 结果标记图例规范 (Color Legend)</b>", h1_style))
story.append(Paragraph("导出表格对所有数据行采用标准化色彩高亮标记，便于采购与复核人员快速排查：", body_style))

table_data = [
    [
        Paragraph("<b>标注底色</b>", tbl_header_style),
        Paragraph("<b>业务状态</b>", tbl_header_style),
        Paragraph("<b>核算处理逻辑与复核动作</b>", tbl_header_style)
    ],
    [
        Paragraph("<font color='#D97706'><b>黄色高亮<br/>(Yellow)</b></font>", tbl_cell_style),
        Paragraph("<b>已取替代料 / 关联标准料</b>", tbl_cell_style),
        Paragraph("主料号在当前库未直接命中，但通过系统关联/替代物料库成功匹配到有效参考价格，核算已采用替代料价格计算。",
                  tbl_cell_style)
    ],
    [
        Paragraph("<font color='#DC2626'><b>橙色高亮<br/>(Orange)</b></font>", tbl_cell_style),
        Paragraph("<b>全库未匹配价格（待核准）</b>", tbl_cell_style),
        Paragraph("穿透所有已勾选的价格库矩阵后，均未能检索到该料号的历史有效价格。此项需由采购工程师人工核对并补录报价。",
                  tbl_cell_style)
    ],
    [
        Paragraph("<b>白色无底色<br/>(White)</b>", tbl_cell_style),
        Paragraph("<b>已补价 / 原价保留（不标绿）</b>", tbl_cell_style),
        Paragraph("命中高优先级历史库、原有合理价格保留，或属于规则认定的标准数字模组保留范围。数据完备，无需介入。",
                  tbl_cell_style)
    ]
]

color_table = Table(table_data, colWidths=[85, 135, 285])
color_table.setStyle(TableStyle([
    ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor("#0284C7")),
    ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
    ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
    ('GRID', (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
    ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.HexColor("#FFFFFF"), colors.HexColor("#F8FAFC")]),
    ('TOPPADDING', (0, 0), (-1, -1), 5),
    ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
    ('LEFTPADDING', (0, 0), (-1, -1), 7),
    ('RIGHTPADDING', (0, 0), (-1, -1), 7),
]))
story.append(color_table)
story.append(Spacer(1, 8))

# 6. 五、 部署与运维事项
story.append(Paragraph("<b>五、 运行部署与维护事项</b>", h1_style))
story.append(Paragraph(
    "• <b>单文件绿色免安装</b>：程序由 PyInstaller 打包为独立绿色文件（<code>成本核算.exe</code>），内置依赖引擎，无需在目标机器安装 Python 环境即可独立分发运行。",
    bullet_style))
story.append(Paragraph(
    "• <b>Excel 文件锁定规避</b>：核算前请确保待核算的源 Excel 与输出目录中同名文件未被 Excel/WPS 占用，以免触发 Windows 独占写入冲突（Permission Denied）。",
    bullet_style))
story.append(Paragraph(
    "• <b>配置本地自动持久化</b>：程序自动在同级目录生成 <code>cleaner_config.json</code>，记忆最近使用的参考库路径、汇率与输出目录，再次启动自动回显。",
    bullet_style))

# 7. 合规注记
callout_data = [[
    Paragraph(
        "<b>【注】合规保密声明：</b>本工作台内置之逻辑与价格映射规范仅供派能科技内部团队使用，使用人员应严格遵守企业数据保密及供应链合规规范。",
        callout_style)
]]
callout_tbl = Table(callout_data, colWidths=[505])
callout_tbl.setStyle(TableStyle([
    ('BACKGROUND', (0, 0), (-1, -1), colors.HexColor("#F0F9FF")),
    ('BOX', (0, 0), (-1, -1), 1, colors.HexColor("#BAE6FD")),
    ('LEFTPADDING', (0, 0), (-1, -1), 10),
    ('RIGHTPADDING', (0, 0), (-1, -1), 10),
    ('TOPPADDING', (0, 0), (-1, -1), 5),
    ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
]))
story.append(Spacer(1, 4))
story.append(callout_tbl)

# 构建 PDF
doc.build(story, canvasmaker=NumberedCanvas)
print("PDF 说明书已成功生成至当前目录！")