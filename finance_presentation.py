"""Generate a Chinese introductory finance presentation as a PowerPoint deck.

Usage:
    pip install -r requirements-finance-ppt.txt
    python finance_presentation.py
"""
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

OUT = "金融入门与理性决策.pptx"
NAVY = RGBColor(15, 29, 51)
PANEL = RGBColor(27, 45, 70)
GOLD = RGBColor(239, 184, 75)
TEAL = RGBColor(73, 199, 183)
WHITE = RGBColor(245, 247, 250)
MUTED = RGBColor(177, 190, 207)
RED = RGBColor(239, 112, 111)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
blank = prs.slide_layouts[6]


def textbox(slide, x, y, w, h, text, size=18, color=WHITE, bold=False,
            font="Microsoft YaHei", align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.alignment = align
        p.font.name = font
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.color.rgb = color
    return box


def rect(slide, x, y, w, h, color, radius=False):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE,
        Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def base(title, kicker, number):
    s = prs.slides.add_slide(blank)
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = NAVY
    rect(s, 0.55, 0.55, 0.12, 0.42, GOLD)
    textbox(s, 0.82, 0.48, 10.8, 0.55, title, 26, WHITE, True)
    textbox(s, 0.84, 1.06, 10.8, 0.32, kicker, 11, MUTED)
    rect(s, 0.82, 1.53, 11.7, 0.015, PANEL)
    textbox(s, 11.95, 7.07, 0.65, 0.2, f"{number:02d}", 10, MUTED, align=PP_ALIGN.RIGHT)
    return s


def card(slide, x, y, w, h, heading, body, accent=GOLD, body_size=16):
    rect(slide, x, y, w, h, PANEL, True)
    rect(slide, x, y, 0.07, h, accent)
    textbox(slide, x + 0.22, y + 0.16, w - 0.42, 0.42, heading, 18, accent, True)
    textbox(slide, x + 0.22, y + 0.67, w - 0.42, h - 0.82, body, body_size, WHITE)

# 1. Cover
s = prs.slides.add_slide(blank)
s.background.fill.solid(); s.background.fill.fore_color.rgb = NAVY
rect(s, 0.85, 1.0, 0.13, 1.05, GOLD)
textbox(s, 1.25, 1.0, 10.8, 0.4, "FINANCE · 入门指南", 15, TEAL, True)
textbox(s, 1.22, 1.65, 10.8, 1.55, "看懂金融\n做出理性决策", 38, WHITE, True)
textbox(s, 1.28, 3.55, 9.6, 0.75, "从资金如何流动，到个人如何管理风险与财富", 20, MUTED)
rect(s, 1.28, 4.65, 2.45, 0.055, GOLD)
textbox(s, 1.28, 5.0, 8.5, 0.45, "金融基础 · 市场机制 · 个人理财", 16, WHITE)
textbox(s, 1.28, 6.75, 8.8, 0.3, "通识分享｜适合入门学习，不构成投资建议", 11, MUTED)
# decorative growth bars
for i, h in enumerate([0.6, 1.0, 1.35, 1.85, 2.45]):
    rect(s, 9.0 + i * 0.55, 5.4 - h, 0.25, h, TEAL if i < 4 else GOLD, True)

# 2. What finance does
s = base("金融是什么：让资金跨越时间与空间", "核心问题：谁有资金、谁需要资金，如何安全有效地连接？", 2)
card(s, 0.9, 1.9, 3.65, 2.0, "资金配置", "把储蓄转化为投资\n支持企业经营、创新与基础设施", GOLD)
card(s, 4.85, 1.9, 3.65, 2.0, "风险管理", "通过保险、分散与合约\n帮助家庭和企业应对不确定性", TEAL)
card(s, 8.8, 1.9, 3.65, 2.0, "支付与定价", "完成交易和资金结算\n用价格反映稀缺性与预期", RED)
textbox(s, 1.05, 4.55, 11.2, 1.0,
        "金融的价值不只是“赚钱”，更在于提高资源配置效率、管理风险，并支持真实经济活动。",
        22, WHITE, True, align=PP_ALIGN.CENTER)

# 3. Financial system
s = base("金融体系：资金如何流动", "直接融资与间接融资共同构成现代金融体系", 3)
card(s, 0.9, 2.0, 3.45, 2.15, "资金供给方", "居民储蓄\n企业留存收益\n机构与政府资金", TEAL)
card(s, 4.95, 2.0, 3.45, 2.15, "金融中介 / 市场", "银行、证券、保险\n交易所、支付网络\n监管与基础设施", GOLD)
card(s, 9.0, 2.0, 3.45, 2.15, "资金需求方", "企业融资与扩张\n居民住房与消费\n政府公共项目", RED)
textbox(s, 4.28, 2.78, 0.55, 0.45, "→", 28, GOLD, True, align=PP_ALIGN.CENTER)
textbox(s, 8.33, 2.78, 0.55, 0.45, "→", 28, GOLD, True, align=PP_ALIGN.CENTER)
textbox(s, 1.05, 4.85, 11.2, 0.7,
        "直接融资：投资者直接持有股票、债券等资产｜间接融资：银行等中介吸收资金并提供贷款",
        17, MUTED, align=PP_ALIGN.CENTER)

# 4. Markets and instruments
s = base("金融市场与常见工具", "不同工具对应不同权利、期限、收益来源与风险", 4)
card(s, 0.9, 1.9, 2.85, 2.7, "股票", "代表公司所有权\n收益来自分红与价格变化\n价格波动较大", GOLD, 15)
card(s, 3.95, 1.9, 2.85, 2.7, "债券", "代表债权关系\n通常约定利息与期限\n仍有信用和利率风险", TEAL, 15)
card(s, 7.0, 1.9, 2.85, 2.7, "存款 / 现金", "流动性较高\n名义波动通常较低\n需关注通胀与存款保障", RED, 15)
card(s, 10.05, 1.9, 2.35, 2.7, "基金", "集合投资\n分散持有一篮子资产\n费用与策略各异", GOLD, 15)
textbox(s, 1.0, 5.15, 11.25, 0.65,
        "看产品先看：底层资产｜收益如何产生｜可能损失多少｜能否及时退出｜费用与规则",
        18, WHITE, True, align=PP_ALIGN.CENTER)

# 5. Interest and compounding
s = base("利率与复利：时间的力量", "复利意味着收益再投入；回报并非保证，波动也会累积", 5)
rect(s, 1.05, 2.0, 5.25, 2.35, PANEL, True)
textbox(s, 1.38, 2.28, 4.6, 0.45, "复利公式", 18, GOLD, True)
textbox(s, 1.38, 2.9, 4.6, 0.8, "终值 = 本金 × (1 + r)ⁿ", 26, WHITE, True)
textbox(s, 1.38, 3.72, 4.6, 0.35, "r：每期收益率；n：期数", 14, MUTED)
card(s, 6.75, 2.0, 5.3, 2.35, "理解三个变量", "本金：起点\n时间：越长，复利效应越明显\n收益率：小幅差异长期也会放大", TEAL, 16)
textbox(s, 1.1, 5.0, 11.1, 0.75,
        "示例仅用于数学说明：假设年化 5% 且持续再投资，10 年后约为本金的 1.63 倍；实际收益不固定。",
        16, MUTED, align=PP_ALIGN.CENTER)

# 6. Risk and return
s = base("风险与收益：没有免费的高回报", "投资决策要同时考虑预期回报、潜在损失与承受能力", 6)
# simple conceptual axes
rect(s, 1.2, 2.0, 0.025, 2.75, MUTED)
rect(s, 1.2, 4.72, 5.1, 0.025, MUTED)
textbox(s, 0.55, 1.85, 0.55, 0.3, "回报", 12, MUTED)
textbox(s, 5.6, 4.85, 0.7, 0.3, "风险", 12, MUTED)
for x, y, label, c in [(2.1,3.8,"现金类",TEAL),(3.3,3.15,"债券类",GOLD),(4.9,2.4,"股票类",RED)]:
    rect(s, x, y, 0.28, 0.28, c, True)
    textbox(s, x + 0.34, y - 0.04, 1.15, 0.35, label, 13, WHITE)
card(s, 7.0, 2.0, 5.0, 2.9, "常见风险", "市场风险：价格下跌\n信用风险：对手方无法履约\n流动性风险：难以按时卖出\n通胀风险：购买力下降", RED, 15)
textbox(s, 1.0, 5.65, 11.2, 0.45, "示意图不代表确定的风险收益排序；具体产品差异很大。", 13, MUTED, align=PP_ALIGN.CENTER)

# 7. Personal finance
s = base("个人财务管理：先建立稳健底座", "顺序比复杂产品更重要：现金流、保障、目标、配置", 7)
steps = [
    ("01", "看清现金流", "记录收入、固定支出与债务"),
    ("02", "准备应急金", "按家庭情况预留流动资金"),
    ("03", "管理高成本债务", "优先关注利率、期限和还款压力"),
    ("04", "按目标规划", "区分短期用钱与长期目标"),
    ("05", "分散并定期复盘", "控制集中度，避免情绪化操作"),
]
for i,(num,head,body) in enumerate(steps):
    y = 1.85 + i * 0.9
    rect(s, 1.0, y, 0.62, 0.62, GOLD if i == 0 else PANEL, True)
    textbox(s, 1.04, y + 0.08, 0.54, 0.35, num, 14, NAVY if i == 0 else TEAL, True, align=PP_ALIGN.CENTER)
    textbox(s, 1.9, y - 0.02, 3.0, 0.38, head, 18, WHITE, True)
    textbox(s, 5.0, y - 0.01, 6.5, 0.4, body, 16, MUTED)

# 8. Interest rates and economy
s = base("宏观金融：利率如何影响经济", "利率变化会通过融资成本、储蓄回报与资产定价传导", 8)
card(s, 0.95, 2.0, 3.55, 2.25, "利率上升时", "借款成本可能提高\n消费与投资需求可能放缓\n债券价格通常承压", RED, 16)
card(s, 4.9, 2.0, 3.55, 2.25, "利率下降时", "融资成本可能降低\n需求可能获得支持\n既有债券价格可能受益", TEAL, 16)
card(s, 8.85, 2.0, 3.55, 2.25, "需要注意", "影响存在时滞\n市场预期会提前反映\n汇率、通胀与政策也重要", GOLD, 16)
textbox(s, 1.05, 4.9, 11.2, 0.8,
        "经济关系不是机械公式：具体影响取决于政策、预期、市场结构和当时的经济环境。",
        18, WHITE, True, align=PP_ALIGN.CENTER)

# 9. Financial literacy and fraud prevention
s = base("金融素养：识别风险与保护自己", "遇到“稳赚、高息、限时名额”，先暂停、核实、再决定", 9)
card(s, 0.95, 1.95, 5.35, 2.75, "警惕信号", "承诺保本高收益、收益明显异常\n催促转账或要求保密\n来源不明的投资链接与群聊\n复杂结构却拒绝解释风险", RED, 16)
card(s, 6.8, 1.95, 5.35, 2.75, "保护步骤", "通过官方渠道核实机构与产品\n不透露验证码、密码和私钥\n确认合同、费用、退出条件\n保留证据，及时联系银行或监管机构", TEAL, 16)
textbox(s, 1.1, 5.2, 11.0, 0.55,
        "记住：看不懂就先不投；不因熟人推荐而跳过独立核查。",
        19, GOLD, True, align=PP_ALIGN.CENTER)

# 10. Takeaways
s = base("带走这五个问题", "金融知识的目标，是让决策更清楚，而不是追逐每一次市场波动", 10)
questions = ["这笔钱的用途和时间期限是什么？", "最坏情况下我可能损失多少？", "收益来自哪里，风险由谁承担？", "费用、规则和退出条件是否清楚？", "这个决定是否符合我的承受能力？"]
for i, q in enumerate(questions):
    y = 1.85 + i * 0.78
    rect(s, 1.15, y + 0.08, 0.32, 0.32, TEAL if i % 2 == 0 else GOLD, True)
    textbox(s, 1.75, y, 10.3, 0.5, q, 20, WHITE, i == 0)
textbox(s, 1.2, 6.2, 10.8, 0.48, "谢谢｜持续学习，审慎决策", 18, GOLD, True, align=PP_ALIGN.CENTER)
textbox(s, 1.0, 6.82, 11.0, 0.25, "本演示文稿仅用于金融知识普及，不构成投资、税务或法律建议。", 10, MUTED, align=PP_ALIGN.CENTER)

prs.save(OUT)
print(f"已生成：{OUT}")
