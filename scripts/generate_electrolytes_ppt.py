from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.chart import XL_CHART_TYPE
from pptx.chart.data import ChartData
from datetime import datetime

PRIMARY = RGBColor(0x1F, 0x4E, 0x79)  # 深蓝
ACCENT = RGBColor(0x2E, 0x75, 0xB6)   # 蓝
ACCENT2 = RGBColor(0x70, 0xAD, 0x47)  # 绿
DANGER = RGBColor(0xC0, 0x00, 0x00)   # 红
GRAY = RGBColor(0x7F, 0x7F, 0x7F)

SLIDE_W, SLIDE_H = Inches(13.333), Inches(7.5)  # 16:9


def set_title(text_frame, text, font_size=36, color=PRIMARY, bold=True):
    p = text_frame.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color


def add_footer(slide, text=None):
    text = text or f"内部培训 | 检验科 | {datetime.now().strftime('%Y-%m')}"
    left = Inches(0.4)
    top = SLIDE_H - Inches(0.5)
    width = SLIDE_W - Inches(0.8)
    height = Inches(0.3)
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(10)
    p.font.color.rgb = GRAY


def add_title_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    # 背景条
    bg_shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, SLIDE_W, Inches(1.8))
    bg_fill = bg_shape.fill
    bg_fill.solid()
    bg_fill.fore_color.rgb = PRIMARY
    # 标题
    title_box = slide.shapes.add_textbox(Inches(0.7), Inches(0.4), SLIDE_W - Inches(1.4), Inches(1.2))
    tf = title_box.text_frame
    tf.clear()
    set_title(tf, "实验室电解质检查——检验科与危急值", 40, RGBColor(255, 255, 255))

    # 子标题
    sub_box = slide.shapes.add_textbox(Inches(0.7), Inches(2.2), SLIDE_W - Inches(1.4), Inches(1.2))
    tf2 = sub_box.text_frame
    tf2.clear()
    p = tf2.paragraphs[0]
    p.text = "内部培训 | 检验科 | 2025"
    p.font.size = Pt(20)
    p.font.color.rgb = PRIMARY

    add_footer(slide)
    return slide


def add_bullets_slide(prs, title, bullets, subtitle=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    # 标题
    title_box = slide.shapes.add_textbox(Inches(0.7), Inches(0.4), SLIDE_W - Inches(1.4), Inches(0.8))
    set_title(title_box.text_frame, title, 32)

    if subtitle:
        sub_box = slide.shapes.add_textbox(Inches(0.7), Inches(1.2), SLIDE_W - Inches(1.4), Inches(0.5))
        tf = sub_box.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.text = subtitle
        p.font.size = Pt(16)
        p.font.color.rgb = GRAY

    # 内容
    box = slide.shapes.add_textbox(Inches(0.9), Inches(1.8), SLIDE_W - Inches(1.8), SLIDE_H - Inches(2.6))
    tf = box.text_frame
    tf.clear()
    for i, item in enumerate(bullets):
        if isinstance(item, tuple):
            text, level = item
        else:
            text, level = item, 0
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = text
        p.level = level
        p.font.size = Pt(18 - level)
        p.font.color.rgb = RGBColor(0, 0, 0)

    add_footer(slide)
    return slide


def add_agenda_slide(prs):
    agenda = [
        "检验科在电解质检测中的角色与职责",
        "标本前质量：采血类型、抗凝剂、溶血/迟滞/温度、复检与拒收",
        "检测方法：ISE（直接/间接）、血气分析、一致性评估",
        "结果解读：参考区间、纠正钙、阴离子间隙、渗透压",
        "各电解质要点：Na/K/Cl/HCO3−/Ca/Mg/P",
        "危急值管理：定义、阈值、时限与闭环",
        "质控与一致性：IQC/EQA、Westgard、KPI",
        "病例演练（溶血致假高钾、极端低钠）",
        "合规与参考：ISO 15189、院内制度"
    ]
    return add_bullets_slide(prs, "目录", agenda)


def add_methods_slides(prs):
    add_bullets_slide(
        prs,
        "检测方法概览",
        [
            "离子选择电极（ISE）——主流临床化学平台",
            ("直接 ISE：全血/血浆未稀释，较少受高脂/高蛋白影响", 1),
            ("间接 ISE：样本稀释，易受水分体积分数变化影响（伪低/高钠）", 1),
            "血气分析（电解质+酸碱）：床旁/急诊常用，HCO3−为计算值",
            "方法学一致性：同名指标跨平台差异需评估与校正"
        ],
        "ISE（直接/间接）、血气分析"
    )
    add_bullets_slide(
        prs,
        "方法差异与一致性评估",
        [
            "对比实验：同批样本≥40例，计算偏倚与相关性（Passing–Bablok/回归）",
            "临床显著性：Total Error 与允许误差（CLIA/WS/T标准）",
            "矩阵效应：血清/血浆/全血/血气标本差异",
            "决策点一致性评估：对危急值阈值附近样本重点验证",
            "切换/并机管理：发布通知、结果解读提示、临床沟通"
        ]
    )


def add_preanalytical_slides(prs):
    add_bullets_slide(
        prs,
        "标本前质量管理（1/2）",
        [
            "采血类型与抗凝剂：",
            ("血清管（不含抗凝剂）：Na/K/Cl/CO2/总钙/镁/磷", 1),
            ("肝素锂血浆：适用于多数电解质；避免EDTA引起伪低Ca/Mg", 1),
            ("有钾盐抗凝剂会导致伪高K，严格按规程采集", 1),
            "采血与混匀：轻柔倒置混匀，避免溶血；记录采血时间"
        ]
    )
    add_bullets_slide(
        prs,
        "标本前质量管理（2/2）",
        [
            "溶血：释放细胞内K/LDH，导致K伪高；按溶血指数/目测判定",
            "迟滞：长时间暴露空气CO2散失，HCO3−降低；及时封盖/尽快检测",
            "温度：低温影响离子钙；iCa请在生理温度条件/规定时间内检测",
            "复检与拒收：满足拒收标准（严重溶血/采集错误/凝块）需重采；对危急值可加做复核"
        ]
    )


def add_interpretation_slides(prs):
    add_bullets_slide(
        prs,
        "结果解读与公式（1/2）",
        [
            "参考区间与单位：默认中国大陆 mmol/L；院内可定制",
            "纠正钙（总钙，白蛋白校正）：",
            ("纠正钙 ≈ 测得总钙 + 0.02 × (40 − 白蛋白[g/L])", 1),
            ("必要时优先报告离子钙iCa（受pH/温度影响）", 1),
            "阴离子间隙（AG）：",
            ("AG = Na + K − Cl − HCO3（或 Na − Cl − HCO3）", 1),
            ("升高提示代谢性酸中毒（乳酸/酮体/毒物）", 1)
        ]
    )
    add_bullets_slide(
        prs,
        "结果解读与公式（2/2）",
        [
            "渗透压（估算）：",
            ("mOsm/kg ≈ 2×Na + 葡萄糖/18 + BUN/2.8", 1),
            ("渗透压间隙 = 实测 − 估算，>10–20考虑酒精/中毒等", 1),
            "呼吸/代谢性紊乱的综合判断：联合血气pH、pCO2、HCO3−",
            "跨方法结果对照提示：血气Na/K与化学平台存在系统差，需解读标注"
        ]
    )


def add_analyte_slides(prs):
    add_bullets_slide(
        prs,
        "电解质要点：钠（Na）",
        [
            "参考范围：136–145 mmol/L（成人）",
            "临床意义：低钠见于容量状态变化、SIADH、利尿剂等；高钠多与水分丧失/高渗相关",
            "常见干扰：高脂/高蛋白（间接ISE伪低钠），溶血影响较小"
        ]
    )
    add_bullets_slide(
        prs,
        "电解质要点：钾（K）",
        [
            "参考范围：3.5–5.1 mmol/L",
            "临床意义：高钾风险致命性心律失常；低钾致肌无力/心律失常",
            "常见干扰：溶血最常见伪高钾；血小板增多/白细胞极高可致血清K升高"
        ]
    )
    add_bullets_slide(
        prs,
        "电解质要点：氯（Cl）",
        [
            "参考范围：98–107 mmol/L",
            "临床意义：与酸碱平衡密切；高氯性代谢性酸中毒/低氯性代谢性碱中毒",
            "干扰：溴化物/碘化物可与部分ISE交叉反应"
        ]
    )
    add_bullets_slide(
        prs,
        "电解质要点：HCO3−/总CO2",
        [
            "参考范围：22–29 mmol/L（血清总CO2）；血气HCO3−为计算值",
            "临床意义：代谢性酸碱紊乱判读核心参数",
            "干扰与注意：开盖暴露CO2丢失导致伪低；尽快检测"
        ]
    )
    add_bullets_slide(
        prs,
        "电解质要点：钙（Ca，总/离子）",
        [
            "总钙参考：2.10–2.55 mmol/L；离子钙：1.12–1.32 mmol/L",
            "临床意义：低钙致手足搐搦/惊厥；高钙与甲旁亢/恶性肿瘤相关",
            "干扰：EDTA/柠檬酸盐螯合钙致伪低；pH、温度影响iCa"
        ]
    )
    add_bullets_slide(
        prs,
        "电解质要点：镁（Mg）",
        [
            "参考范围：0.75–1.06 mmol/L",
            "临床意义：低镁与低钾/低钙相关；高镁见于肾衰/摄入过多",
            "干扰：溶血可致伪高；EDTA影响测定"
        ]
    )
    add_bullets_slide(
        prs,
        "电解质要点：磷（P）",
        [
            "参考范围：0.81–1.45 mmol/L（成人）",
            "临床意义：低磷致呼吸肌无力/溶血；高磷多见肾功能不全/溶骨",
            "干扰：溶血/高脂/高胆红素对比色法影响；抗凝剂选择遵循平台建议"
        ]
    )


def add_critical_value_slides(prs):
    add_bullets_slide(
        prs,
        "危急值管理：定义与触发",
        [
            "定义：实验室检验结果提示潜在致命风险，需在规定时限内通知并采取干预",
            "触发规则：达到或超过院内批准的阈值；结合方法学与临床背景进行复核",
            "复核策略：仪器复测/换方法/采新标本；排除溶血/稀释/抗凝剂错误"
        ]
    )

    # 流程图
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_title(slide.shapes.add_textbox(Inches(0.7), Inches(0.4), SLIDE_W - Inches(1.4), Inches(0.8)).text_frame,
              "危急值上报闭环流程（示意）", 32)

    y = Inches(1.6)
    box_w = Inches(3.1)
    box_h = Inches(1.1)
    gap = Inches(0.4)

    steps = [
        ("仪器结果触发/复核", ACCENT),
        ("排除干扰与复测", ACCENT),
        ("确认危急值并登记", ACCENT),
        ("通知临床（≤30分钟）", DANGER),
        ("回执确认与医嘱执行", ACCENT2),
        ("闭环审核与留痕", ACCENT2),
    ]

    x = Inches(0.6)
    rects = []
    for text, color in steps:
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, y, box_w, box_h)
        fill = shape.fill
        fill.solid()
        fill.fore_color.rgb = color
        line = shape.line
        line.color.rgb = RGBColor(255, 255, 255)
        tf = shape.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.text = text
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.alignment = PP_ALIGN.CENTER
        rects.append(shape)
        x += box_w + gap

    # 箭头
    x = Inches(0.6) + box_w
    for _ in range(len(steps) - 1):
        arrow = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, x + Inches(0.05), y + Inches(0.25), Inches(0.3), Inches(0.6))
        arrow.fill.solid()
        arrow.fill.fore_color.rgb = GRAY
        x += box_w + gap

    # 备注
    box = slide.shapes.add_textbox(Inches(0.8), Inches(3.2), SLIDE_W - Inches(1.6), Inches(1.0))
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = "时限建议：自结果产生起≤30分钟完成首轮通知；需记录通知人、接听人、时间与结果。再次复测不应延误上报。"
    p.font.size = Pt(14)
    p.font.color.rgb = GRAY

    add_footer(slide)

    # 阈值表
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_title(slide.shapes.add_textbox(Inches(0.7), Inches(0.4), SLIDE_W - Inches(1.4), Inches(0.8)).text_frame,
              "典型危急值阈值（示例，可按院内制度调整）", 32)

    rows = 9
    cols = 3
    table_w = SLIDE_W - Inches(1.4)
    table = slide.shapes.add_table(rows, cols, Inches(0.7), Inches(1.3), table_w, Inches(4.6)).table

    head = ["项目", "低值（≤）", "高值（≥）"]
    data = [
        ("Na (mmol/L)", "120", "160"),
        ("K (mmol/L)", "2.5", "6.5"),
        ("Cl (mmol/L)", "80", "120"),
        ("HCO3−/总CO2 (mmol/L)", "10", "40"),
        ("离子钙 iCa (mmol/L)", "0.8", "1.6"),
        ("Mg (mmol/L)", "0.5", "2.0"),
        ("P (mmol/L)", "0.3", "2.2"),
        ("渗透压 mOsm/kg", "—", "320"),
    ]

    # 头
    for c, text in enumerate(head):
        cell = table.cell(0, c)
        cell.text = text
        cell.text_frame.paragraphs[0].font.bold = True
        cell.text_frame.paragraphs[0].font.size = Pt(14)
        cell.fill.solid()
        cell.fill.fore_color.rgb = ACCENT
        cell.text_frame.paragraphs[0].font.color.rgb = RGBColor(255, 255, 255)

    # 行
    for r, row in enumerate(data, start=1):
        for c, text in enumerate(row):
            cell = table.cell(r, c)
            cell.text = text
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(12)
            if r % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(240, 245, 250)

    note = slide.shapes.add_textbox(Inches(0.7), Inches(6.0), table_w, Inches(0.6))
    nt = note.text_frame
    nt.clear()
    pn = nt.paragraphs[0]
    pn.text = "注：阈值需结合方法学与人群，最终以院内危急值制度为准。"
    pn.font.size = Pt(12)
    pn.font.color.rgb = GRAY

    add_footer(slide)


def add_qc_kpi_slides(prs):
    add_bullets_slide(
        prs,
        "质控与一致性保障（1/2）",
        [
            "室内质控（IQC）：多水平每日运行，Westgard规则判读（1_3s/2_2s/R_4s等）",
            "室间质量评价（EQA/能力验证）：追踪偏倚与同方法群体对比",
            "方法学比对：切换平台前后进行，形成可追溯的校正与偏倚评估报告"
        ]
    )

    # KPI与方法比对/趋势图
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_title(slide.shapes.add_textbox(Inches(0.7), Inches(0.4), SLIDE_W - Inches(1.4), Inches(0.8)).text_frame,
              "质控与一致性保障（2/2）：KPI示意", 32)

    bullets_box = slide.shapes.add_textbox(Inches(0.9), Inches(1.3), Inches(4.5), Inches(2.8))
    tf = bullets_box.text_frame
    tf.clear()
    for i, t in enumerate([
        "关键KPI：TAT（检验周转时间）、危急值闭环率、IQC失控率",
        "目标示例：急诊电解质TAT P90≤45分钟；危急值闭环≥98%",
        "改进：监测仪器宕机/复测比例/重采率，形成PDCA循环"
    ]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = t
        p.font.size = Pt(16)

    # 简单趋势图
    chart_data = ChartData()
    chart_data.categories = ["1月", "2月", "3月", "4月", "5月", "6月"]
    chart_data.add_series("TAT P90 (min)", (48, 46, 45, 43, 42, 40))
    chart_data.add_series("危急值闭环率(%)", (96, 96.5, 97, 97.5, 98, 98.2))

    x, y, cx, cy = Inches(5.6), Inches(1.3), Inches(7.0), Inches(3.8)
    slide.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, x, y, cx, cy, chart_data)

    add_footer(slide)


def add_case_slides(prs):
    # 病例1：溶血致假性高钾
    add_bullets_slide(
        prs,
        "病例演练1：溶血致假性高钾",
        [
            "场景：门诊成年男性，血清K=6.8 mmol/L，溶血指数HI=3+，其余电解质正常",
            "初步判断：考虑溶血致伪高钾，临床未见心电图改变",
            "检验处置：",
            ("1) 立即仪器复测同管；2) 以肝素血浆或新鲜静脉血复采复检", 1),
            ("3) 必要时以血气分析K做交叉验证（床旁）", 1),
            "沟通闭环：如复测仍≥6.5或床旁K≥6.0，按危急值时限电话通知并记录；若证实伪高，备注原因并出具解释"
        ]
    )

    # 病例2：极端低钠
    add_bullets_slide(
        prs,
        "病例演练2：极端低钠",
        [
            "场景：急诊老年女性，血清Na=116 mmol/L，血糖6 mmol/L，血脂明显升高",
            "分析：间接ISE潜在伪低钠（高脂/高蛋白）；需评估血清渗透压与容量状态",
            "检验处置：",
            ("1) 立即复测并切换至直接ISE/血气仪交叉验证", 1),
            ("2) 计算估算渗透压与AG，提示临床高渗/等渗/低渗低钠分型", 1),
            "沟通闭环：结果≤120属危急，≤30分钟内电话上报；附带方法学提示，建议复测与动态监测"
        ]
    )


def add_summary_and_refs(prs):
    add_bullets_slide(
        prs,
        "总结与Q&A",
        [
            "电解质检测以标本前质量和方法学一致性为基石",
            "危急值管理需贯彻“快速、准确、闭环留痕”",
            "与临床良好沟通，结合血气/化学平台综合判读",
            "欢迎提问与讨论"
        ]
    )

    # 参考文献
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_title(slide.shapes.add_textbox(Inches(0.7), Inches(0.4), SLIDE_W - Inches(1.4), Inches(0.8)).text_frame,
              "参考文献", 32)

    refs = [
        "ISO 15189:2022 Medical laboratories — Requirements for quality and competence.",
        "CLSI C29-A4: Electrolytes in Multiple Profile Testing; Approved Guideline.",
        "CLSI EP09c: Measurement Procedure Comparison and Bias Estimation Using Patient Samples.",
        "CLSI GP44: Procedures for the Handling and Processing of Blood Specimens.",
        "Westgard JO. Basic QC Practices. 4th ed.",
        "中国国家卫生行业标准（WS/T）：临床检验室质量管理相关文件。",
        "院内危急值管理制度（最新版）。"
    ]

    box = slide.shapes.add_textbox(Inches(0.9), Inches(1.2), SLIDE_W - Inches(1.8), SLIDE_H - Inches(2.0))
    tf = box.text_frame
    tf.clear()
    for i, r in enumerate(refs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = f"{i+1}. {r}"
        p.font.size = Pt(14)

    add_footer(slide)


def build_presentation(output_path: str):
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    add_title_slide(prs)
    add_agenda_slide(prs)

    add_bullets_slide(
        prs,
        "检验科在电解质检测中的角色与职责",
        [
            "方法学选择与验证：确保测量可溯源、符合临床需求",
            "质量管理：标本前/中/后全流程控制，危急值及时上报",
            "解读支持：对临床提供报告解读与复检建议",
            "数据治理：与LIS/HIS对接，KPI监测与持续改进（PDCA）"
        ]
    )

    add_preanalytical_slides(prs)
    add_methods_slides(prs)
    add_interpretation_slides(prs)
    add_analyte_slides(prs)
    add_critical_value_slides(prs)
    add_qc_kpi_slides(prs)
    add_case_slides(prs)
    add_summary_and_refs(prs)

    prs.save(output_path)


if __name__ == "__main__":
    output = "/home/engine/project/docs-slides-2025-_pptx/实验室电解质检查_检验科与危急值_v1.pptx"
    build_presentation(output)
    print(f"已生成：{output}")
