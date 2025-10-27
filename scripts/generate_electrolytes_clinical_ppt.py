from datetime import datetime
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

PRIMARY = RGBColor(0x1F, 0x4E, 0x79)  # 深蓝
ACCENT = RGBColor(0x2E, 0x75, 0xB6)   # 蓝
ACCENT2 = RGBColor(0x70, 0xAD, 0x47)  # 绿
ACCENT3 = RGBColor(0xF2, 0x7C, 0x0C)  # 橙
GRAY = RGBColor(0x66, 0x66, 0x66)
LIGHT_BG = RGBColor(0xF4, 0xF7, 0xFB)

SLIDE_W, SLIDE_H = Inches(13.333), Inches(7.5)  # 16:9


def set_title(text_frame, text, font_size=36, color=PRIMARY, bold=True):
    p = text_frame.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = color


def add_footer(slide, text=None):
    footer_text = text or f"教学演示 | 实验室医学 | {datetime.now().strftime('%Y-%m')}"
    left = Inches(0.4)
    top = SLIDE_H - Inches(0.5)
    width = SLIDE_W - Inches(0.8)
    height = Inches(0.3)
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = footer_text
    p.font.size = Pt(10)
    p.font.color.rgb = GRAY


def set_notes(slide, notes):
    if not notes:
        return
    if isinstance(notes, str):
        notes_lines = [notes]
    else:
        notes_lines = list(notes)
    notes_tf = slide.notes_slide.notes_text_frame
    notes_tf.clear()
    for idx, line in enumerate(notes_lines):
        p = notes_tf.paragraphs[0] if idx == 0 else notes_tf.add_paragraph()
        p.text = line
        p.font.size = Pt(12)


def add_title_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    header_shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        0,
        0,
        SLIDE_W,
        Inches(1.9),
    )
    header_shape.fill.solid()
    header_shape.fill.fore_color.rgb = PRIMARY
    header_shape.line.fill.background()

    title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.45), SLIDE_W - Inches(1.6), Inches(1.2))
    title_tf = title_box.text_frame
    title_tf.clear()
    set_title(title_tf, "实验室电解质的检查及临床意义", font_size=44, color=RGBColor(255, 255, 255))

    subtitle_box = slide.shapes.add_textbox(Inches(0.8), Inches(2.1), SLIDE_W - Inches(1.6), Inches(0.8))
    subtitle_tf = subtitle_box.text_frame
    subtitle_tf.clear()
    p = subtitle_tf.paragraphs[0]
    p.text = "住院医师/医学生教学 | 2025"
    p.font.size = Pt(22)
    p.font.color.rgb = PRIMARY

    add_footer(slide)
    set_notes(slide, [
        "介绍课程主题与定位，面向住院医师和医学生，强调掌握电解质检测及临床解读的重要性。",
        "提醒学员本课件可作为授课与自学双用途材料。",
    ])


def add_bullet_slide(prs, title, bullets, subtitle=None, notes=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.45), SLIDE_W - Inches(1.6), Inches(0.8))
    set_title(title_box.text_frame, title, font_size=32)

    if subtitle:
        subtitle_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.2), SLIDE_W - Inches(1.6), Inches(0.5))
        subtitle_tf = subtitle_box.text_frame
        subtitle_tf.clear()
        p = subtitle_tf.paragraphs[0]
        p.text = subtitle
        p.font.size = Pt(18)
        p.font.color.rgb = GRAY

    content_box = slide.shapes.add_textbox(Inches(1.0), Inches(1.8), SLIDE_W - Inches(2.0), SLIDE_H - Inches(2.6))
    tf = content_box.text_frame
    tf.clear()
    for idx, item in enumerate(bullets):
        if isinstance(item, tuple):
            text, level = item
        else:
            text, level = item, 0
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = text
        p.level = level
        p.font.size = Pt(21 - level)
        p.font.color.rgb = RGBColor(0, 0, 0)
        p.space_after = Pt(4)

    add_footer(slide)
    set_notes(slide, notes)
    return slide


def add_table_slide(prs, title, headers, rows, note_text=None, notes=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.45), SLIDE_W - Inches(1.6), Inches(0.8))
    set_title(title_box.text_frame, title, font_size=32)

    rows_count = len(rows) + 1
    cols_count = len(headers)
    table = slide.shapes.add_table(
        rows_count,
        cols_count,
        Inches(0.8),
        Inches(1.4),
        SLIDE_W - Inches(1.6),
        Inches(4.8),
    ).table

    for col_idx, header in enumerate(headers):
        cell = table.cell(0, col_idx)
        cell.text = header
        p = cell.text_frame.paragraphs[0]
        p.font.bold = True
        p.font.size = Pt(16)
        p.font.color.rgb = RGBColor(255, 255, 255)
        cell.fill.solid()
        cell.fill.fore_color.rgb = ACCENT

    for row_idx, row in enumerate(rows, start=1):
        for col_idx, value in enumerate(row):
            cell = table.cell(row_idx, col_idx)
            cell.text = value
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(14)
            if row_idx % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = LIGHT_BG

    if note_text:
        note_box = slide.shapes.add_textbox(Inches(0.8), Inches(6.3), SLIDE_W - Inches(1.6), Inches(0.6))
        note_tf = note_box.text_frame
        note_tf.clear()
        p = note_tf.paragraphs[0]
        p.text = note_text
        p.font.size = Pt(14)
        p.font.color.rgb = GRAY

    add_footer(slide)
    set_notes(slide, notes)
    return slide


def add_flow_slide(prs, title, steps, summary_points=None, notes=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.45), SLIDE_W - Inches(1.6), Inches(0.8))
    set_title(title_box.text_frame, title, font_size=32)

    box_width = Inches(6.6)
    box_height = Inches(0.95)
    left = (SLIDE_W - box_width) / 2
    top_start = Inches(1.5)
    gap = Inches(0.35)
    color_cycle = [ACCENT, ACCENT2, ACCENT, ACCENT3, ACCENT2, ACCENT]

    for idx, text in enumerate(steps):
        top = top_start + idx * (box_height + gap)
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, box_width, box_height)
        shape.fill.solid()
        shape.fill.fore_color.rgb = color_cycle[idx % len(color_cycle)]
        shape.line.color.rgb = RGBColor(255, 255, 255)
        tf = shape.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.text = text
        p.font.size = Pt(18)
        p.font.bold = True
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.alignment = PP_ALIGN.CENTER

        if idx < len(steps) - 1:
            arrow = slide.shapes.add_shape(
                MSO_SHAPE.DOWN_ARROW,
                left + box_width / 2 - Inches(0.2),
                top + box_height,
                Inches(0.4),
                gap,
            )
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = GRAY
            arrow.line.color.rgb = GRAY

    if summary_points:
        summary_box = slide.shapes.add_textbox(Inches(8.4), Inches(1.6), SLIDE_W - Inches(9.2), Inches(3.6))
        summary_tf = summary_box.text_frame
        summary_tf.clear()
        for idx, point in enumerate(summary_points):
            p = summary_tf.paragraphs[0] if idx == 0 else summary_tf.add_paragraph()
            p.text = point
            p.font.size = Pt(16)
            p.level = 0
        summary_box.line.color.rgb = ACCENT

    add_footer(slide)
    set_notes(slide, notes)
    return slide


def build_presentation(output_path: str):
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    add_title_slide(prs)

    add_bullet_slide(
        prs,
        "目录",
        [
            "电解质概念与体液稳态",
            "常规检测项目与方法学要点",
            "参考范围与单位换算提示",
            "常见紊乱的临床评估与处理",
            "诊断流程图与病例分析",
            "误差控制、关键要点与参考资料",
        ],
        notes=[
            "概述课程结构，说明内容从基础到临床应用再到质控逐步展开。",
            "提醒听众关注流程图、病例及质量管理章节，便于实践应用。",
        ],
    )

    add_bullet_slide(
        prs,
        "电解质概念与作用",
        [
            "电解质是维持渗透压、细胞电兴奋和酶活性的带电粒子",
            "主要阳离子：Na⁺（细胞外）、K⁺（细胞内）、Ca²⁺、Mg²⁺",
            "主要阴离子：Cl⁻、HCO₃⁻、磷酸盐、蛋白质阴离子",
            "紊乱会影响神经肌肉传导、心律、血压及代谢通路",
            "临床异常常由摄入、分布或排泄失衡所致",
        ],
        notes=[
            "强调不同离子在体内分布的差异及其生理功能。",
            "提示学生认识电解质异常对多系统的影响，为后续内容铺垫。",
        ],
    )

    add_bullet_slide(
        prs,
        "体液分布与组成",
        [
            "成人体液约占体重60%，其中细胞外液约占1/3",
            "血浆渗透压主要由Na⁺、葡萄糖和尿素共同决定",
            "细胞内液富含K⁺、Mg²⁺和磷酸盐，维持细胞代谢",
            "跨膜水分移动遵循渗透压梯度和钠泵活动",
            "胶体渗透压（白蛋白）维持血管内容量稳定",
        ],
        notes=[
            "解释体液不同区室的电解质组成，联系到渗透压变化导致的临床表现。",
            "提醒关注ICU患者液体管理与电解质浓度变化的关联。",
        ],
    )

    add_bullet_slide(
        prs,
        "稳态调控关键系统",
        [
            "肾脏：滤过、重吸收与分泌决定电解质排泄",
            "内分泌：RAAS、ADH、醛固酮、PTH等激素调控水盐平衡",
            "酸碱调节：呼吸与肾脏共同维持HCO₃⁻/pH稳态",
            "摄入与丢失：饮食、饮水、皮肤及胃肠道出入量",
            "神经及血流反馈影响渗透感受器与容量反射",
        ],
        notes=[
            "突出肾脏和激素调节在电解质稳态中的核心作用。",
            "结合临床场景说明摄入/丢失的变化如何影响体内平衡。",
        ],
    )

    add_bullet_slide(
        prs,
        "常规检测项目总览",
        [
            "血清/血浆 Na⁺、K⁺、Cl⁻、总CO₂或HCO₃⁻",
            "总钙、离子钙 iCa、镁、无机磷",
            "渗透压（冰点下降法或计算值）",
            "阴离子间隙（基于电解质计算的辅助指标）",
            "必要时联合乳酸、血糖、BUN以完善解读",
        ],
        notes=[
            "说明常规化学检验单中的电解质项目及其互补意义。",
            "提醒根据病情加做床旁血气或渗透压测定。",
        ],
    )

    add_bullet_slide(
        prs,
        "检测方法与特点",
        [
            "离子选择电极（ISE）为核心：直接ISE适用于全血，间接ISE需稀释",
            "血气分析提供pH、pCO₂、iCa等床旁数据，适合危重患者",
            "渗透压测定可采用冰点下降法，计算值需结合实测验证",
            "总钙/镁/磷多为比色法，溶血与黄疸可干扰结果",
            "方法验证需评估偏倚、精密度和临床决策水平",
        ],
        notes=[
            "区分直接和间接ISE的临床应用场景，强调假低钠风险。",
            "提醒在平台切换或床旁检测时做好比对与提示。",
        ],
    )

    add_bullet_slide(
        prs,
        "采血与标本处理要点",
        [
            "首选肝素锂血浆或静脉血清，严格遵循抗凝剂使用规范",
            "采血后轻柔倒置混匀，避免溶血与微凝块",
            "标本需及时分离血清/血浆，防止CO₂散失造成伪低HCO₃⁻",
            "血气样本排尽气泡并在37℃条件下尽快检测",
            "记录采集时间、输液及用药信息，辅助结果解释",
        ],
        notes=[
            "强调前分析环节的重要性，避免因操作问题导致结果失真。",
            "结合住院病房常见错误（氯化钠输注侧采血等）进行提醒。",
        ],
    )

    add_bullet_slide(
        prs,
        "溶血与常见干扰",
        [
            "溶血释放K⁺、Mg²⁺、磷，使结果假性升高",
            "间接ISE遇高脂/高蛋白可出现伪低钠",
            "EDTA或柠檬酸盐螯合Ca²⁺/Mg²⁺导致假性降低",
            "样本迟滞或暴露空气使HCO₃⁻降低、pH升高",
            "监测溶血指数和滞留时间，必要时提示重采",
        ],
        notes=[
            "列举最常见的干扰因素，并说明其对各项电解质的影响方向。",
            "提醒在报告中加入干扰说明，避免误导临床决策。",
        ],
    )

    add_table_slide(
        prs,
        "成人常用参考范围",
        ["项目", "参考范围 (mmol/L)", "常用换算/说明"],
        [
            ("Na⁺", "136–145", "1 mmol/L ≈ 1 mEq/L"),
            ("K⁺", "3.5–5.1", "1 mmol/L ≈ 1 mEq/L"),
            ("Cl⁻", "98–107", "关注高氯性酸中毒"),
            ("总CO₂ / HCO₃⁻", "22–29", "血气HCO₃⁻为计算值"),
            ("总钙", "2.10–2.55", "mg/dL ≈ mmol/L × 4.0"),
            ("离子钙 iCa", "1.12–1.32", "受pH影响，报告需注明条件"),
            ("Mg²⁺", "0.75–1.06", "mg/dL ≈ mmol/L × 2.4"),
            ("无机磷", "0.81–1.45", "mg/dL ≈ mmol/L × 3.1"),
            ("渗透压", "275–295", "单位：mOsm/kg"),
            ("阴离子间隙", "8–16", "AG = Na⁺ + K⁺ − Cl⁻ − HCO₃⁻"),
        ],
        note_text="注：具体参考区间需结合本院方法学验证与人群特征进行调整。",
        notes=[
            "说明表格列出了主要电解质与相关指标的成人常用区间。",
            "强调实验室应根据方法和人群做本地验证。",
        ],
    )

    add_bullet_slide(
        prs,
        "单位换算与提示",
        [
            "Na⁺、K⁺、Cl⁻：1 mmol/L ≈ 1 mEq/L（单价离子）",
            "总钙 mg/dL = mmol/L × 4.0；无机磷 mg/dL = mmol/L × 3.1",
            "渗透压估算：2×Na⁺ + 葡萄糖/18 + 尿素氮/2.8",
            "离子钙需注明采样pH与温度条件",
            "实验室间差异应在报告上提供方法学及警示信息",
        ],
        notes=[
            "提供最常用的换算公式，方便临床对照不同单位。",
            "强调结果解读需结合方法提示与患者背景。",
        ],
    )

    add_bullet_slide(
        prs,
        "钠紊乱临床概览",
        [
            "低钠血症按容量状态分为低容量、等容量（SIADH）、高容量",
            "症状：头痛、恶心、意识障碍、抽搐，急性变化风险最高",
            "关键检查：血浆渗透压、尿渗透压、尿钠、血糖",
            "处理原则：慢性低钠纠正≤10 mmol/L/24 h，急性伴症状需超高渗盐水",
            "高钠血症多由水分丢失或摄入高渗溶液引起",
            "高钠纠正速率＜0.5 mmol/L/h，补等/低渗液并严密监测神经系统",
        ],
        notes=[
            "强调低钠的分型与必要的辅助检查，以便定位原因。",
            "提示高钠处理需控制速度，避免脑水肿。",
        ],
    )

    add_flow_slide(
        prs,
        "低钠血症评估路径",
        [
            "确认真实低钠：复测并校正高血糖或高脂干扰",
            "测定血浆渗透压：区分低渗、等渗、假性高渗",
            "评估容量状态：体格检查结合尿钠、尿渗",
            "定位病因：失盐、SIADH、心肾肝等导致的水潴留",
            "制定处理：限水/补钠/拮抗剂并监测纠正速率",
        ],
        summary_points=[
            "排除假性低钠（高血糖、蛋白/脂质）",
            "容量状态判断结合临床体征与实验室指标",
            "制定补钠方案前评估慢性程度与症状严重度",
        ],
        notes=[
            "讲解每一步评估的关键指标和常见陷阱。",
            "提醒处理阶段要根据病因选择限水或补钠策略。",
        ],
    )

    add_bullet_slide(
        prs,
        "钾紊乱临床概览",
        [
            "低钾常见原因：利尿剂、胃肠丢失、肾小管酸中毒、镁缺乏",
            "低钾心电图：T波变平、U波出现、QT间期延长",
            "危险分级：K⁺<3.0 mmol/L或伴症状需快速补钾",
            "高钾常因肾功能不全、ACEI/ARB、溶血或组织破坏",
            "高钾心电图：尖峰T波、QRS拓宽、心律失常",
            "紧急处理：钙剂稳膜、胰岛素+葡萄糖、β₂激动剂、透析",
        ],
        notes=[
            "说明低钾与高钾的常见病因及ECG特征，便于床旁识别。",
            "突出高危阈值与立即处理原则。",
        ],
    )

    add_flow_slide(
        prs,
        "低钾血症处理算法",
        [
            "确认真实低钾：复测并评估溶血、酸碱状态",
            "评估症状与心电图，判定严重程度",
            "查找病因：胃肠丢失、肾性丢失、药物、低镁",
            "制定补钾方案：口服为主，严重者静脉补钾并补镁",
            "动态监测：血钾、尿量与补钾速率，防止反跳",
        ],
        summary_points=[
            "K⁺<3.0 mmol/L或心律失常需静脉补钾并心电监护",
            "合并低镁时补镁是纠正低钾的关键",
            "避免葡萄糖输注导致进一步低钾，必要时使用无糖液体",
        ],
        notes=[
            "逐步说明从确认到处理的流程，强调监测的重要性。",
            "提醒补钾时需关注肾功能与输注速度。",
        ],
    )

    add_bullet_slide(
        prs,
        "氯离子与酸碱平衡",
        [
            "氯离子与钠协同决定强离子差，影响酸碱状态",
            "高氯性代谢性酸中毒常见于腹泻、肾小管酸中毒",
            "低氯性代谢性碱中毒多见呕吐、胃肠减压或袢利尿剂",
            "阴离子间隙 = Na⁺ + K⁺ − Cl⁻ − HCO₃⁻ (8–16 mmol/L)",
            "AG增高提示乳酸酸中毒、酮症、尿毒症或毒物摄入",
            "结合血气 (pH/pCO₂) 识别混合酸碱紊乱",
        ],
        notes=[
            "阐述氯离子在酸碱判断中的作用，联系常见代谢性酸中毒类型。",
            "强调结合AG和血气判断混合紊乱。",
        ],
    )

    add_flow_slide(
        prs,
        "代谢性酸中毒评估",
        [
            "确认代谢性酸中毒：低pH伴HCO₃⁻下降",
            "计算阴离子间隙：AG = Na⁺ + K⁺ − Cl⁻ − HCO₃⁻",
            "AG增高：评估乳酸、酮体、毒物、肾功能",
            "AG正常：关注氯离子、尿阴离子差，排查腹泻与RTA",
            "比较ΔAG与ΔHCO₃⁻，识别混合酸碱紊乱",
        ],
        summary_points=[
            "优先排除乳酸、酮症和中毒等高AG原因",
            "尿阴离子差有助区分肾性与胃肠道丢失",
            "结合血气趋势指导碳酸氢盐或透析治疗决策",
        ],
        notes=[
            "结合实例说明如何利用AG和尿阴离子差进行分层。",
            "提醒ΔAG/ΔHCO₃的应用帮助识别混合紊乱。",
        ],
    )

    add_bullet_slide(
        prs,
        "钙异常临床提示",
        [
            "低钙常见原因：低PTH、维生素D缺乏、急性胰腺炎、输血",
            "临床表现：口周麻木、手足搐搦、Chvostek/Trousseau征",
            "高钙多见于原发性甲旁亢、恶性肿瘤骨转移",
            "症状：多尿、口渴、便秘、意识改变或心律失常",
            "处理：低钙补钙并纠正低镁，高钙补液、利尿与降钙药物",
        ],
        notes=[
            "强调识别低钙的体征，并提示检查离子钙以排除白蛋白影响。",
            "介绍高钙紧急处理策略，包括补液和降钙药的选择。",
        ],
    )

    add_bullet_slide(
        prs,
        "镁磷异常要点",
        [
            "低镁多与利尿剂、酒精滥用、再喂养综合征相关",
            "低镁会加重低钾及低钙，纠正时需同步补镁",
            "高镁常见肾衰或孕期硫酸镁治疗，表现反射减弱、呼吸抑制",
            "低磷见于营养不良、再喂养、DKA恢复期，导致肌无力或溶血",
            "高磷多由肾功能不全、肿瘤溶解或甲旁减退引起",
            "治疗需结合肾功能，使用饮食控制、磷结合剂或透析",
        ],
        notes=[
            "提示镁与磷紊乱常与营养和肾功能相关，需要综合评估。",
            "强调低镁在电解质纠正中的协同作用。",
        ],
    )

    add_bullet_slide(
        prs,
        "病例情景 1：SIADH 相关低钠",
        [
            "患者：68岁男性，肺炎住院第5天，血清Na⁺ 118 mmol/L",
            "表现：意识模糊、轻度水肿，血压稳定、体温正常",
            "辅助检查：血浆渗透压 255 mOsm/kg，尿钠 45 mmol/L",
            "诊断思路：等容量低钠 → 优先考虑SIADH，排查甲状腺/肾上腺功能",
            "处置：限水≤800 mL/d，必要时短程3%NaCl并监测纠正速率",
        ],
        notes=[
            "通过病例展示等容量低钠的评估思路。",
            "强调纠正速度与神经症状监测的重要性。",
        ],
    )

    add_bullet_slide(
        prs,
        "病例情景 2：低钾伴低镁",
        [
            "患者：35岁女性，胃肠炎后乏力，血清K⁺ 2.4 mmol/L",
            "表现：肌无力、室性早搏，血压稳定",
            "辅助检查：Mg²⁺ 0.52 mmol/L，动脉血气 pH 7.48",
            "诊断思路：胃肠丢失 + 代谢性碱中毒，低镁加重低钾",
            "处置：心电监护下静脉 KCl 10 mmol/h，同步补镁并评估丢失原因",
        ],
        notes=[
            "说明低钾合并低镁的常见场景，强调补镁的重要性。",
            "提醒监测心律和补钾速度，防止快速波动。",
        ],
    )

    add_bullet_slide(
        prs,
        "误差来源与风险控制",
        [
            "前分析：溶血、延迟离心、灌注侧取血造成假性异常",
            "分析阶段：电极污染、校准漂移、温度控制不足",
            "后分析：报告延迟、LIS接口错误、危急值传递不完整",
            "干预：建立拒收标准、记录溶血指数、复检策略",
            "信息提示：在报告中标注干扰因素与复测建议",
        ],
        notes=[
            "总结从前分析到后分析的主要风险点，提醒建立标准化流程。",
            "强调危急值沟通闭环和记录的重要性。",
        ],
    )

    add_bullet_slide(
        prs,
        "质量控制与持续改进",
        [
            "每日多水平室内质控，采用Westgard规则判读",
            "按时参加室间质量评价，分析偏倚并反馈",
            "建立KPI：TAT、危急值闭环率、重采率等",
            "设备更换或方法切换前后需做比对与重新验证",
            "加强临床沟通与培训，形成PDCA持续改进",
        ],
        notes=[
            "强调质控工具的使用与持续改进框架。",
            "提示将质控结果与临床沟通结合以提升服务质量。",
        ],
    )

    add_bullet_slide(
        prs,
        "关键要点与学习小结",
        [
            "理解体液稳态与主要电解质功能是临床解读基础",
            "熟悉检测项目与参考区间，结合方法学提示进行判断",
            "掌握危及生命电解质紊乱的评估流程与处理要点",
            "重视标本质量与实验室质量控制，确保结果可靠",
            "强化与临床团队的沟通协作，优化诊疗决策",
        ],
        notes=[
            "回顾课程核心信息，帮助学员构建知识框架。",
            "鼓励将所学内容应用于日常病例讨论。",
        ],
    )

    add_bullet_slide(
        prs,
        "参考文献",
        [
            "1. Verbalis JG, Goldsmith SR. Hyponatremia in adults. UpToDate. 更新于2024年。",
            "2. Palmer BF, Clegg DJ. Hypokalemia and hyperkalemia. UpToDate. 更新于2024年。",
            "3. NICE Guideline NG215. Hyperkalaemia: treatment. National Institute for Health and Care Excellence. 2022。",
            "4. KDIGO 2024 Clinical Practice Guideline for the Evaluation and Management of CKD. Kidney Int Suppl. 2024;14(1):1-188。",
            "5. 《中华内科学（第十一版）》。人民卫生出版社，2023。",
            "6. Harrison's Principles of Internal Medicine. 21st ed. McGraw-Hill, 2022。",
        ],
        notes=[
            "列出近五年内权威指南与教材，便于学员查阅原始资料。",
            "提醒关注更新版本的指南以保持知识时效。",
        ],
    )

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    prs.save(output_path)


if __name__ == "__main__":
    output = "/home/engine/project/slides/实验室电解质的检查及临床意义.pptx"
    build_presentation(output)
    print(f"已生成：{output}")
