from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
from pptx.util import Inches, Pt


ROOT = Path(r"D:\codex\gdm")
OUT_PPTX = ROOT / "AI_Integrated_STEM_Proposal_Presentation_White_Professional.pptx"

TITLE = (
    "Development and Evaluation of an AI-Integrated STEM Curriculum Module "
    "and Teacher Readiness Instrument to Enhance Primary School Pupils' "
    "Critical and Creative Thinking Skills"
)
AUTHOR = "Prepared by Siti Zaleha Binti Jusoh"

NAVY = RGBColor(18, 53, 91)
TEAL = RGBColor(42, 157, 143)
GOLD = RGBColor(202, 162, 88)
TEXT = RGBColor(31, 41, 55)
MUTED = RGBColor(94, 109, 128)
LIGHT = RGBColor(244, 246, 248)
MID = RGBColor(221, 226, 230)
WHITE = RGBColor(255, 255, 255)


def set_background(slide):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = WHITE


def add_top_bar(slide):
    bar = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, 0, 0, Inches(13.333), Inches(0.28))
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()


def add_footer(slide, num):
    line = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0.6), Inches(7.1), Inches(12.1), Inches(0.02))
    line.fill.solid()
    line.fill.fore_color.rgb = MID
    line.line.fill.background()
    box = slide.shapes.add_textbox(Inches(12.25), Inches(7.15), Inches(0.4), Inches(0.25))
    p = box.text_frame.paragraphs[0]
    p.text = str(num)
    p.alignment = PP_ALIGN.RIGHT
    r = p.runs[0]
    r.font.name = "Aptos"
    r.font.size = Pt(10)
    r.font.color.rgb = MUTED


def add_title(slide, title, subtitle=""):
    box = slide.shapes.add_textbox(Inches(0.8), Inches(0.7), Inches(11.4), Inches(1.6))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.alignment = PP_ALIGN.LEFT
    r = p.runs[0]
    r.font.name = "Aptos Display"
    r.font.size = Pt(24)
    r.font.bold = True
    r.font.color.rgb = NAVY
    if subtitle:
        p2 = tf.add_paragraph()
        p2.text = subtitle
        p2.alignment = PP_ALIGN.LEFT
        r2 = p2.runs[0]
        r2.font.name = "Aptos"
        r2.font.size = Pt(12)
        r2.font.color.rgb = MUTED


def add_section_label(slide, text):
    shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(0.45), Inches(2.05), Inches(0.38))
    shape.fill.solid()
    shape.fill.fore_color.rgb = LIGHT
    shape.line.color.rgb = MID
    tf = shape.text_frame
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = PP_ALIGN.CENTER
    r = p.runs[0]
    r.font.name = "Aptos"
    r.font.size = Pt(10)
    r.font.bold = True
    r.font.color.rgb = NAVY


def add_bullets(slide, left, top, width, height, bullets, font_size=18, color=TEXT):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    for idx, bullet in enumerate(bullets):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.text = bullet
        p.level = 0
        p.alignment = PP_ALIGN.LEFT
        p.space_after = Pt(8)
        p.bullet = True
        r = p.runs[0]
        r.font.name = "Aptos"
        r.font.size = Pt(font_size)
        r.font.color.rgb = color
    return box


def add_paragraph(slide, left, top, width, height, text, font_size=18, color=TEXT, bold=False):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = PP_ALIGN.LEFT
    r = p.runs[0]
    r.font.name = "Aptos"
    r.font.size = Pt(font_size)
    r.font.color.rgb = color
    r.font.bold = bold
    return box


def add_card(slide, left, top, width, height, number, label):
    shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = LIGHT
    shape.line.color.rgb = MID
    tf = shape.text_frame
    p1 = tf.paragraphs[0]
    p1.text = number
    p1.alignment = PP_ALIGN.CENTER
    r1 = p1.runs[0]
    r1.font.name = "Aptos Display"
    r1.font.size = Pt(24)
    r1.font.bold = True
    r1.font.color.rgb = NAVY
    p2 = tf.add_paragraph()
    p2.text = label
    p2.alignment = PP_ALIGN.CENTER
    r2 = p2.runs[0]
    r2.font.name = "Aptos"
    r2.font.size = Pt(12)
    r2.font.color.rgb = MUTED


def add_phase(slide, left, top, width, title, body, accent):
    head = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, left, top, width, Inches(0.52))
    head.fill.solid()
    head.fill.fore_color.rgb = accent
    head.line.fill.background()
    p = head.text_frame.paragraphs[0]
    p.text = title
    p.alignment = PP_ALIGN.CENTER
    r = p.runs[0]
    r.font.name = "Aptos"
    r.font.size = Pt(12)
    r.font.bold = True
    r.font.color.rgb = WHITE

    body_box = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, left, top + Inches(0.55), width, Inches(1.18))
    body_box.fill.solid()
    body_box.fill.fore_color.rgb = LIGHT
    body_box.line.color.rgb = MID
    tf = body_box.text_frame
    tf.word_wrap = True
    p2 = tf.paragraphs[0]
    p2.text = body
    p2.alignment = PP_ALIGN.LEFT
    r2 = p2.runs[0]
    r2.font.name = "Aptos"
    r2.font.size = Pt(12)
    r2.font.color.rgb = TEXT


def add_framework_box(slide, left, top, width, height, text, fill_color=LIGHT, line_color=MID, font_color=TEXT, bold=False):
    shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    shape.line.color.rgb = line_color
    tf = shape.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.alignment = PP_ALIGN.CENTER
    r = p.runs[0]
    r.font.name = "Aptos"
    r.font.size = Pt(11)
    r.font.color.rgb = font_color
    r.font.bold = bold
    return shape


def connect(slide, x1, y1, x2, y2, color=NAVY, width=1.5):
    line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, x1, y1, x2, y2)
    line.line.color.rgb = color
    line.line.width = Pt(width)
    return line


def build():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Slide 1: title
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_top_bar(slide)
    add_section_label(slide, "Research Proposal")
    add_title(slide, TITLE, AUTHOR)
    add_paragraph(
        slide,
        Inches(0.8),
        Inches(2.3),
        Inches(7.2),
        Inches(1.2),
        "A clean proposal overview for Chapters 1-3 with focus on research gap, conceptual framework, and methodology.",
        font_size=18,
        color=TEXT,
    )
    accent = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(8.45), Inches(1.5), Inches(3.9), Inches(3.2))
    accent.fill.solid()
    accent.fill.fore_color.rgb = LIGHT
    accent.line.color.rgb = MID
    add_paragraph(slide, Inches(8.85), Inches(1.95), Inches(3.1), Inches(0.45), "Core Focus", font_size=14, color=TEAL, bold=True)
    add_bullets(
        slide,
        Inches(8.75),
        Inches(2.35),
        Inches(3.1),
        Inches(1.8),
        [
            "AI-integrated STEM curriculum module",
            "Teacher readiness instrument",
            "Critical and creative thinking outcomes",
            "Primary school implementation",
        ],
        font_size=14,
    )
    add_footer(slide, 1)

    # Slide 2: background
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_top_bar(slide)
    add_section_label(slide, "Study Context")
    add_title(slide, "Background of the Study")
    add_bullets(
        slide,
        Inches(0.85),
        Inches(1.55),
        Inches(11.5),
        Inches(4.7),
        [
            "Artificial intelligence is becoming more visible in classroom learning, assessment, and instructional support.",
            "STEM education offers a strong platform for inquiry, design, and higher-order thinking development.",
            "Primary pupils need early opportunities to build critical and creative thinking through authentic learning tasks.",
            "Teachers need structured support to integrate AI meaningfully, ethically, and pedagogically into STEM lessons.",
        ],
    )
    add_paragraph(
        slide,
        Inches(0.85),
        Inches(6.15),
        Inches(11.4),
        Inches(0.55),
        "The proposed study responds to this need by developing both an instructional module and a teacher readiness measure.",
        font_size=15,
        color=MUTED,
    )
    add_footer(slide, 2)

    # Slide 3: problem statement
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_top_bar(slide)
    add_section_label(slide, "Problem")
    add_title(slide, "Problem Statement")
    x_positions = [Inches(0.85), Inches(4.43), Inches(8.01)]
    titles = ["Instruction Gap", "Measurement Gap", "Outcome Gap"]
    bodies = [
        "Few validated AI-integrated STEM curriculum modules are designed specifically for primary classrooms.",
        "Existing scales focus on general technology, AI literacy, or attitudes rather than readiness for AI-integrated STEM implementation.",
        "Critical and creative thinking are often examined separately, not as joint outcomes within one primary AI-STEM intervention.",
    ]
    colors = [NAVY, TEAL, GOLD]
    for left, title, body, color in zip(x_positions, titles, bodies, colors):
        shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, left, Inches(1.9), Inches(3.0), Inches(3.3))
        shape.fill.solid()
        shape.fill.fore_color.rgb = LIGHT
        shape.line.color.rgb = MID
        bar = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, left, Inches(1.9), Inches(3.0), Inches(0.18))
        bar.fill.solid()
        bar.fill.fore_color.rgb = color
        bar.line.fill.background()
        add_paragraph(slide, left + Inches(0.25), Inches(2.18), Inches(2.45), Inches(0.4), title, font_size=16, color=color, bold=True)
        add_paragraph(slide, left + Inches(0.25), Inches(2.65), Inches(2.45), Inches(1.9), body, font_size=15, color=TEXT)
    add_footer(slide, 3)

    # Slide 4: literature snapshot
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_top_bar(slide)
    add_section_label(slide, "SLR Snapshot")
    add_title(slide, "Evidence From the Related Literature")
    add_card(slide, Inches(0.9), Inches(1.9), Inches(2.6), Inches(1.6), "104", "Related downloaded studies used")
    add_card(slide, Inches(3.65), Inches(1.9), Inches(2.6), Inches(1.6), "17", "Primary / elementary studies")
    add_card(slide, Inches(6.4), Inches(1.9), Inches(2.6), Inches(1.6), "8", "Primary studies with explicit AI focus")
    add_card(slide, Inches(9.15), Inches(1.9), Inches(2.6), Inches(1.6), "1", "Integrated primary + AI + readiness + both thinking outcomes")
    add_bullets(
        slide,
        Inches(1.0),
        Inches(4.1),
        Inches(10.8),
        Inches(2.0),
        [
            "Most studies are concentrated in higher education, pre-service teacher education, or broad K-12 contexts.",
            "The evidence base remains fragmented across AI literacy, STEM pedagogy, readiness, and higher-order thinking.",
            "A unified primary-school intervention and measurement framework remains underdeveloped.",
        ],
        font_size=16,
    )
    add_footer(slide, 4)

    # Slide 5: research gaps
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_top_bar(slide)
    add_section_label(slide, "Gap")
    add_title(slide, "Research Gaps")
    add_bullets(
        slide,
        Inches(0.95),
        Inches(1.55),
        Inches(11.3),
        Inches(4.9),
        [
            "Limited empirical research on AI-integrated STEM module development for primary school pupils.",
            "Lack of a dedicated teacher readiness instrument for AI-integrated STEM implementation in primary education.",
            "Insufficient studies that evaluate both critical and creative thinking as concurrent outcomes.",
            "Few studies connect module usability, implementation quality, teacher readiness, and pupil outcomes in one design.",
            "Context-specific evidence remains thin for school systems seeking practical, classroom-ready AI integration.",
        ],
        font_size=17,
    )
    add_footer(slide, 5)

    # Slide 6: aim/objectives
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_top_bar(slide)
    add_section_label(slide, "Direction")
    add_title(slide, "Aim and Objectives")
    aim_box = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(0.9), Inches(1.55), Inches(11.45), Inches(0.95))
    aim_box.fill.solid()
    aim_box.fill.fore_color.rgb = LIGHT
    aim_box.line.color.rgb = MID
    add_paragraph(
        slide,
        Inches(1.15),
        Inches(1.78),
        Inches(10.95),
        Inches(0.45),
        "Aim: To develop and evaluate an AI-integrated STEM curriculum module and a teacher readiness instrument to enhance primary school pupils' critical and creative thinking skills.",
        font_size=16,
        color=NAVY,
        bold=True,
    )
    add_bullets(
        slide,
        Inches(0.95),
        Inches(2.85),
        Inches(11.2),
        Inches(3.8),
        [
            "Identify the key constructs of teacher readiness for AI-integrated STEM implementation.",
            "Develop the AI-integrated STEM curriculum module and the teacher readiness instrument.",
            "Establish face validity, content validity, reliability, and construct validity.",
            "Evaluate module usability and feasibility in the primary school context.",
            "Examine the effect of the module on critical and creative thinking and relate outcomes to teacher readiness.",
        ],
        font_size=16,
    )
    add_footer(slide, 6)

    # Slide 7: questions and hypotheses
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_top_bar(slide)
    add_section_label(slide, "Inquiry")
    add_title(slide, "Research Questions and Hypotheses")
    left_box = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(0.85), Inches(1.75), Inches(6.0), Inches(4.6))
    left_box.fill.solid()
    left_box.fill.fore_color.rgb = LIGHT
    left_box.line.color.rgb = MID
    add_paragraph(slide, Inches(1.15), Inches(2.0), Inches(5.3), Inches(0.35), "Key Research Questions", font_size=16, color=NAVY, bold=True)
    add_bullets(
        slide,
        Inches(1.1),
        Inches(2.45),
        Inches(5.2),
        Inches(3.3),
        [
            "What readiness constructs should be included?",
            "What should the module and instrument contain?",
            "How valid, reliable, usable, and feasible are the developed products?",
            "Do pupils improve in critical and creative thinking after implementation?",
            "Does teacher readiness relate to implementation effectiveness?",
        ],
        font_size=15,
    )
    right_box = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(7.05), Inches(1.75), Inches(5.45), Inches(4.6))
    right_box.fill.solid()
    right_box.fill.fore_color.rgb = LIGHT
    right_box.line.color.rgb = MID
    add_paragraph(slide, Inches(7.35), Inches(2.0), Inches(4.8), Inches(0.35), "Null Hypotheses", font_size=16, color=TEAL, bold=True)
    add_bullets(
        slide,
        Inches(7.3),
        Inches(2.45),
        Inches(4.7),
        Inches(3.2),
        [
            "No significant pre-post difference in critical thinking.",
            "No significant pre-post difference in creative thinking.",
            "Teacher readiness does not significantly relate to implementation effectiveness.",
        ],
        font_size=15,
    )
    add_footer(slide, 7)

    # Slide 8: conceptual framework
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_top_bar(slide)
    add_section_label(slide, "Framework")
    add_title(slide, "Conceptual Framework")
    top = add_framework_box(
        slide, Inches(0.9), Inches(1.35), Inches(11.3), Inches(0.65),
        "Foundational Inputs: Needs Analysis | Literature Review | Curriculum Standards | Theoretical Foundations",
        fill_color=LIGHT, line_color=MID, font_color=NAVY, bold=True
    )
    mod_box = add_framework_box(slide, Inches(1.0), Inches(2.35), Inches(3.4), Inches(0.8), "Development of AI-Integrated STEM Curriculum Module")
    ins_box = add_framework_box(slide, Inches(8.0), Inches(2.35), Inches(3.2), Inches(0.8), "Development of Teacher Readiness Instrument")
    val_box = add_framework_box(slide, Inches(4.75), Inches(3.45), Inches(3.8), Inches(0.8), "Expert Validation and Pilot Testing", fill_color=LIGHT, line_color=TEAL)
    final_mod = add_framework_box(slide, Inches(0.95), Inches(4.75), Inches(3.5), Inches(0.8), "Finalized AI-Integrated STEM Curriculum Module")
    final_ins = add_framework_box(slide, Inches(7.9), Inches(4.75), Inches(3.4), Inches(0.8), "Teacher Readiness for Implementation")
    impl = add_framework_box(slide, Inches(4.05), Inches(5.95), Inches(4.4), Inches(0.8), "Implementation in Primary School", fill_color=LIGHT, line_color=GOLD, font_color=NAVY, bold=True)
    out1 = add_framework_box(slide, Inches(0.9), Inches(6.85), Inches(3.5), Inches(0.45), "Critical Thinking Skills")
    out2 = add_framework_box(slide, Inches(4.95), Inches(6.85), Inches(3.5), Inches(0.45), "Creative Thinking Skills")
    out3 = add_framework_box(slide, Inches(9.0), Inches(6.85), Inches(3.3), Inches(0.45), "Usability and Feasibility")
    connect(slide, top.left + top.width / 2, top.top + top.height, mod_box.left + mod_box.width / 2, mod_box.top)
    connect(slide, top.left + top.width / 2, top.top + top.height, ins_box.left + ins_box.width / 2, ins_box.top)
    connect(slide, mod_box.left + mod_box.width, mod_box.top + mod_box.height / 2, val_box.left, val_box.top + val_box.height / 2)
    connect(slide, ins_box.left, ins_box.top + ins_box.height / 2, val_box.left + val_box.width, val_box.top + val_box.height / 2)
    connect(slide, val_box.left, val_box.top + val_box.height, final_mod.left + final_mod.width / 2, final_mod.top)
    connect(slide, val_box.left + val_box.width, val_box.top + val_box.height, final_ins.left + final_ins.width / 2, final_ins.top)
    connect(slide, final_mod.left + final_mod.width, final_mod.top + final_mod.height / 2, impl.left, impl.top + impl.height / 2)
    connect(slide, final_ins.left, final_ins.top + final_ins.height / 2, impl.left + impl.width, impl.top + impl.height / 2, color=TEAL)
    connect(slide, impl.left + impl.width / 2, impl.top + impl.height, out2.left + out2.width / 2, out2.top, color=GOLD)
    connect(slide, impl.left + Inches(0.35), impl.top + impl.height, out1.left + out1.width / 2, out1.top, color=GOLD)
    connect(slide, impl.left + impl.width - Inches(0.35), impl.top + impl.height, out3.left + out3.width / 2, out3.top, color=GOLD)
    add_footer(slide, 8)

    # Slide 9: methodology
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_top_bar(slide)
    add_section_label(slide, "Methodology")
    add_title(slide, "Research Design and Phases")
    add_paragraph(
        slide,
        Inches(0.9),
        Inches(1.3),
        Inches(11.4),
        Inches(0.45),
        "Mixed-methods developmental research with a quasi-experimental evaluation phase.",
        font_size=17,
        color=MUTED,
    )
    add_phase(slide, Inches(0.9), Inches(2.0), Inches(2.85), "Phase 1", "Needs analysis and conceptualisation of AI-integrated STEM and teacher readiness constructs.", NAVY)
    add_phase(slide, Inches(3.95), Inches(2.0), Inches(2.85), "Phase 2", "Development and validation of the module and the readiness instrument.", TEAL)
    add_phase(slide, Inches(7.0), Inches(2.0), Inches(2.85), "Phase 3", "Pilot testing and refinement based on expert and classroom feedback.", GOLD)
    add_phase(slide, Inches(10.05), Inches(2.0), Inches(2.35), "Phase 4", "Field implementation and evaluation of outcomes.", NAVY)
    add_footer(slide, 9)

    # Slide 10: methods detail
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_top_bar(slide)
    add_section_label(slide, "Methods")
    add_title(slide, "Participants, Instruments, and Data Collection")
    add_bullets(
        slide,
        Inches(0.95),
        Inches(1.65),
        Inches(5.75),
        Inches(4.9),
        [
            "Participants: experts, primary school teachers, and primary pupils (e.g. Year 5 or Year 6).",
            "Sampling: purposive sampling for experts, pilot sampling, and cluster/quasi-experimental classroom sampling.",
            "Data collection: validation review, pilot feedback, teacher readiness responses, classroom implementation, pre-test and post-test.",
        ],
        font_size=16,
    )
    add_bullets(
        slide,
        Inches(6.95),
        Inches(1.65),
        Inches(5.35),
        Inches(4.9),
        [
            "Main instruments: AI-integrated STEM curriculum module and teacher readiness instrument.",
            "Outcome measures: critical thinking assessment and creative thinking assessment.",
            "Support tools: observation checklist, interview/reflection protocol, implementation notes.",
        ],
        font_size=16,
    )
    add_footer(slide, 10)

    # Slide 11: analysis and expected contribution
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_top_bar(slide)
    add_section_label(slide, "Outcomes")
    add_title(slide, "Data Analysis and Expected Contributions")
    left = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(0.9), Inches(1.7), Inches(5.7), Inches(4.9))
    left.fill.solid()
    left.fill.fore_color.rgb = LIGHT
    left.line.color.rgb = MID
    add_paragraph(slide, Inches(1.18), Inches(2.0), Inches(5.0), Inches(0.35), "Data Analysis", font_size=16, color=NAVY, bold=True)
    add_bullets(
        slide,
        Inches(1.15),
        Inches(2.4),
        Inches(5.0),
        Inches(3.5),
        [
            "Thematic analysis for interviews, expert feedback, and observations.",
            "Descriptive statistics for usability, feasibility, and readiness profiles.",
            "Content validity indices, reliability analysis, and construct validation.",
            "Paired t-test / ANCOVA and correlation or regression for outcomes and readiness links.",
        ],
        font_size=15,
    )
    right = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, Inches(6.85), Inches(1.7), Inches(5.55), Inches(4.9))
    right.fill.solid()
    right.fill.fore_color.rgb = LIGHT
    right.line.color.rgb = MID
    add_paragraph(slide, Inches(7.15), Inches(2.0), Inches(4.8), Inches(0.35), "Expected Contributions", font_size=16, color=TEAL, bold=True)
    add_bullets(
        slide,
        Inches(7.1),
        Inches(2.4),
        Inches(4.8),
        Inches(3.5),
        [
            "A validated AI-integrated STEM curriculum module for primary schools.",
            "A valid and reliable teacher readiness instrument.",
            "Evidence on critical and creative thinking enhancement.",
            "Practical guidance for AI-supported STEM implementation, teacher development, and school planning.",
        ],
        font_size=15,
    )
    add_footer(slide, 11)

    # Slide 12: closing
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_background(slide)
    add_top_bar(slide)
    add_section_label(slide, "Closing")
    add_title(slide, "Thank You")
    add_paragraph(
        slide,
        Inches(0.9),
        Inches(2.25),
        Inches(11.0),
        Inches(0.7),
        "This study seeks to bridge AI integration, STEM pedagogy, teacher readiness, and higher-order thinking within one coherent primary school framework.",
        font_size=20,
        color=TEXT,
        bold=True,
    )
    add_paragraph(
        slide,
        Inches(0.9),
        Inches(3.3),
        Inches(11.0),
        Inches(0.6),
        "Questions and feedback are welcome.",
        font_size=18,
        color=MUTED,
    )
    add_footer(slide, 12)

    prs.save(OUT_PPTX)
    print(OUT_PPTX)


if __name__ == "__main__":
    build()
