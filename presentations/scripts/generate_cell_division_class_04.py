#!/usr/bin/env python3
"""
Generate Pepar Academic Biology Masterclass Deck: Cell Division (Class 04)
Topic: ক্রসিং ওভার, তুলনামূলক পার্থক্য ও টপ ২০ হাই-ইল্ড বোর্ড এবং মেডিকেল MCQ সলভিং মাস্টারক্লাস
Format: Studio Canvas 40.0" x 22.5" & 40.0" x 20.5"
Style: Professional Executive Academic Edition
- Cover Slide: Signature Pepar cover with Po mascot waving Hi
- Content Slides (02-08, 29): Clean, full-width professional floating typography (Zero cartoon images/funny things)
- MCQ Slides (09-28): 1 Question per slide in serial order (01-20), Question at top, 4 options below
"""

import os
import sys
import pptx
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

# --- COLOR PALETTE TOKENS ---
COLOR_BG            = RGBColor(5, 6, 8)       # #050608 (Pitch Obsidian Canvas)
COLOR_WHITE         = RGBColor(255, 255, 255) # #FFFFFF Pure White
COLOR_TEXT_LIGHT    = RGBColor(241, 245, 249) # #F1F5F9 (High contrast text)
COLOR_MUTED         = RGBColor(148, 163, 184) # #94A3B8 (Subtitles, Captions, Labels)
COLOR_DIM           = RGBColor(100, 116, 139) # #64748B (Footers, Muted Lines)

COLOR_CYAN          = RGBColor(56, 189, 248)  # #38BDF8 (Scientific Precision, Discovery)
COLOR_AMBER         = RGBColor(245, 158, 11)  # #F59E0B (Key Concepts, Traps, Quotes)
COLOR_EMERALD       = RGBColor(52, 211, 153)  # #34D399 (Growth, Mitosis, Correct Answers)
COLOR_ROSE          = RGBColor(244, 114, 182) # #F472B6 (Meiosis Reduction, Chiasma, Crossing Over)

FONT_BENGALI = "Kohinoor Bangla"
FONT_ENGLISH = "Helvetica"

# --- SCALED TYPOGRAPHY TOKENS (3.0x SCALE) ---
FONT_SIZE_MAIN_TITLE  = Pt(96.0) # 32pt * 3.0
FONT_SIZE_BODY_BULLET = Pt(58.0) # Spacious executive readability
FONT_SIZE_FOOTER      = Pt(28.0) # 9.5pt * 3.0
FONT_SIZE_COUNTER     = Pt(32.0) # 10.5pt * 3.0
FONT_SIZE_BRAND_MAIN  = Pt(60.0) # 20pt * 3.0
FONT_SIZE_BRAND_SUB   = Pt(26.0) # 8.5pt * 3.0

# --- PATHS ---
WORKSPACE_ROOT = "/Users/admin/Documents/Elhams Universe/Business/OmniaLearn/Team Management of Pepar/noman"
BG_MASTER_PATH = os.path.join(WORKSPACE_ROOT, "assets/bg/image.png")
LOGO_PATH      = os.path.join(WORKSPACE_ROOT, "assets/pepar_logo_dark_clean.png")

# Single Po Mascot (Cover ONLY)
PO_SINGLE_IMG  = os.path.join(WORKSPACE_ROOT, "assets/characters/po/image.png")

OUT_DIR_1 = os.path.join(WORKSPACE_ROOT, "contents/cell devision class 4")
OUT_DIR_2 = os.path.join(WORKSPACE_ROOT, "presentations")

MCQS = [
    ("০১", "মাইটোসিসের কোন ধাপে স্পিন্ডল তন্তু গঠন করে?",
     ["(ক) প্রোফেজ", "(খ) টেলোফেজ", "(গ) প্রি-মেটাফেজ", "(ঘ) অ্যানাফেজ"]),
    ("০২", "জীবনচক্রের বিভাজন প্রক্রিয়ার কোন পর্যায়ে DNA-এর প্রতিলিপি তৈরি হয়?",
     ["(ক) G₁ দশা", "(খ) S দশা", "(গ) G₂ দশা", "(ঘ) M দশা"]),
    ("০৩", "p53 প্রোটিনের ভূমিকা কী?",
     ["(ক) কোষ বিভাজন হতে বিরত রাখা", "(খ) কোষ বিভাজনকে ত্বরান্বিত করা", "(গ) কোষ বিভাজনের গতি বৃদ্ধি করা", "(ঘ) কোষ বিভাজনের গতি হ্রাস করা"]),
    ("০৪", "কোষ বিভাজনের কোন ধাপে ক্রোমোজোম বিষুবীয় অঞ্চলে অবস্থান করে?",
     ["(ক) প্রোফেজ", "(খ) মেটাফেজ", "(গ) অ্যানাফেজ", "(ঘ) টেলোফেজ"]),
    ("০৫", "সাইটোকাইনেসিস কখন ঘটে?",
     ["(ক) মেটাফেজ", "(খ) প্রোফেজ", "(গ) অ্যানাফেজ", "(ঘ) টেলোফেজের শেষে"]),
    ("০৬", "ক্যারিওকাইনেসিসের পরবর্তী ধাপ কোনটি?",
     ["(ক) প্রোফেজ", "(খ) মেটাফেজ", "(গ) সাইটোকাইনেসিস", "(ঘ) অ্যানাফেজ"]),
    ("০৭", "মাইটোসিসের কোন ধাপে ক্রোমাটিডগুলো বিপরীত মেরুর দিকে সরে যায়?",
     ["(ক) প্রোফেজ", "(খ) টেলোফেজ", "(গ) অ্যানাফেজ", "(ঘ) মেটাফেজ"]),
    ("০৮", "কোষ বিভাজনের কোন পর্যায়ে ক্রোমোজোম V, L, J আকৃতি ধারণ করে?",
     ["(ক) প্রোফেজ", "(খ) মেটাফেজ", "(গ) অ্যানাফেজ", "(ঘ) টেলোফেজ"]),
    ("০৯", "মাইটোসিস কোষ বিভাজনের সবচেয়ে দীর্ঘস্থায়ী পর্যায় কোনটি?",
     ["(ক) প্রোফেজ", "(খ) মেটাফেজ", "(গ) অ্যানাফেজ", "(ঘ) টেলোফেজ"]),
    ("১০", "মাইটোসিস কোষ বিভাজনে কয়টি নিউক্লিয়াস সৃষ্টি হয়?",
     ["(ক) ১টি", "(খ) ২টি", "(গ) ৫টি", "(ঘ) ৪টি"]),
    ("১১", "মাইটোসিস বিভাজনের জনক/প্রবর্তক হিসেবে কাকে উল্লেখ করা হয়?",
     ["(ক) Flemming", "(খ) Watson", "(গ) Schleicher", "(ঘ) Mendel"]),
    ("১২", "কোষের অনিয়ন্ত্রিত বিভাজন রোধে কোনটি গুরুত্বপূর্ণ?",
     ["(ক) সাইক্লিন-CDR", "(খ) সাইক্লিন-CDK-MPF", "(গ) p53", "(ঘ) p27"]),
    ("১৩", "কোষের অনিয়ন্ত্রিত বৃদ্ধি বা বিভাজনের ফলে কোনটি হতে পারে?",
     ["(ক) Oncogenesis", "(খ) Necrosis", "(গ) Metastasis", "(ঘ) Apoptosis"]),
    ("১৪", "কোষের প্রোগ্রামড মৃত্যু (Programmed cell death) কী?",
     ["(ক) নেক্রোসিস", "(খ) অ্যাপোপটোসিস", "(গ) অটোফ্যাজি", "(ঘ) মাইটোসিস"]),
    ("১৫", "মিয়োসিসে ক্রসিং ওভার কোন উপপর্যায়ে ঘটে?",
     ["(ক) লেপ্টোটিন", "(খ) জাইগোটিন", "(গ) প্যাকাইটিন", "(ঘ) ডায়াকাইনেসিস"]),
    ("১৬", "মিয়োসিস-I এর কোন উপ-পর্যায়ে সমসংস্থ ক্রোমোজোমের জোড় বাঁধা ঘটে?",
     ["(ক) লেপ্টোটিন", "(খ) জাইগোটিন", "(গ) প্যাকাইটিন", "(ঘ) ডায়াকাইনেসিস"]),
    ("১৭", "মিয়োসিস-I এর কোন উপ-পর্যায়ে কায়াজমা সৃষ্টি/দৃশ্যমান হয়?",
     ["(ক) লেপ্টোটিন", "(খ) জাইগোটিন", "(গ) ডিপ্লোটিন", "(ঘ) ডায়াকাইনেসিস"]),
    ("১৮", "মিয়োসিস কোষ বিভাজন কোথায় ঘটে?",
     ["(ক) দেহকোষে", "(খ) জনন মাতৃকোষে", "(গ) স্নায়ুকোষে", "(ঘ) পেশিকোষে"]),
    ("১৯", "কোন পর্যায়ে ক্রোমোজোমের সর্বাধিক ঘনীভবন দেখা যায়?",
     ["(ক) প্রোফেজ", "(খ) মেটাফেজ", "(গ) অ্যানাফেজ", "(ঘ) টেলোফেজ"]),
    ("২০", "একটি মাইটোসিস বিভাজনে ২টি অপত্য কোষ সৃষ্টি হলে ২৮টি মাতৃকোষের বিভাজনে মোট কতটি অপত্য কোষ হবে?",
     ["(ক) ৭টি", "(খ) ২১টি", "(গ) ৪২টি", "(ঘ) ৫৬টি"]),
]

def build_presentation(canvas_w, canvas_h, filename):
    prs = Presentation()
    prs.slide_width = Inches(canvas_w)
    prs.slide_height = Inches(canvas_h)
    blank_layout = prs.slide_layouts[6]

    def apply_bg(slide):
        if os.path.exists(BG_MASTER_PATH):
            slide.shapes.add_picture(BG_MASTER_PATH, Inches(0), Inches(0), Inches(canvas_w), Inches(canvas_h))
        else:
            bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(canvas_w), Inches(canvas_h))
            bg.fill.solid()
            bg.fill.fore_color.rgb = COLOR_BG
            bg.line.fill.background()

    def add_brand_header(slide):
        if os.path.exists(LOGO_PATH):
            slide.shapes.add_picture(LOGO_PATH, Inches(2.40), Inches(1.10), Inches(1.75), Inches(1.75))
        
        brand_box = slide.shapes.add_textbox(Inches(4.40), Inches(1.05), Inches(12.0), Inches(1.80))
        tf = brand_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        
        p1 = tf.paragraphs[0]
        p1.text = "pepar"
        p1.font.name = FONT_ENGLISH
        p1.font.size = FONT_SIZE_BRAND_MAIN
        p1.font.bold = True
        p1.font.color.rgb = COLOR_WHITE
        p1.space_after = Pt(2.0)
        
        p2 = tf.add_paragraph()
        p2.text = "ACADEMY"
        p2.font.name = FONT_ENGLISH
        p2.font.size = FONT_SIZE_BRAND_SUB
        p2.font.bold = True
        p2.font.color.rgb = COLOR_CYAN

    def add_footer(slide, current_counter, total_topics=28):
        footer_y = Inches(canvas_h - 1.70)
        
        footer_box = slide.shapes.add_textbox(Inches(2.40), footer_y, Inches(26.0), Inches(1.10))
        tf = footer_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.text = "Pepar Learning Ecosystem • HSC & Admission Smart Biology Series"
        p.font.name = FONT_BENGALI
        p.font.size = FONT_SIZE_FOOTER
        p.font.color.rgb = COLOR_MUTED

        counter_box = slide.shapes.add_textbox(Inches(canvas_w - 9.40), footer_y, Inches(7.0), Inches(1.10))
        tf2 = counter_box.text_frame
        tf2.word_wrap = True
        tf2.margin_left = tf2.margin_top = tf2.margin_right = tf2.margin_bottom = 0
        p2 = tf2.paragraphs[0]
        p2.alignment = PP_ALIGN.RIGHT
        p2.text = f"{current_counter:02d} / {total_topics:02d}"
        p2.font.name = FONT_ENGLISH
        p2.font.size = FONT_SIZE_COUNTER
        p2.font.bold = True
        p2.font.color.rgb = COLOR_CYAN

    def add_cover():
        slide = prs.slides.add_slide(blank_layout)
        apply_bg(slide)
        
        logo_top  = Inches(canvas_h * 0.140)
        logo_size = Inches(canvas_h * 0.100)
        logo_left = Inches(canvas_w * 0.060)
        
        if os.path.exists(LOGO_PATH):
            slide.shapes.add_picture(LOGO_PATH, logo_left, logo_top, logo_size, logo_size)
        
        brand_left = logo_left + logo_size + Inches(0.40)
        brand_box  = slide.shapes.add_textbox(brand_left, logo_top - Inches(0.05), Inches(18.0), logo_size + Inches(0.50))
        tf = brand_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        p1 = tf.paragraphs[0]
        p1.text = "pepar"
        p1.font.name = FONT_ENGLISH
        p1.font.size = Pt(76.0)
        p1.font.bold = True
        p1.font.color.rgb = COLOR_WHITE
        p2 = tf.add_paragraph()
        p2.text = "SMART STUDY ECOSYSTEM"
        p2.font.name = FONT_ENGLISH
        p2.font.size = Pt(26.0)
        p2.font.bold = True
        p2.font.color.rgb = COLOR_CYAN
        
        title_top  = Inches(canvas_h * 0.325)
        title_left = Inches(canvas_w * 0.059)
        title_w    = Inches(canvas_w * 0.520)
        title_h    = Inches(canvas_h * 0.550)
        
        title_box = slide.shapes.add_textbox(title_left, title_top, title_w, title_h)
        tf_t = title_box.text_frame
        tf_t.word_wrap = True
        tf_t.margin_left = tf_t.margin_top = tf_t.margin_right = tf_t.margin_bottom = 0
        
        p_kicker = tf_t.paragraphs[0]
        p_kicker.text = "HSC BIOLOGY 1ST PAPER • CHAPTER 3"
        p_kicker.font.name = FONT_ENGLISH
        p_kicker.font.size = Pt(28.0)
        p_kicker.font.bold = True
        p_kicker.font.color.rgb = COLOR_AMBER
        p_kicker.space_after = Pt(22.0)
        
        p_main1 = tf_t.add_paragraph()
        p_main1.space_after = Pt(4.0)
        
        run1_1 = p_main1.add_run()
        run1_1.text = "কোষ বিভাজন: "
        run1_1.font.name = FONT_BENGALI
        run1_1.font.size = Pt(114.0)
        run1_1.font.bold = True
        run1_1.font.color.rgb = COLOR_WHITE
        
        run1_2 = p_main1.add_run()
        run1_2.text = "রিভিশন ও"
        run1_2.font.name = FONT_BENGALI
        run1_2.font.size = Pt(114.0)
        run1_2.font.bold = True
        run1_2.font.color.rgb = COLOR_CYAN
        
        p_main2 = tf_t.add_paragraph()
        p_main2.space_after = Pt(42.0)
        
        run2_1 = p_main2.add_run()
        run2_1.text = "MCQ মাস্টারক্লাস"
        run2_1.font.name = FONT_BENGALI
        run2_1.font.size = Pt(114.0)
        run2_1.font.bold = True
        run2_1.font.color.rgb = RGBColor(255, 69, 0)
        
        p_mentor = tf_t.add_paragraph()
        p_mentor.text = "Lead Biology Mentor: Noman | Pepar Smart Study Ecosystem"
        p_mentor.font.name = FONT_ENGLISH
        p_mentor.font.size = Pt(26.0)
        p_mentor.font.bold = True
        p_mentor.font.color.rgb = COLOR_CYAN
        
        # Starting Panda Slide Mascot
        po_size = Inches(canvas_h * 0.650)
        po_top  = Inches(canvas_h * 0.160)
        po_left = Inches(canvas_w - (canvas_h * 0.650) - (canvas_w * 0.040))
        
        if os.path.exists(PO_SINGLE_IMG):
            slide.shapes.add_picture(PO_SINGLE_IMG, po_left, po_top, po_size, po_size)

    def add_professional_slide(topic_num, total_topics, b_title, bullets):
        """
        Clean, executive-grade text-only slide with zero images or funny elements.
        Full-width floating typography on pitch obsidian canvas.
        """
        slide = prs.slides.add_slide(blank_layout)
        apply_bg(slide)
        add_brand_header(slide)
        add_footer(slide, topic_num, total_topics)
        
        # Main Title
        title_box = slide.shapes.add_textbox(Inches(2.40), Inches(3.35), Inches(canvas_w - 4.80), Inches(1.80))
        tf_title = title_box.text_frame
        tf_title.word_wrap = True
        tf_title.margin_left = tf_title.margin_top = tf_title.margin_right = tf_title.margin_bottom = 0
        
        p_t = tf_title.paragraphs[0]
        if isinstance(b_title, list):
            for txt, clr in b_title:
                run = p_t.add_run()
                run.text = txt
                run.font.name = FONT_BENGALI
                run.font.size = FONT_SIZE_MAIN_TITLE # 96pt
                run.font.bold = True
                run.font.color.rgb = clr
        else:
            run = p_t.add_run()
            run.text = b_title
            run.font.name = FONT_BENGALI
            run.font.size = FONT_SIZE_MAIN_TITLE
            run.font.bold = True
            run.font.color.rgb = COLOR_WHITE

        # Full-Width Clean Content Area
        t_box = slide.shapes.add_textbox(Inches(2.40), Inches(5.60), Inches(canvas_w - 4.80), Inches(13.50))
        tf = t_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        
        for idx, bullet in enumerate(bullets):
            p_b = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p_b.space_after = Pt(42.0)
            p_b.line_spacing = 1.35
            
            # Support bold highlighted prefix if colon exists
            if ":" in bullet:
                parts = bullet.split(":", 1)
                r_head = p_b.add_run()
                r_head.text = parts[0] + ":"
                r_head.font.name = FONT_BENGALI
                r_head.font.size = FONT_SIZE_BODY_BULLET
                r_head.font.bold = True
                r_head.font.color.rgb = COLOR_CYAN
                
                r_body = p_b.add_run()
                r_body.text = parts[1]
                r_body.font.name = FONT_BENGALI
                r_body.font.size = FONT_SIZE_BODY_BULLET
                r_body.font.color.rgb = COLOR_TEXT_LIGHT
            else:
                r_body = p_b.add_run()
                r_body.text = bullet
                r_body.font.name = FONT_BENGALI
                r_body.font.size = FONT_SIZE_BODY_BULLET
                r_body.font.color.rgb = COLOR_TEXT_LIGHT

    def add_mcq_slide(topic_num, total_topics, q_num_bn, question_text, options):
        """
        Dedicated MCQ slide layout:
        - Question at top (bold, huge, crystal clear)
        - 4 options (ক, খ, গ, ঘ) cleanly stacked below in serial order
        """
        slide = prs.slides.add_slide(blank_layout)
        apply_bg(slide)
        add_brand_header(slide)
        add_footer(slide, topic_num, total_topics)

        # Top Kicker Title: "MCQ প্র্যাকটিস • প্রশ্ন ০১"
        title_box = slide.shapes.add_textbox(Inches(2.40), Inches(3.25), Inches(canvas_w - 4.80), Inches(1.40))
        tf_title = title_box.text_frame
        tf_title.word_wrap = True
        tf_title.margin_left = tf_title.margin_top = tf_title.margin_right = tf_title.margin_bottom = 0
        p_t = tf_title.paragraphs[0]
        
        r1 = p_t.add_run()
        r1.text = "MCQ প্র্যাকটিস • "
        r1.font.name = FONT_BENGALI
        r1.font.size = Pt(64.0)
        r1.font.bold = True
        r1.font.color.rgb = COLOR_AMBER
        
        r2 = p_t.add_run()
        r2.text = f"প্রশ্ন {q_num_bn}"
        r2.font.name = FONT_BENGALI
        r2.font.size = Pt(64.0)
        r2.font.bold = True
        r2.font.color.rgb = COLOR_CYAN

        # 1. Question at Top (Below Header)
        q_box = slide.shapes.add_textbox(Inches(2.40), Inches(5.00), Inches(canvas_w - 4.80), Inches(3.40))
        tf_q = q_box.text_frame
        tf_q.word_wrap = True
        tf_q.margin_left = tf_q.margin_top = tf_q.margin_right = tf_q.margin_bottom = 0
        
        p_q = tf_q.paragraphs[0]
        p_q.line_spacing = 1.25
        
        rq_num = p_q.add_run()
        rq_num.text = f"{q_num_bn}। "
        rq_num.font.name = FONT_BENGALI
        rq_num.font.size = Pt(74.0)
        rq_num.font.bold = True
        rq_num.font.color.rgb = COLOR_CYAN
        
        rq_txt = p_q.add_run()
        rq_txt.text = question_text
        rq_txt.font.name = FONT_BENGALI
        rq_txt.font.size = Pt(74.0)
        rq_txt.font.bold = True
        rq_txt.font.color.rgb = COLOR_WHITE

        # 2. 4 Options Below in a Clean Serial Stack
        opt_top = Inches(9.10) if len(question_text) < 70 else Inches(9.70)
        opt_box = slide.shapes.add_textbox(Inches(3.20), opt_top, Inches(canvas_w - 6.40), Inches(9.50))
        tf_o = opt_box.text_frame
        tf_o.word_wrap = True
        tf_o.margin_left = tf_o.margin_top = tf_o.margin_right = tf_o.margin_bottom = 0

        for idx, opt in enumerate(options):
            p_o = tf_o.paragraphs[0] if idx == 0 else tf_o.add_paragraph()
            p_o.space_after = Pt(42.0)
            p_o.line_spacing = 1.25
            
            prefix = opt[:4]
            rest = opt[4:]
            
            ro_pre = p_o.add_run()
            ro_pre.text = prefix
            ro_pre.font.name = FONT_BENGALI
            ro_pre.font.size = Pt(60.0)
            ro_pre.font.bold = True
            ro_pre.font.color.rgb = COLOR_CYAN
            
            ro_txt = p_o.add_run()
            ro_txt.text = rest
            ro_txt.font.name = FONT_BENGALI
            ro_txt.font.size = Pt(60.0)
            ro_txt.font.color.rgb = COLOR_TEXT_LIGHT

    total_topics = 28

    # SLIDE 01: COVER SLIDE (Starting Panda Slide)
    add_cover()

    # SLIDE 02: AGENDA ROADMAP
    add_professional_slide(
        topic_num=1, total_topics=total_topics,
        b_title=[("আজকের ক্লাসের ", COLOR_WHITE), ("মূল আলোচ্যসূচি", COLOR_CYAN)],
        bullets=[
            "• ক্রসিং ওভার: নন-সিস্টার ক্রোমাটিডের জিন বিনিময় প্রক্রিয়া ও তাৎপর্য।",
            "• মাইটোসিস: সমীকরণিক বিভাজনের মূল বৈশিষ্ট্য ও পর্যায়সমূহ।",
            "• মিয়োসিস: হ্রাসমূলক বিভাজন ও প্রোফেজ-১ এর ৫টি উপপর্যায়।",
            "• তুলনামূলক বিশ্লেষণ: মাইটোসিস বনাম মিয়োসিসের পার্থক্য ছক।",
            "• MCQ অনুশীলন: বোর্ড ও মেডিকেল ভর্তি পরীক্ষার টপ ২০টি প্রশ্ন সমাধান।"
        ]
    )

    # SLIDE 03: CROSSING OVER MECHANISM
    add_professional_slide(
        topic_num=2, total_topics=total_topics,
        b_title=[("ক্রসিং ওভার: ", COLOR_WHITE), ("মৌলিক ধারণা ও ", COLOR_ROSE), ("মেকানিজম", COLOR_CYAN)],
        bullets=[
            "• সংজ্ঞা: প্রোফেজ-১ এর প্যাকাইটিন উপপর্যায়ে সমসংস্থ ক্রোমোজোমের দুটি নন-সিস্টার ক্রোমাটিডের মধ্যে অংশের বিনিময়।",
            "• কায়াজমা গঠন: ক্রসিং ওভারের ফলে দুটি নন-সিস্টার ক্রোমাটিডের মধ্যে X-আকৃতির মিলনস্থল (Chiasma) সৃষ্টি হয়।",
            "• এনজাইমের ভূমিকা: এন্ডোনিউক্লিয়েজ এনজাইম ক্রোমাটিড কর্তন করে এবং লাইগেজ এনজাইম বিপরীত প্রান্ত জোড়া লাগায়।"
        ]
    )

    # SLIDE 04: CROSSING OVER IMPORTANCE
    add_professional_slide(
        topic_num=3, total_topics=total_topics,
        b_title=[("ক্রসিং ওভারের গুরুত্ব: ", COLOR_WHITE), ("জিনগত বৈচিত্র্য ও ", COLOR_EMERALD), ("নতুন প্রকরণ", COLOR_AMBER)],
        bullets=[
            "• নতুন জিন সমন্বয়: ক্রোমোজোমে জিনের নতুন বিন্যাস (Genetic Recombination) ঘটে, ফলে অপত্যে নতুন বৈশিষ্ট্য আসে।",
            "• বৈচিত্র্য ও বিবর্তন: জীবের মধ্যে বৈশিষ্ট্যগত প্রকরণ (Variation) সৃষ্টি করে জৈব অভিব্যক্তিতে ভূমিকা রাখে।",
            "• প্রজননবিদ্যায় প্রয়োগ: কাঙ্ক্ষিত উন্নত জাতের ফসল ও প্রাণীর জাত উদ্ভাবনে ক্রসিং ওভারের অবদান অপরিসীম।"
        ]
    )

    # SLIDE 05: MITOSIS ESSENTIALS
    add_professional_slide(
        topic_num=4, total_topics=total_topics,
        b_title=[("মাইটোসিস: ", COLOR_WHITE), ("সমীকরণিক বিভাজনের ", COLOR_CYAN), ("মূল বৈশিষ্ট্য", COLOR_EMERALD)],
        bullets=[
            "• অপত্য কোষ সৃষ্টি: ১টি মাতৃকোষের বিভাজনের ফলে হুবহু সমগুণসম্পন্ন ২টি অপত্য কোষ সৃষ্টি হয়।",
            "• ক্রোমোজোম সংখ্যা: অপত্য কোষে ক্রোমোজোম সংখ্যা মাতৃকোষের সম্পূর্ণ সমান (2n ➔ 2n) ও অপরিবর্তিত থাকে।",
            "• জৈবিক ভূমিকা: বহুকোষী জীবের দৈহিক বৃদ্ধি, ক্ষয়পূরণ ও কোষের সংখ্যা বৃদ্ধিতে মাইটোসিস অপরিহার্য।"
        ]
    )

    # SLIDE 06: MITOSIS 4 STAGES
    add_professional_slide(
        topic_num=5, total_topics=total_topics,
        b_title=[("মাইটোসিসের ", COLOR_WHITE), ("পর্যায়ক্রমিক ধাপসমূহ", COLOR_AMBER)],
        bullets=[
            "• প্রোফেজ: জলবিয়োজনের মাধ্যমে ক্রোমোজোম ঘনীভূত, খাটো ও স্পষ্ট হয় (সবচেয়ে দীর্ঘস্থায়ী পর্যায়)।",
            "• মেটাফেজ: ক্রোমোজোমগুলো কোষের বিষুবীয় অঞ্চলে সারিবদ্ধ হয় এবং সর্বাধিক ঘনীভবন দেখা যায়।",
            "• অ্যানাফেজ: সেন্ট্রোমিয়ার বিভক্ত হয়ে ক্রোমাটিডগুলো বিপরীত মেরুর দিকে সরে যায় (V, L, J, I আকৃতি)।",
            "• টেলোফেজ ও সাইটোকাইনেসিস: দুই মেরুতে নতুন নিউক্লিয়াস গঠিত হয় এবং শেষে সাইটোপ্লাজম বিভক্ত হয়।"
        ]
    )

    # SLIDE 07: MEIOSIS ESSENTIALS & PROPHASE-I
    add_professional_slide(
        topic_num=6, total_topics=total_topics,
        b_title=[("মিয়োসিস: ", COLOR_WHITE), ("হ্রাসমূলক বিভাজন ও ", COLOR_ROSE), ("প্রোফেজ-১", COLOR_CYAN)],
        bullets=[
            "• মূল বৈশিষ্ট্য: ধারাবাহিক ২টি নিউক্লিয়ার বিভাজনের মাধ্যমে ১টি মাতৃকোষ থেকে অর্ধেক ক্রোমোজোমযুক্ত (n) ৪টি অপত্য কোষ তৈরি হয়।",
            "• পৃথকীকরণ: মিয়োসিস-I এ সমসংস্থ ক্রোমোজোম পৃথক হয়; মিয়োসিস-II এ সিস্টার ক্রোমাটিড পৃথক হয়।",
            "• প্রোফেজ-১ এর ৫টি উপপর্যায়: লেপ্টোটিন (সরু সুতা) ➔ জাইগোটিন (জোড় বাঁধা) ➔ প্যাকাইটিন (ক্রসিং ওভার) ➔ ডিপ্লোটিন (কায়াজমা) ➔ ডায়াকাইনেসিস।"
        ]
    )

    # SLIDE 08: MITOSIS VS MEIOSIS COMPARISON
    add_professional_slide(
        topic_num=7, total_topics=total_topics,
        b_title=[("মাইটোসিস বনাম মিয়োসিস: ", COLOR_WHITE), ("তুলনামূলক পার্থক্য", COLOR_CYAN)],
        bullets=[
            "• বিভাজন ও অপত্য কোষ: মাইটোসিসে ১ বার বিভাজনে ২টি সমান কোষ; মিয়োসিসে ২ বার বিভাজনে ৪টি অর্ধেক কোষ তৈরি হয়।",
            "• ক্রোমোজোম সংখ্যা: মাইটোসিসে অপরিবর্তিত (2n ➔ 2n) থাকে; মিয়োসিসে মাতৃকোষের অর্ধেক (2n ➔ n) হয়।",
            "• সাইন্যাপসিস ও ক্রসিং ওভার: মাইটোসিসে ঘটে না; মিয়োসিস-I এর প্রোফেজ-I (জাইগোটিন ও প্যাকাইটিন)-এ ঘটে।",
            "• জিনগত বৈচিত্র্য: মাইটোসিসে সৃষ্টি হয় না; মিয়োসিসে জিনগত বৈচিত্র্য ও নতুন প্রকরণ সৃষ্টি হয়।"
        ]
    )

    # SLIDES 09 - 28: 20 SERIAL MCQS (ONE QUESTION PER SLIDE, TOP QN + BELOW 4 OPTIONS)
    for idx, (q_num_bn, q_text, opts) in enumerate(MCQS, start=8):
        add_mcq_slide(
            topic_num=idx,
            total_topics=total_topics,
            q_num_bn=q_num_bn,
            question_text=q_text,
            options=opts
        )

    # SLIDE 29: FINAL EXAM RECAP & OUTRO
    add_professional_slide(
        topic_num=28, total_topics=total_topics,
        b_title=[("কোষ বিভাজন অধ্যায়: ", COLOR_WHITE), ("ফাইনাল এক্সাম রিক্যাপ", COLOR_EMERALD)],
        bullets=[
            "• মাইটোসিস: দেহকোষের বৃদ্ধি, 2n ➔ 2n, প্রোফেজ দীর্ঘস্থায়ী, মেটাফেজে সর্বাধিক ঘনীভবন, অ্যানাফেজে V, L, J, I আকৃতি।",
            "• মিয়োসিস: জনন মাতৃকোষ, 2n ➔ n, জাইগোটিনে সাইন্যাপসিস, প্যাকাইটিনে ক্রসিং ওভার এবং ডিপ্লোটিনে কায়াজমা।",
            "• কোষচক্র ও নিয়ন্ত্রণ: S দশায় DNA প্রতিলিপি, p53 প্রোটিন অনিয়ন্ত্রিত বিভাজন রোধ করে, প্রোগ্রামড সেল ডেথ হলো অ্যাপোপটোসিস।"
        ]
    )

    os.makedirs(OUT_DIR_1, exist_ok=True)
    os.makedirs(OUT_DIR_2, exist_ok=True)

    file_1 = os.path.join(OUT_DIR_1, filename)
    file_2 = os.path.join(OUT_DIR_2, filename)
    
    prs.save(file_1)
    prs.save(file_2)
    print(f"Generated {filename} ({len(prs.slides)} slides, {canvas_w}x{canvas_h} inches)")
    return file_1

if __name__ == "__main__":
    build_presentation(40.0, 22.5, "Cell_Division_Class_04_MCQ_Masterclass_40x22.5.pptx")
    build_presentation(40.0, 20.5, "Cell_Division_Class_04_MCQ_Masterclass_40x20.5.pptx")
    build_presentation(40.0, 22.5, "Cell_Division_Class_04_MCQ_Masterclass.pptx")
