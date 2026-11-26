#!/usr/bin/env python3
"""
Generate Pepar Academic Biology Masterclass Deck: Meiosis (হ্রাসমূলক বিভাজন)
Format: Studio Canvas 40.0" x 22.5" (Exact 3.0x Scale of 16:9 Widescreen) & 40.0" x 20.5"
Design Standard: Inherited from pepar-class-slide-design + NOMAN_SLIDE_DESIGN.md

Visual Architecture:
- EXACT 3D Educational Animations on pure black background:
  * 01_leptotene_bouquet_3d.jpg (Bouquet stage with glowing chromosomes tied like flowers)
  * 02_zygotene_synapsis_zipper_3d.jpg (Homologous hugging with Synaptonemal Complex zipper)
  * 03_pachytene_crossing_over_swap_3d.jpg (Crossing over with Endonuclease scissors & Ligase glue)
  * 04_diplotene_chiasma_repulsion_3d.jpg (Repulsion & Terminalization at X Chiasma)
  * 05_anaphase1_vs_anaphase2_centromere_3d.jpg (Anaphase-I intact vs Anaphase-II centromere split POP!)
  * 06_interkinesis_no_dna_replication_3d.jpg (Cell chef sipping ATP tea with locked DNA vault)
  * 07_meiosis_4_unique_gametes_diversity_3d.jpg (1 diploid mother with 4 jumping unique haploid baby cells)
- EXACT 5 Cytology Diagrams from Noman's Doc:
  * meiosis_doc_img_01.png (চিত্র: লেপ্টোটিন ও জাইগোটিন)
  * meiosis_doc_img_02.png (চিত্র: প্যাকাইটিন ও ডিপ্লোটিন)
  * meiosis_doc_img_03.png (চিত্র: ডায়াকাইনেসিস ও মেটাফেজ-I)
  * meiosis_doc_img_04.png (চিত্র: অ্যানাফেজ-I ও টেলোফেজ-I)
  * meiosis_doc_img_05.png (চিত্র: মিয়োসিস-II-এর পর্যায়সমূহ)
- Single Po Mascot on Cover Slide ONLY (No po anywhere else).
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
COLOR_EMERALD       = RGBColor(52, 211, 153)  # #34D399 (Growth, Genetic Diversity, Exam Focus)
COLOR_ROSE          = RGBColor(244, 114, 182) # #F472B6 (Meiosis Reduction, Chiasma, Crossing Over)

FONT_BENGALI = "Hind Siliguri"
FONT_ENGLISH = "Hind Siliguri"

# --- SCALED TYPOGRAPHY TOKENS (3.0x SCALE) ---
FONT_SIZE_MAIN_TITLE  = Pt(96.0) # 32pt * 3.0
FONT_SIZE_SUBTITLE    = Pt(36.0) # 12pt * 3.0
FONT_SIZE_SUBHEAD     = Pt(72.0) # 24pt * 3.0
FONT_SIZE_BODY_BULLET = Pt(54.0) # 18pt * 3.0
FONT_SIZE_CAPTION     = Pt(30.0) # 10pt * 3.0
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

# 3D Educational Animation Paths
ANIM_DIR       = os.path.join(WORKSPACE_ROOT, "assets/animations")
ANIM_BOUQUET   = os.path.join(ANIM_DIR, "01_leptotene_bouquet_3d.jpg")
ANIM_SYNAPSIS  = os.path.join(ANIM_DIR, "02_zygotene_synapsis_zipper_3d.jpg")
ANIM_CROSSING  = os.path.join(ANIM_DIR, "03_pachytene_crossing_over_swap_3d.jpg")
ANIM_CHIASMA   = os.path.join(ANIM_DIR, "04_diplotene_chiasma_repulsion_3d.jpg")
ANIM_ANAPHASE  = os.path.join(ANIM_DIR, "05_anaphase1_vs_anaphase2_centromere_3d.jpg")
ANIM_INTERKIN  = os.path.join(ANIM_DIR, "06_interkinesis_no_dna_replication_3d.jpg")
ANIM_GAMETES   = os.path.join(ANIM_DIR, "07_meiosis_4_unique_gametes_diversity_3d.jpg")
ANIM_SHRINKRAY = os.path.join(ANIM_DIR, "08_farmer_moore_meiosis_shrinkray_3d.jpg")
ANIM_PUZZLE    = os.path.join(ANIM_DIR, "09_chromosome_constancy_puzzle_3d.jpg")
ANIM_EQUATOR   = os.path.join(ANIM_DIR, "10_metaphase1_equator_dance_line_3d.jpg")
ANIM_TUG       = os.path.join(ANIM_DIR, "11_anaphase1_polar_tug_of_war_3d.jpg")
ANIM_POP       = os.path.join(ANIM_DIR, "12_meiosis2_sister_chromatids_pop_3d.jpg")
ANIM_ROADMAP   = os.path.join(ANIM_DIR, "13_agenda_meiosis_hiker_roadmap_3d.jpg")
ANIM_PIZZA     = os.path.join(ANIM_DIR, "14_definition_pizza_kitchen_2n_to_n_3d.jpg")
ANIM_CENTRIOLE = os.path.join(ANIM_DIR, "15_leptotene_zygotene_centriole_launchers_3d.jpg")
ANIM_BOYBAND   = os.path.join(ANIM_DIR, "16_pachytene_diplotene_tetrad_boyband_3d.jpg")

# Docx Extracted Diagrams
DOC_IMG_DIR    = os.path.join(WORKSPACE_ROOT, "contents/Class_02_Meiosis_Mastery/extracted_meiosis_doc_images")
DOC_IMG_1      = os.path.join(DOC_IMG_DIR, "meiosis_doc_img_01.png") # Leptotene & Zygotene
DOC_IMG_2      = os.path.join(DOC_IMG_DIR, "meiosis_doc_img_02.png") # Pachytene & Diplotene
DOC_IMG_3      = os.path.join(DOC_IMG_DIR, "meiosis_doc_img_03.png") # Diakinesis & Metaphase-I
DOC_IMG_4      = os.path.join(DOC_IMG_DIR, "meiosis_doc_img_04.png") # Anaphase-I & Telophase-I
DOC_IMG_5      = os.path.join(DOC_IMG_DIR, "meiosis_doc_img_05.png") # Meiosis-II All Stages

OUTPUT_DIR     = os.path.join(WORKSPACE_ROOT, "contents/Class_02_Meiosis_Mastery")

def build_presentation(canvas_w, canvas_h, output_filename):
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

    def add_footer(slide, current_counter, total_topics=16):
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
        
        # Exact proportional geometry derived from target screenshot (1024x577)
        # 1. Top-Left Brand Logo & Ecosystem (Rows 14.0% to 23.9%, Cols 7.7% to 29.1%)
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
        
        # 2. Main Title Stack (Rows 32.6% to 69.0%, Cols 5.9% to 44.2%)
        title_top  = Inches(canvas_h * 0.325)
        title_left = Inches(canvas_w * 0.059)
        title_w    = Inches(canvas_w * 0.500)
        title_h    = Inches(canvas_h * 0.550)
        
        title_box = slide.shapes.add_textbox(title_left, title_top, title_w, title_h)
        tf_t = title_box.text_frame
        tf_t.word_wrap = True
        tf_t.margin_left = tf_t.margin_top = tf_t.margin_right = tf_t.margin_bottom = 0
        
        # Kicker: HSC BIOLOGY 1ST PAPER • CHAPTER 2
        p_kicker = tf_t.paragraphs[0]
        p_kicker.text = "HSC BIOLOGY 1ST PAPER • CHAPTER 2"
        p_kicker.font.name = FONT_ENGLISH
        p_kicker.font.size = Pt(28.0)
        p_kicker.font.bold = True
        p_kicker.font.color.rgb = COLOR_AMBER
        p_kicker.space_after = Pt(22.0)
        
        # Main Title Line 1: "মিয়োসিস: " (White) + "হ্রাসমূলক" (Cyan)
        p_main1 = tf_t.add_paragraph()
        p_main1.space_after = Pt(4.0)
        
        run1_1 = p_main1.add_run()
        run1_1.text = "মিয়োসিস: "
        run1_1.font.name = FONT_BENGALI
        run1_1.font.size = Pt(114.0)
        run1_1.font.bold = True
        run1_1.font.color.rgb = COLOR_WHITE
        
        run1_2 = p_main1.add_run()
        run1_2.text = "হ্রাসমূলক"
        run1_2.font.name = FONT_BENGALI
        run1_2.font.size = Pt(114.0)
        run1_2.font.bold = True
        run1_2.font.color.rgb = COLOR_CYAN
        
        # Main Title Line 2: "কোষ বিভাজন" (Vibrant Orange-Coral #FF4500)
        p_main2 = tf_t.add_paragraph()
        p_main2.space_after = Pt(42.0)
        
        run2_1 = p_main2.add_run()
        run2_1.text = "কোষ বিভাজন"
        run2_1.font.name = FONT_BENGALI
        run2_1.font.size = Pt(114.0)
        run2_1.font.bold = True
        run2_1.font.color.rgb = RGBColor(255, 69, 0) # Vibrant Orange-Red / Coral
        
        # Mentor line: Lead Biology Mentor: Noman | Pepar Smart Study Ecosystem (Zero English subtitle)
        p_mentor = tf_t.add_paragraph()
        p_mentor.text = "Lead Biology Mentor: Noman | Pepar Smart Study Ecosystem"
        p_mentor.font.name = FONT_ENGLISH
        p_mentor.font.size = Pt(26.0)
        p_mentor.font.bold = True
        p_mentor.font.color.rgb = COLOR_CYAN
        
        # 3. Single Po Mascot with "Hi" on Right (Rows 10% to 75%, Cols 58% to 92%)
        po_size = Inches(canvas_h * 0.650)
        po_top  = Inches(canvas_h * 0.160)
        po_left = Inches(canvas_w - (canvas_h * 0.650) - (canvas_w * 0.040))
        
        if os.path.exists(PO_SINGLE_IMG):
            slide.shapes.add_picture(PO_SINGLE_IMG, po_left, po_top, po_size, po_size)

    def add_split(topic_num, total_topics, b_title, bullets, 
                  img_path=None, caption="", accent_color=COLOR_CYAN, layout="LEFT"):
        slide = prs.slides.add_slide(blank_layout)
        apply_bg(slide)
        add_brand_header(slide)
        add_footer(slide, topic_num, total_topics)
        
        # Slide Title: Increased gap from logo (Top = 3.35") with multi-colored keyword emphasis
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

        # Geometry: Generous breathing room between header and content
        text_w = Inches(17.60)
        vis_w  = Inches(17.20)
        content_top = Inches(5.50)
        content_h   = Inches(13.20)
        
        if layout == "LEFT":
            text_x = Inches(2.40)
            vis_x  = Inches(canvas_w - 19.60)
        else:
            vis_x  = Inches(2.40)
            text_x = Inches(canvas_w - 20.00)

        # 1. Text Box (Pure floating bullets - Zero subheaders or small text!)
        t_box = slide.shapes.add_textbox(text_x, content_top, text_w, content_h)
        tf = t_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        
        for idx, b in enumerate(bullets):
            p_b = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p_b.text = b
            p_b.font.name = FONT_BENGALI
            p_b.font.size = Pt(56.0) # Elevated readable size
            p_b.font.color.rgb = COLOR_TEXT_LIGHT
            p_b.space_after = Pt(36.0)
            p_b.line_spacing = 1.30

        # 2. Visual / Diagram Box (Expanded aesthetic fill)
        if img_path and os.path.exists(img_path):
            vis_h = Inches(11.20)
            slide.shapes.add_picture(img_path, vis_x, content_top, vis_w, vis_h)
            
            # Caption Box below image
            if caption:
                cap_box = slide.shapes.add_textbox(vis_x, Inches(16.90), vis_w, Inches(1.50))
                tf_cap = cap_box.text_frame
                tf_cap.word_wrap = True
                tf_cap.margin_left = tf_cap.margin_top = tf_cap.margin_right = tf_cap.margin_bottom = 0
                p_c = tf_cap.paragraphs[0]
                p_c.alignment = PP_ALIGN.CENTER
                p_c.text = caption
                p_c.font.name = FONT_BENGALI
                p_c.font.size = Pt(28.0)
                p_c.font.color.rgb = COLOR_MUTED

    total_topics = 15

    # Slide 01: Cover Slide (with Single Po)
    add_cover()

    # Slide 02: Outline / Learning Agenda (LEFT)
    add_split(
        topic_num=1, total_topics=total_topics,
        b_title=[("কি কি শিখব ", COLOR_WHITE), ("আজকের Class এ ", COLOR_CYAN), ("আমরা?", COLOR_AMBER)],
        bullets=[
            "• মিয়োসিসের সংজ্ঞা, মৌলিক নীতি ও ক্রোমোজোম হ্রাসের কারণ।",
            "• আবিষ্কার, নামকরণ (Farmer & Moore) ও ৩টি সংঘটনকাল।",
            "• মিয়োসিস-১: প্রোফেজ-১ এর ৫টি উপপর্যায় (লেপ্টোটিন থেকে ডায়াকাইনেসিস)।",
            "• ক্রসিংওভার মেকানিজম, টেট্রাড, কায়াজমা ও টার্মিনালাইজেশন।",
            "• অ্যানাফেজ-১ বনাম অ্যানাফেজ-২ এর সেন্ট্রোমিয়ার ট্র্যাপ ও মিয়োসিস-২।"
        ],
        img_path=ANIM_ROADMAP if os.path.exists(ANIM_ROADMAP) else ANIM_GAMETES,
        caption="চিত্র: ১টি ডিপ্লয়েড মাতৃকোষ থেকে ৪টি অনন্য হ্যাপ্লয়েড গ্যামেট গন্তব্যের রোডম্যাপ [3D Render]",
        accent_color=COLOR_CYAN,
        layout="LEFT"
    )

    # Slide 03: Definition & Core Features (RIGHT)
    add_split(
        topic_num=2, total_topics=total_topics,
        b_title=[("মিয়োসিস: ", COLOR_CYAN), ("হ্রাসমূলক বিভাজন ", COLOR_ROSE), ("ও মূল নীতি", COLOR_WHITE)],
        bullets=[
            "• মিয়োসিস হলো এমন কোষবিভাজন, যেখানে একটি ডিপ্লয়েড জনন মাতৃকোষ পরপর দুবার নিউক্লিয়াস বিভাজনের মাধ্যমে চারটি অপত্য কোষ তৈরি করে।",
            "• মিয়োসিসে নিউক্লিয়াস দুবার বিভক্ত হয়, কিন্তু DNA প্রতিলিপি একবারই হয়; ফলে অপত্য কোষে ক্রোমোজোম সংখ্যা মাতৃকোষের অর্ধেক হয়।",
            "• প্রথম বিভাজনে (Meiosis-I) ক্রোমোজোম সংখ্যা অর্ধেকে নেমে আসে (Reductional division); দ্বিতীয় বিভাজনে সিস্টার ক্রোমাটিড পৃথক হয়।"
        ],
        img_path=ANIM_GAMETES,
        caption="চিত্র: ডিপ্লয়েড (2n) মাতৃকোষ থেকে ৪টি হ্যাপ্লয়েড (n) অপত্য গ্যামেট সৃষ্টির সাইটোলজি [3D Render]",
        accent_color=COLOR_CYAN,
        layout="RIGHT"
    )

    # Slide 04: Discovery & Occurrence (LEFT)
    add_split(
        topic_num=3, total_topics=total_topics,
        b_title=[("আবিষ্কার ও নামকরণ ", COLOR_AMBER), ("(Farmer & Moore) ", COLOR_CYAN), ("ও সংঘটনকাল", COLOR_WHITE)],
        bullets=[
            "• মিয়োসিস শব্দটি গ্রিক শব্দ meiosis থেকে এসেছে, যার অর্থ হ্রাস বা কমে যাওয়া।",
            "• বিভিন্ন বিজ্ঞানী মিয়োসিস পর্যবেক্ষণ ও নামকরণে অবদান রাখেন; Farmer ও Moore ১৯০৫ সালে “Meiosis” পরিভাষাটি ব্যবহার করেন।",
            "• সংঘটনকাল: টার্মিনাল মিয়োসিস (গ্যামেট গঠনের পূর্বে), স্পোরিক মিয়োসিস (স্পোর গঠনের সময়) এবং জাইগোটিক মিয়োসিস (জাইগোটে)।"
        ],
        img_path=ANIM_SHRINKRAY if os.path.exists(ANIM_SHRINKRAY) else ANIM_GAMETES,
        caption="চিত্র: ফার্মার ও মুর (১৯০৫) মেকানিজম — ৫০% হ্রাসমূলক রেপ্লিকেশন বিহীন ডিভিশন [3D Render]",
        accent_color=COLOR_AMBER,
        layout="LEFT"
    )

    # Slide 05: Biological Significance (RIGHT)
    add_split(
        topic_num=4, total_topics=total_topics,
        b_title=[("মিয়োসিসের ", COLOR_WHITE), ("পরম জৈবিক তাৎপর্য ", COLOR_EMERALD), ("ও ক্রোমোজোম সমতা", COLOR_CYAN)],
        bullets=[
            "• ক্রোমোজোম সংখ্যা ধ্রুব রাখা: গ্যামেটে ক্রোমোজোম সংখ্যা অর্ধেক করে নিষেকের মাধ্যমে প্রজাতির নির্দিষ্ট ক্রোমোজোম সংখ্যা বজায় রাখে।",
            "• জিনগত বৈচিত্র্য সৃষ্টি: ক্রসিংওভার ও ক্রোমোজোমের স্বাধীন বিন্যাসের মাধ্যমে নতুন বৈশিষ্ট্যের সমন্বয় ও বৈচিত্র্য সৃষ্টি করে।",
            "• বিবর্তন ও প্রজনন: জিনগত বৈচিত্র্য জীবের অভিযোজন ও বিবর্তনের উপাদান সরবরাহ করে যৌন প্রজননের ধারাবাহিকতা অক্ষুণ্ণ রাখে।"
        ],
        img_path=ANIM_PUZZLE if os.path.exists(ANIM_PUZZLE) else ANIM_GAMETES,
        caption="চিত্র: ২৩ + ২৩ = ৪৬ গ্যামেট পাজল — মিয়োসিস না থাকলে প্রতি প্রজন্মে ক্রোমোজোম দ্বিগুণ হয়ে যেত! [3D Render]",
        accent_color=COLOR_EMERALD,
        layout="RIGHT"
    )

    # Slide 06: Leptotene Bouquet Stage (LEFT)
    add_split(
        topic_num=5, total_topics=total_topics,
        b_title=[("প্রোফেজ-১ • ", COLOR_WHITE), ("লেপ্টোটিন ", COLOR_AMBER), ("উপপর্যায় ও ", COLOR_WHITE), ("বুকে (Bouquet)", COLOR_CYAN)],
        bullets=[
            "• লেপ্টোটিন (Leptotene): ক্রোমোজোম সরু সুতার মতো দেখা যায় এবং জলবিয়োজনের মাধ্যমে ক্রমাগত সংকুচিত ও পুরু হয়।",
            "• বুকে (Bouquet) বিন্যাস: প্রাণিকোষে ক্রোমোজোমের প্রান্তগুলো সেন্ট্রোসোমের দিকে গুচ্ছবদ্ধ হয়ে সুন্দর ফুলের তোড়ার মতো রূপ নেয়।",
            "• ক্রোমোমিয়ার (Chromomere): ক্রোমোজোমের গায়ে পুঁতির দানার মতো ক্ষুদ্র ক্ষুদ্র ক্রোমোমিয়ার স্পষ্ট দৃশ্যমান হয়।"
        ],
        img_path=ANIM_BOUQUET,
        caption="চিত্র: লেপ্টোটিন উপপর্যায়ে সেন্ট্রোসোমমুখী ক্রোমোজোমের 'বুকে' (Bouquet) বিন্যাস [3D Render]",
        accent_color=COLOR_AMBER,
        layout="LEFT"
    )

    # Slide 07: Zygotene Synapsis & Bivalent (RIGHT)
    add_split(
        topic_num=6, total_topics=total_topics,
        b_title=[("প্রোফেজ-১ • ", COLOR_WHITE), ("জাইগোটিন ", COLOR_CYAN), ("উপপর্যায় ও ", COLOR_WHITE), ("সাইন্যাপসিস", COLOR_EMERALD)],
        bullets=[
            "• সিন্যাপসিস (Synapsis): পিতা ও মাতা থেকে আসা দুটি সমসংস্থ (Homologous) ক্রোমোজোম পরস্পর জোড় বাঁধার প্রক্রিয়া।",
            "• সাইন্যাপটনেমাল কমপ্লেক্স: ক্রোমোজোমদ্বয়ের মাঝে জিপারের মতো প্রোটিন নির্মিত কাঠামো এদের ঘনিষ্ঠভাবে আবদ্ধ করে।",
            "• বাইভ্যালেন্ট (Bivalent): সিন্যাপসিসের ফলে জোড় বাঁধা প্রতিটি সমসংস্থ ক্রোমোজোম জোড়াকে বাইভ্যালেন্ট বলে (সংখ্যা = n)।"
        ],
        img_path=ANIM_SYNAPSIS,
        caption="চিত্র: জাইগোটিনে সাইন্যাপটনেমাল কমপ্লেক্স (Synaptonemal Complex) জিপার ও বাইভ্যালেন্ট [3D Render]",
        accent_color=COLOR_CYAN,
        layout="RIGHT"
    )

    # Slide 08: Pachytene & Crossing Over (LEFT)
    add_split(
        topic_num=7, total_topics=total_topics,
        b_title=[("প্রোফেজ-১ • ", COLOR_WHITE), ("প্যাকাইটিন ", COLOR_CYAN), ("ও ", COLOR_WHITE), ("ক্রসিংওভার মেকানিজম", COLOR_ROSE)],
        bullets=[
            "• টেট্রাড অবস্থা: প্রতিটি ক্রোমোজোম দুটি ক্রোমাটিডে বিভক্ত হওয়ায় বাইভ্যালেন্টে মোট চারটি ক্রোমাটিড (টেট্রাড) দেখা যায়।",
            "• এন্ডোনিউক্লিয়েজ ও লাইগেজ: এন্ডোনিউক্লিয়েজ এনজাইম নন-সিস্টার ক্রোমাটিডকে কাটে এবং লাইগেজ সমতুল্য খণ্ড জোড়া লাগায়।",
            "• ক্রসিংওভার (Crossing Over): নন-সিস্টার ক্রোমাটিডের মধ্যে এই খণ্ড বিনিময়ের ফলেই জিনগত পুনর্মিলন (Recombination) ঘটে।"
        ],
        img_path=ANIM_CROSSING,
        caption="চিত্র: প্যাকাইটিনে এন্ডোনিউক্লিয়েজ কাটিং ও লাইগেজ আঠার মাধ্যমে ক্রসিংওভার [3D Render]",
        accent_color=COLOR_ROSE,
        layout="LEFT"
    )

    # Slide 09: Diplotene Chiasma & Terminalization (RIGHT)
    add_split(
        topic_num=8, total_topics=total_topics,
        b_title=[("প্রোফেজ-১ • ", COLOR_WHITE), ("ডিপ্লোটিন ", COLOR_AMBER), ("উপপর্যায় ও ", COLOR_WHITE), ("কায়াজমা প্রান্তীয়করণ", COLOR_ROSE)],
        bullets=[
            "• বিকর্ষণ সূচনা: সমসংস্থ ক্রোমোজোমদ্বয়ের সেন্ট্রোমিয়ারের মধ্যে তীব্র বিকর্ষণ শুরু হওয়ায় তারা পরস্পর থেকে দূরে সরে যায়।",
            "• কায়াজমা (Chiasma): নন-সিস্টার ক্রোমাটিডের সংযোগস্থল এখনও 'X' আকৃতিতে যুক্ত থাকে (বহুবচনে কায়াজমাটা)।",
            "• প্রান্তীয়করণ (Terminalization): বিকর্ষণের চাপে কায়াজমা সেন্ট্রোমিয়ার থেকে ক্রমান্বয়ে ক্রোমোজোমের প্রান্তের দিকে পিছলে সরে যায়।"
        ],
        img_path=ANIM_CHIASMA,
        caption="চিত্র: ডিপ্লোটিনে হোমোলোগাস বিকর্ষণ ও কায়াজমার প্রান্তীয়করণ (Terminalization) [3D Render]",
        accent_color=COLOR_AMBER,
        layout="RIGHT"
    )

    # Slide 10: Diakinesis & Metaphase-I (LEFT)
    add_split(
        topic_num=9, total_topics=total_topics,
        b_title=[("ডায়াকাইনেসিস ", COLOR_CYAN), ("ও ", COLOR_WHITE), ("মেটাফেজ-১ ", COLOR_EMERALD), ("পর্যায়", COLOR_WHITE)],
        bullets=[
            "• ডায়াকাইনেসিস: ক্রোমোজোম সর্বোচ্চ ঘনীভূত ও খাটো হয়; নিউক্লিওলাস ও নিউক্লিয়ার এনভেলপ সম্পূর্ণ বিলুপ্ত হয়।",
            "• মেটাফেজ-১: বাইভ্যালেন্টগুলো কোষের বিষুবীয় অঞ্চলে সারিবদ্ধভাবে অবস্থান গ্রহণ করে।",
            "• সেন্ট্রোমিয়ারের অবিভক্তি: মেটাফেজ-১ এ সেন্ট্রোমিয়ার বিভক্ত হয় না; প্রতিটি ক্রোমোজোম স্পিন্ডল তন্তুর সাথে যুক্ত থেকে বিপরীত মেরুমুখী হয়।"
        ],
        img_path=ANIM_EQUATOR if os.path.exists(ANIM_EQUATOR) else ANIM_BOUQUET,
        caption="চিত্র: মেটাফেজ-১ এ বিষুবীয় রেখায় ক্রোমোজোম কোরাস লাইন — সেন্ট্রোমিয়ার বেল্ট শক্ত করে বাঁধা! [3D Render]",
        accent_color=COLOR_EMERALD,
        layout="LEFT"
    )

    # Slide 11: Anaphase-I & Telophase-I (RIGHT)
    add_split(
        topic_num=10, total_topics=total_topics,
        b_title=[("অ্যানাফেজ-১ ", COLOR_ROSE), ("(হ্রাসমূলক চলন) ", COLOR_AMBER), ("ও ", COLOR_WHITE), ("টেলোফেজ-১ ", COLOR_CYAN), ("পর্যায়", COLOR_WHITE)],
        bullets=[
            "• অ্যানাফেজ-১ (ক্রোমোজোম হ্রাস): সমসংস্থ ক্রোমোজোম জোড়া পৃথক হয়ে বিপরীত মেরুর দিকে সরে যায়; সেন্ট্রোমিয়ার বিভক্ত হয় না।",
            "• হ্যাপ্লয়েড অবস্থা: এ পর্যায়েই ক্রোমোজোম সংখ্যা ডিপ্লয়েড (2n) থেকে অর্ধেকে (n) নেমে আসে।",
            "• টেলোফেজ-১: ক্রোমোজোম দুটি বিপরীত মেরুতে পৌঁছে এবং সাইটোকাইনেসিসের মাধ্যমে দুটি হ্যাপ্লয়েড কোষ তৈরি হয়।"
        ],
        img_path=ANIM_TUG if os.path.exists(ANIM_TUG) else ANIM_GAMETES,
        caption="চিত্র: অ্যানাফেজ-১ পোলার টাগ-অব-ওয়ার — সেন্ট্রোমিয়ার না ভেঙেই ডায়াড ক্রোমোজোমের মেরুমুখী যাত্রা [3D Render]",
        accent_color=COLOR_ROSE,
        layout="RIGHT"
    )

    # Slide 12: Interkinesis - 3D ANIMATION (LEFT)
    add_split(
        topic_num=11, total_topics=total_topics,
        b_title=[("ইন্টারকাইনেসিস: ", COLOR_AMBER), ("মধ্যবর্তী বিশ্রাম পর্ব ", COLOR_WHITE), ("(No DNA Replication!)", COLOR_ROSE)],
        bullets=[
            "• সংজ্ঞা: মিয়োসিস-I ও মিয়োসিস-II-এর মধ্যবর্তী স্বল্প বিরতিকে ইন্টারকাইনেসিস বলে।",
            "• প্রোটিন সংশ্লেষণ: এ সময় পরবর্তী বিভাজনের জন্য প্রয়োজনীয় RNA ও স্পিন্ডল প্রোটিন সংশ্লেষ হতে পারে।",
            "• উচ্চ-গুরুত্বপূর্ণ সতর্কবার্তা (Exam Trap): ইন্টারকাইনেসিসে কোনো DNA-এর নতুন প্রতিলিপন বা রেপ্লিকেশন ঘটে না!"
        ],
        img_path=ANIM_INTERKIN,
        caption="চিত্র: ইন্টারকাইনেসিসের বিশ্রাম পর্যায় — শক্তি সঞ্চয় কিন্তু DNA ভল্ট কঠোরভাবে তালাবদ্ধ [3D Render]",
        accent_color=COLOR_AMBER,
        layout="LEFT"
    )

    # Slide 13: Meiosis-II All Stages (RIGHT)
    add_split(
        topic_num=12, total_topics=total_topics,
        b_title=[("মিয়োসিস-২: ", COLOR_CYAN), ("সমীকরণিক বিভাজন ", COLOR_EMERALD), ("ও সেন্ট্রোমিয়ার বিভাজন", COLOR_WHITE)],
        bullets=[
            "• সমীকরণিক প্রকৃতি: মিয়োসিস-II অনেকটা মাইটোসিসের মতো; এখানে সিস্টার ক্রোমাটিড পৃথক হয় এবং ক্রোমোজোম সংখ্যা অপরিবর্তিত থাকে।",
            "• সেন্ট্রোমিয়ার বিভাজন: অ্যানাফেজ-II এ সেন্ট্রোমিয়ার বিভক্ত হয় এবং পৃথক ক্রোমাটিডগুলো স্বাধীন অপত্য ক্রোমোজোমে পরিণত হয়।",
            "• চূড়ান্ত ফলাফল: টেলোফেজ-II ও সাইটোকাইনেসিস শেষে সর্বমোট চারটি হ্যাপ্লয়েড (n) অপত্য কোষ তৈরি হয়।"
        ],
        img_path=ANIM_POP if os.path.exists(ANIM_POP) else ANIM_GAMETES,
        caption="চিত্র: মিয়োসিস-২ এ সেন্ট্রোমিয়ার স্ন্যাপ পপ! — সিস্টার ক্রোমাটিড মুক্ত হয়ে অপত্য ক্রোমোজোমে রূপান্তর [3D Render]",
        accent_color=COLOR_CYAN,
        layout="RIGHT"
    )

    # Slide 14: Anaphase-I vs Anaphase-II - 3D ANIMATION (LEFT)
    add_split(
        topic_num=13, total_topics=total_topics,
        b_title=[("HIGH-YIELD CLINIC: ", COLOR_AMBER), ("অ্যানাফেজ-১ ", COLOR_ROSE), ("বনাম ", COLOR_WHITE), ("অ্যানাফেজ-২", COLOR_CYAN)],
        bullets=[
            "• সেন্ট্রোমিয়ার অবস্থা: অ্যানাফেজ-১ এ সেন্ট্রোমিয়ার বিভক্ত হয় না | অ্যানাফেজ-২ এ সেন্ট্রোমিয়ার লম্বালম্বি বিভক্ত হয়।",
            "• পৃথকীকরণের লক্ষ্য: অ্যানাফেজ-১ এ সমসংস্থ ক্রোমোজোম জোড়া পৃথক হয় | অ্যানাফেজ-২ এ সিস্টার ক্রোমাটিড পৃথক হয়।",
            "• ক্রোমোজোম সংখ্যার প্রভাব: অ্যানাফেজ-১ ক্রোমোজোম সংখ্যা অর্ধেকে (2n ➔ n) কমায় | অ্যানাফেজ-২ ক্রোমোজোম সংখ্যা সমান (n ➔ n) রাখে।"
        ],
        img_path=ANIM_ANAPHASE,
        caption="চিত্র: অ্যানাফেজ-১ (সেন্ট্রোমিয়ার অক্ষত) বনাম অ্যানাফেজ-২ (সেন্ট্রোমিয়ার বিভাজন POP!) [3D Render]",
        accent_color=COLOR_AMBER,
        layout="LEFT"
    )

    # Slide 15: Summary & Outro (RIGHT)
    add_split(
        topic_num=14, total_topics=total_topics,
        b_title=[("মিয়োসিস মাস্টারক্লাস সমাপ্তি • ", COLOR_WHITE), ("ফাইনাল টেক-অ্যাওয়ে", COLOR_CYAN)],
        bullets=[
            "• মিয়োসিস প্রজাতির ক্রোমোজোম সংখ্যা বংশানুক্রমে ধ্রুব রাখে এবং ক্রসিংওভারের মাধ্যমে অনন্য জিনগত বৈচিত্র্য সৃষ্টি করে।",
            "• একটি ডিপ্লয়েড (2n) জনন মাতৃকোষ থেকে উৎপন্ন হয় সর্বমোট চারটি হ্যাপ্লয়েড (n) অপত্য গ্যামেট।",
            "• Pepar Learning Ecosystem • HSC & Admission Smart Biology Series."
        ],
        img_path=ANIM_GAMETES,
        caption="চিত্র: মিয়োসিস সমাপ্তিতে ৪টি অনন্য জিনগত বৈচিত্র্যময় হ্যাপ্লয়েড অপত্য গ্যামেট [3D Render]",
        accent_color=COLOR_CYAN,
        layout="RIGHT"
    )

    out_path = os.path.join(OUTPUT_DIR, output_filename)
    prs.save(out_path)
    print(f"Generated: {out_path} ({len(prs.slides)} slides, {canvas_w}x{canvas_h} inches)")

if __name__ == "__main__":
    # Generate 40 x 22.5 (Exact 3.0x Scale of 16:9 Widescreen)
    build_presentation(40.0, 22.5, "Meiosis_Masterclass_40x22.5.pptx")
    # Also generate 40 x 20.5 as requested by user
    build_presentation(40.0, 20.5, "Meiosis_Masterclass_40x20.5.pptx")
    # Standard copy
    build_presentation(40.0, 22.5, "Meiosis_Masterclass.pptx")
