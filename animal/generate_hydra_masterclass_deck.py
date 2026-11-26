#!/usr/bin/env python3
"""
Generate Pepar Academic Biology Masterclass Deck: Hydra (অধ্যায় ২: প্রাণীর পরিচিতি - হাইড্রা)
Based on Noman's Master Visual Sculpting Skill & Studio Masterclass Design Standards.
Directly derived from the underlined textbook sections and medical annotations.

Format : 40.0" x 22.5" Studio Widescreen (3.0x Scale of 16:9)
Design : Deep Obsidian (#050608) Canvas + Pure Floating Typography + High-Yield Medical MCQs
"""

import os
import sys
import pptx
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

# --- COLOR PALETTE TOKENS (Noman Standard) ---
COLOR_BG            = RGBColor(5, 6, 8)       # #050608 Pitch Obsidian Canvas
COLOR_WHITE         = RGBColor(255, 255, 255) # #FFFFFF Pure White
COLOR_TEXT_LIGHT    = RGBColor(241, 245, 249) # #F1F5F9 High-Contrast Slate Text
COLOR_MUTED         = RGBColor(148, 163, 184) # #94A3B8 Muted Slate (Labels/Footers)
COLOR_DIM           = RGBColor(100, 116, 139) # #64748B Inactive Lines / Dividers

COLOR_CYAN          = RGBColor(56, 189, 248)  # #38BDF8 Electric Cyan (Scientific Truth, Anatomy)
COLOR_AMBER         = RGBColor(245, 158, 11)  # #F59E0B Golden Amber (Key Milestones, Traps)
COLOR_EMERALD       = RGBColor(52, 211, 153)  # #34D399 Vibrant Emerald (Physiology, Budding)
COLOR_ROSE          = RGBColor(244, 114, 182) # #F472B6 Rose Pink (Nematocysts, Mesoglea)
COLOR_CORAL         = RGBColor(255, 69, 0)    # #FF4500 Vibrant Coral / Orange-Red

FONT_BENGALI = "Kohinoor Bangla"
FONT_ENGLISH = "Helvetica"

# --- SCALED TYPOGRAPHY TOKENS (3.0x SCALE) ---
FONT_SIZE_MAIN_TITLE  = Pt(96.0) # 32pt * 3.0
FONT_SIZE_BODY_BULLET = Pt(56.0) # 56pt spacious executive readability
FONT_SIZE_FOOTER      = Pt(28.0) # 9.5pt * 3.0
FONT_SIZE_COUNTER     = Pt(32.0) # 10.5pt * 3.0
FONT_SIZE_BRAND_MAIN  = Pt(60.0) # 20pt * 3.0
FONT_SIZE_BRAND_SUB   = Pt(26.0) # 8.5pt * 3.0

# --- PATHS ---
ROOT = "/Users/admin/Documents/Elhams Universe/Business/OmniaLearn/Team Management of Pepar"
NOMAN = os.path.join(ROOT, "noman")
BG_MASTER = os.path.join(NOMAN, "assets/bg/image.png")
LOGO = os.path.join(NOMAN, "assets/pepar_logo_dark_clean.png")
PO_IMG = os.path.join(NOMAN, "assets/characters/po/image.png")

OUT_DECK_1 = os.path.join(NOMAN, "animal/Hydra_Masterclass_Noman_40x22.5.pptx")
OUT_DECK_2 = os.path.join(NOMAN, "contents/animal/Hydra_Masterclass_Noman_40x22.5.pptx")
OUT_DECK_3 = os.path.join(NOMAN, "presentations/Hydra_Masterclass_Noman_40x22.5.pptx")

# 10 High-Yield Medical & Board Questions directly from underlined text
MCQS = [
    ("০১", "প্রাণীজগতের কোন দুটি পর্ব দ্বিস্তরী বা ডিপ্লোব্লাস্টিক প্রাণী হিসেবে পরিচিত?",
     ["(ক) নিডারিয়া ও পরিফেরা", "(খ) নিডারিয়া ও টিনোফোরা", "(গ) পরিফেরা ও প্লাটিহেলমিন্থেস", "(ঘ) অ্যানিলিডা ও মোলাস্কা"]),
    
    ("০২", "১৭৪৪ সালে হাইড্রার প্রচণ্ড পুনরুৎপত্তি ক্ষমতা কে প্রথম আবিষ্কার করেন?",
     ["(ক) ক্যারোলাস লিনিয়াস", "(খ) আব্রাহাম ট্রেম্বলে", "(গ) লুই পাস্তুর", "(ঘ) চার্লস ডারউইন"]),
    
    ("০৩", "গ্রিক রূপকথার ৯ মাথাবিশিষ্ট ড্রাগনের নামানুসারে কে ১৭৫৮ সালে হাইড্রার নামকরণ করেন?",
     ["(ক) আব্রাহাম ট্রেম্বলে", "(খ) জর্জ কুভিয়ার", "(গ) ক্যারোলাস লিনিয়াস", "(ঘ) গ্রেগর জোহান মেন্ডেল"]),
    
    ("০৪", "বাংলাদেশের উদ্ভিদ ও প্রাণী জ্ঞানকোষ (২০০৮) অনুযায়ী দেশে কয় প্রজাতির হাইড্রা পাওয়া যায়?",
     ["(ক) ২ প্রজাতির", "(খ) ৩ প্রজাতির", "(গ) ৪ প্রজাতির", "(ঘ) ৫ প্রজাতির"]),
    
    ("০৫", "বাংলাদেশে প্রাপ্ত সবুজ বর্ণের হাইড্রার সঠিক বৈজ্ঞানিক নাম কোনটি?",
     ["(ক) Hydra vulgaris", "(খ) Hydra oligactis", "(গ) Hydra viridissima", "(ঘ) Hydra fusca"]),
    
    ("০৬", "হাইড্রার শারীরিক গঠন কোন ধরনের প্রতিসাম্য প্রদর্শন করে?",
     ["(ক) দ্বিপার্শ্বীয় প্রতিসাম্য", "(খ) গোলীয় প্রতিসাম্য", "(গ) অরীয় প্রতিসাম্য (Radial)", "(ঘ) অপ্রতিসম"]),
    
    ("০৭", "হাইপোস্টোমের গোড়া ঘিরে কয়টি কর্ষিকা (Tentacles) চক্রাকারে বিন্যস্ত থাকে?",
     ["(ক) ৪ থেকে ৮টি", "(খ) ৬ থেকে ১০টি", "(গ) ৮ থেকে ১২টি", "(ঘ) ১০ থেকে ১৪টি"]),
    
    ("০৮", "কর্ষিকা ও নেমাটোসিস্ট পারস্পরিক সহযোগিতায় কোন কাজগুলো সম্পাদন করে? [MAT]",
     ["(ক) শ্বসন ও রেচন", "(খ) ব্যাপন ও পরাগায়ন", "(গ) আহার সংগ্রহ, চলন ও আত্মরক্ষা", "(ঘ) মুকুলোদগম ও বিভাজন"]),
    
    ("০৯", "হাইড্রার অনুকূল পরিবেশে মুকুল (Bud) সৃষ্টির মোক্ষম ঋতু কোনটি?",
     ["(ক) শীতকাল", "(খ) বর্ষাকাল", "(গ) গ্রীষ্মকাল (খাদ্য প্রাচুর্য)", "(ঘ) বসন্তকাল"]),
    
    ("১০", "এপিডার্মিস ও গ্যাস্ট্রোডার্মিসের মাঝখানে অবস্থিত অকোষীয় স্তরটির নাম কী? [MAT 19-20]",
     ["(ক) সিলেন্টেরন", "(খ) মেসোগ্লিয়া (Mesoglea)", "(গ) পেরিডার্ম", "(ঘ) হাইপোস্টোম"]),
]

def build_presentation():
    prs = Presentation()
    prs.slide_width = Inches(40.0)
    prs.slide_height = Inches(22.5)
    blank_layout = prs.slide_layouts[6]
    total_slides = 21 # Cover + 10 Theory + 10 MCQs

    def apply_bg(slide):
        if os.path.exists(BG_MASTER):
            slide.shapes.add_picture(BG_MASTER, 0, 0, Inches(40.0), Inches(22.5))
        else:
            bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(40.0), Inches(22.5))
            bg.fill.solid()
            bg.fill.fore_color.rgb = COLOR_BG
            bg.line.fill.background()

    def add_brand_header(slide):
        if os.path.exists(LOGO):
            slide.shapes.add_picture(LOGO, Inches(2.40), Inches(1.10), Inches(1.75), Inches(1.75))
        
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

    def add_footer(slide, current_counter):
        footer_y = Inches(22.5 - 1.70)
        
        footer_box = slide.shapes.add_textbox(Inches(2.40), footer_y, Inches(26.0), Inches(1.10))
        tf = footer_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.text = "Pepar Learning Ecosystem • HSC & Admission Smart Biology Series • Noman"
        p.font.name = FONT_BENGALI
        p.font.size = FONT_SIZE_FOOTER
        p.font.color.rgb = COLOR_MUTED

        counter_box = slide.shapes.add_textbox(Inches(40.0 - 9.40), footer_y, Inches(7.0), Inches(1.10))
        tf2 = counter_box.text_frame
        tf2.word_wrap = True
        tf2.margin_left = tf2.margin_top = tf2.margin_right = tf2.margin_bottom = 0
        p2 = tf2.paragraphs[0]
        p2.alignment = PP_ALIGN.RIGHT
        p2.text = f"{current_counter:02d} / {total_slides:02d}"
        p2.font.name = FONT_ENGLISH
        p2.font.size = FONT_SIZE_COUNTER
        p2.font.bold = True
        p2.font.color.rgb = COLOR_CYAN

    # --- 1. COVER SLIDE ---
    s_cover = prs.slides.add_slide(blank_layout)
    apply_bg(s_cover)

    # Top Brand Stack
    logo_size = Inches(22.5 * 0.100) # 2.25 in
    logo_top = Inches(22.5 * 0.140)  # 3.15 in
    logo_left = Inches(40.0 * 0.060) # 2.40 in
    if os.path.exists(LOGO):
        s_cover.shapes.add_picture(LOGO, logo_left, logo_top, logo_size, logo_size)
    
    brand_box = s_cover.shapes.add_textbox(logo_left + logo_size + Inches(0.40), logo_top - Inches(0.05), Inches(18.0), logo_size + Inches(0.50))
    tf_b = brand_box.text_frame
    tf_b.word_wrap = True
    tf_b.margin_left = tf_b.margin_top = tf_b.margin_right = tf_b.margin_bottom = 0
    p1 = tf_b.paragraphs[0]
    p1.text = "pepar"
    p1.font.name = FONT_ENGLISH
    p1.font.size = Pt(76.0)
    p1.font.bold = True
    p1.font.color.rgb = COLOR_WHITE
    p2 = tf_b.add_paragraph()
    p2.text = "SMART STUDY ECOSYSTEM"
    p2.font.name = FONT_ENGLISH
    p2.font.size = Pt(26.0)
    p2.font.bold = True
    p2.font.color.rgb = COLOR_CYAN

    # Title Stack
    title_box = s_cover.shapes.add_textbox(Inches(40.0 * 0.059), Inches(22.5 * 0.325), Inches(40.0 * 0.520), Inches(22.5 * 0.550))
    tf_t = title_box.text_frame
    tf_t.word_wrap = True
    tf_t.margin_left = tf_t.margin_top = tf_t.margin_right = tf_t.margin_bottom = 0
    
    p_kicker = tf_t.paragraphs[0]
    p_kicker.text = "HSC BIOLOGY 2ND PAPER • CHAPTER 2"
    p_kicker.font.name = FONT_ENGLISH
    p_kicker.font.size = Pt(28.0)
    p_kicker.font.bold = True
    p_kicker.font.color.rgb = COLOR_AMBER
    p_kicker.space_after = Pt(22.0)

    p_m1 = tf_t.add_paragraph()
    p_m1.space_after = Pt(4.0)
    r1 = p_m1.add_run()
    r1.text = "প্রাণীর পরিচিতি: "
    r1.font.name = FONT_BENGALI
    r1.font.size = Pt(114.0)
    r1.font.bold = True
    r1.font.color.rgb = COLOR_WHITE

    r2 = p_m1.add_run()
    r2.text = "হাইড্রা"
    r2.font.name = FONT_BENGALI
    r2.font.size = Pt(114.0)
    r2.font.bold = True
    r2.font.color.rgb = COLOR_CYAN

    p_m2 = tf_t.add_paragraph()
    p_m2.space_after = Pt(42.0)
    r3 = p_m2.add_run()
    r3.text = "বহির্গঠন ও দেহপ্রাচীর"
    r3.font.name = FONT_BENGALI
    r3.font.size = Pt(114.0)
    r3.font.bold = True
    r3.font.color.rgb = COLOR_CORAL

    p_lead = tf_t.add_paragraph()
    p_lead.text = "Lead Biology Mentor: Noman | Pepar Smart Study Ecosystem"
    p_lead.font.name = FONT_ENGLISH
    p_lead.font.size = Pt(26.0)
    p_lead.font.bold = True
    p_lead.font.color.rgb = COLOR_CYAN

    # Po Mascot
    po_size = Inches(22.5 * 0.650)
    po_top = Inches(22.5 * 0.160)
    po_left = Inches(40.0 - (22.5 * 0.650) - (40.0 * 0.040))
    if os.path.exists(PO_IMG):
        s_cover.shapes.add_picture(PO_IMG, po_left, po_top, po_size, po_size)

    # --- 2. THEORY SLIDES BUILDER ---
    def add_theory_slide(topic_num, b_title, bullets):
        slide = prs.slides.add_slide(blank_layout)
        apply_bg(slide)
        add_brand_header(slide)
        add_footer(slide, topic_num)

        # Title
        title_box = slide.shapes.add_textbox(Inches(2.40), Inches(3.35), Inches(40.0 - 4.80), Inches(1.80))
        tf_title = title_box.text_frame
        tf_title.word_wrap = True
        tf_title.margin_left = tf_title.margin_top = tf_title.margin_right = tf_title.margin_bottom = 0
        p_t = tf_title.paragraphs[0]
        for txt, clr in b_title:
            run = p_t.add_run()
            run.text = txt
            run.font.name = FONT_BENGALI
            run.font.size = FONT_SIZE_MAIN_TITLE
            run.font.bold = True
            run.font.color.rgb = clr

        # Content Area
        t_box = slide.shapes.add_textbox(Inches(2.40), Inches(5.60), Inches(40.0 - 4.80), Inches(13.50))
        tf = t_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

        for idx, bullet in enumerate(bullets):
            p_b = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p_b.space_after = Pt(40.0)
            p_b.line_spacing = 1.35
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
                r_b = p_b.add_run()
                r_b.text = bullet
                r_b.font.name = FONT_BENGALI
                r_b.font.size = FONT_SIZE_BODY_BULLET
                r_b.font.color.rgb = COLOR_TEXT_LIGHT

    # --- SLIDES 02-11: THEORY CONTENT ---

    # Slide 02: Discovery & Greek Mythology
    add_theory_slide(
        2,
        [("হাইড্রার আবিষ্কার: ", COLOR_WHITE), ("আব্রাহাম ট্রেম্বলে ", COLOR_AMBER), ("ও লিনিয়াস", COLOR_CYAN)],
        [
            "• আবিষ্কারক (১৭৪৪): সুইজারল্যান্ডের প্রকৃতিবিজ্ঞানী আব্রাহাম ট্রেম্বলে (Abraham Trembley) ১৭৪৪ সালে হাইড্রার প্রচণ্ড পুনরুৎপত্তি ক্ষমতা (regeneration) আবিষ্কারের মাধ্যমে প্রাণিপ্রকৃতি প্রতিষ্ঠা করেন। এজন্য ট্রেম্বলেকেই হাইড্রার আবিষ্কারক বলা হয়।",
            "• নামকরণ (১৭৫৮): ১৭৫৮ সালে ক্যারোলাস লিনিয়াস (Carolus Linnaeus) এর নাম দেন Hydra। গ্রিক রূপকথার ৯ মাথাবিশিষ্ট ড্রাগনের নামানুসারে এই নামকরণ—যার এক মাথা কাটলে একাধিক নতুন মাথা গজাতো, যাকে বীর হারকিউলিস বধ করেন।",
            "• ডিপ্লোব্লাস্টিক পর্ব: প্রাণীজগতের দুটি পর্ব দ্বিস্তরী বা ডিপ্লোব্লাস্টিক প্রাণী নামে পরিচিত—একটি হলো নিডারিয়া (Cnidaria), এবং অপরটি টিনোফোরা (Ctenophora)।"
        ]
    )

    # Slide 03: Habit, Habitat & Bangladesh Species
    add_theory_slide(
        3,
        [("হাইড্রার বাসস্থান: ", COLOR_WHITE), ("স্বভাব ", COLOR_CYAN), ("ও প্রজাতি বৈচিত্র্য", COLOR_AMBER)],
        [
            "• বাসস্থান ও স্বভাব: একক মুক্তজীবী ও মাংসাশী জলজ প্রাণী। এরা মিঠাপানিতে (খাল, বিল, পুকুর, হ্রদ) নিমজ্জিত পাতা বা শক্ত বস্তুর নিম্নপৃষ্ঠে ঝুলে থাকে। কর্ষিকার সাহায্যে খাদ্য ধরে এবং ব্যাপন (diffusion) প্রক্রিয়ায় শ্বসন ও রেচন সম্পন্ন করে।",
            "• প্রজাতি বৈচিত্র্য: বিশ্বে প্রায় ৪০টি প্রজাতি পরিচিত। ২০০৮ সালে প্রকাশিত বাংলাদেশের উদ্ভিদ ও প্রাণী জ্ঞানকোষ (Vol. 14) তথ্য অনুযায়ী বাংলাদেশে ৩ প্রজাতির হাইড্রার সন্ধান পাওয়া যায়।",
            "• ৩টি দেশীয় প্রজাতি: ১. বর্ণহীন/হলুদ-বাদামী Hydra vulgaris (সুলভ), ২. সবুজ বর্ণের Hydra viridissima (বা Chlorohydra viridissima), এবং ৩. বাদামী বর্ণের Hydra oligactis (বা H. fusca)।"
        ]
    )

    # Slide 04: Systematic Position / Taxonomical Hierarchy
    add_theory_slide(
        4,
        [("শ্রেণীতাত্ত্বিক অবস্থান: ", COLOR_WHITE), ("ট্যাক্সোনমিক ", COLOR_CYAN), ("হায়ারার্কি", COLOR_EMERALD)],
        [
            "• Kingdom & Phylum: Kingdom: Animalia (বহুকোষী প্রাণী) | Phylum: Cnidaria (নিডোসাইট কোষ ও পরিপাক-সংবহন গহ্বর সিলেন্টেরন উপস্থিত)।",
            "• Class & Order: Class: Hydrozoa (অবিভক্ত সিলেন্টেরন বিদ্যমান) | Order: Hydroida (দেহে প্রধানত পলিপ দশা সুগঠিত)।",
            "• Family, Genus & Species: Family: Hydridae (একক মুক্তজীবী হিসেবে বসবাস করে) | Genus: Hydra (প্রচণ্ড পুনরুৎপত্তি ক্ষমতাসম্পন্ন) | Species: Hydra vulgaris।"
        ]
    )

    # Slide 05: External Morphology & Radial Symmetry
    add_theory_slide(
        5,
        [("হাইড্রার বাহ্যিক গঠন: ", COLOR_WHITE), ("অরীয় প্রতিসাম্য ", COLOR_CYAN), ("ও হাইপোস্টোম", COLOR_AMBER)],
        [
            "• আকার ও প্রতিসাম্য: দেহ নরম, নলাকার, অরীয় প্রতিসম (Radial symmetry); লম্বায় ১০-৩০ মিলিমিটার ও চওড়ায় প্রায় ১ মিমি। দেহের একপ্রান্ত খোলা (ওরাল/মৌখিক প্রান্ত) এবং অপরপ্রান্ত বন্ধ (অ্যাবোরাল/বিমৌখিক প্রান্ত)।",
            "• ৩টি প্রধান অঞ্চল: একটি পরিণত হাইড্রার দেহ প্রধান তিনটি অংশে বিভক্ত—১. হাইপোস্টোম (অগ্রভাগ), ২. দেহকাণ্ড (মধ্যভাগ) এবং ৩. পদতল বা পদ-চাকতি (পশ্চাৎভাগ)।",
            "• হাইপোস্টোম (Hypostome): দেহের মুক্ত প্রান্তে অবস্থিত মোচাকার, ক্ষুদ্র ও সংকোচন-প্রসারণশীল অংশ। এর চূড়ায় বৃত্তাকার মুখছিদ্র থাকে—মুখছিদ্রপথে খাদ্য গৃহীত ও অপাচ্য অংশ বহিষ্কৃত হয়।"
        ]
    )

    # Slide 06: Trunk Morphology: Tentacles & Batteries
    add_theory_slide(
        6,
        [("দেহকাণ্ড: ", COLOR_WHITE), ("কর্ষিকা ", COLOR_CYAN), ("ও নেমাটোসিস্ট ব্যাটারী", COLOR_ROSE)],
        [
            "• কর্ষিকার গঠন: হাইপোস্টোমের গোড়ার চারদিক ঘিরে ৬ থেকে ১০টি সরু, সংকোচনশীল, দেহ অপেক্ষা দীর্ঘ ও ফাঁপা সুতার মতো কর্ষিকা (Tentacles) চক্রাকারে বিন্যস্ত থাকে।",
            "• নেমাটোসিস্ট ব্যাটারী: কর্ষিকার বহিঃপ্রাচীরে অসংখ্য ছোট টিউমারের মতো স্ফীত নেমাটোসিস্ট ব্যাটারী (nematocyst battery) সারিবদ্ধ থাকে।",
            "• ত্রিপাক্ষিক কাজ [MAT Focus]: কর্ষিকা ও নেমাটোসিস্ট পারস্পরিক সহযোগিতায় ৩টি প্রধান কাজ করে—১. আহার সংগ্রহ, ২. চলন (Locomotion) এবং ৩. শত্রুর বিরুদ্ধে আত্মরক্ষা।"
        ]
    )

    # Slide 07: Seasonal Adaptations: Budding vs Gonads
    add_theory_slide(
        7,
        [("অঙ্গসংস্থান: ", COLOR_WHITE), ("মুকুলোদগম ", COLOR_EMERALD), ("ও ঋতুভিত্তিক জননাঙ্গ", COLOR_AMBER)],
        [
            "• মুকুল (Bud) — গ্রীষ্মকালীন প্রাচুর্য: গ্রীষ্মকালে যখন পর্যাপ্ত খাদ্য পাওয়া যায়, তখন অনুকূল পরিবেশে দেহকাণ্ডের মধ্যবর্তী অঞ্চল থেকে এক বা একাধিক মুকুল সৃষ্টি হয় (হাইড্রার প্রধান অযৌন জনন)।",
            "• জননাঙ্গ (Gonads) — শীতকালীন সংকট: হেমন্ত ও শীতকালে খাদ্য সংকট দেখা দিলে দেহকাণ্ডে অস্থায়ী জননাঙ্গ গজায়। উপরের অংশে এক বা একাধিক কোণাকার শুক্রাশয় (Testis) এবং নিচের অংশে গোলাকার ডিম্বাশয় (Ovary) তৈরি হয়।",
            "• প্রজনন নীতি: খাদ্য প্রাচুর্যে মুকুলোদগম ও দ্বিবিভাজনের মাধ্যমে অযৌন জনন; প্রতিকূল বা সংকটময় পরিবেশে শুক্রাণু-ডিম্বাণু সৃষ্টির মাধ্যমে যৌন জনন সম্পন্ন হয়।"
        ]
    )

    # Slide 08: Pedal Disc & Gliding Locomotion
    add_theory_slide(
        8,
        [("পদ-চাকতি: ", COLOR_WHITE), ("সংযুক্তি, ভাসন ", COLOR_CYAN), ("ও গ্লাইডিং চলন", COLOR_EMERALD)],
        [
            "• পদ-চাকতি (Pedal disc): দেহকাণ্ডের নিম্নপ্রান্তে অবস্থিত গোল ও চাপা অংশটি পদ-চাকতি বা পদতল, যা অ্যাবোরাল প্রান্তে অবস্থান করে।",
            "• সাবস্ট্রেট সংযুক্তি ও ভাসন: পদ-চাকতি থেকে ক্ষরিত আঠালো রসের সাহায্যে প্রাণী কোনো শক্ত তলের সাথে লেগে থাকে। এছাড়া গ্যাসীয় বুদবুদ (bubble) সৃষ্টি করে প্রাণীকে পানির উপরিতলে উল্টো হয়ে ভাসিয়ে রাখে।",
            "• গ্লাইডিং চলন: চাকতির ক্ষণপদ গঠনকারী বহিস্ত্বকীয় কোষের অ্যামিবয়েড চলনের মাধ্যমে হাইড্রা মসৃণ তলে ধীরে ধীরে পিছলিয়ে স্থান পরিবর্তন (Gliding) সম্পন্ন করে।"
        ]
    )

    # Slide 09: Diploblastic Architecture & Mesoglea
    add_theory_slide(
        9,
        [("ডিপ্লোব্লাস্টিক প্রাণী: ", COLOR_WHITE), ("দ্বিস্তরী বিন্যাস ", COLOR_CYAN), ("ও মেসোগ্লিয়া", COLOR_ROSE)],
        [
            "• ডিপ্লোব্লাস্টিক সংজ্ঞা: ভ্রূণাবস্থায় যেসব প্রাণীর দেহপ্রাচীরের কোষগুলো কেবল একটোডার্ম ও এন্ডোডার্ম নামক দুটি নির্দিষ্ট স্তরে বিন্যস্ত থাকে, তাদের দ্বিস্তরী বা ডিপ্লোব্লাস্টিক প্রাণী বলে।",
            "• এপিডার্মিস ও গ্যাস্ট্রোডার্মিস: পূর্ণাঙ্গ প্রাণীতে একটোডার্ম বহিঃস্থ এপিডার্মিস (Epidermis) এবং এন্ডোডার্ম অন্তঃস্থ গ্যাস্ট্রোডার্মিস (Gastrodermis)-এ রূপান্তরিত হয়।",
            "• মেসোগ্লিয়া স্তর [MAT Focus]: এ দুই স্তরের মাঝখানে মেসোগ্লিয়া (mesoglea) নামক অকোষীয় ও জেলির মতো স্তর থাকে। হাইড্রা দ্বিস্তরী প্রাণীর এক অবিসংবাদিত আদর্শ উদাহরণ।"
        ]
    )

    # Slide 10: Internal Structure & Body Wall Composition
    add_theory_slide(
        10,
        [("অন্তর্গঠন: ", COLOR_WHITE), ("দেহপ্রাচীর ", COLOR_CYAN), ("ও সিলেন্টেরন গহ্বর", COLOR_AMBER)],
        [
            "• টিস্যু-মাত্রার সংগঠন: হাইড্রা কোষ-টিস্যু মাত্রার প্রাণী হওয়ায় এদের অন্তর্গঠনে কোনো জটিল টিস্যু, টিস্যুতন্ত্র, অঙ্গ বা অঙ্গতন্ত্র দেখা যায় না।",
            "• ২টি প্রধান অভ্যন্তরীণ উপাদান: দেহের অন্তর্গঠনে মূলত দুটি প্রধান অংশ থাকে—চারপাশের পরিবেষ্টনকারী 'দেহপ্রাচীর' এবং ভেতরের অন্ধ পরিপাক-সংবহন গহ্বর 'সিলেন্টেরন'।",
            "• দেহপ্রাচীরের ৩টি স্তর: পরিণত হাইড্রার দেহপ্রাচীরে ৩টি অংশ দেখা যায়—১. বহিঃস্থ এপিডার্মিস (কোষীয়), ২. অকোষীয় মেসোগ্লিয়া (জেলি সদৃশ) এবং ৩. অন্তঃস্থ গ্যাস্ট্রোডার্মিস (কোষীয়)।"
        ]
    )

    # Slide 11: High-Yield Medical & Board Traps
    add_theory_slide(
        11,
        [("এক্সাম ট্র্যাপ: ", COLOR_WHITE), ("হাইড্রা চ্যাপ্টারের ", COLOR_AMBER), ("টপ মেডিকেল পয়েন্ট", COLOR_ROSE)],
        [
            "• আবিষ্কারক বনাম নামকরণ ট্র্যাপ: আবিষ্কারক আব্রাহাম ট্রেম্বলে (১৭৪৪); কিন্তু নামকরণ করেন ক্যারোলাস লিনিয়াস (১৭৫৮)। সাল ও বিজ্ঞানীর নামে ভুল করা যাবে না।",
            "• ঋতুভিত্তিক জনন ট্র্যাপ: গ্রীষ্মকালে পর্যাপ্ত খাদ্যে মুকুলোদগম (অযৌন); হেমন্ত ও শীতকালে খাদ্য সংকটে শুক্রাশয় ও ডিম্বাশয় (যৌন জনন)। কোণাকার শুক্রাশয় থাকে উপরে, গোলাকার ডিম্বাশয় থাকে নিচে।",
            "• অকোষীয় মেসোগ্লিয়া ট্র্যাপ: মেসোগ্লিয়া কোনো কোষীয় স্তর নয়; এটি অকোষীয়, স্বচ্ছ, জেলি-সদৃশ স্তর যা এপিডার্মিস ও গ্যাস্ট্রোডার্মিসকে আঠার মতো আটকে রাখে।"
        ]
    )

    # --- 3. MCQ SLIDES BUILDER (Slides 12 - 21) ---
    def add_mcq_slide(topic_num, q_num_bn, question_text, options):
        slide = prs.slides.add_slide(blank_layout)
        apply_bg(slide)
        add_brand_header(slide)
        add_footer(slide, topic_num)

        # MCQ Kicker
        kicker_box = slide.shapes.add_textbox(Inches(2.40), Inches(3.25), Inches(35.20), Inches(1.30))
        tf_k = kicker_box.text_frame
        tf_k.word_wrap = True
        tf_k.margin_left = tf_k.margin_top = tf_k.margin_right = tf_k.margin_bottom = 0
        p_k = tf_k.paragraphs[0]
        
        r_k1 = p_k.add_run()
        r_k1.text = "মেডিকেল ও বোর্ড প্রশ্ন • "
        r_k1.font.name = FONT_BENGALI
        r_k1.font.size = Pt(64.0)
        r_k1.font.bold = True
        r_k1.font.color.rgb = COLOR_AMBER
        
        r_k2 = p_k.add_run()
        r_k2.text = f"প্রশ্ন {q_num_bn}"
        r_k2.font.name = FONT_BENGALI
        r_k2.font.size = Pt(64.0)
        r_k2.font.bold = True
        r_k2.font.color.rgb = COLOR_CYAN

        # Question Text Box
        q_box = slide.shapes.add_textbox(Inches(2.40), Inches(5.00), Inches(35.20), Inches(3.60))
        tf_q = q_box.text_frame
        tf_q.word_wrap = True
        tf_q.margin_left = tf_q.margin_top = tf_q.margin_right = tf_q.margin_bottom = 0
        p_q = tf_q.paragraphs[0]
        p_q.line_spacing = 1.25
        
        r_qnum = p_q.add_run()
        r_qnum.text = f"{q_num_bn}। "
        r_qnum.font.name = FONT_BENGALI
        r_qnum.font.size = Pt(74.0)
        r_qnum.font.bold = True
        r_qnum.font.color.rgb = COLOR_CYAN
        
        r_qtxt = p_q.add_run()
        r_qtxt.text = question_text
        r_qtxt.font.name = FONT_BENGALI
        r_qtxt.font.size = Pt(74.0)
        r_qtxt.font.bold = True
        r_qtxt.font.color.rgb = COLOR_WHITE

        # 4 Serial Options
        opt_box = slide.shapes.add_textbox(Inches(3.20), Inches(9.20), Inches(34.00), Inches(10.00))
        tf_opt = opt_box.text_frame
        tf_opt.word_wrap = True
        tf_opt.margin_left = tf_opt.margin_top = tf_opt.margin_right = tf_opt.margin_bottom = 0

        for o_idx, opt_str in enumerate(options):
            p_o = tf_opt.paragraphs[0] if o_idx == 0 else tf_opt.add_paragraph()
            p_o.space_after = Pt(40.0)
            p_o.line_spacing = 1.30
            
            badge_end = opt_str.find(")")
            if badge_end != -1:
                badge = opt_str[:badge_end + 1]
                content = opt_str[badge_end + 1:]
                
                r_badge = p_o.add_run()
                r_badge.text = badge + " "
                r_badge.font.name = FONT_BENGALI
                r_badge.font.size = Pt(60.0)
                r_badge.font.bold = True
                r_badge.font.color.rgb = COLOR_CYAN
                
                r_content = p_o.add_run()
                r_content.text = content.strip()
                r_content.font.name = FONT_BENGALI
                r_content.font.size = Pt(60.0)
                r_content.font.bold = False
                r_content.font.color.rgb = COLOR_TEXT_LIGHT
            else:
                r_o = p_o.add_run()
                r_o.text = opt_str
                r_o.font.name = FONT_BENGALI
                r_o.font.size = Pt(60.0)
                r_o.font.color.rgb = COLOR_TEXT_LIGHT

    # Generate the 10 MCQ Slides
    for idx, (q_bn, q_text, opts) in enumerate(MCQS, start=12):
        add_mcq_slide(idx, q_bn, q_text, opts)

    # Save to all target paths
    for pth in [OUT_DECK_1, OUT_DECK_2, OUT_DECK_3]:
        os.makedirs(os.path.dirname(pth), exist_ok=True)
        prs.save(pth)
        print(f"Presentation saved to: {pth}")

    print(f"Successfully generated {len(prs.slides)} slides in Studio Widescreen 40x22.5 format!")
    return OUT_DECK_1

if __name__ == "__main__":
    build_presentation()
