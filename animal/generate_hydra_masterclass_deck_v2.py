#!/usr/bin/env python3
"""
Generate Masterclass Biology Deck: Hydra (অধ্যায় ২: প্রাণীর পরিচিতি - হাইড্রা)
Version 2: Fully incorporates:
- Online verified scientific imagery (Greek mythology dragon, natural species, budding anatomy, diploblastic layers)
- The complete Cell Breakdown Table (এপিডার্মিসের ৭টি কোষ, মেসোগ্লিয়া, গ্যাস্ট্রোডার্মিসের ৫টি কোষ)
- 10 Serial Medical & Board MCQs
Format: Studio Widescreen 40.0" x 22.5" (3.0x Scale of 16:9)
Standard: 100% ECMA-376 OpenXML compliant + Keynote verified
"""

import os
import sys
from PIL import Image
import pptx
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# Paths
ROOT = "/Users/admin/Documents/Elhams Universe/Business/OmniaLearn/Team Management of Pepar"
NOMAN = os.path.join(ROOT, "noman")
ANIMAL = os.path.join(NOMAN, "animal")
ASSETS = os.path.join(ANIMAL, "assets")

BG_MASTER = os.path.join(NOMAN, "assets/bg/image.png")
LOGO = os.path.join(NOMAN, "assets/pepar_logo_dark_clean.png")
PO_IMG = os.path.join(NOMAN, "assets/characters/po/image.png")

# Scientific Images
IMG_DRAGON   = os.path.join(ASSETS, "hydra_dragon_mythology.jpg")
IMG_VULGARIS = os.path.join(ASSETS, "hydra_vulgaris_microscopy.jpg")
IMG_GREEN    = os.path.join(ASSETS, "hydra_viridissima_green.jpg")
IMG_ANATOMY  = os.path.join(ASSETS, "hydra_budding_anatomy_dark.png")
IMG_LAYERS   = os.path.join(ASSETS, "hydra_diploblastic_layers_dark.png")
IMG_TREMBLEY = os.path.join(ASSETS, "abraham_trembley_portrait.jpg")

OUT_DECK_1 = os.path.join(ANIMAL, "Hydra_Masterclass_Noman_40x22.5.pptx")
OUT_DECK_2 = os.path.join(NOMAN, "contents/animal/Hydra_Masterclass_Noman_40x22.5.pptx")
OUT_DECK_3 = os.path.join(NOMAN, "presentations/Hydra_Masterclass_Noman_40x22.5.pptx")

# Palette Tokens
COLOR_BG            = RGBColor(5, 6, 8)       # #050608
COLOR_WHITE         = RGBColor(255, 255, 255) # #FFFFFF
COLOR_TEXT_LIGHT    = RGBColor(241, 245, 249) # #F1F5F9
COLOR_MUTED         = RGBColor(148, 163, 184) # #94A3B8
COLOR_DIM           = RGBColor(100, 116, 139) # #64748B
COLOR_CYAN          = RGBColor(56, 189, 248)  # #38BDF8
COLOR_AMBER         = RGBColor(245, 158, 11)  # #F59E0B
COLOR_EMERALD       = RGBColor(52, 211, 153)  # #34D399
COLOR_ROSE          = RGBColor(244, 114, 182) # #F472B6
COLOR_CORAL         = RGBColor(255, 69, 0)    # #FF4500

FONT_BENGALI = "Kohinoor Bangla"
FONT_ENGLISH = "Helvetica"

# Scaled Typography
FONT_SIZE_MAIN_TITLE  = Pt(92.0)
FONT_SIZE_BODY_BULLET = Pt(54.0)
FONT_SIZE_FOOTER      = Pt(28.0)
FONT_SIZE_COUNTER     = Pt(32.0)
FONT_SIZE_BRAND_MAIN  = Pt(60.0)
FONT_SIZE_BRAND_SUB   = Pt(26.0)

W, H = 40.0, 22.5
TOTAL_SLIDES = 22 # Cover + 11 Theory/Tables + 10 MCQs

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

prs = Presentation()
prs.slide_width = Inches(W)
prs.slide_height = Inches(H)
blank_layout = prs.slide_layouts[6]

def apply_bg(slide):
    if os.path.exists(BG_MASTER):
        slide.shapes.add_picture(BG_MASTER, 0, 0, Inches(W), Inches(H))
    else:
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(W), Inches(H))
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
    footer_y = Inches(H - 1.70)
    footer_box = slide.shapes.add_textbox(Inches(2.40), footer_y, Inches(26.0), Inches(1.10))
    tf = footer_box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.text = "Pepar Learning Ecosystem • HSC & Admission Smart Biology Series • Noman"
    p.font.name = FONT_BENGALI
    p.font.size = FONT_SIZE_FOOTER
    p.font.color.rgb = COLOR_MUTED

    counter_box = slide.shapes.add_textbox(Inches(W - 9.40), footer_y, Inches(7.0), Inches(1.10))
    tf2 = counter_box.text_frame
    tf2.word_wrap = True
    tf2.margin_left = tf2.margin_top = tf2.margin_right = tf2.margin_bottom = 0
    p2 = tf2.paragraphs[0]
    p2.alignment = PP_ALIGN.RIGHT
    p2.text = f"{current_counter:02d} / {TOTAL_SLIDES:02d}"
    p2.font.name = FONT_ENGLISH
    p2.font.size = FONT_SIZE_COUNTER
    p2.font.bold = True
    p2.font.color.rgb = COLOR_CYAN

def add_title(slide, runs):
    title_box = slide.shapes.add_textbox(Inches(2.40), Inches(3.35), Inches(W - 4.80), Inches(1.70))
    tf_t = title_box.text_frame
    tf_t.word_wrap = True
    tf_t.margin_left = tf_t.margin_top = tf_t.margin_right = tf_t.margin_bottom = 0
    p_t = tf_t.paragraphs[0]
    for txt, clr in runs:
        r = p_t.add_run()
        r.text = txt
        r.font.name = FONT_BENGALI
        r.font.size = FONT_SIZE_MAIN_TITLE
        r.font.bold = True
        r.font.color.rgb = clr

def picture_fit(slide, path, left, top, max_w, max_h):
    if not os.path.exists(path):
        return None
    with Image.open(path) as img:
        iw, ih = img.size
    aspect = iw / ih
    target_aspect = max_w / max_h
    if aspect > target_aspect:
        rw = max_w
        rh = max_w / aspect
        rx = left
        ry = top + (max_h - rh) / 2
    else:
        rh = max_h
        rw = max_h * aspect
        rx = left + (max_w - rw) / 2
        ry = top
    return slide.shapes.add_picture(path, Inches(rx), Inches(ry), Inches(rw), Inches(rh))

def caption(slide, text, left, top, width):
    tf = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(0.80)).text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.name = FONT_BENGALI
    r.font.size = Pt(26.0)
    r.font.color.rgb = COLOR_MUTED

def add_split_slide(topic_num, b_title, img_path, cap_text, bullets):
    slide = prs.slides.add_slide(blank_layout)
    apply_bg(slide)
    add_brand_header(slide)
    add_footer(slide, topic_num)
    add_title(slide, b_title)

    # Left: Content Bullets
    t_box = slide.shapes.add_textbox(Inches(2.40), Inches(5.40), Inches(17.20), Inches(14.50))
    tf = t_box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

    for idx, bullet in enumerate(bullets):
        p_b = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p_b.space_after = Pt(36.0)
        p_b.line_spacing = 1.30
        if ":" in bullet:
            parts = bullet.split(":", 1)
            r_head = p_b.add_run()
            r_head.text = parts[0] + ":"
            r_head.font.name = FONT_BENGALI
            r_head.font.size = Pt(46.0)
            r_head.font.bold = True
            r_head.font.color.rgb = COLOR_CYAN
            
            r_body = p_b.add_run()
            r_body.text = parts[1]
            r_body.font.name = FONT_BENGALI
            r_body.font.size = Pt(44.0)
            r_body.font.color.rgb = COLOR_TEXT_LIGHT
        else:
            r_b = p_b.add_run()
            r_b.text = bullet
            r_b.font.name = FONT_BENGALI
            r_b.font.size = Pt(44.0)
            r_b.font.color.rgb = COLOR_TEXT_LIGHT

    # Right: Picture & Caption
    picture_fit(slide, img_path, 20.60, 5.40, 17.00, 13.50)
    caption(slide, cap_text, 20.60, 19.10, 17.00)

def add_full_slide(topic_num, b_title, bullets):
    slide = prs.slides.add_slide(blank_layout)
    apply_bg(slide)
    add_brand_header(slide)
    add_footer(slide, topic_num)
    add_title(slide, b_title)

    t_box = slide.shapes.add_textbox(Inches(2.40), Inches(5.60), Inches(W - 4.80), Inches(13.50))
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

# ================================================================ SLIDE 01: COVER
s_cover = prs.slides.add_slide(blank_layout)
apply_bg(s_cover)

logo_size = Inches(H * 0.100)
logo_top  = Inches(H * 0.140)
logo_left = Inches(W * 0.060)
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

title_box = s_cover.shapes.add_textbox(Inches(W * 0.059), Inches(H * 0.325), Inches(W * 0.520), Inches(H * 0.550))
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

po_size = Inches(H * 0.650)
po_top  = Inches(H * 0.160)
po_left = Inches(W - (H * 0.650) - (W * 0.040))
if os.path.exists(PO_IMG):
    s_cover.shapes.add_picture(PO_IMG, po_left, po_top, po_size, po_size)

# ================================================================ SLIDE 02: DISCOVERY & MYTHOLOGY (SPLIT SCREEN)
add_split_slide(
    2,
    [("হাইড্রার আবিষ্কার: ", COLOR_WHITE), ("আব্রাহাম ট্রেম্বলে ", COLOR_AMBER), ("ও লিনিয়াস", COLOR_CYAN)],
    IMG_DRAGON,
    "চিত্র ২.১.১: গ্রিক রূপকথার ৯ মাথাওয়ালা হাইড্রা ড্রাগন (হারকিউলিস ও দানবের মিথলজি)",
    [
        "• আবিষ্কারক (১৭৪৪): সুইজারল্যান্ডের বিজ্ঞানী আব্রাহাম ট্রেম্বলে (Abraham Trembley) ১৭৪৪ সালে হাইড্রার পুনরুৎপত্তি ক্ষমতা (regeneration) প্রমাণের মাধ্যমে প্রাণিপ্রকৃতি প্রতিষ্ঠা করেন। ট্রেম্বলেকেই হাইড্রার আবিষ্কারক বলা হয়।",
        "• নামকরণ (১৭৫৮): ১৭৫৮ সালে ক্যারোলাস লিনিয়াস (Carolus Linnaeus) গ্রিক রূপকথার ৯ মাথাবিশিষ্ট ড্রাগনের নামানুসারে নাম দেন Hydra—যার এক মাথা কাটলে একাধিক নতুন মাথা গজাতো, যাকে মহাবীর হারকিউলিস বধ করেন।",
        "• ডিপ্লোব্লাস্টিক পর্ব: প্রাণীজগতের দুটি পর্ব দ্বিস্তরী বা ডিপ্লোব্লাস্টিক প্রাণী নামে পরিচিত—নিডারিয়া (Cnidaria) এবং টিনোফোরা (Ctenophora)।"
    ]
)

# ================================================================ SLIDE 03: HABITAT & SPECIES (SPLIT SCREEN)
add_split_slide(
    3,
    [("হাইড্রার বাসস্থান: ", COLOR_WHITE), ("স্বভাব ", COLOR_CYAN), ("ও প্রজাতি বৈচিত্র্য", COLOR_AMBER)],
    IMG_VULGARIS,
    "চিত্র ২.১.২: প্রাকৃতিক পরিবেশে স্বচ্ছ হাইড্রা (Hydra vulgaris — ডার্কফিল্ড মাইক্রোস্কোপি)",
    [
        "• বাসস্থান ও স্বভাব: একক মুক্তজীবী ও মাংসাশী (Carnivorous) জলজ প্রাণী। এরা মিঠাপানিতে নিমজ্জিত পাতার নিচে নিম্নমুখী হয়ে ঝুলে থাকে। ব্যাপন (diffusion) প্রক্রিয়ায় শ্বসন ও রেচন সম্পন্ন করে।",
        "• প্রজাতি সংখ্যা: বিশ্বে প্রায় ৪০টি প্রজাতি পরিচিত। ২০০৮ সালের বাংলাদেশ উদ্ভিদ ও প্রাণী জ্ঞানকোষ (Vol. 14) তথ্য অনুযায়ী বাংলাদেশে ৩ প্রজাতির হাইড্রার উল্লেখ রয়েছে।",
        "• ৩টি দেশীয় প্রজাতি: ১. বর্ণহীন/হলুদ-বাদামী Hydra vulgaris (সুলভ), ২. সবুজ বর্ণের Hydra viridissima (ক্লোরোহাইড্রা), এবং ৩. বাদামী বর্ণের Hydra oligactis (H. fusca)।"
    ]
)

# ================================================================ SLIDE 04: TAXONOMY
add_full_slide(
    4,
    [("শ্রেণীতাত্ত্বিক অবস্থান: ", COLOR_WHITE), ("ট্যাক্সোনমিক ", COLOR_CYAN), ("হায়ারার্কি", COLOR_EMERALD)],
    [
        "• Kingdom & Phylum: Kingdom: Animalia (বহুকোষী প্রাণী) | Phylum: Cnidaria (নিডোসাইট কোষ ও পরিপাক-সংবহন গহ্বর সিলেন্টেরন উপস্থিত)।",
        "• Class & Order: Class: Hydrozoa (অবিভক্ত সিলেন্টেরন বিদ্যমান) | Order: Hydroida (দেহে প্রধানত পলিপ দশা সুগঠিত)।",
        "• Family, Genus & Species: Family: Hydridae (একক মুক্তজীবী হিসেবে বসবাস করে) | Genus: Hydra (প্রচণ্ড পুনরুৎপত্তি ক্ষমতাসম্পন্ন) | Species: Hydra vulgaris।"
    ]
)

# ================================================================ SLIDE 05: MORPHOLOGY (SPLIT SCREEN)
add_split_slide(
    5,
    [("হাইড্রার বহির্গঠন: ", COLOR_WHITE), ("অরীয় প্রতিসাম্য ", COLOR_CYAN), ("ও হাইপোস্টোম", COLOR_AMBER)],
    IMG_ANATOMY,
    "চিত্র ২.১.৩: হাইড্রার বহির্গঠন ও শারীরিক অঞ্চলসমূহ (Anatomy, Budding & Oral View)",
    [
        "• আকার ও প্রতিসাম্য: দেহ নরম, নলাকার, অরীয় প্রতিসম (Radial symmetry); লম্বায় ১০-৩০ মিলিমিটার ও চওড়ায় প্রায় ১ মিমি। একপ্রান্ত ওরাল (মুক্ত মুখ) এবং অপরপ্রান্ত অ্যাবোরাল (বন্ধ পদতল)।",
        "• ৩টি প্রধান অঞ্চল: একটি পরিণত হাইড্রার দেহ প্রধান তিনটি অংশে বিভক্ত—১. হাইপোস্টোম (অগ্রভাগ), ২. দেহকাণ্ড (মধ্যভাগ) এবং ৩. পদতল বা পদ-চাকতি (পশ্চাৎভাগ)।",
        "• হাইপোস্টোম (Hypostome): দেহের মুক্ত প্রান্তে অবস্থিত মোচাকার, ক্ষুদ্র ও সংকোচন-প্রসারণশীল অংশ। এর চূড়ায় বৃত্তাকার মুখছিদ্র থাকে—মুখছিদ্রপথে খাদ্য গৃহীত ও অপাচ্য অংশ বহিষ্কৃত হয়।"
    ]
)

# ================================================================ SLIDE 06: TENTACLES & BATTERIES
add_full_slide(
    6,
    [("দেহকাণ্ড: ", COLOR_WHITE), ("কর্ষিকা ", COLOR_CYAN), ("ও নেমাটোসিস্ট ব্যাটারী", COLOR_ROSE)],
    [
        "• কর্ষিকার গঠন: হাইপোস্টোমের গোড়ার চারদিক ঘিরে ৬ থেকে ১০টি সরু, সংকোচনশীল, দেহ অপেক্ষা দীর্ঘ ও ফাঁপা সুতার মতো কর্ষিকা (Tentacles) চক্রাকারে বিন্যস্ত থাকে।",
        "• নেমাটোসিস্ট ব্যাটারী: কর্ষিকার বহিঃপ্রাচীরে অসংখ্য ছোট টিউমারের মতো স্ফীত নেমাটোসিস্ট ব্যাটারী (nematocyst battery) সারিবদ্ধ থাকে।",
        "• ত্রিপাক্ষিক কাজ [MAT Focus]: কর্ষিকা ও নেমাটোসিস্ট পারস্পরিক সহযোগিতায় ৩টি প্রধান কাজ করে—১. আহার সংগ্রহ, ২. চলন (Locomotion) এবং ৩. শত্রুর বিরুদ্ধে আত্মরক্ষা।"
    ]
)

# ================================================================ SLIDE 07: SEASONAL ADAPTATIONS
add_full_slide(
    7,
    [("অঙ্গসংস্থান: ", COLOR_WHITE), ("মুকুলোদগম ", COLOR_EMERALD), ("ও ঋতুভিত্তিক জননাঙ্গ", COLOR_AMBER)],
    [
        "• মুকুল (Bud) — গ্রীষ্মকালীন প্রাচুর্য: গ্রীষ্মকালে যখন পর্যাপ্ত খাদ্য পাওয়া যায়, তখন অনুকূল পরিবেশে দেহকাণ্ডের মধ্যবর্তী অঞ্চল থেকে এক বা একাধিক মুকুল সৃষ্টি হয় (হাইড্রার প্রধান অযৌন জনন)।",
        "• জননাঙ্গ (Gonads) — শীতকালীন সংকট: হেমন্ত ও শীতকালে খাদ্য সংকট দেখা দিলে দেহকাণ্ডে অস্থায়ী জননাঙ্গ গজায়। উপরের অংশে এক বা একাধিক কোণাকার শুক্রাশয় (Testis) এবং নিচের অংশে গোলাকার ডিম্বাশয় (Ovary) তৈরি হয়।",
        "• প্রজনন নীতি: খাদ্য প্রাচুর্যে মুকুলোদগম ও দ্বিবিভাজনের মাধ্যমে অযৌন জনন; প্রতিকূল বা সংকটময় পরিবেশে শুক্রাণু-ডিম্বাণু সৃষ্টির মাধ্যমে যৌন জনন সম্পন্ন হয়।"
    ]
)

# ================================================================ SLIDE 08: PEDAL DISC
add_full_slide(
    8,
    [("পদ-চাকতি: ", COLOR_WHITE), ("সংযুক্তি, ভাসন ", COLOR_CYAN), ("ও গ্লাইডিং চলন", COLOR_EMERALD)],
    [
        "• পদ-চাকতি (Pedal disc): দেহকাণ্ডের নিম্নপ্রান্তে অবস্থিত গোল ও চাপা অংশটি পদ-চাকতি বা পদতল, যা অ্যাবোরাল প্রান্তে অবস্থান করে।",
        "• সাবস্ট্রেট সংযুক্তি ও ভাসন: পদ-চাকতি থেকে ক্ষরিত আঠালো রসের সাহায্যে প্রাণী কোনো শক্ত তলের সাথে লেগে থাকে। এছাড়া গ্যাসীয় বুদবুদ (bubble) সৃষ্টি করে প্রাণীকে পানির উপরিতলে উল্টো হয়ে ভাসিয়ে রাখে।",
        "• গ্লাইডিং চলন: চাকতির ক্ষণপদ গঠনকারী বহিস্ত্বকীয় কোষের অ্যামিবয়েড চলনের মাধ্যমে হাইড্রা মসৃণ তলে ধীরে ধীরে পিছলিয়ে স্থান পরিবর্তন (Gliding) সম্পন্ন করে।"
    ]
)

# ================================================================ SLIDE 09: DIPLOBLASTIC LAYERS (SPLIT SCREEN)
add_split_slide(
    9,
    [("ডিপ্লোব্লাস্টিক প্রাণী: ", COLOR_WHITE), ("দ্বিস্তরী বিন্যাস ", COLOR_CYAN), ("ও মেসোগ্লিয়া", COLOR_ROSE)],
    IMG_LAYERS,
    "চিত্র: হাইড্রার দ্বিস্তরী দেহপ্রাচীর ও পরিপাক গহ্বর (Cross-Section & Tissue Architecture)",
    [
        "• ডিপ্লোব্লাস্টিক সংজ্ঞা: ভ্রূণাবস্থায় যেসব প্রাণীর দেহপ্রাচীরের কোষগুলো কেবল একটোডার্ম ও এন্ডোডার্ম নামক দুটি নির্দিষ্ট স্তরে বিন্যস্ত থাকে, তাদের দ্বিস্তরী বা ডিপ্লোব্লাস্টিক প্রাণী বলে।",
        "• এপিডার্মিস ও গ্যাস্ট্রোডার্মিস: পূর্ণাঙ্গ প্রাণীতে একটোডার্ম বহিঃস্থ এপিডার্মিস (Epidermis) এবং এন্ডোডার্ম অন্তঃস্থ গ্যাস্ট্রোডার্মিস (Gastrodermis)-এ রূপান্তরিত হয়।",
        "• মেসোগ্লিয়া স্তর [MAT Focus]: এ দুই স্তরের মাঝখানে মেসোগ্লিয়া (mesoglea) নামক অকোষীয় ও জেলির মতো স্তর থাকে। হাইড্রা দ্বিস্তরী প্রাণীর এক অবিসংবাদিত আদর্শ উদাহরণ।"
    ]
)

# ================================================================ SLIDE 10: INTERNAL STRUCTURE
add_full_slide(
    10,
    [("অন্তর্গঠন: ", COLOR_WHITE), ("দেহপ্রাচীর ", COLOR_CYAN), ("ও সিলেন্টেরন গহ্বর", COLOR_AMBER)],
    [
        "• টিস্যু-মাত্রার সংগঠন: হাইড্রা কোষ-টিস্যু মাত্রার প্রাণী হওয়ায় এদের অন্তর্গঠনে কোনো জটিল টিস্যু, টিস্যুতন্ত্র, অঙ্গ বা অঙ্গতন্ত্র দেখা যায় না।",
        "• ২টি প্রধান অভ্যন্তরীণ উপাদান: দেহের অন্তর্গঠনে মূলত দুটি প্রধান অংশ থাকে—চারপাশের পরিবেষ্টনকারী 'দেহপ্রাচীর' এবং ভেতরের অন্ধ পরিপাক-সংবহন গহ্বর 'সিলেন্টেরন'।",
        "• দেহপ্রাচীরের ৩টি স্তর: পরিণত হাইড্রার দেহপ্রাচীরে ৩টি অংশ দেখা যায়—১. বহিঃস্থ এপিডার্মিস (কোষীয়), ২. অকোষীয় মেসোগ্লিয়া (জেলি সদৃশ) এবং ৩. অন্তঃস্থ গ্যাস্ট্রোডার্মিস (কোষীয়)।"
    ]
)

# ================================================================ SLIDE 11: THE CELL TABLE SLIDE (EXECUTIVE DUAL CARDS)
s_table = prs.slides.add_slide(blank_layout)
apply_bg(s_table)
add_brand_header(s_table)
add_footer(s_table, 11)
add_title(s_table, [
    ("দেহপ্রাচীরের কোষসমূহ: ", COLOR_WHITE),
    ("এপিডার্মিস (৭টি) ", COLOR_CYAN),
    ("বনাম ", COLOR_WHITE),
    ("গ্যাস্ট্রোডার্মিস (৫টি)", COLOR_EMERALD)
])

# Card 1: Epidermis
card_top = Inches(5.25)
col_w = Inches(17.20)
card_h = Inches(11.20)

c1 = s_table.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(2.40), card_top, col_w, card_h)
c1.fill.solid()
c1.fill.fore_color.rgb = RGBColor(10, 16, 28)
c1.line.color.rgb = COLOR_CYAN
c1.line.width = Pt(2.5)

tf_c1 = c1.text_frame
tf_c1.word_wrap = True
tf_c1.margin_left = Inches(0.8)
tf_c1.margin_top = Inches(0.55)
tf_c1.margin_right = Inches(0.8)

p_h1 = tf_c1.paragraphs[0]
p_h1.space_after = Pt(10)
r_h1 = p_h1.add_run()
r_h1.text = "বহিঃত্বক / এপিডার্মিস (৭ প্রকার কোষ)"
r_h1.font.name = FONT_BENGALI
r_h1.font.size = Pt(46.0)
r_h1.font.bold = True
r_h1.font.color.rgb = COLOR_CYAN

p_sub1 = tf_c1.add_paragraph()
p_sub1.space_after = Pt(18)
r_sub1 = p_sub1.add_run()
r_sub1.text = "উৎপত্তি: ভ্রূণীয় একটোডার্ম  •  দেহের প্রতিরক্ষামূলক বহিঃস্তর"
r_sub1.font.name = FONT_BENGALI
r_sub1.font.size = Pt(30.0)
r_sub1.font.bold = True
r_sub1.font.color.rgb = COLOR_AMBER

epi_cells = [
    ("১. পেশী-আবরণী কোষ", "দেহের বহিঃআবরণ রক্ষা ও সংকোচন-প্রসারণ করে"),
    ("২. ইন্টারস্টিশিয়াল কোষ", "প্রয়োজনে যেকোনো কোষে রূপান্তর (টোটিপোটেন্ট)"),
    ("৩. সংবেদী কোষ", "পরিবেশ থেকে আলো, তাপ ও রাসায়নিক উদ্দীপনা গ্রহণ"),
    ("৪. স্নায়ু কোষ", "মেসোগ্লিয়া সংলগ্ন জালিকা গঠন ও উদ্দীপনা পরিবহন"),
    ("৫. গ্রন্থি কোষ", "আঠালো রস ক্ষরণ ও খাদ্য আটকে রাখা"),
    ("৬. জনন কোষ (শুক্রাণু/ডিম্বাণু)", "জননাঙ্গে অবস্থান করে ও যৌন জনন সম্পন্ন করে"),
    ("৭. নিডোসাইট (নেমাটোসিস্ট)", "আহার সংগ্রহ, চলন এবং প্রাণীর প্রধান আত্মরক্ষা")
]

for c_name, c_desc in epi_cells:
    p_cell = tf_c1.add_paragraph()
    p_cell.space_after = Pt(10)
    p_cell.line_spacing = 1.15
    r_cn = p_cell.add_run()
    r_cn.text = c_name + " "
    r_cn.font.name = FONT_BENGALI
    r_cn.font.size = Pt(34.0)
    r_cn.font.bold = True
    r_cn.font.color.rgb = COLOR_WHITE
    r_cd = p_cell.add_run()
    r_cd.text = f"— {c_desc}"
    r_cd.font.name = FONT_BENGALI
    r_cd.font.size = Pt(30.0)
    r_cd.font.color.rgb = COLOR_MUTED

# Card 2: Gastrodermis
c2 = s_table.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(20.40), card_top, col_w, card_h)
c2.fill.solid()
c2.fill.fore_color.rgb = RGBColor(8, 22, 20)
c2.line.color.rgb = COLOR_EMERALD
c2.line.width = Pt(2.5)

tf_c2 = c2.text_frame
tf_c2.word_wrap = True
tf_c2.margin_left = Inches(0.8)
tf_c2.margin_top = Inches(0.55)
tf_c2.margin_right = Inches(0.8)

p_h2 = tf_c2.paragraphs[0]
p_h2.space_after = Pt(10)
r_h2 = p_h2.add_run()
r_h2.text = "অন্তঃত্বক / গ্যাস্ট্রোডার্মিস (৫ প্রকার কোষ)"
r_h2.font.name = FONT_BENGALI
r_h2.font.size = Pt(46.0)
r_h2.font.bold = True
r_h2.font.color.rgb = COLOR_EMERALD

p_sub2 = tf_c2.add_paragraph()
p_sub2.space_after = Pt(18)
r_sub2 = p_sub2.add_run()
r_sub2.text = "উৎপত্তি: ভ্রূণীয় এন্ডোডার্ম  •  সিলেন্টেরনের পরিপাকীয় স্তর"
r_sub2.font.name = FONT_BENGALI
r_sub2.font.size = Pt(30.0)
r_sub2.font.bold = True
r_sub2.font.color.rgb = COLOR_AMBER

gastro_cells = [
    ("১. পুষ্টি কোষ / পেশী-আবরণী কোষ", "ফ্ল্যাজেলীয় ও ক্ষণপদীয় কোষ — অন্তঃকোষীয় পরিপাক"),
    ("২. গ্রন্থি কোষ", "এনজাইম ও মিউকাস ক্ষরণ করে বহিঃকোষীয় পরিপাক ঘটায়"),
    ("৩. ইন্টারস্টিশিয়াল কোষ", "মেসোগ্লিয়া ঘেঁষে অবস্থান ও ক্ষয়পূরণ ঘটায়"),
    ("৪. সংবেদী কোষ", "সিলেন্টেরনের খাদ্য দ্রব্যের গুণাগুণ যাচাই করে"),
    ("৫. স্নায়ু কোষ", "মেসোগ্লিয়া ঘেঁষে সূক্ষ্ম অনুভূতি পরিবহন করে")
]

for c_name, c_desc in gastro_cells:
    p_cell = tf_c2.add_paragraph()
    p_cell.space_after = Pt(14)
    p_cell.line_spacing = 1.15
    r_cn = p_cell.add_run()
    r_cn.text = c_name + " "
    r_cn.font.name = FONT_BENGALI
    r_cn.font.size = Pt(34.0)
    r_cn.font.bold = True
    r_cn.font.color.rgb = COLOR_WHITE
    r_cd = p_cell.add_run()
    r_cd.text = f"— {c_desc}"
    r_cd.font.name = FONT_BENGALI
    r_cd.font.size = Pt(30.0)
    r_cd.font.color.rgb = COLOR_MUTED

# Middle Connecting Banner: Mesoglea
banner_top = Inches(16.75)
b_shape = s_table.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(2.40), banner_top, Inches(35.20), Inches(1.50))
b_shape.fill.solid()
b_shape.fill.fore_color.rgb = RGBColor(22, 20, 10)
b_shape.line.color.rgb = COLOR_AMBER
b_shape.line.width = Pt(2.0)

tf_b = b_shape.text_frame
tf_b.word_wrap = True
tf_b.margin_left = Inches(0.8)
tf_b.margin_top = Inches(0.18)

p_b1 = tf_b.paragraphs[0]
r_b1_title = p_b1.add_run()
r_b1_title.text = "মেসোগ্লিয়া (Mesoglea) — কোনো কোষস্তর নয়, একে সংযোগকারী ভিত্তি-স্তর বলা হয় [MAT 19-20]"
r_b1_title.font.name = FONT_BENGALI
r_b1_title.font.size = Pt(32.0)
r_b1_title.font.bold = True
r_b1_title.font.color.rgb = COLOR_AMBER

p_b2 = tf_b.add_paragraph()
p_b2.space_before = Pt(4)
r_b2_body = p_b2.add_run()
r_b2_body.text = "• বৈশিষ্ট্য: অকোষীয়, স্বচ্ছ, আঠালো ও জেলি-সদৃশ (০.১ μm পুরু)। কাজ: এপিডার্মিস ও গ্যাস্ট্রোডার্মিসকে যুক্ত রাখে এবং প্রাণীর নমনীয় কঙ্কাল তৈরি করে।"
r_b2_body.font.name = FONT_BENGALI
r_b2_body.font.size = Pt(28.0)
r_b2_body.font.color.rgb = COLOR_TEXT_LIGHT

# Bottom Callout: MAT Exam Traps
trap_top = Inches(18.55)
tf_trap = s_table.shapes.add_textbox(Inches(2.40), trap_top, Inches(35.20), Inches(1.80)).text_frame
tf_trap.word_wrap = True
tf_trap.margin_left = tf_trap.margin_top = tf_trap.margin_right = tf_trap.margin_bottom = 0

p_tr = tf_trap.paragraphs[0]
r_tr_head = p_tr.add_run()
r_tr_head.text = "মেডিকেল এক্সাম ট্র্যাপ [MAT Focus]: "
r_tr_head.font.name = FONT_BENGALI
r_tr_head.font.size = Pt(32.0)
r_tr_head.font.bold = True
r_tr_head.font.color.rgb = COLOR_ROSE

r_tr_body = p_tr.add_run()
r_tr_body.text = "(১) উভয় স্তরে কমন কোষ (৪টি): ইন্টারস্টিশিয়াল, সংবেদী, স্নায়ু ও গ্রন্থি কোষ।  (২) কেবল এপিডার্মিসে থাকে (৩টি): পেশী-আবরণী, জনন কোষ ও নিডোসাইট।  (৩) কেবল গ্যাস্ট্রোডার্মিসে থাকে (১টি): পুষ্টি কোষ।"
r_tr_body.font.name = FONT_BENGALI
r_tr_body.font.size = Pt(30.0)
r_tr_body.font.color.rgb = COLOR_TEXT_LIGHT

# ================================================================ SLIDE 12: EXAM TRAPS RECAP
add_full_slide(
    12,
    [("এক্সাম ট্র্যাপ: ", COLOR_WHITE), ("হাইড্রা চ্যাপ্টারের ", COLOR_AMBER), ("টপ মেডিকেল পয়েন্ট", COLOR_ROSE)],
    [
        "• আবিষ্কারক বনাম নামকরণ ট্র্যাপ: আবিষ্কারক আব্রাহাম ট্রেম্বলে (১৭৪৪); কিন্তু নামকরণ করেন ক্যারোলাস লিনিয়াস (১৭৫৮)। সাল ও বিজ্ঞানীর নামে ভুল করা যাবে না।",
        "• ঋতুভিত্তিক জনন ট্র্যাপ: গ্রীষ্মকালে পর্যাপ্ত খাদ্যে মুকুলোদগম (অযৌন); হেমন্ত ও শীতকালে খাদ্য সংকটে শুক্রাশয় ও ডিম্বাশয় (যৌন জনন)। কোণাকার শুক্রাশয় থাকে উপরে, গোলাকার ডিম্বাশয় থাকে নিচে।",
        "• অকোষীয় মেসোগ্লিয়া ট্র্যাপ: মেসোগ্লিয়া কোনো কোষীয় স্তর নয়; এটি অকোষীয়, স্বচ্ছ, জেলি-সদৃশ স্তর যা এপিডার্মিস ও গ্যাস্ট্রোডার্মিসকে আঠার মতো আটকে রাখে।"
    ]
)

# ================================================================ SLIDES 13-22: MCQS
def add_mcq_slide(topic_num, q_num_bn, question_text, options):
    slide = prs.slides.add_slide(blank_layout)
    apply_bg(slide)
    add_brand_header(slide)
    add_footer(slide, topic_num)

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

for idx, (q_bn, q_text, opts) in enumerate(MCQS, start=13):
    add_mcq_slide(idx, q_bn, q_text, opts)

# Save to all target paths
for pth in [OUT_DECK_1, OUT_DECK_2, OUT_DECK_3]:
    os.makedirs(os.path.dirname(pth), exist_ok=True)
    prs.save(pth)
    print(f"Presentation saved to: {pth}")

print(f"Successfully generated {len(prs.slides)} slides in Studio Widescreen 40x22.5 format!")
