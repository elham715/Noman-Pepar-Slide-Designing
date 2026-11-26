#!/usr/bin/env python3
"""
Generate Masterclass Biology Deck: Hydra (অধ্যায় ২: প্রাণীর পরিচিতি - হাইড্রা)
Version 3: Fully Enforcing:
- "Keep ONE PART in ONE SLIDE": Absolute anti-congestion, zero cramped boxes.
- Full-Width Spacious Floating Typography (Pt 54-58 body, Pt 92-96 title).
- Rigorous coverage of Pages 63, 64, 65, 66 (Every epidermal cell type, typical cnidocyte, 4 nematocysts, discharge mechanism, gastrodermal cells).
- Scientific visuals (Lernaean dragon, darkfield living hydra, budding anatomy, diploblastic layers).
- 10 Serial Medical & Board MCQs (1 per slide).
Format: Studio Widescreen 40.0" x 22.5" (3.0x Scale of 16:9)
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

IMG_DRAGON   = os.path.join(ASSETS, "hydra_dragon_mythology.jpg")
IMG_VULGARIS = os.path.join(ASSETS, "hydra_vulgaris_microscopy.jpg")
IMG_ANATOMY  = os.path.join(ASSETS, "hydra_budding_anatomy_dark.png")
IMG_LAYERS   = os.path.join(ASSETS, "hydra_diploblastic_layers_dark.png")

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
TOTAL_SLIDES = 31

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
    
    ("০৬", "হাইড্রার পেশী-আবরণী কোষের মায়োনিম সূত্রকের কাজ কী?",
     ["(ক) এনজাইম ক্ষরণ", "(খ) পেশীর মতো সংকোচন-প্রসারণ ঘটিয়ে চলনে সহায়তা", "(গ) বিষ ক্ষরণ", "(ঘ) খাদ্য পরিপাক"]),
    
    ("০৭", "হাইড্রার দেহের সব কোষ প্রতি ৪৫ দিন পর পর কোন কোষ দিয়ে প্রতিস্থাপিত হয়? [MAT 23-24]",
     ["(ক) গ্রন্থি কোষ", "(খ) সংবেদী কোষ", "(গ) ইন্টারস্টিশিয়াল কোষ (টটিপোটেন্ট)", "(ঘ) নিডোসাইট"]),
    
    ("০৮", "আদর্শ নিডোসাইটের ক্যাপসুল কোন উপাদানে গঠিত এবং বিষাক্ত তরলটির নাম কী? [MAT 20-21]",
     ["(ক) কাইটিন ও সেলুলোজ", "(খ) প্রোটিন ও ফেনলে গঠিত হিপনোটক্সিন", "(গ) গ্লুকোজ ও লিপিড", "(ঘ) হিমোসায়ানিন"]),
    
    ("০৯", "হাইড্রার চার প্রকার নেমাটোসিস্টের মধ্যে ক্ষুদ্রতম নেমাটোসিস্ট কোনটি? [MAT 17-18]",
     ["(ক) স্টিনোটিল", "(খ) ভলভেন্ট", "(গ) স্ট্রেপটোলিন গ্লুটিন্যান্ট", "(ঘ) স্টেরিওলিন গ্লুটিন্যান্ট"]),
    
    ("১০", "নেমাটোসিস্টের সূত্রক নিক্ষিপ্ত হলে তা পুনরায় প্রতিস্থাপিত হতে কত সময় লাগে?",
     ["(ক) ১২ ঘণ্টা", "(খ) ২৪ ঘণ্টা", "(গ) ৪৮ ঘণ্টা", "(ঘ) ৭২ ঘণ্টা"]),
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

def add_full_slide(topic_num, b_title, bullets, body_size=54):
    slide = prs.slides.add_slide(blank_layout)
    apply_bg(slide)
    add_brand_header(slide)
    add_footer(slide, topic_num)
    add_title(slide, b_title)

    t_box = slide.shapes.add_textbox(Inches(2.40), Inches(5.50), Inches(W - 4.80), Inches(14.00))
    tf = t_box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

    for idx, bullet in enumerate(bullets):
        p_b = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p_b.space_after = Pt(36.0)
        p_b.line_spacing = 1.35
        if ":" in bullet:
            parts = bullet.split(":", 1)
            r_head = p_b.add_run()
            r_head.text = parts[0] + ":"
            r_head.font.name = FONT_BENGALI
            r_head.font.size = Pt(body_size + 2)
            r_head.font.bold = True
            r_head.font.color.rgb = COLOR_CYAN
            
            r_body = p_b.add_run()
            r_body.text = parts[1]
            r_body.font.name = FONT_BENGALI
            r_body.font.size = Pt(body_size)
            r_body.font.color.rgb = COLOR_TEXT_LIGHT
        else:
            r_b = p_b.add_run()
            r_b.text = bullet
            r_b.font.name = FONT_BENGALI
            r_b.font.size = Pt(body_size)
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

# ================================================================ SLIDE 02: DISCOVERY & MYTHOLOGY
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

# ================================================================ SLIDE 03: HABITAT & SPECIES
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

# ================================================================ SLIDE 05: MORPHOLOGY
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

# ================================================================ SLIDE 09: DIPLOBLASTIC LAYERS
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

# ================================================================ SLIDE 10: EPIDERMIS OVERVIEW (Page 63)
add_full_slide(
    10,
    [("এপিডার্মিস: ", COLOR_WHITE), ("বহিঃত্বকের গঠন ", COLOR_CYAN), ("ও ৭ প্রকার কোষ", COLOR_AMBER)],
    [
        "• বহিরাবরণ ও কিউটিকল: হাইড্রার দেহপ্রাচীর বাইরে থেকে একটি পাতলা, নমনীয় ও প্রতিরক্ষামূলক কিউটিকল (cuticle) দ্বারা আবৃত থাকে। এই এপিডার্মিস দেহের সুরক্ষা নিশ্চিত করে।",
        "• ৭ প্রকার কোষের বিন্যাস: এপিডার্মিসে কাজের ভিন্নতা অনুযায়ী ৭ ধরনের কোষ থাকে: ১. পেশী-আবরণী কোষ, ২. ইন্টারস্টিশিয়াল কোষ, ৩. সংবেদী কোষ, ৪. স্নায়ু কোষ, ৫. গ্রন্থি কোষ, ৬. জনন কোষ এবং ৭. নিডোসাইট।",
        "• প্রধান দায়িত্ব: দেহের বহিরাবরণ রক্ষা, আত্মরক্ষা, খাদ্য গ্রহণ, অনুভূতি গ্রহণ ও প্রজনন সম্পন্ন করা।"
    ]
)

# ================================================================ SLIDE 11: CELL 1 - MUSCULO-EPITHELIAL (Page 63)
add_full_slide(
    11,
    [("১. পেশী-আবরণী কোষ: ", COLOR_WHITE), ("গঠন ", COLOR_CYAN), ("ও ৬টি প্রধান কাজ", COLOR_EMERALD)],
    [
        "• আকার ও অবস্থান [MAT 16-17]: এপিডার্মিসের কোষে সংখ্যায় সবচেয়ে বেশি ও আকারে বড়। কোষগুলো কোণাকার বা নাশপাতি আকৃতির এবং সম্পূর্ণ এপিডার্মিসের পুরুত্ব বরাবর মেসোগ্লিয়ার উপর ভিত্তি করে অবস্থান করে।",
        "• মিউকাস দানা ও মায়োনিম: কোষের মুক্ত চওড়া প্রান্তে একসারি গোলাকার মিউকাস দানা থাকে। ভেতরের সরু প্রান্তের দুপাশে প্রসারিত পেশী-লেজে সূত্রকের মতো মায়োনিম (myoneme) তন্তু থাকে।",
        "• বহুমাত্রিক ৬টি কাজ: (১) দেহাবরণ রক্ষা, (২) মিউকাস দিয়ে কিউটিকল গঠন ও দেহ পিচ্ছিল রাখা, (৩) কর্ষিকায় নিডোব্লাস্ট ধারণ, (৪) মায়োনিম সংকুচিত করে চলন ও খাদ্যগ্রহণ, (৫) সাবস্ট্রেটে দেহ আবদ্ধ রাখা, (৬) মিউকাস অংশ শ্বসনে সহায়তা।"
    ]
)

# ================================================================ SLIDE 12: CELL 2 - INTERSTITIAL & TOTIPOTENCY (Page 63-64)
add_full_slide(
    12,
    [("২. ইন্টারস্টিশিয়াল কোষ: ", COLOR_WHITE), ("টটিপোটেন্সি ", COLOR_ROSE), ("ও পুনরুৎপত্তি", COLOR_AMBER)],
    [
        "• সূক্ষ্ম গঠন: পেশী-আবরণী কোষের ফাঁকে ফাঁকে মেসোগ্লিয়া ঘেঁষে অবস্থিত ৫ μm ব্যাসের গোল বা তিনকোণা কোষ। এরা সম্মিলিতভাবে হাইপোস্টোমের নিচে একটি 'বৃদ্ধি এলাকা' (growth zone) তৈরি করে।",
        "• টটিপোটেন্ট ক্ষমতা [MAT 23-24, 18-19]: এই কোষগুলো যেকোনো কোষে রূপান্তরের ক্ষমতা রাখে। এরা মুকুল, জননকোষ ও নিডোসাইট সৃষ্টি করে এবং গ্যাস্ট্রোডার্মিসের যেকোনো নষ্ট কোষ পুনর্গঠন করে।",
        "• ব্রাইনের ৪৫ দিনের প্রতিস্থাপন (Brien, 1955): বিজ্ঞানী ব্রাইন প্রমাণ করেন যে প্রতি ৪৫ দিন পর পর হাইড্রার দেহের সকল কোষ এই ইন্টারস্টিশিয়াল কোষের বিভাজনের মাধ্যমে সম্পূর্ণরূপে নতুন কোষে প্রতিস্থাপিত হয়!"
    ]
)

# ================================================================ SLIDE 13: CELLS 3 & 4 - SENSORY & NERVE (Page 64)
add_full_slide(
    13,
    [("৩ ও ৪. সংবেদী ও স্নায়ু কোষ: ", COLOR_WHITE), ("উদ্দীপনা গ্রহণ ", COLOR_CYAN), ("ও স্নায়ু-জালিকা", COLOR_AMBER)],
    [
        "• সংবেদী কোষ (Sensory Cell): লম্বা ও সরু কোষ, কর্ষিকা, হাইপোস্টোম ও পদ-চাকতিতে বেশি থাকে। মুক্তপ্রান্তে সংবেদী রোম (sensory hair) থাকে যা আলো, তাপ ও রাসায়নিক স্পর্শ গ্রহণ করে স্নায়ুকোষে পাঠায়।",
        "• স্নায়ু কোষ (Nerve Cell): মেসোগ্লিয়ার গায়ে সংলগ্ন অনিয়ত আকারের কোষ। সূক্ষ্ম শাখান্বিত স্নায়ু-রোমগুলো পরস্পর মিলে মেসোগ্লিয়ার উপর একটি অখণ্ড 'স্নায়ু-জালিকা' (nerve net) গঠন করে।",
        "• সমন্বয় সাধন: সংবেদী কোষ থেকে উদ্দীপনা গ্রহণ করে স্নায়ু কোষ দেহের সব কোষে পরিবহন করে এবং প্রাণীর সমস্ত শারীরবৃত্তীয় কাজের মধ্যে নিবিড় সমন্বয় ঘটায়।"
    ]
)

# ================================================================ SLIDE 14: CELLS 5 & 6 - GLAND & GERM CELLS (Page 64)
add_full_slide(
    14,
    [("৫ ও ৬. গ্রন্থি ও জনন কোষ: ", COLOR_WHITE), ("ক্ষরণ, ভাসন ", COLOR_EMERALD), ("ও যৌন প্রজনন", COLOR_ROSE)],
    [
        "• গ্রন্থি কোষ (Gland Cell): ক্ষরণকারী দানাবিশিষ্ট রূপান্তরিত কোষ। মুখছিদ্রের চারদিকে ও পদ-চাকতিতে প্রচুর থাকে। আঠালো মিউকাস ক্ষরণ করে বস্তুর সাথে আটকে থাকা, বুদবুদ সৃষ্টি করে ভাসতে এবং খাদ্য গলাধঃকরণে সাহায্য করে।",
        "• জনন কোষ (Germ Cell): হেমন্ত ও শীতকালে অস্থায়ী জননাঙ্গে অবস্থান করে। দুই প্রকার—শুক্রাণু ও ডিম্বাণু।",
        "• শুক্রাণু ও ডিম্বাণুর রূপতত্ত্ব: শুক্রাণু অতি ক্ষুদ্র, স্ফীত মস্তক, সেন্ট্রিওলযুক্ত সংকীর্ণ মধ্যখণ্ড ও লম্বা লেজবিশিষ্ট। ডিম্বাণুটি বৃহৎ ও গোলাকার এবং এর সাথে ৩টি পোলার বডি (polar bodies) যুক্ত থাকে।"
    ]
)

# ================================================================ SLIDE 15: CELL 7 - CNIDOCYTE OVERVIEW (Page 64)
add_full_slide(
    15,
    [("৭. নিডোসাইট কোষ: ", COLOR_WHITE), ("অস্ত্রভাণ্ডার ", COLOR_CYAN), ("ও আত্মরক্ষা", COLOR_ROSE)],
    [
        "• বিস্তৃতি ও অবস্থান [MAT 19-20]: পদতল ছাড়া বহিরাবরণের সর্বত্র, বিশেষ করে কর্ষিকার পেশী-আবরণী কোষের ফাঁকে বা ভেতরে নিডোসাইট অনুপ্রবিষ্ট থাকে। পরিস্ফুটনরত দশাকে নিডোব্লাস্ট (cnidoblast) বলে।",
        "• প্রধান অঙ্গাণু: দ্বিস্তরী আবরণবেষ্টিত কোষটির ভেতরে বিষাক্ত রসে পূর্ণ ক্যাপসুল 'নেমাটোসিস্ট', মুক্তপ্রান্তে সংবেদী 'নিডোসিল' এবং ঢাকনা 'অপারকুলাম' থাকে।",
        "• বহুমাত্রিক ভূমিকা: (১) শিকারকে অবশ ও নিস্তেজ করা, (২) প্রতিকূল পরিবেশে শত্রুর হাত থেকে আত্মরক্ষা, (৩) চলনে সহায়তা, এবং (৪) কোনো বস্তুকে শক্তভাবে আঁকড়ে ধরা।"
    ]
)

# ================================================================ SLIDE 16: TYPICAL CNIDOCYTE STRUCTURE (Page 65)
add_full_slide(
    16,
    [("আদর্শ নিডোসাইটের গঠন: ", COLOR_WHITE), ("হিপনোটক্সিন ", COLOR_AMBER), ("ও ৫টি অঙ্গাণু", COLOR_CYAN)],
    [
        "• নেমাটোসিস্ট ও হিপনোটক্সিন [MAT 20-21]: কাইটিনের মতো আবরণে তৈরি ক্যাপসুল। এর বিষাক্ত তরল হিপনোটক্সিন প্রোটিন ও ফেনল (Protein + Phenol) দ্বারা গঠিত। সূত্রকের চওড়া গোড়াকে বাট/শ্যাফট বলে, যাতে ৩টি বড় তীক্ষ্ণ বার্ব ও সর্পিল বার্বিউল থাকে।",
        "• নিডোসিল ট্রিগার: মুক্তপ্রান্তের শক্ত সংবেদী কাঁটা যা প্রকৃতপক্ষে একটি রূপান্তরিত সিলিয়াম (modified cilium)। শিকার স্পর্শ করামাত্র এটি ট্রিগারের মতো কাজ করে অপারকুলাম খুলে দেয়।",
        "• আবরণ, অপারকুলাম ও ল্যাসো: দ্বিস্তরী আবরণ, ক্যাপসুলের ঢাকনা অপারকুলাম এবং নিচে অবস্থিত প্যাঁচানো সূত্রক ল্যাসো (lasso) যা নেমাটোসিস্টকে কোষের সাথে দৃঢ়ভাবে বেঁধে রাখে।"
    ]
)

# ================================================================ SLIDE 17: 4 TYPES OF NEMATOCYSTS (Page 65-66)
add_full_slide(
    17,
    [("৪ প্রকার নেমাটোসিস্ট: ", COLOR_WHITE), ("ভার্নার (Werner) ক্লাসিফিকেশন ", COLOR_AMBER), ("ও বৈশিষ্ট্য", COLOR_EMERALD)],
    [
        "• ১. স্টিনোটিল বা পেনিট্র্যান্ট (Stenotele): বৃহত্তম নেমাটোসিস্ট; প্রশস্ত বাট, ৩টি বড় তীক্ষ্ণ বার্ব ও ৩ সারি বার্বিউলযুক্ত। সূত্রক উন্মুক্ত। শিকারের দেহে বিষাক্ত হিপনোটক্সিন প্রবেশ করিয়ে অবশ করে।",
        "• ২. ভলভেন্ট বা ডেসপোনিম (Volvent): অপেক্ষাকৃত ছোট; সূত্রক খাটো, মোটা, স্থিতিস্থাপক ও কাঁটাহীন। শীর্ষদেশ বন্ধ। নিক্ষিপ্ত হলে কর্ক-স্ক্রুর মতো শিকারকে পেঁচিয়ে শক্তভাবে আঁকড়ে ধরে।",
        "• ৩. স্ট্রেপটোলিন ও ৪. স্টেরিওলিন [MAT 17-18]: স্ট্রেপটোলিনের সূত্রক সর্পিল কাঁটাযুক্ত। অপরদিকে স্টেরিওলিন হলো হাইড্রার ক্ষুদ্রতম নেমাটোসিস্ট (কাঁটাবিহীন)। উভয়ই আঠালো রস ক্ষরণ করে শিকার আটকাতে ও চলনে সাহায্য করে।"
    ]
)

# ================================================================ SLIDE 18: DISCHARGE MECHANISM (Page 66)
add_full_slide(
    18,
    [("সূত্রক নিক্ষেপ কৌশল: ", COLOR_WHITE), ("হাইড্রোস্ট্যাটিক চাপ ", COLOR_CYAN), ("ও প্রতিস্থাপন", COLOR_AMBER)],
    [
        "• নিক্ষেপ মেকানিজম: শিকার কাছে এলে প্রাচীরের ভেদ্যতা বাড়ে এবং পলি-γ-গ্লুটামেট ক্ষরিত হয়। এতে পানি প্রবেশ করে প্রচণ্ড হাইড্রোস্ট্যাটিক চাপ তৈরি হয়। নিডোসিল স্পর্শ করামাত্র অপারকুলাম খুলে ক্ষিপ্রবেগে সূত্রক নিক্ষিপ্ত হয়।",
        "• অপ্রত্যাবর্তনীয় নীতি: একবার নিক্ষিপ্ত সূত্রক আর কখনোই নিডোসাইটে ফিরে আনা যায় না বা পুনরায় ব্যবহার করা যায় না। ব্যবহৃত নিডোসাইট গ্যাস্ট্রোডার্মিসে গিয়ে খাদ্যবস্তুর মতো হজম হয়ে যায়।",
        "• ৪৮ ঘণ্টায় প্রতিস্থাপন: ব্যবহৃত নিডোসাইটের শূন্যস্থান পূরণে ইন্টারস্টিশিয়াল কোষ মাত্র ৪৮ ঘণ্টার মধ্যে রূপান্তরিত হয়ে সম্পূর্ণ নতুন নিডোসাইট তৈরি করে!"
    ]
)

# ================================================================ SLIDE 19: GASTRODERMAL CELLS & MESOGLEA
add_full_slide(
    19,
    [("গ্যাস্ট্রোডার্মিসের ৫টি কোষ: ", COLOR_WHITE), ("অন্তঃত্বক ", COLOR_EMERALD), ("ও মেসোগ্লিয়ার ভিত্তি", COLOR_AMBER)],
    [
        "• মেসোগ্লিয়া (Mesoglea) [MAT 19-20]: কোনো কোষস্তর নয়—এটি ০.১ μm পুরু, অকোষীয়, স্বচ্ছ, জেলি-সদৃশ সংযোগকারী ভিত্তি-স্তর। এটি এপিডার্মিস ও গ্যাস্ট্রোডার্মিসকে যুক্ত রাখে এবং প্রাণীর নমনীয় কঙ্কাল হিসেবে কাজ করে।",
        "• গ্যাস্ট্রোডার্মিসের ৫টি কোষ: (১) পুষ্টি কোষ (ফ্ল্যাজেলীয় ও ক্ষণপদীয় কোষ যা অন্তঃকোষীয় পরিপাক ঘটায়), (২) গ্রন্থি কোষ (এনজাইম ক্ষরণ করে বহিঃকোষীয় পরিপাক ঘটায়), (৩) ইন্টারস্টিশিয়াল কোষ, (৪) সংবেদী কোষ, এবং (৫) স্নায়ু কোষ।",
        "• পরিপাকের সমন্বয়: গ্যাস্ট্রোডার্মিসের মূল কাজ হলো সিলেন্টেরনে শিকারের রাসায়নিক পরিপাক সম্পন্ন করা ও পুষ্টি শোষণ করা।"
    ]
)

# ================================================================ SLIDE 20: FULL-WIDTH COMPARATIVE MATRIX
add_full_slide(
    20,
    [("তুলনামূলক ম্যাট্রিক্স: ", COLOR_WHITE), ("এপিডার্মিস (৭টি) ", COLOR_CYAN), ("বনাম গ্যাস্ট্রোডার্মিস (৫টি)", COLOR_EMERALD)],
    [
        "• উৎপত্তি ও স্তরভেদ: এপিডার্মিস ভ্রূণীয় একটোডার্ম থেকে উৎপন্ন হয়ে বহিরাবরণ তৈরি করে (৭ প্রকার কোষ)। গ্যাস্ট্রোডার্মিস ভ্রূণীয় এন্ডোডার্ম থেকে উৎপন্ন হয়ে সিলেন্টেরনের অভ্যন্তরীণ আস্তরণ তৈরি করে (৫ প্রকার কোষ)।",
        "• উভয় স্তরে বিদ্যমান সাধারণ কোষ (৪টি): ইন্টারস্টিশিয়াল কোষ, সংবেদী কোষ, স্নায়ু কোষ এবং গ্রন্থি কোষ—এই ৪টি কোষ এপিডার্মিস ও গ্যাস্ট্রোডার্মিস উভয় স্তরেই পাওয়া যায়।",
        "• স্তর-নির্দিষ্ট অনন্য কোষসমূহ: কেবল এপিডার্মিসে থাকে ৩টি কোষ—পেশী-আবরণী, জনন কোষ ও নিডোসাইট। অপরদিকে কেবল গ্যাস্ট্রোডার্মিসে থাকে ১টি কোষ—পুষ্টি কোষ (পুষ্টি-পেশী কোষ)।"
    ]
)

# ================================================================ SLIDE 21: EXAM TRAPS RECAP
add_full_slide(
    21,
    [("এক্সাম ট্র্যাপ: ", COLOR_WHITE), ("হাইড্রা চ্যাপ্টারের ", COLOR_AMBER), ("টপ মেডিকেল পয়েন্ট", COLOR_ROSE)],
    [
        "• আবিষ্কারক বনাম নামকরণ ট্র্যাপ: আবিষ্কারক আব্রাহাম ট্রেম্বলে (১৭৪৪); কিন্তু নামকরণ করেন ক্যারোলাস লিনিয়াস (১৭৫৮)। সাল ও বিজ্ঞানীর নামে ভুল করা যাবে না।",
        "• ঋতুভিত্তিক জনন ট্র্যাপ: গ্রীষ্মকালে পর্যাপ্ত খাদ্যে মুকুলোদগম (অযৌন); হেমন্ত ও শীতকালে খাদ্য সংকটে শুক্রাশয় ও ডিম্বাশয় (যৌন জনন)। কোণাকার শুক্রাশয় থাকে উপরে, গোলাকার ডিম্বাশয় থাকে নিচে।",
        "• টটিপোটেন্সি ও ৪৫ দিনের প্রতিস্থাপন: ইন্টারস্টিশিয়াল কোষের টটিপোটেন্ট ক্ষমতার কারণে প্রতি ৪৫ দিনে হাইড্রার সব কোষ প্রতিস্থাপিত হয় (Brien, 1955)।"
    ]
)

# ================================================================ SLIDES 22-31: MCQS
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

for idx, (q_bn, q_text, opts) in enumerate(MCQS, start=22):
    add_mcq_slide(idx, q_bn, q_text, opts)

# Save to all target paths
for pth in [OUT_DECK_1, OUT_DECK_2, OUT_DECK_3]:
    os.makedirs(os.path.dirname(pth), exist_ok=True)
    prs.save(pth)
    print(f"Presentation saved to: {pth}")

print(f"Successfully generated {len(prs.slides)} slides in Studio Widescreen 40x22.5 format!")
