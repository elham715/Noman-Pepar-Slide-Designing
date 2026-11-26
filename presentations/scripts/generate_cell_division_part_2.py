#!/usr/bin/env python3
"""
Generate Pepar Academic Biology Masterclass Deck: Cell Division (Part 2)
Strictly adheres to:
- Cover Slide 01 matching Pepar_Master_Background_Template.pptx (Signature bg + Big logo)
- White header size 33
- Next header (Topic sub-heading) size 24 (Blue/Accent)
- Below body texts size 18 (Spacious, airy, max 2-3 concise bullets per slide)
- Alternating Zig-Zag layout: Slide A (Text Left, Image Right) ➔ Slide B (Image Left, Text Right)
"""

import os
import pptx
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

# --- COLOR PALETTE TOKENS ---
COLOR_BG            = RGBColor(5, 6, 8)       # #050608 (Pitch Obsidian Canvas)
COLOR_WHITE         = RGBColor(255, 255, 255) # Pure White
COLOR_TEXT_LIGHT    = RGBColor(241, 245, 249) # #F1F5F9 (High contrast text)
COLOR_MUTED         = RGBColor(148, 163, 184) # #94A3B8 (Subtitles, Captions)
COLOR_DIM           = RGBColor(100, 116, 139) # #64748B (Footers, Slide Counters)

COLOR_CYAN          = RGBColor(56, 189, 248)  # #38BDF8 (Scientific Precision)
COLOR_AMBER         = RGBColor(245, 158, 11)  # #F59E0B (Discovery, Key Quotes)
COLOR_EMERALD       = RGBColor(52, 211, 153)  # #34D399 (Growth, Mitosis, Exam Focus)
COLOR_ROSE          = RGBColor(244, 114, 182) # #F472B6 (Ploidy, Telophase, Cancer)

FONT_BENGALI = "Hind Siliguri"
FONT_ENGLISH = "Hind Siliguri"

BG_MASTER_PATH = "/Users/admin/Documents/Elhams Universe/Business/OmniaLearn/Team Management of Pepar/noman/assets/bg/image.png"
LOGO_PATH = "/Users/admin/Documents/Elhams Universe/Business/OmniaLearn/Team Management of Pepar/noman/assets/pepar_logo_dark_clean.png"
OUTPUT_PATH = "/Users/admin/Documents/Elhams Universe/Business/OmniaLearn/Team Management of Pepar/noman/presentations/Cell_Division_Part_02_Masterclass.pptx"

def create_presentation():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.500)
    blank_layout = prs.slide_layouts[6]
    return prs, blank_layout

def apply_background(slide):
    # Apply Pepar's signature master background (Top-right blue S-curve on deep obsidian)
    if os.path.exists(BG_MASTER_PATH):
        slide.shapes.add_picture(BG_MASTER_PATH, Inches(0), Inches(0), Inches(13.333), Inches(7.500))
    else:
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.500))
        bg.fill.solid()
        bg.fill.fore_color.rgb = COLOR_BG
        bg.line.fill.background()

def add_header(slide, main_title, subtitle):
    # Top-Left Logo
    if os.path.exists(LOGO_PATH):
        slide.shapes.add_picture(LOGO_PATH, Inches(0.80), Inches(0.42), height=Inches(0.58))
    
    # Brand Wordmark
    brand_box = slide.shapes.add_textbox(Inches(1.48), Inches(0.40), Inches(3.0), Inches(0.65))
    tf = brand_box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    
    p1 = tf.paragraphs[0]
    p1.text = "pepar"
    p1.font.name = FONT_BENGALI
    p1.font.size = Pt(20)
    p1.font.bold = True
    p1.font.color.rgb = COLOR_WHITE
    
    p2 = tf.add_paragraph()
    p2.text = "ACADEMY"
    p2.font.name = FONT_ENGLISH
    p2.font.size = Pt(8.0)
    p2.font.bold = True
    p2.font.color.rgb = COLOR_CYAN

    # Main Title (Size 33 Bold White)
    title_box = slide.shapes.add_textbox(Inches(0.80), Inches(1.15), Inches(11.733), Inches(0.70))
    tf_title = title_box.text_frame
    tf_title.word_wrap = True
    tf_title.margin_left = tf_title.margin_top = tf_title.margin_right = tf_title.margin_bottom = 0
    p_title = tf_title.paragraphs[0]
    p_title.text = main_title
    p_title.font.name = FONT_BENGALI
    p_title.font.size = Pt(33)
    p_title.font.bold = True
    p_title.font.color.rgb = COLOR_WHITE

    # English Subtitle (Size 11 Muted Slate)
    sub_box = slide.shapes.add_textbox(Inches(0.80), Inches(1.72), Inches(11.733), Inches(0.35))
    tf_sub = sub_box.text_frame
    tf_sub.word_wrap = True
    tf_sub.margin_left = tf_sub.margin_top = tf_sub.margin_right = tf_sub.margin_bottom = 0
    p_sub = tf_sub.paragraphs[0]
    p_sub.text = subtitle
    p_sub.font.name = FONT_ENGLISH
    p_sub.font.size = Pt(11)
    p_sub.font.color.rgb = COLOR_MUTED

def add_footer(slide, counter_text):
    footer_box = slide.shapes.add_textbox(Inches(0.80), Inches(7.08), Inches(11.733), Inches(0.30))
    tf = footer_box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    
    p = tf.paragraphs[0]
    p.text = "Pepar Learning Ecosystem • HSC & Admission Smart Biology Series"
    p.font.name = FONT_ENGLISH
    p.font.size = Pt(9)
    p.font.color.rgb = COLOR_DIM
    
    counter_box = slide.shapes.add_textbox(Inches(10.0), Inches(7.08), Inches(2.533), Inches(0.30))
    tf_c = counter_box.text_frame
    tf_c.word_wrap = True
    tf_c.margin_left = tf_c.margin_top = tf_c.margin_right = tf_c.margin_bottom = 0
    p_c = tf_c.paragraphs[0]
    p_c.text = counter_text
    p_c.alignment = PP_ALIGN.RIGHT
    p_c.font.name = FONT_ENGLISH
    p_c.font.size = Pt(9)
    p_c.font.color.rgb = COLOR_DIM

def add_content_slide(slide, topic_heading, accent_color, bullets, caption_text="", layout="left", image_path=None):
    """
    Alternating Zig-Zag Split-Screen Layout:
    - layout="left": Text Box on LEFT (0.80"), Visual Area on RIGHT (7.10")
    - layout="right": Visual Area on LEFT (0.80"), Text Box on RIGHT (6.68")
    """
    if layout == "right":
        text_x = Inches(6.68)
        visual_x = Inches(0.80)
        caption_x = Inches(0.80)
    else:
        text_x = Inches(0.80)
        visual_x = Inches(7.10)
        caption_x = Inches(7.10)
        
    # Insert visual image if provided
    if image_path and os.path.exists(image_path):
        slide.shapes.add_picture(image_path, visual_x, Inches(2.20), width=Inches(5.433))
        
    content_box = slide.shapes.add_textbox(text_x, Inches(2.20), Inches(5.85), Inches(4.65))
    tf = content_box.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    
    # Topic Heading (Size 24 Bold Accent)
    p_head = tf.paragraphs[0]
    p_head.text = topic_heading
    p_head.font.name = FONT_BENGALI
    p_head.font.size = Pt(24)
    p_head.font.bold = True
    p_head.font.color.rgb = accent_color
    p_head.space_after = Pt(20)
    
    # Bullets (Size 18 White, spacious line spacing)
    for b in bullets:
        p = tf.add_paragraph()
        p.text = b
        p.font.name = FONT_BENGALI
        p.font.size = Pt(18)
        p.font.color.rgb = COLOR_TEXT_LIGHT
        p.space_after = Pt(16)
        p.line_spacing = 1.25

    # Caption (aligned under the visual area)
    if caption_text:
        caption_box = slide.shapes.add_textbox(caption_x, Inches(6.55), Inches(5.433), Inches(0.40))
        tf_cap = caption_box.text_frame
        tf_cap.word_wrap = True
        tf_cap.margin_left = tf_cap.margin_top = tf_cap.margin_right = tf_cap.margin_bottom = 0
        p_cap = tf_cap.paragraphs[0]
        p_cap.text = caption_text
        p_cap.alignment = PP_ALIGN.CENTER
        p_cap.font.name = FONT_BENGALI
        p_cap.font.size = Pt(9.5)
        p_cap.font.color.rgb = COLOR_MUTED

def add_starting_cover_slide(prs, blank_layout, tag="HSC BIOLOGY 1ST PAPER • CHAPTER 3", title="কোষ বিভাজন ও কোষচক্র: মাস্টারক্লাস", subtitle="Cell Division & The Eukaryotic Cell Cycle • Cognitive Master Deck"):
    """Creates the signature Pepar Cover / Starting Page with Signature image.png Background"""
    slide = prs.slides.add_slide(blank_layout)
    
    # Apply Pepar's signature master background (Top-right blue S-curve)
    apply_background(slide)
    
    # Big Logo Picture (1.00 x 1.00 inches at 0.80, 1.80)
    if os.path.exists(LOGO_PATH):
        slide.shapes.add_picture(LOGO_PATH, Inches(0.80), Inches(1.80), width=Inches(1.00), height=Inches(1.00))
    
    # Wordmark text box at (2.00, 1.85)
    wb = slide.shapes.add_textbox(Inches(2.00), Inches(1.85), Inches(6.00), Inches(1.00))
    tf = wb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    
    p1 = tf.paragraphs[0]
    p1.text = "pepar"
    p1.font.name = FONT_BENGALI
    p1.font.size = Pt(36.0)
    p1.font.bold = True
    p1.font.color.rgb = COLOR_WHITE
    p1.space_after = Pt(2)
    
    p2 = tf.add_paragraph()
    p2.text = "SMART STUDY ECOSYSTEM"
    p2.font.name = FONT_ENGLISH
    p2.font.size = Pt(13.0)
    p2.font.bold = True
    p2.font.color.rgb = COLOR_CYAN
    
    # Hero Title Text Box at (0.80, 3.20)
    tb = slide.shapes.add_textbox(Inches(0.80), Inches(3.20), Inches(11.733), Inches(2.60))
    tf2 = tb.text_frame
    tf2.word_wrap = True
    tf2.margin_left = tf2.margin_top = tf2.margin_right = tf2.margin_bottom = 0
    
    p_tag = tf2.paragraphs[0]
    p_tag.text = tag
    p_tag.font.name = FONT_ENGLISH
    p_tag.font.size = Pt(14.0)
    p_tag.font.bold = True
    p_tag.font.color.rgb = COLOR_CYAN
    p_tag.space_after = Pt(12)
    
    p_title = tf2.add_paragraph()
    p_title.text = title
    p_title.font.name = FONT_BENGALI
    p_title.font.size = Pt(40.0)
    p_title.font.bold = True
    p_title.font.color.rgb = COLOR_TEXT_LIGHT
    p_title.space_after = Pt(10)
    
    p_sub = tf2.add_paragraph()
    p_sub.text = subtitle
    p_sub.font.name = FONT_ENGLISH
    p_sub.font.size = Pt(18.0)
    p_sub.font.color.rgb = COLOR_MUTED

# Asset Image Paths
ASSETS_DIR = "/Users/admin/Documents/Elhams Universe/Business/OmniaLearn/Team Management of Pepar/noman/presentations/assets"
IMG_CYCLIN_CDK = os.path.join(ASSETS_DIR, "cyclin_cdk_action.jpg")
IMG_CYCLIN_DE  = os.path.join(ASSETS_DIR, "cyclin_d_e_action.jpg")
IMG_CYCLIN_AB  = os.path.join(ASSETS_DIR, "cyclin_a_b_action.jpg")
IMG_INTERPHASE_TIME = os.path.join(ASSETS_DIR, "interphase_vs_mphase_time.jpg")
IMG_CHROMATIN_CHROMOSOME = os.path.join(ASSETS_DIR, "chromatin_vs_chromosome.jpg")
IMG_IPMAT = os.path.join(ASSETS_DIR, "ipmat_mitosis_stages.jpg")

# Master Data for 30 Content Slides
SLIDES_DATA = [
    # --- TOPIC 1: কোষচক্রের নিয়ন্ত্রক ---
    {
        "title": "কোষচক্রের নিয়ন্ত্রক: সাইক্লিন ও CDK",
        "subtitle": "Molecular Regulators of the Cell Cycle: Cyclins & CDKs",
        "subhead": "০১ • কোষচক্রের নিয়ন্ত্রক ব্যবস্থা",
        "accent": COLOR_CYAN,
        "bullets": [
            "• কোষচক্রের সার্বিক নিয়ন্ত্রণ মূলত দুটি প্রোটিনের সমন্বয়ে চলে: সাইক্লিন (Cyclin) ও CDK।",
            "• সাইক্লিন হলো বিশেষ অ্যাক্টিভেটর প্রোটিন এবং CDK একটি অপরিহার্য এনজাইম (কাইনেজ)।"
        ],
        "caption": "চিত্র: সাইক্লিন ও CDK প্রোটিনের যৌথ সমন্বয়ে কোষচক্রের আণবিক সংকেত সক্রিয়করণ",
        "counter": "01 / 14",
        "image_path": IMG_CYCLIN_CDK
    },
    {
        "title": "কোষচক্রের নিয়ন্ত্রক: সাইক্লিন ও CDK",
        "subtitle": "Molecular Regulators of the Cell Cycle: Cyclins & CDKs",
        "subhead": "সাইক্লিন-CDK কমপ্লেক্সের মেকানিজম",
        "accent": COLOR_AMBER,
        "bullets": [
            "• সাইক্লিন যুক্ত না হওয়া পর্যন্ত এনজাইম CDK সম্পূর্ণ নিষ্ক্রিয় থাকে।",
            "• সাইক্লিন-CDK কমপ্লেক্স গঠিত হলে প্রোটিনকে ফসফোরাইলেট করে কোষকে পরবর্তী ধাপে এগিয়ে নেয়।"
        ],
        "caption": "চিত্র: সাইক্লিন ও CDK সংযোগে আণবিক ফসফোরাইলেশন সুইচ সক্রিয়করণ",
        "counter": "01 / 14",
        "image_path": IMG_CYCLIN_CDK
    },
    {
        "title": "কোষচক্রের নিয়ন্ত্রক: সাইক্লিন ও CDK",
        "subtitle": "Human Cyclin Subtypes: Cyclin D & Cyclin E",
        "subhead": "সাইক্লিন-D ও সাইক্লিন-E",
        "accent": COLOR_CYAN,
        "bullets": [
            "• সাইক্লিন-D: কোষকে G₁ থেকে S পর্যায়ে এবং G₁ থেকে G₂ পর্যায়ে অগ্রসর হতে সংকেত দেয়।",
            "• সাইক্লিন-E: S-পর্যায়ে DNA অনুলিপন বা রেপ্লিকেশনের জন্য কোষকে প্রস্তুত করে।"
        ],
        "caption": "চিত্র: কোষচক্রের G₁ ও S দশায় সাইক্লিন-D ও সাইক্লিন-E এর সক্রিয়তা স্তর",
        "counter": "01 / 14",
        "image_path": IMG_CYCLIN_DE
    },
    {
        "title": "কোষচক্রের নিয়ন্ত্রক: সাইক্লিন ও CDK",
        "subtitle": "Human Cyclin Subtypes: Cyclin A & Cyclin B",
        "subhead": "সাইক্লিন-A ও সাইক্লিন-B",
        "accent": COLOR_EMERALD,
        "bullets": [
            "• সাইক্লিন-A: S-পর্যায়ে DNA রেপ্লিকেশন সক্রিয় রাখে ও প্রক্রিয়াকে ত্বরান্বিত করে।",
            "• সাইক্লিন-B: মাইটোসিসের (M-phase) জন্য প্রয়োজনীয় প্রোটিন ও স্পিন্ডল উপাদান সক্রিয় করে।"
        ],
        "caption": "চিত্র: কোষচক্রের S ও M দশায় সাইক্লিন-A ও সাইক্লিন-B এর পর্যায়ক্রমিক সক্রিয়তা",
        "counter": "01 / 14",
        "image_path": IMG_CYCLIN_AB
    },

    # --- TOPIC 2: ইন্টারফেজ ---
    {
        "title": "ইন্টারফেজ: প্রস্তুতি ও তাৎপর্য",
        "subtitle": "Significance of Interphase: Biochemical & Genetic Preparation",
        "subhead": "ইন্টারফেজ • বিভাজনের সিদ্ধান্ত ও প্রস্তুতি",
        "accent": COLOR_EMERALD,
        "bullets": [
            "• ইন্টারফেজের শুরুতেই নির্ধারিত হয় কোষটি পরবর্তী বিভাজনে অংশ নেবে কি না।",
            "• পরবর্তী বিভাজনের জন্য প্রোটিন, RNA এবং DNA রেপ্লিকেশনের প্রয়োজনীয় উপাদান তৈরি হয়।"
        ],
        "caption": "চিত্র: ইন্টারফেজ দশায় কোষীয় বস্তুর দ্বিগুণ বৃদ্ধি ও আণবিক প্রস্তুতি",
        "counter": "02 / 14"
    },
    {
        "title": "ইন্টারফেজ: প্রস্তুতি ও তাৎপর্য",
        "subtitle": "Significance of Interphase: Energy & Spindle Synthesis",
        "subhead": "ইন্টারফেজ • অনুলিপন ও শক্তি উৎপাদন",
        "accent": COLOR_AMBER,
        "bullets": [
            "• DNA সম্পূর্ণরূপে রেপ্লিকেটেড হয় এবং স্পিন্ডল তন্তুর জন্য মাইক্রোটিউবিউলস সৃষ্টি হয়।",
            "• বিভাজনের প্রয়োজনীয় শক্তি (ATP) তৈরি হয়; ইন্টারফেজ ছাড়া কোষচক্র সম্পূর্ণ হয় না।"
        ],
        "caption": "চিত্র: ইন্টারফেজের নিউক্লিয়াসে সক্রিয় DNA অনুলিপন ও সাইটোপ্লাজমে ATP উৎপাদন",
        "counter": "02 / 14"
    },
    {
        "title": "ইন্টারফেজ বনাম মাইটোটিক ফেজ (M-phase)",
        "subtitle": "Comparative Reading: Preparatory Phase vs Actual Division",
        "subhead": "ইন্টারফেজ বনাম M-Phase (দশার প্রকৃতি ও সময়)",
        "accent": COLOR_CYAN,
        "bullets": [
            "• ইন্টারফেজ: দীর্ঘ প্রস্তুতিমূলক দশা; সম্পূর্ণ কোষচক্রের প্রায় ৯০–৯৫% সময় ব্যয় হয়।",
            "• M-Phase: প্রকৃত বিভাজন দশা; সম্পূর্ণ কোষচক্রের মাত্র ৫–১০% সময় ব্যয় হয়।"
        ],
        "caption": "চিত্র: কোষচক্রের ২৪ ঘণ্টার ঘড়িতে দীর্ঘ প্রস্তুতি (৯০-৯৫%) বনাম দ্রুত বিভাজন (৫-১০%)",
        "counter": "02 / 14",
        "image_path": IMG_INTERPHASE_TIME
    },
    {
        "title": "ইন্টারফেজ বনাম মাইটোটিক ফেজ (M-phase)",
        "subtitle": "Comparative Reading: Cellular Dynamics & Chromatin State",
        "subhead": "ইন্টারফেজ বনাম M-Phase (উপাদান ও রূপ)",
        "accent": COLOR_ROSE,
        "bullets": [
            "• ইন্টারফেজ: কোষীয় উপাদানের বৃদ্ধি ঘটে এবং বংশগত বস্তু ক্রোমাটিন তন্তু হিসেবে থাকে।",
            "• M-Phase: কোষীয় উপাদানের বিস্তার ও বিভাজন ঘটে; বংশগত বস্তু স্পষ্ট ক্রোমোজোম হিসেবে দৃশ্যমান।"
        ],
        "caption": "চিত্র: ইন্টারফেজের আরামদায়ক ক্রোমাটিন তন্তু বনাম M-Phase এর সুটকেস ক্রোমোজোম",
        "counter": "02 / 14",
        "image_path": IMG_CHROMATIN_CHROMOSOME
    },

    # --- TOPIC 3: মাইটোসিস ধারণা ও IPMAT ---
    {
        "title": "মাইটোসিস: ধারণা ও পর্যায়ক্রম",
        "subtitle": "Mitosis: Karyokinesis & Cytokinesis",
        "subhead": "০২ • মাইটোসিসের দুটি মূল বিভাগ",
        "accent": COLOR_CYAN,
        "bullets": [
            "• (i) ক্যারিওকাইনেসিস (Karyokinesis): কোষের নিউক্লিয়াসের সুশৃঙ্খল ও ধারাবাহিক বিভাজন।",
            "• (ii) সাইটোকাইনেসিস (Cytokinesis): নিউক্লিয়াস বিভাজন শেষে সাইটোপ্লাজমের সমবণ্টন।"
        ],
        "caption": "চিত্র: নিউক্লিয়াস বিভাজন ও পরবর্তী সাইটোপ্লাজম বিভাজনের ধারাবাহিক ওভারভিউ",
        "counter": "03 / 14"
    },
    {
        "title": "মাইটোসিস: ধারণা ও পর্যায়ক্রম",
        "subtitle": "The IPMAT Framework: 5 Sequential Stages",
        "subhead": "মনে রাখার সহজ উপায়: IPMAT",
        "accent": COLOR_AMBER,
        "bullets": [
            "• I ➔ Interphase (প্রস্তুতি) • P ➔ Prophase (আদ্য পর্যায়)",
            "• M ➔ Metaphase (মধ্য পর্যায়) • A ➔ Anaphase (গতি পর্যায়)",
            "• T ➔ Telophase (অন্ত পর্যায়)"
        ],
        "caption": "চিত্র: মাইটোসিসের ৫টি পর্যায়ের ধারাবাহিক কোড ও রূপান্তরের ওভারভিউ",
        "counter": "03 / 14",
        "image_path": IMG_IPMAT
    },

    # --- TOPIC 4: প্রোফেজ ---
    {
        "title": "মাইটোসিস: প্রোফেজ পর্যায়",
        "subtitle": "Stages of Mitosis: Prophase & Condensation",
        "subhead": "০১ • প্রোফেজ • জলবিয়োজন ও ঘনীভবন",
        "accent": COLOR_CYAN,
        "bullets": [
            "• মাইটোসিসের দীর্ঘতম পর্যায়গুলোর একটি; নিউক্লিয়াসের আকার তুলনামূলক বাড়ে।",
            "• ক্রমাগত জলবিয়োজনের ফলে ক্রোমাটিন সংকুচিত ও মোটা হয়ে স্পষ্ট ক্রোমোজোমে রূপ নেয়।"
        ],
        "caption": "চিত্র: প্রোফেজ দশায় জলবিয়োজিত হয়ে ক্রোমোজোম স্পষ্ট হওয়ার 3D মাইক্রোস্কোপি",
        "counter": "04 / 14"
    },
    {
        "title": "মাইটোসিস: প্রোফেজ পর্যায়",
        "subtitle": "Stages of Mitosis: Prophase & Spindle Initiation",
        "subhead": "০১ • প্রোফেজ • সিস্টার ক্রোমাটিড ও স্পিন্ডল",
        "accent": COLOR_EMERALD,
        "bullets": [
            "• প্রতিটি ক্রোমোজোমে সেন্ট্রোমিয়ার দ্বারা যুক্ত দুটি সিস্টার ক্রোমাটিড থাকে।",
            "• নিউক্লিওলাস অস্পষ্ট হয়ে যায় এবং প্রাণিকোষে সেন্ট্রিওল মেরুর দিকে সরে স্পিন্ডল তন্তু তৈরি শুরু করে।"
        ],
        "caption": "চিত্র: সেন্ট্রিওল থেকে স্পিন্ডল তন্তুর বিস্তার ও সিস্টার ক্রোমাটিড গঠন",
        "counter": "04 / 14"
    },

    # --- TOPIC 5: প্রো-মেটাফেজ ---
    {
        "title": "মাইটোসিস: প্রো-মেটাফেজ পর্যায়",
        "subtitle": "Stages of Mitosis: Prometaphase & Kinetochore Attachment",
        "subhead": "০২ • প্রো-মেটাফেজ • কাইনেটোকোর সংযুক্তি",
        "accent": COLOR_AMBER,
        "bullets": [
            "• নিউক্লিয়ার এনভেলপ ভেঙে যায় এবং স্পিন্ডল তন্তু নিউক্লিয়াসের উন্মুক্ত অঞ্চলে প্রবেশ করে।",
            "• স্পিন্ডল তন্তু ক্রোমোজোমের সেন্ট্রোমিয়ার-সংলগ্ন কাইনেটোকোরে (Kinetochore) যুক্ত হয়।",
            "• ক্রোমোজোমগুলো কোষের বিষুবীয় অঞ্চলের দিকে চলতে শুরু করে।"
        ],
        "caption": "চিত্র: প্রো-মেটাফেজ দশায় কাইনেটোকোরে স্পিন্ডল তন্তুর সংযুক্তি",
        "counter": "05 / 14"
    },

    # --- TOPIC 6: মেটাফেজ ---
    {
        "title": "মাইটোসিস: মেটাফেজ পর্যায়",
        "subtitle": "Stages of Mitosis: Metaphase Plate Alignment",
        "subhead": "০৩ • মেটাফেজ • মেটাফেজ প্লেট গঠন",
        "accent": COLOR_CYAN,
        "bullets": [
            "• সব ক্রোমোজোম স্পিন্ডল যন্ত্রের বিষুবীয় অঞ্চলে সারিবদ্ধভাবে অবস্থান করে।",
            "• বিষুবীয় অঞ্চলের এই কাল্পনিক সমতলকে মেটাফেজ প্লেট (Metaphase Plate) বলে।",
            "• প্রতিটি ক্রোমাটিডের কাইনেটোকোর বিপরীত মেরুর স্পিন্ডল তন্তুর সঙ্গে যুক্ত থাকে।"
        ],
        "caption": "চিত্র: স্পিন্ডল যন্ত্রের বিষুবীয় অঞ্চলে ক্রোমোজোমের মেটাফেজ প্লেট গঠন",
        "counter": "06 / 14"
    },
    {
        "title": "মাইটোসিস: মেটাফেজ পর্যায়",
        "subtitle": "Stages of Mitosis: Supercoiling & Metakinesis",
        "subhead": "EXAM FOCUS • সুপারকয়েলিং ও মেটাকাইনেসিস",
        "accent": COLOR_EMERALD,
        "bullets": [
            "• মেটাকাইনেসিস: বিষুবীয় অঞ্চলে ক্রোমোজোমগুলোর এসে বিন্যস্ত হওয়ার সক্রিয় চলন।",
            "• এ পর্যায়ে ক্রোমোজোম সবচেয়ে বেশি ঘনীভূত (Supercoiled), খাটো, মোটা ও আলোক অণুবীক্ষণে স্পষ্ট দেখা যায়।"
        ],
        "caption": "চিত্র: মেটাফেজ দশায় ক্রোমোজোমের সর্বাধিক ঘনীভবন ও স্পষ্ট দৃশ্যমানতা",
        "counter": "06 / 14"
    },

    # --- TOPIC 7: অ্যানাফেজ ---
    {
        "title": "মাইটোসিস: অ্যানাফেজ পর্যায়",
        "subtitle": "Stages of Mitosis: Anaphase & Polar Migration",
        "subhead": "০৪ • অ্যানাফেজ • অপত্য ক্রোমোজোমের চলন",
        "accent": COLOR_CYAN,
        "bullets": [
            "• প্রতিটি ক্রোমোজোমের সেন্ট্রোমিয়ার বিভক্ত হয়ে সিস্টার ক্রোমাটিড দুটি অপত্য ক্রোমোজোমে পরিণত হয়।",
            "• স্পিন্ডল তন্তুর টানে অপত্য ক্রোমোজোম দুটি বিপরীত মেরুর দিকে সরে যায়।"
        ],
        "caption": "চিত্র: সেন্ট্রোমিয়ার বিভাজনের মাধ্যমে অপত্য ক্রোমোজোমের মেরুমুখী চলন",
        "counter": "07 / 14"
    },
    {
        "title": "মাইটোসিস: অ্যানাফেজ পর্যায়",
        "subtitle": "Anaphase Chromosome Shapes: V, L, J, I Morphology",
        "subhead": "সেন্ট্রোমিয়ারের অবস্থানভিত্তিক রূপ (V, L, J, I)",
        "accent": COLOR_AMBER,
        "bullets": [
            "• মেটাসেন্ট্রিক: সেন্ট্রোমিয়ার কেন্দ্রে ➔ দেখতে ইংরেজি 'V' অক্ষরের মতো।",
            "• সাব-মেটাসেন্ট্রিক ➔ ইংরেজি 'L' | অ্যাক্রোসেন্ট্রিক ➔ ইংরেজি 'J' অক্ষরের মতো।",
            "• টেলোসেন্ট্রিক: সেন্ট্রোমিয়ার ঠিক প্রান্তে ➔ দেখতে ইংরেজি 'I' অক্ষরের মতো।"
        ],
        "caption": "চিত্র: সেন্ট্রোমিয়ারের অবস্থানের ওপর নির্ভর করে ক্রোমোজোমের V, L, J, I রূপ",
        "counter": "07 / 14"
    },

    # --- TOPIC 8: টেলোফেজ ---
    {
        "title": "মাইটোসিস: টেলোফেজ পর্যায়",
        "subtitle": "Stages of Mitosis: Telophase & Nuclear Reconstitution",
        "subhead": "০৫ • টেলোফেজ • রিভার্স প্রোফেজ ও পুনর্গঠন",
        "accent": COLOR_ROSE,
        "bullets": [
            "• অপত্য ক্রোমোজোম দুটি বিপরীত মেরুতে পৌঁছায় এবং প্যাঁচ খুলে ক্রোমাটিনে শিথিল হতে থাকে।",
            "• প্রতিটি মেরুতে নিউক্লিয়ার এনভেলপ ও নিউক্লিওলাস পুনর্গঠিত হয়; স্পিন্ডল তন্তু সম্পূর্ণ বিলুপ্ত হয়।"
        ],
        "caption": "চিত্র: টেলোফেজ দশায় দুটি নতুন অপত্য নিউক্লিয়াসের পূর্ণাঙ্গ পুনর্গঠন",
        "counter": "08 / 14"
    },

    # --- TOPIC 9: সাইটোকাইনেসিস ---
    {
        "title": "সাইটোকাইনেসিস: সাইটোপ্লাজমের বিভাজন",
        "subtitle": "Cytokinesis: Plant Cell Plate vs Animal Cleavage Furrow",
        "subhead": "উদ্ভিদকোষ বনাম প্রাণিকোষে সাইটোকাইনেসিস",
        "accent": COLOR_CYAN,
        "bullets": [
            "• উদ্ভিদকোষ: গলগি ভেসিকল জমা হয়ে কোষের মাঝে কোষপ্লেট (Cell Plate) তৈরি করে কোষপ্রাচীর গড়ে তোলে।",
            "• প্রাণিকোষ: অ্যাকটিন-মায়োসিনের সংকোচনে cleavage furrow (খাঁজ) তৈরি হয়ে কোষ দুটি পৃথক হয়।"
        ],
        "caption": "চিত্র: উদ্ভিদকোষের কোষপ্লেট বনাম প্রাণিকোষের ক্লিভেজ ফারো পদ্ধতি",
        "counter": "09 / 14"
    },
    {
        "title": "সাইটোকাইনেসিস: সাইটোপ্লাজমের বিভাজন",
        "subtitle": "Free Nuclear Division: Coenocytic State & Plasmodium",
        "subhead": "মুক্ত নিউক্লিয়ার বিভাজন ও কোয়েনোসাইটিক দশা",
        "accent": COLOR_AMBER,
        "bullets": [
            "• কখনো নিউক্লিয়াস বিভাজিত হলেও সাইটোপ্লাজম বিভাজিত হয় না; ফলে এক কোষে একাধিক নিউক্লিয়াস থাকে।",
            "• এ ধরনের বহু-নিউক্লিয়াসযুক্ত সাইটোপ্লাজমিক অবস্থাকে কোয়েনোসাইটিক (বা প্লাজমোডিয়াম) বলা হয়।"
        ],
        "caption": "চিত্র: সাইটোকাইনেসিস অনুপস্থিতির ফলে সৃষ্ট বহু-নিউক্লিয়াসযুক্ত কোয়েনোসাইটিক গঠন",
        "counter": "09 / 14"
    },

    # --- TOPIC 10: ক্যারিওকাইনেসিস বনাম সাইটোকাইনেসিস ---
    {
        "title": "ক্যারিওকাইনেসিস বনাম সাইটোকাইনেসিস",
        "subtitle": "Comparative Analysis: Targets & Sequence",
        "subhead": "ক্যারিওকাইনেসিস বনাম সাইটোকাইনেসিস (১)",
        "accent": COLOR_CYAN,
        "bullets": [
            "• ক্যারিওকাইনেসিস: নিউক্লিয়াসের বিভাজন; নির্দিষ্ট ৫টি ধাপে সাইটোকাইনেসিসের পূর্বে ঘটে।",
            "• সাইটোকাইনেসিস: সাইটোপ্লাজমের বিভাজন; তুলনামূলক সহজ ও ক্যারিওকাইনেসিসের পরে সম্পন্ন হয়।"
        ],
        "caption": "চিত্র: ক্যারিওকাইনেসিস ও সাইটোকাইনেসিসের পর্যায়ক্রমিক প্রক্রিয়া",
        "counter": "10 / 14"
    },
    {
        "title": "ক্যারিওকাইনেসিস বনাম সাইটোকাইনেসিস",
        "subtitle": "Comparative Analysis: Products & Outcomes",
        "subhead": "ক্যারিওকাইনেসিস বনাম সাইটোকাইনেসিস (২)",
        "accent": COLOR_EMERALD,
        "bullets": [
            "• ক্যারিওকাইনেসিস: একটি নিউক্লিয়াস থেকে দুটি অপত্য নিউক্লিয়াস তৈরি হয়।",
            "• সাইটোকাইনেসিস: একটি কোষ থেকে দুটি সম্পূর্ণ স্বাধীন অপত্য কোষ তৈরি হয়।"
        ],
        "caption": "চিত্র: দুটি অপত্য নিউক্লিয়াস থেকে দুটি পৃথক কোষ সৃষ্টির ফলাফল রূপ",
        "counter": "10 / 14"
    },

    # --- TOPIC 11: মাইটোসিসের গুরুত্ব ---
    {
        "title": "মাইটোসিসের গুরুত্ব ও তাৎপর্য",
        "subtitle": "Biological Significance: Growth & Reproduction",
        "subhead": "মাইটোসিসের গুরুত্ব • দেহ গঠন ও বংশবৃদ্ধি",
        "accent": COLOR_EMERALD,
        "bullets": [
            "• এককোষী জাইগোটের ধারাবাহিক মাইটোসিসে বহুকোষী দেহ গঠিত হয় এবং দেহের বৃদ্ধি ঘটে।",
            "• Chlamydomonas-এর মতো কিছু এককোষী ইউক্যারিওটে মাইটোসিসের মাধ্যমেই বংশবৃদ্ধি ঘটে।"
        ],
        "caption": "চিত্র: জাইগোট থেকে মাইটোসিসের মাধ্যমে বহুকোষী ভ্রূণ গঠন ও বৃদ্ধি",
        "counter": "11 / 14"
    },
    {
        "title": "মাইটোসিসের গুরুত্ব ও তাৎপর্য",
        "subtitle": "Biological Significance: Genetic Stability & Healing",
        "subhead": "মাইটোসিসের গুরুত্ব • সমতা ও টিস্যু মেরামত",
        "accent": COLOR_CYAN,
        "bullets": [
            "• অপত্য কোষে মাতৃকোষের সমান সংখ্যক ও একই ধরনের ক্রোমোজোম বজায় থাকে।",
            "• ক্ষতিগ্রস্ত বা মৃত কোষের পরিবর্তে নতুন কোষ সৃষ্টি করে ক্ষতস্থান পূরণ ও টিস্যু মেরামত করে।"
        ],
        "caption": "চিত্র: এপিথেলিয়াল ক্ষতস্থানে মাইটোসিসের মাধ্যমে টিস্যু পুনর্গঠন",
        "counter": "11 / 14"
    },

    # --- TOPIC 12: অনিয়ন্ত্রিত মাইটোসিস ও ক্যানসার ---
    {
        "title": "অনিয়ন্ত্রিত মাইটোসিস, ক্যানসার ও কোষমৃত্যু",
        "subtitle": "Tumorigenesis & The Guardian of the Genome (p53)",
        "subhead": "অনিয়ন্ত্রিত মাইটোসিস ও p53 গার্ডিয়ান প্রোটিন",
        "accent": COLOR_ROSE,
        "bullets": [
            "• কোষচক্রের নিয়ন্ত্রণ নষ্ট হলে অনিয়ন্ত্রিত মাইটোসিস ঘটে; এর ফলে টিউমার বা ক্যানসার সৃষ্টি হয়।",
            "• p53 প্রোটিন DNA-র ক্ষতি শনাক্ত হলে বিভাজন থামায়; p53 অকার্যকর হলে ক্যানসার কোষ দ্রুত বাড়ে।"
        ],
        "caption": "চিত্র: p53 চেকপয়েন্ট ব্যর্থতায় সাধারণ কোষের টিউমার কোষে রূপান্তর",
        "counter": "12 / 14"
    },
    {
        "title": "অনিয়ন্ত্রিত মাইটোসিস, ক্যানসার ও কোষমৃত্যু",
        "subtitle": "High-Yield Medical & Board Terminology",
        "subhead": "EXAM FOCUS • ক্যানসার সংক্রান্ত অপরিহার্য টার্মস",
        "accent": COLOR_AMBER,
        "bullets": [
            "• Oncogene: সক্রিয় হলে অনিয়ন্ত্রিত বৃদ্ধি/ক্যানসার ঘটায় | Mutagen: জিনগত পরিবর্তনকারী উপাদান।",
            "• Carcinogen: সরাসরি ক্যানসার সৃষ্টিকারী পদার্থ | Metastasis: রক্তে অন্য অঙ্গে ক্যানসার ছড়িয়ে পড়া।"
        ],
        "caption": "চিত্র: রক্তসংবহনতন্ত্রে মেটাস্ট্যাসিস প্রক্রিয়ায় ক্যানসার কোষের বিস্তার",
        "counter": "12 / 14"
    },
    {
        "title": "কোষমৃত্যু: নেক্রোসিস বনাম অ্যাপোপটোসিস",
        "subtitle": "Cell Death Pathways: Necrosis vs Apoptosis",
        "subhead": "কোষমৃত্যুর ধরন: নেক্রোসিস বনাম অ্যাপোপটোসিস",
        "accent": COLOR_CYAN,
        "bullets": [
            "• Necrosis: আঘাত, অক্সিজেনের অভাব বা বিষে কোষের অনিয়ন্ত্রিত আকস্মিক মৃত্যু (প্রদাহ সৃষ্টি হয়)।",
            "• Apoptosis: জিনগতভাবে নিয়ন্ত্রিত, পূর্বপরিকল্পিত কোষমৃত্যু; কোষ খণ্ডিত হয়ে শান্তভাবে অপসারিত হয়।"
        ],
        "caption": "চিত্র: আঘাতজনিত নেক্রোসিস বনাম নিয়ন্ত্রিত প্রোগ্রামড সেল ডেথ (অ্যাপোপটোসিস)",
        "counter": "12 / 14"
    },

    # --- TOPIC 13: মাইটোটিক ইনডেক্স ---
    {
        "title": "মাইটোটিক ইনডেক্স (Mitotic Index • MI)",
        "subtitle": "Cell Proliferation Kinetics: Definition, Formula & Value",
        "subhead": "মাইটোটিক ইনডেক্স (Mitotic Index • MI)",
        "accent": COLOR_CYAN,
        "bullets": [
            "• কোনো টিস্যুর মোট কোষসংখ্যার তুলনায় মাইটোসিসরত কোষের অনুপাতকে মাইটোটিক ইনডেক্স বলে।",
            "• MI = মাইটোসিসরত কোষের সংখ্যা ÷ মোট কোষের সংখ্যা",
            "• মাইটোটিক ইনডেক্স থেকে টিস্যুর কোষবিভাজনের সক্রিয়তা সম্পর্কে সুস্পষ্ট ধারণা পাওয়া যায়।"
        ],
        "caption": "চিত্র: হিস্টোলজিক্যাল টিস্যু সেকশনে মাইটোটিক ইনডেক্স গণনা প্রণালী",
        "counter": "13 / 14"
    },

    # --- TOPIC 14: অ্যামাইটোসিস ও মাইটোসিসের পার্থক্য ---
    {
        "title": "অ্যামাইটোসিস ও মাইটোসিসের পার্থক্য",
        "subtitle": "Comparative Reading: Fission Nature & Nuclear Division",
        "subhead": "অ্যামাইটোসিস ও মাইটোসিস • ধরন ও নিউক্লিয়াস",
        "accent": COLOR_AMBER,
        "bullets": [
            "• অ্যামাইটোসিস: সরাসরি/সরল নিউক্লিয়াস বিভাজন; নিউক্লিয়াস সরাসরি ডাম্বেল রূপ নিয়ে বিভক্ত হয়।",
            "• মাইটোসিস: ধাপভিত্তিক নিয়ন্ত্রিত বিভাজন (৫টি পর্যায়); নিউক্লিয়াস পর্যায়ক্রমে বিভক্ত হয়।"
        ],
        "caption": "চিত্র: ডাম্বেল আকৃতির সরল অ্যামাইটোসিস ফিশন বনাম ধাপভিত্তিক মাইটোসিস",
        "counter": "14 / 14"
    },
    {
        "title": "অ্যামাইটোসিস ও মাইটোসিসের পার্থক্য",
        "subtitle": "Comparative Reading: Spindle Formation & Outcomes",
        "subhead": "অ্যামাইটোসিস ও মাইটোসিস • প্রক্রিয়া ও ফলাফল",
        "accent": COLOR_EMERALD,
        "bullets": [
            "• অ্যামাইটোসিস: স্পিন্ডল তন্তু গঠিত হয় না; কখনো সমবণ্টন নাও হতে পারে (যেমন: সরল জীব/ইস্ট)।",
            "• মাইটোসিস: স্পিন্ডল তন্তু গঠিত হয়; সমসংখ্যক ক্রোমোজোম অপত্য কোষে যায় (যেমন: বহুকোষী দেহ)।"
        ],
        "caption": "চিত্র: স্পিন্ডল অনুপস্থিতি বনাম সমগুণসম্পন্ন ক্রোমোজোম বণ্টনের রূপভেদ",
        "counter": "14 / 14"
    }
]

def build_all_slides():
    prs, blank_layout = create_presentation()
    
    # ==================== SLIDE 00: STARTING COVER PAGE ====================
    add_starting_cover_slide(prs, blank_layout)
    
    # ==================== CONTENT SLIDES (ZIG-ZAG ALTERNATING RHYTHM) ====================
    for i, s_data in enumerate(SLIDES_DATA):
        # Alternating Zig-Zag layout: Even index -> left, Odd index -> right
        layout = "left" if i % 2 == 0 else "right"
        
        slide = prs.slides.add_slide(blank_layout)
        apply_background(slide)
        add_header(slide, s_data["title"], s_data["subtitle"])
        add_content_slide(
            slide,
            s_data["subhead"],
            s_data["accent"],
            s_data["bullets"],
            s_data["caption"],
            layout=layout,
            image_path=s_data.get("image_path")
        )
        add_footer(slide, s_data["counter"])

    # Save presentation
    prs.save(OUTPUT_PATH)
    print(f"Successfully generated {len(prs.slides)} slides (Zig-Zag Rhythm) at: {OUTPUT_PATH}")

if __name__ == "__main__":
    build_all_slides()
