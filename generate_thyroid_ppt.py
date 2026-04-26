"""
generate_thyroid_ppt.py
Generates a professional 30-slide PowerPoint presentation on
Thyroid Gland & Thyroid Carcinoma for surgical residents.

Slide breakdown:
  Slide 1   — Title
  Slide 2   — Outline
  Slides 3–28 — Content (anatomy, physiology, carcinoma, surgery, follow-up)
  Slide 29  — References
  Slide 30  — Bonus: Thyroid Scintigraphy image slide

Dependencies: python-pptx, requests, Pillow
"""

import io
import os
import sys

import requests
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt, Emu

# ── colour palette ───────────────────────────────────────────────────────────
NAVY      = RGBColor(0x1F, 0x38, 0x64)   # dark navy blue
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_GREY= RGBColor(0xF2, 0xF2, 0xF2)
DARK_GREY = RGBColor(0x40, 0x40, 0x40)
ACCENT    = RGBColor(0x2E, 0x75, 0xB6)   # mid-blue accent
GOLD      = RGBColor(0xC0, 0x96, 0x00)

# ── slide dimensions (widescreen 13.33 × 7.5 in) ────────────────────────────
SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)

prs = Presentation()
prs.slide_width  = SLIDE_W
prs.slide_height = SLIDE_H

# ── blank layout ─────────────────────────────────────────────────────────────
BLANK = prs.slide_layouts[6]

# ─────────────────────────────────────────────────────────────────────────────
# Helper utilities
# ─────────────────────────────────────────────────────────────────────────────

def bg(slide, colour):
    """Fill the slide background with a solid colour."""
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = colour


def add_box(slide, l, t, w, h, txt, size=18, bold=False, colour=DARK_GREY,
            align=PP_ALIGN.LEFT, bg_colour=None, wrap=True):
    """Add a text-box and return it."""
    txBox = slide.shapes.add_textbox(l, t, w, h)
    tf    = txBox.text_frame
    tf.word_wrap = wrap
    p  = tf.paragraphs[0]
    r  = p.add_run()
    r.text = txt
    r.font.size  = Pt(size)
    r.font.bold  = bold
    r.font.color.rgb = colour
    p.alignment  = align
    if bg_colour:
        txBox.fill.solid()
        txBox.fill.fore_color.rgb = bg_colour
    return txBox


def add_para(tf, text, size=18, bold=False, colour=DARK_GREY,
             indent=0, align=PP_ALIGN.LEFT, space_before=4):
    """Append a paragraph to an existing text-frame."""
    p = tf.add_paragraph()
    p.alignment = align
    p.space_before = Pt(space_before)
    p.level = indent
    r = p.add_run()
    r.text = text
    r.font.size  = Pt(size)
    r.font.bold  = bold
    r.font.color.rgb = colour
    return p


def title_bar(slide, title_text, subtitle=None):
    """Navy top banner with white title text."""
    # Banner rectangle
    banner = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        0, 0, SLIDE_W, Inches(1.35)
    )
    banner.fill.solid()
    banner.fill.fore_color.rgb = NAVY
    banner.line.color.rgb = NAVY

    # Title text
    tf = banner.text_frame
    tf.word_wrap = True
    p  = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    r  = p.add_run()
    r.text = title_text
    r.font.size  = Pt(32)
    r.font.bold  = True
    r.font.color.rgb = WHITE

    if subtitle:
        p2 = tf.add_paragraph()
        p2.alignment = PP_ALIGN.LEFT
        r2 = p2.add_run()
        r2.text = subtitle
        r2.font.size  = Pt(18)
        r2.font.bold  = False
        r2.font.color.rgb = RGBColor(0xBF, 0xD7, 0xED)


def slide_number(slide, num):
    """Small slide number at bottom-right."""
    add_box(slide,
            SLIDE_W - Inches(0.7), SLIDE_H - Inches(0.3),
            Inches(0.6), Inches(0.25),
            str(num), size=11, colour=DARK_GREY,
            align=PP_ALIGN.RIGHT)


def fetch_image(url, timeout=10):
    """Download an image and return a BytesIO stream, or None on failure."""
    try:
        resp = requests.get(url, timeout=timeout,
                            headers={"User-Agent": "Mozilla/5.0"})
        if resp.status_code == 200:
            return io.BytesIO(resp.content)
    except Exception:
        pass
    return None


def insert_image(slide, url, l, t, w, h, caption=None):
    """Insert image from URL; fall back to a grey placeholder box."""
    stream = fetch_image(url)
    if stream:
        try:
            pic = slide.shapes.add_picture(stream, l, t, width=w, height=h)
        except Exception:
            stream = None
    if not stream:
        # placeholder box
        ph = slide.shapes.add_shape(1, l, t, w, h)
        ph.fill.solid()
        ph.fill.fore_color.rgb = RGBColor(0xCC, 0xCC, 0xCC)
        ph.line.color.rgb = NAVY
        add_box(slide, l + Inches(0.05), t + h/2 - Inches(0.2),
                w - Inches(0.1), Inches(0.4),
                "[Image: see reference]", size=11,
                colour=DARK_GREY, align=PP_ALIGN.CENTER)
    if caption:
        add_box(slide, l, t + h, w, Inches(0.35),
                caption, size=10, colour=DARK_GREY,
                align=PP_ALIGN.CENTER)


def content_slide(title_text, bullets, num,
                  subtitle=None, img_url=None,
                  img_l=None, img_t=None, img_w=None, img_h=None,
                  img_caption=None, extra_table=None):
    """Standard content slide: navy title bar + bulleted body."""
    slide = prs.slides.add_slide(BLANK)
    bg(slide, LIGHT_GREY)
    title_bar(slide, title_text, subtitle)

    # Body text area
    body_l = Inches(0.4)
    body_t = Inches(1.45)
    body_w = SLIDE_W - Inches(0.8) if not img_url else SLIDE_W * 0.52
    body_h = SLIDE_H - Inches(1.65)

    txBox = slide.shapes.add_textbox(body_l, body_t, body_w, body_h)
    tf = txBox.text_frame
    tf.word_wrap = True

    first = True
    for item in bullets:
        if isinstance(item, tuple):
            text, lvl = item
        else:
            text, lvl = item, 0
        if first:
            p  = tf.paragraphs[0]
            first = False
        else:
            p  = tf.add_paragraph()
        p.level = lvl
        p.space_before = Pt(4 if lvl == 0 else 2)
        r = p.add_run()
        r.text = ("• " if lvl == 0 else "  – ") + text
        r.font.size  = Pt(16 if lvl == 0 else 14)
        r.font.bold  = (lvl == 0)
        r.font.color.rgb = NAVY if lvl == 0 else DARK_GREY

    # Optional image
    if img_url:
        il = img_l or (SLIDE_W * 0.55)
        it = img_t or Inches(1.5)
        iw = img_w or (SLIDE_W * 0.43)
        ih = img_h or (SLIDE_H - Inches(1.8))
        insert_image(slide, img_url, il, it, iw, ih, img_caption)

    slide_number(slide, num)
    return slide


def add_table_slide(title_text, headers, rows, num, col_widths=None,
                    subtitle=None, note=None):
    """Slide with a formatted table."""
    slide = prs.slides.add_slide(BLANK)
    bg(slide, LIGHT_GREY)
    title_bar(slide, title_text, subtitle)

    ncols = len(headers)
    nrows = len(rows) + 1   # +1 for header
    tl = Inches(0.4)
    tt = Inches(1.5)
    tw = SLIDE_W - Inches(0.8)
    th = SLIDE_H - Inches(1.9) if not note else SLIDE_H - Inches(2.3)

    table = slide.shapes.add_table(nrows, ncols, tl, tt, tw, th).table

    if col_widths:
        for i, cw in enumerate(col_widths):
            table.columns[i].width = Inches(cw)

    # Header row
    for ci, hdr in enumerate(headers):
        cell = table.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = hdr
        r.font.size = Pt(14)
        r.font.bold = True
        r.font.color.rgb = WHITE

    # Data rows
    for ri, row in enumerate(rows):
        shade = RGBColor(0xE8, 0xF0, 0xFB) if ri % 2 == 0 else WHITE
        for ci, cell_text in enumerate(row):
            cell = table.cell(ri + 1, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = shade
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            r = p.add_run()
            r.text = str(cell_text)
            r.font.size  = Pt(12)
            r.font.color.rgb = DARK_GREY

    if note:
        add_box(slide, Inches(0.4),
                SLIDE_H - Inches(0.55),
                SLIDE_W - Inches(0.8), Inches(0.4),
                note, size=11, colour=DARK_GREY)

    slide_number(slide, num)
    return slide


# ─────────────────────────────────────────────────────────────────────────────
# SLIDE 1 — Title
# ─────────────────────────────────────────────────────────────────────────────
def slide_01_title():
    slide = prs.slides.add_slide(BLANK)
    bg(slide, NAVY)

    # Decorative accent strip
    strip = slide.shapes.add_shape(1, 0, Inches(6.7), SLIDE_W, Inches(0.08))
    strip.fill.solid(); strip.fill.fore_color.rgb = GOLD
    strip.line.color.rgb = GOLD

    add_box(slide, Inches(1), Inches(1.6), Inches(11.3), Inches(1.4),
            "Thyroid Gland & Thyroid Carcinoma",
            size=42, bold=True, colour=WHITE, align=PP_ALIGN.CENTER)

    add_box(slide, Inches(1), Inches(3.1), Inches(11.3), Inches(0.7),
            "A Surgical Perspective",
            size=26, bold=False,
            colour=RGBColor(0xBF, 0xD7, 0xED), align=PP_ALIGN.CENTER)

    add_box(slide, Inches(1), Inches(4.0), Inches(11.3), Inches(0.5),
            "Presenter: Surgical Resident  |  Department of Surgery",
            size=18, colour=RGBColor(0xA0, 0xC0, 0xE0),
            align=PP_ALIGN.CENTER)

    add_box(slide, Inches(1), Inches(4.7), Inches(11.3), Inches(0.45),
            "Based on Bailey & Love's • Schwartz's • Sabiston's",
            size=16, colour=RGBColor(0x80, 0xA0, 0xC0),
            align=PP_ALIGN.CENTER)

    # Thin bottom bar
    bot = slide.shapes.add_shape(1, 0, SLIDE_H - Inches(0.5),
                                  SLIDE_W, Inches(0.5))
    bot.fill.solid(); bot.fill.fore_color.rgb = ACCENT
    bot.line.color.rgb = ACCENT
    add_box(slide, Inches(0.2), SLIDE_H - Inches(0.45),
            SLIDE_W - Inches(0.4), Inches(0.38),
            "For educational purposes only — Surgical Residency Teaching Programme",
            size=12, colour=WHITE, align=PP_ALIGN.CENTER)


# ─────────────────────────────────────────────────────────────────────────────
# SLIDE 2 — Outline
# ─────────────────────────────────────────────────────────────────────────────
def slide_02_outline():
    slide = prs.slides.add_slide(BLANK)
    bg(slide, LIGHT_GREY)
    title_bar(slide, "Outline / Table of Contents")

    sections = [
        ("Anatomy & Embryology", ["Embryology", "Surgical Anatomy",
                                   "Blood Supply & Lymphatics", "Physiology"]),
        ("Clinical Assessment", ["Thyroid Examination", "Investigations",
                                  "Differential Diagnosis of Thyroid Swelling"]),
        ("Benign Disease & Surgery", ["Benign Thyroid Disease & Indications"]),
        ("Thyroid Carcinoma", ["Epidemiology & Risk Factors",
                                "WHO Classification",
                                "PTC / FTC / MTC / Anaplastic / Rare Tumours",
                                "AJCC/TNM Staging & MACIS Score"]),
        ("Surgical Management", ["Thyroidectomy — Indications & Technique",
                                  "Lymph Node Dissection",
                                  "Complications"]),
        ("Adjuvant & Follow-Up", ["RAI / TSH Suppression / EBRT / Targeted Therapy",
                                   "Follow-Up & Surveillance",
                                   "Prognosis & Scoring Systems"]),
        ("Closing", ["Summary & Key Points", "References"]),
    ]

    col_w   = (SLIDE_W - Inches(0.8)) / 2
    col_gap = Inches(0.4)
    y_start = Inches(1.5)

    for idx, (section, items) in enumerate(sections):
        col = idx % 2
        row = idx // 2
        lx = Inches(0.4) + col * (col_w + col_gap)
        ly = y_start + row * Inches(1.35)

        box = slide.shapes.add_textbox(lx, ly, col_w, Inches(1.3))
        tf  = box.text_frame
        tf.word_wrap = True

        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = section
        r.font.size  = Pt(15)
        r.font.bold  = True
        r.font.color.rgb = NAVY

        for item in items:
            p2 = tf.add_paragraph()
            p2.space_before = Pt(1)
            r2 = p2.add_run()
            r2.text = "  • " + item
            r2.font.size  = Pt(12)
            r2.font.color.rgb = DARK_GREY

    slide_number(slide, 2)


# ─────────────────────────────────────────────────────────────────────────────
# SLIDES 3–28
# ─────────────────────────────────────────────────────────────────────────────
ANATOMY_IMG  = ("https://upload.wikimedia.org/wikipedia/commons/thumb/9/94/"
                "Thyroid_and_parathyroid_glands.jpg/"
                "640px-Thyroid_and_parathyroid_glands.jpg")
PTC_HIST_IMG = ("https://upload.wikimedia.org/wikipedia/commons/thumb/6/63/"
                "Papillary_thyroid_carcinoma_histology.jpg/"
                "640px-Papillary_thyroid_carcinoma_histology.jpg")
SCAN_IMG     = ("https://upload.wikimedia.org/wikipedia/commons/thumb/5/5e/"
                "Thyroid_scan.jpg/640px-Thyroid_scan.jpg")


def build_slides():
    # ── Slide 3: Embryology ───────────────────────────────────────────────
    content_slide(
        "Embryology of the Thyroid Gland",
        [
            ("Origin: median endodermal bud from floor of primitive pharynx (foramen caecum)", 0),
            ("Week 3–4: migrates caudally via thyroglossal duct", 0),
            ("Thyroglossal duct normally obliterates by week 8", 0),
            ("Final position: anterior to 2nd–4th tracheal rings", 0),
            ("Pyramidal lobe: remnant of thyroglossal duct (50% of people)", 0),
            ("Thyroglossal duct cyst: most common midline neck cyst; moves on tongue protrusion", 0),
            ("Ectopic thyroid:", 0),
            ("Lingual thyroid — most common ectopic site (foramen caecum)", 1),
            ("Substernal/intrathoracic thyroid", 1),
            ("Lateral aberrant thyroid — usually lymph node metastasis from PTC", 1),
            ("Parafollicular (C) cells: derived from 4th pharyngeal pouch (ultimobranchial body)", 0),
            ("Clinical relevance: thyroglossal duct cysts require Sistrunk's operation", 0),
        ],
        num=3,
        subtitle="Week 3–8 of embryonic development | Bailey & Love 27th Ed., Ch. 54"
    )

    # ── Slide 4: Surgical Anatomy ─────────────────────────────────────────
    content_slide(
        "Surgical Anatomy of the Thyroid",
        [
            ("Two lateral lobes connected by isthmus overlying 2nd–4th tracheal rings", 0),
            ("Pyramidal lobe ascends from isthmus in ~50% (left of midline commoner)", 0),
            ("Weight: 20–30 g; encased in pretracheal fascia (false capsule)", 0),
            ("Relations:", 0),
            ("Anterolateral: sternothyroid, sternohyoid, omohyoid (strap muscles)", 1),
            ("Posterior medial: trachea, oesophagus (left lobe closer)", 1),
            ("Posterior lateral: carotid sheath (CCA, IJV, vagus nerve)", 1),
            ("RLN (Recurrent Laryngeal Nerve): runs in tracheo-oesophageal groove", 0),
            ("Non-recurrent laryngeal nerve: right side ~0.5–1% — surgical hazard", 0),
            ("SLN (Superior Laryngeal Nerve): external branch motor to cricothyroid", 0),
            ("Parathyroid glands: 4 glands; superior (more constant) posterior to upper lobe", 0),
            ("Berry's ligament: condensation of pretracheal fascia attaching gland to trachea", 0),
            ("Tubercle of Zuckerkandl: posteromedial projection — key landmark for RLN", 0),
        ],
        num=4,
        subtitle="Critical knowledge for safe thyroid surgery",
        img_url=ANATOMY_IMG,
        img_caption="Fig: Thyroid & parathyroid anatomy (Wikimedia Commons)"
    )

    # ── Slide 5: Blood Supply & Lymphatics ───────────────────────────────
    content_slide(
        "Blood Supply & Lymphatic Drainage",
        [
            ("ARTERIAL SUPPLY", 0),
            ("Superior thyroid artery — 1st branch of external carotid artery", 1),
            ("Inferior thyroid artery — from thyrocervical trunk (subclavian)", 1),
            ("Thyroid ima artery — inconstant, from aortic arch/brachiocephalic (~3%)", 1),
            ("VENOUS DRAINAGE — three veins on each side:", 0),
            ("Superior thyroid vein → IJV", 1),
            ("Middle thyroid vein → IJV (ligated early in thyroidectomy)", 1),
            ("Inferior thyroid vein → brachiocephalic vein", 1),
            ("LYMPHATIC DRAINAGE — multidirectional:", 0),
            ("Level VI (central): pretracheal, paratracheal nodes — first-echelon for PTC", 1),
            ("Level II–V (lateral): deep cervical chain", 1),
            ("Superior mediastinal nodes (Level VII)", 1),
            ("Delphian (precricoid) node — important pre-operative palpation landmark", 0),
            ("Clinical: lymphatic mapping guides extent of neck dissection in carcinoma", 0),
        ],
        num=5,
        subtitle="Schwartz's Principles of Surgery, 11th Ed., Ch. 38"
    )

    # ── Slide 6: Physiology ───────────────────────────────────────────────
    content_slide(
        "Thyroid Physiology",
        [
            ("THYROID HORMONE SYNTHESIS:", 0),
            ("Step 1: Iodide trapping — Na/I symporter (NIS) actively transports I⁻ into follicular cell", 1),
            ("Step 2: Oxidation of I⁻ → I₂ (thyroid peroxidase, TPO)", 1),
            ("Step 3: Organification — iodination of tyrosine residues on thyroglobulin → MIT, DIT", 1),
            ("Step 4: Coupling — MIT + DIT → T3 (triiodothyronine); DIT + DIT → T4 (thyroxine)", 1),
            ("Step 5: Secretion — proteolysis of thyroglobulin releases T3 & T4 into blood", 1),
            ("T4 peripherally converted to active T3 by deiodinase (mainly in liver & kidney)", 0),
            ("FEEDBACK LOOP:", 0),
            ("Hypothalamus → TRH → Anterior pituitary → TSH → Thyroid → T3/T4", 1),
            ("T3/T4 exert negative feedback on both hypothalamus & pituitary", 1),
            ("CALCITONIN:", 0),
            ("Secreted by parafollicular (C) cells; lowers serum calcium", 1),
            ("Tumour marker for medullary thyroid carcinoma", 1),
            ("Wolff–Chaikoff effect: high iodine load transiently inhibits thyroid hormone synthesis", 0),
        ],
        num=6,
        subtitle="Sabiston Textbook of Surgery, 21st Ed., Ch. 36"
    )

    # ── Slide 7: Examination ──────────────────────────────────────────────
    content_slide(
        "Clinical Examination of the Thyroid",
        [
            ("INSPECTION: Neck swelling — moves on swallowing (attached to pretracheal fascia)", 0),
            ("Thyroglossal cyst moves on tongue protrusion", 0),
            ("WHO Goitre Classification (2001):", 0),
            ("Grade 0: No palpable or visible goitre", 1),
            ("Grade 1: Palpable but not visible with neck in normal position", 1),
            ("Grade 2: Clearly visible with neck in normal position", 1),
            ("PALPATION (from behind):", 0),
            ("Size, surface (smooth/nodular), consistency, tenderness, mobility, fixity", 1),
            ("PERCUSSION: Retrosternal extension — dullness over manubrium", 0),
            ("AUSCULTATION: Bruit (Graves' disease — high vascularity)", 0),
            ("TRACHEA: Deviation — indicates large/asymmetric goitre", 0),
            ("REGIONAL LN: Cervical lymphadenopathy — malignancy until proven otherwise", 0),
            ("SIGNS OF TOXICITY: Lid lag, lid retraction, exophthalmos (Graves'), tremor, tachycardia", 0),
            ("PEMBERTON'S SIGN: Facial congestion/JVD on raising arms — retrosternal goitre", 0),
        ],
        num=7,
        subtitle="Bailey & Love 27th Ed., Ch. 54"
    )

    # ── Slide 8: Investigations — with Bethesda table later ───────────────
    content_slide(
        "Investigations for Thyroid Disease",
        [
            ("THYROID FUNCTION TESTS (TFTs):", 0),
            ("TSH — first-line screening; T4/T3 if TSH abnormal", 1),
            ("Thyroid antibodies: Anti-TPO (Hashimoto's), TSH-R antibody (Graves')", 1),
            ("Serum calcitonin: if MTC suspected; CEA (follow-up MTC)", 1),
            ("Thyroglobulin: post-thyroidectomy surveillance marker for DTC", 1),
            ("ULTRASONOGRAPHY (USS) — first-line imaging:", 0),
            ("TIRADS classification (ACR-TIRADS 1–5) guides FNAC decision", 1),
            ("Features of malignancy: hypoechoic, microcalcifications, irregular margins, taller-than-wide", 1),
            ("FINE NEEDLE ASPIRATION CYTOLOGY (FNAC) — key diagnostic tool:", 0),
            ("Bethesda system I–VI (see table slide)", 1),
            ("Limitation: cannot distinguish follicular adenoma from follicular carcinoma", 1),
            ("NUCLEAR SCAN (Technetium-99m / I-123):", 0),
            ("Cold nodule (↓uptake): higher risk of malignancy (~5–15%)", 1),
            ("Hot nodule (↑uptake): almost always benign", 1),
            ("CT/MRI NECK: assess retrosternal extension, tracheal compression, vascular encasement", 0),
            ("PET-CT: recurrent DTC, Tg elevation with negative WBS", 0),
        ],
        num=8,
        subtitle="ACR-TIRADS | Bethesda System | ATA Guidelines 2015"
    )

    # ── Slide 8b: Bethesda Table ──────────────────────────────────────────
    add_table_slide(
        "Bethesda System for Reporting Thyroid Cytopathology",
        ["Category", "Diagnosis", "Malignancy Risk", "Usual Management"],
        [
            ["I",   "Non-diagnostic / Unsatisfactory",        "1–4%",   "Repeat FNAC"],
            ["II",  "Benign",                                  "0–3%",   "Clinical follow-up"],
            ["III", "Atypia of Undetermined Significance (AUS)","~10–30%","Repeat / Molecular testing"],
            ["IV",  "Follicular Neoplasm / Suspicious for FN", "25–40%", "Lobectomy"],
            ["V",   "Suspicious for Malignancy",               "50–75%", "Near-total / Total thyroidectomy"],
            ["VI",  "Malignant",                               "97–99%", "Total thyroidectomy ± LND"],
        ],
        num=9,
        col_widths=[0.6, 3.8, 2.0, 3.5],
        subtitle="Cibas & Ali, 2017 — Sabiston 21st Ed.",
        note="AUS: repeat FNAC, molecular panel (ThyroSeq, Afirma) or diagnostic lobectomy based on clinical context."
    )

    # ── Slide 9: Differential Diagnosis ──────────────────────────────────
    content_slide(
        "Thyroid Swelling — Differential Diagnosis",
        [
            ("NON-TOXIC GOITRE:", 0),
            ("Simple diffuse goitre: iodine deficiency (endemic) or physiological", 1),
            ("Multinodular goitre (MNG): commonest cause of thyroid swelling globally", 1),
            ("TOXIC CONDITIONS:", 0),
            ("Graves' disease (diffuse toxic goitre): TSH-R antibody driven", 1),
            ("Toxic multinodular goitre (Plummer's disease)", 1),
            ("Toxic adenoma (solitary hot nodule)", 1),
            ("THYROIDITIS:", 0),
            ("Hashimoto's (autoimmune): anti-TPO +ve; may progress to hypothyroidism", 1),
            ("De Quervain's (subacute granulomatous): post-viral, painful, transient thyrotoxicosis", 1),
            ("Riedel's thyroiditis: fibrous, woody hard, may mimic carcinoma", 1),
            ("NEOPLASIA:", 0),
            ("Benign: follicular adenoma, Hurthle cell adenoma", 1),
            ("Malignant: PTC, FTC, MTC, ATC, lymphoma", 1),
            ("CYSTS: Thyroid cysts, thyroglossal duct cyst, parathyroid cyst", 0),
        ],
        num=10,
        subtitle="Bailey & Love 27th Ed., Ch. 54"
    )

    # ── Slide 10: Benign disease & surgery ────────────────────────────────
    content_slide(
        "Benign Thyroid Disease & Surgical Indications",
        [
            ("MULTINODULAR GOITRE (MNG) — Indications for surgery:", 0),
            ("Compressive symptoms: dysphagia, dyspnoea, stridor, hoarseness", 1),
            ("Retrosternal extension", 1),
            ("Cosmetic disfigurement", 1),
            ("Suspicion of malignancy (dominant nodule, rapid growth, FNAC V/VI)", 1),
            ("GRAVES' DISEASE — Indications for thyroidectomy:", 0),
            ("Failed/refused antithyroid drugs or radioiodine", 1),
            ("Large goitre, compressive symptoms, suspected coexisting carcinoma", 1),
            ("Pregnancy (2nd trimester if needed)", 1),
            ("Surgery: near-total or total thyroidectomy after euthyroid state achieved", 1),
            ("TOXIC ADENOMA / TOXIC MNG:", 0),
            ("Radioiodine preferred; surgery for large glands or coexisting malignancy", 1),
            ("Pre-operative preparation: achieve euthyroid state (carbimazole/propylthiouracil)", 0),
            ("Lugol's iodine 10 days pre-op in Graves' — reduces vascularity (Wolff–Chaikoff)", 0),
            ("Procedure of choice for benign bilateral disease: total thyroidectomy", 0),
        ],
        num=11,
        subtitle="Schwartz's 11th Ed., Ch. 38 | Bailey & Love 27th Ed., Ch. 55"
    )

    # ── Slide 11: Epidemiology ────────────────────────────────────────────
    content_slide(
        "Introduction to Thyroid Carcinoma — Epidemiology",
        [
            ("Most common endocrine malignancy (~3% of all cancers)", 0),
            ("Incidence increasing globally — largely due to increased detection of small PTCs", 0),
            ("Female:Male ratio ≈ 3:1", 0),
            ("Peak incidence: PTC 30–50 years; FTC 45–60 years; ATC >65 years", 0),
            ("RISK FACTORS:", 0),
            ("Ionising radiation exposure (therapeutic/environmental) — strongest risk factor", 1),
            ("Chernobyl data: increased PTC incidence in children post-accident", 1),
            ("Iodine deficiency → FTC commoner; Iodine excess → PTC commoner", 1),
            ("Family history (PTC, MTC — RET proto-oncogene mutation)", 1),
            ("Prior thyroid disease (Hashimoto's → thyroid lymphoma risk)", 1),
            ("Female sex, age, obesity (modest association)", 1),
            ("GENETICS:", 0),
            ("BRAF V600E mutation: ~60% PTC — worse prognosis", 1),
            ("RET/PTC rearrangement: radiation-associated PTC", 1),
            ("RAS mutation: FTC & follicular-variant PTC", 1),
            ("RET point mutation: Hereditary MTC (MEN2A/2B)", 1),
        ],
        num=12,
        subtitle="Sabiston 21st Ed., Ch. 36 | Schwartz's 11th Ed., Ch. 38"
    )

    # ── Slide 12: WHO Classification table ───────────────────────────────
    add_table_slide(
        "WHO Classification of Thyroid Tumours (2022)",
        ["Origin", "Tumour Type", "Subtype / Notes"],
        [
            ["Follicular cell", "Papillary Thyroid Carcinoma (PTC)",
             "Classical, follicular-variant, tall-cell, diffuse sclerosing"],
            ["Follicular cell", "Follicular Thyroid Carcinoma (FTC)",
             "Minimally invasive, widely invasive; Hurthle cell variant"],
            ["Follicular cell", "Poorly Differentiated Thyroid Carcinoma",
             "Insular pattern; intermediate prognosis"],
            ["Follicular cell", "Anaplastic (Undifferentiated) Carcinoma",
             "Most aggressive; rare; rapidly fatal"],
            ["C-cells", "Medullary Thyroid Carcinoma (MTC)",
             "Sporadic (75%) vs Hereditary (25%) — RET mutation"],
            ["Various", "Thyroid Lymphoma",
             "Usually DLBCL; Hashimoto's background"],
            ["Various", "Squamous Cell Carcinoma",
             "Rare; poor prognosis"],
            ["Various", "Metastases to Thyroid",
             "Renal cell, breast, lung, melanoma"],
        ],
        num=13,
        col_widths=[2.0, 3.5, 6.8],
        subtitle="WHO Classification of Tumours — Endocrine & Neuroendocrine Tumours, 5th Ed. 2022"
    )

    # ── Slide 13: PTC ─────────────────────────────────────────────────────
    content_slide(
        "Papillary Thyroid Carcinoma (PTC)",
        [
            ("Most common thyroid malignancy — ~80% of all thyroid cancers", 0),
            ("Age: 30–50 years; F > M; excellent prognosis (10-yr survival >95%)", 0),
            ("PATHOLOGY:", 0),
            ("Papillary architecture with fibrovascular cores", 1),
            ("Nuclear features: Orphan Annie eye nuclei (ground-glass), nuclear grooves, pseudo-inclusions", 1),
            ("Psammoma bodies (calcified concentric rings) — pathognomonic", 1),
            ("VARIANTS:", 0),
            ("Follicular-variant PTC: most common variant; encapsulated — better prognosis", 1),
            ("Tall-cell variant: height ≥ 3× width; aggressive; BRAF+", 1),
            ("Diffuse sclerosing variant: young patients; bilateral; LN spread", 1),
            ("SPREAD:", 0),
            ("Lymphatic spread: cervical LN (often cystic) — N1a (central) & N1b (lateral)", 1),
            ("Haematogenous: lungs (military pattern) > bone (uncommon)", 1),
            ("Multifocal in 20–80% cases (bilateral involvement common)", 0),
            ("BRAF V600E mutation: ~60%; associated with extrathyroidal extension", 0),
            ("RAI-avid: benefits from I-131 remnant ablation", 0),
        ],
        num=14,
        subtitle="Bailey & Love 27th Ed., Ch. 55 | Sabiston 21st Ed., Ch. 36",
        img_url=PTC_HIST_IMG,
        img_caption="Histology: Orphan Annie nuclei, psammoma bodies (H&E)"
    )

    # ── Slide 14: FTC ─────────────────────────────────────────────────────
    content_slide(
        "Follicular Thyroid Carcinoma (FTC)",
        [
            ("Second most common — ~10–15% of thyroid cancers", 0),
            ("Age: 40–60 years; slightly commoner in iodine-deficient areas", 0),
            ("DIAGNOSIS CHALLENGE: FNAC CANNOT distinguish from follicular adenoma!", 0),
            ("Diagnosis requires histology: capsular and/or vascular invasion", 1),
            ("Minimally invasive FTC: limited capsular breach — excellent prognosis", 1),
            ("Widely invasive FTC: extensive vascular invasion — worse prognosis", 1),
            ("HURTHLE CELL (ONCOCYTIC) CARCINOMA:", 0),
            ("Large polygonal cells with abundant granular eosinophilic cytoplasm (mitochondria-rich)", 1),
            ("Less RAI-avid; less TSH-responsive; higher recurrence rate", 1),
            ("SPREAD:", 0),
            ("Haematogenous predominant: lung, bone (osteolytic), brain, liver", 1),
            ("Lymph node spread: less common than PTC (~5%)", 1),
            ("GENETICS: RAS mutations (~40%); PAX8/PPARγ rearrangement (~30–35%)", 0),
            ("MANAGEMENT:", 0),
            ("Diagnostic lobectomy for Bethesda IV → completion thyroidectomy if malignant", 1),
            ("Total thyroidectomy for minimally invasive FTC > 4 cm or widely invasive FTC", 1),
        ],
        num=15,
        subtitle="Schwartz's 11th Ed., Ch. 38 | Bailey & Love 27th Ed., Ch. 55"
    )

    # ── Slide 15: MTC ─────────────────────────────────────────────────────
    content_slide(
        "Medullary Thyroid Carcinoma (MTC)",
        [
            ("Arises from parafollicular C-cells (calcitonin-secreting)", 0),
            ("~5–10% of thyroid cancers; NOT iodine-avid (does NOT respond to RAI)", 0),
            ("PATHOLOGY:", 0),
            ("Sheets of polygonal/spindle cells with amyloid stroma (Congo red +ve)", 1),
            ("Calcitonin immunostaining strongly positive", 1),
            ("SPORADIC (75%): usually unilateral; presents in 5th–6th decade", 0),
            ("HEREDITARY (25%): bilateral and multifocal; earlier onset:", 0),
            ("MEN2A: MTC + phaeochromocytoma + hyperparathyroidism (RET C634 mutation)", 1),
            ("MEN2B: MTC + phaeochromocytoma + marfanoid habitus + mucosal neuromas", 1),
            ("Familial MTC (FMTC): MTC only, less aggressive", 1),
            ("RET proto-oncogene mutation: germline testing mandatory in all MTC patients", 0),
            ("BIOMARKERS:", 0),
            ("Serum calcitonin: diagnosis, monitoring, recurrence detection", 1),
            ("CEA: less sensitive but useful for follow-up", 1),
            ("SCREENING: Calcitonin stimulation test (pentagastrin/calcium) in RET carriers", 0),
            ("Phaeochromocytoma must be excluded BEFORE thyroid surgery in hereditary MTC", 0),
        ],
        num=16,
        subtitle="Sabiston 21st Ed., Ch. 36 | Schwartz's 11th Ed., Ch. 38"
    )

    # ── Slide 16: ATC ─────────────────────────────────────────────────────
    content_slide(
        "Anaplastic (Undifferentiated) Thyroid Carcinoma",
        [
            ("Rarest but most aggressive thyroid malignancy — <2% of cases", 0),
            ("Median survival: 3–6 months; 1-year survival <10%", 0),
            ("Age: predominantly >65 years; may arise from pre-existing differentiated tumour", 0),
            ("PRESENTATION:", 0),
            ("Rapidly enlarging neck mass — weeks to months", 1),
            ("Compressive symptoms: dysphagia, stridor, hoarseness (early)", 1),
            ("Vocal cord paralysis, superior vena cava syndrome", 1),
            ("PATHOLOGY:", 0),
            ("Pleomorphic undifferentiated cells (giant cell, spindle cell, squamoid variants)", 1),
            ("All ATC = Stage IVA/IVB/IVC by definition (AJCC 8th Ed.)", 1),
            ("GENETICS: TP53 mutation, BRAF V600E, TERT promoter, ALK", 0),
            ("MANAGEMENT — Multimodal, usually PALLIATIVE:", 0),
            ("Surgery: rarely curative; may offer debulking or tracheostomy for airway", 1),
            ("EBRT + concurrent doxorubicin-based chemotherapy: modestly improves local control", 1),
            ("BRAF V600E-positive ATC: dabrafenib + trametinib (FDA approved 2018)", 1),
            ("Lenvatinib: showing promise in clinical trials", 1),
        ],
        num=17,
        subtitle="Sabiston 21st Ed., Ch. 36 | ATA ATC Guidelines 2021"
    )

    # ── Slide 17: Rare Tumours ────────────────────────────────────────────
    content_slide(
        "Rare Thyroid Tumours",
        [
            ("PRIMARY THYROID LYMPHOMA:", 0),
            ("Usually diffuse large B-cell lymphoma (DLBCL) or MALT lymphoma", 1),
            ("Background Hashimoto's thyroiditis in most cases (40–80×  risk)", 1),
            ("Presents as rapidly enlarging goitre — may mimic ATC clinically", 1),
            ("Diagnosis: core needle biopsy (FNAC often insufficient)", 1),
            ("Treatment: R-CHOP chemotherapy ± radiotherapy — NOT surgery", 1),
            ("5-year survival: MALT ~90%; DLBCL ~50–75%", 1),
            ("SQUAMOUS CELL CARCINOMA OF THYROID:", 0),
            ("Extremely rare; poor prognosis; diagnosis of exclusion", 1),
            ("May arise from metaplasia or thyroglossal duct remnant", 1),
            ("METASTASES TO THYROID:", 0),
            ("Primary sites: renal cell carcinoma (most common), breast, lung, melanoma, GI", 1),
            ("Clinical: known primary + new thyroid nodule — suspect metastasis", 1),
            ("FNAC: may show clear cells (RCC) or other specific features", 1),
            ("TERATOMA: rare, usually in neonates/children; benign in children", 0),
            ("CARCINOSARCOMA: exceedingly rare; locally aggressive", 0),
        ],
        num=18,
        subtitle="Sabiston 21st Ed., Ch. 36 | Bailey & Love 27th Ed., Ch. 55"
    )

    # ── Slide 18: TNM Staging Table ───────────────────────────────────────
    add_table_slide(
        "AJCC/TNM Staging — Differentiated Thyroid Carcinoma (8th Ed., 2017)",
        ["Stage", "PTC/FTC <55 yrs", "PTC/FTC ≥55 yrs", "MTC", "ATC"],
        [
            ["I",   "Any T, any N, M0", "T1–2, N0/NX, M0",     "T1, N0, M0",       "—"],
            ["II",  "Any T, any N, M1", "T1–2, N1 or T3a, M0", "T2–3, N0, M0",     "—"],
            ["III", "—",                "T3b, any N, M0",       "T1–3, N1a, M0",    "—"],
            ["IVA", "—",                "T4a, any N, M0",       "T4a or T1–3, N1b, M0","Any T, any N, M0 (resectable)"],
            ["IVB", "—",                "T4b, any N, M0",       "T4b, any N, M0",   "Any T, any N, M0 (unresectable)"],
            ["IVC", "—",                "Any T, any N, M1",     "Any T, any N, M1", "Any T, any N, M1"],
        ],
        num=19,
        col_widths=[0.9, 2.8, 2.8, 2.8, 2.8],
        subtitle="AJCC Cancer Staging Manual, 8th Edition | Key change: age cut-off moved from 45 → 55 years",
        note="ATC: All cases are Stage IVA–C by definition. T3a = tumour >4 cm; T3b = gross extrathyroidal extension into strap muscles only."
    )

    # ── Slide 19: Surgical Management ────────────────────────────────────
    content_slide(
        "Surgical Management — Thyroidectomy",
        [
            ("HEMITHYROIDECTOMY (LOBECTOMY):", 0),
            ("Bethesda IV (follicular neoplasm) for diagnostic purposes", 1),
            ("Single low-risk PTC ≤1 cm (microcarcinoma) — controversial", 1),
            ("Unilateral benign disease (toxic adenoma, single benign nodule)", 1),
            ("TOTAL THYROIDECTOMY:", 0),
            ("All differentiated thyroid carcinoma >4 cm or with high-risk features", 1),
            ("Bilateral disease, extrathyroidal extension, distant metastases", 1),
            ("MTC (all cases) — bilateral multifocality", 1),
            ("Graves' disease, large/bilateral MNG", 1),
            ("COMPLETION THYROIDECTOMY:", 0),
            ("After diagnostic lobectomy reveals malignancy on final histology", 1),
            ("Within 6 months; allows RAI ablation & Tg monitoring", 1),
            ("ATA RISK STRATIFICATION guides extent of surgery:", 0),
            ("Low-risk: lobectomy may suffice; Intermediate/High-risk: total thyroidectomy", 1),
            ("MINIMALLY INVASIVE / ROBOTIC THYROIDECTOMY:", 0),
            ("Transaxillary, retroauricular (BABA), transoral (TOETVA) approaches", 1),
            ("Select cases — cosmetic benefit; longer operative time", 1),
        ],
        num=20,
        subtitle="ATA Guidelines 2015 | Bailey & Love 27th Ed., Ch. 55"
    )

    # ── Slide 20: Surgical Technique ──────────────────────────────────────
    content_slide(
        "Surgical Technique — Total Thyroidectomy",
        [
            ("POSITION: Supine, neck extended (shoulder roll), arms tucked", 0),
            ("INCISION: Kocher's collar incision — 2 cm above sternal notch, skin crease", 0),
            ("SKIN FLAPS: Superior to thyroid cartilage, inferior to sternal notch (subplatysmal)", 0),
            ("STRAP MUSCLES: Divided in midline (linea alba) — rarely need division", 0),
            ("LIGATION OF MIDDLE THYROID VEIN: Early step — allows medial rotation of lobe", 0),
            ("SUPERIOR POLE DISSECTION:", 0),
            ("Close to thyroid (capsular dissection) to avoid SLN external branch injury", 1),
            ("Ligate superior thyroid artery close to thyroid capsule", 1),
            ("IDENTIFICATION OF RLN:", 0),
            ("Tracheo-oesophageal groove — followed from thoracic inlet upwards", 1),
            ("Tubercle of Zuckerkandl: landmark — RLN lies medial to it", 1),
            ("Berry's ligament: RLN passes deep to it — extreme caution here", 1),
            ("Neuromonitoring (IONM) of RLN — standard practice in many centres", 0),
            ("PARATHYROID PRESERVATION:", 0),
            ("Identify all 4 glands; preserve blood supply; autotransplant if devascularised", 1),
            ("SPECIMEN DELIVERY: Divide isthmus, deliver specimen; haemostasis", 0),
            ("CLOSURE: Strap muscles, platysma, skin; drain (surgeon preference)", 0),
        ],
        num=21,
        subtitle="Schwartz's 11th Ed., Ch. 38 | Sabiston 21st Ed., Ch. 36"
    )

    # ── Slide 21: Lymph Node Dissection ───────────────────────────────────
    content_slide(
        "Lymph Node Dissection in Thyroid Cancer",
        [
            ("CENTRAL NECK DISSECTION (CND) — Level VI:", 0),
            ("Boundaries: hyoid bone (superior), innominate vessels (inferior), carotid arteries (lateral)", 1),
            ("Contents: pretracheal, paratracheal, precricoid (Delphian) lymph nodes", 1),
            ("Prophylactic CND: controversial in PTC; improves staging, reduces reoperation risk", 1),
            ("Therapeutic CND: clinically/radiologically positive central nodes (cN1a)", 1),
            ("LATERAL NECK DISSECTION — Levels II–V (modified radical):", 0),
            ("Indication: biopsy-proven lateral neck metastases (cN1b)", 1),
            ("Prophylactic lateral dissection NOT routinely recommended", 1),
            ("Levels preserved in modified radical neck dissection:", 1),
            ("SCM (sternocleidomastoid), IJV (internal jugular vein), CN XI (spinal accessory)", 2),
            ("LEVEL VII (Superior Mediastinal):", 0),
            ("Extended CND into superior mediastinum when involved", 1),
            ("May require sternotomy for large mediastinal disease", 1),
            ("MTC: bilateral CND recommended due to bilateral multifocality", 0),
            ("Extent: calcitonin levels guide extent — calcitonin >400 pg/mL → bilateral CND + prophylactic lateral", 0),
        ],
        num=22,
        subtitle="BTA Guidelines 2014/2016 | ATA Guidelines 2015"
    )

    # ── Slide 22: Complications ───────────────────────────────────────────
    content_slide(
        "Complications of Thyroid Surgery",
        [
            ("RECURRENT LARYNGEAL NERVE (RLN) INJURY:", 0),
            ("Incidence: transient palsy 2–5%; permanent <1% in expert hands", 1),
            ("Unilateral: hoarse voice, aspiration; Bilateral: stridor, respiratory distress → AIRWAY EMERGENCY", 1),
            ("Intraoperative neuromonitoring (IONM) — reduces risk", 1),
            ("HYPOPARATHYROIDISM / HYPOCALCAEMIA:", 0),
            ("Most common complication after total thyroidectomy", 1),
            ("Transient: 20–30%; Permanent: <2% in experienced hands", 1),
            ("Symptoms: perioral tingling, Chvostek's sign, Trousseau's sign, tetany", 1),
            ("Management: IV calcium gluconate (acute); oral calcium + calcitriol (maintenance)", 1),
            ("POST-OPERATIVE HAEMORRHAGE:", 0),
            ("Neck haematoma (~1%): rapidly expanding — airway compromise", 1),
            ("EMERGENCY: open wound at bedside to release haematoma → theatre", 1),
            ("SUPERIOR LARYNGEAL NERVE INJURY:", 0),
            ("External branch: loss of cricothyroid — voice fatigue, loss of high pitch", 1),
            ("THYROID STORM:", 0),
            ("Rare; hyperthyroid patients incompletely controlled pre-operatively", 1),
            ("Rx: propranolol, lugol's iodine, PTU, dexamethasone, cooling", 1),
            ("WOUND: infection, seroma, keloid; chyle leak (left lateral neck dissection)", 0),
        ],
        num=23,
        subtitle="Bailey & Love 27th Ed., Ch. 55 | Schwartz's 11th Ed., Ch. 38"
    )

    # ── Slide 23: RAI & TSH Suppression ──────────────────────────────────
    content_slide(
        "Adjuvant Therapy — Radioactive Iodine & TSH Suppression",
        [
            ("RADIOACTIVE IODINE (RAI / I-131):", 0),
            ("Applicable to PTC and FTC (NOT MTC or ATC — not iodine-avid)", 1),
            ("Mechanism: follicular cells concentrate I-131 → β-emission destroys cells", 1),
            ("INDICATIONS (ATA 2015):", 0),
            ("High-risk: gross ETE, vascular invasion, distant metastases, large tumours → RAI recommended", 1),
            ("Intermediate-risk: selective use based on risk stratification", 1),
            ("Low-risk: RAI generally not recommended (microPTC, unifocal, no ETE)", 1),
            ("REMNANT ABLATION: 30–100 mCi I-131; requires TSH stimulation (TSH >30 mU/L)", 0),
            ("TSH stimulation: thyroxine withdrawal (4–6 weeks) or recombinant TSH (Thyrogen® — preferred)", 0),
            ("High-dose therapy (>150 mCi): metastatic disease — lung, bone", 0),
            ("TSH SUPPRESSION THERAPY:", 0),
            ("L-thyroxine to maintain TSH <0.1 mU/L (high-risk) or 0.1–0.5 (low-risk)", 1),
            ("Reduces recurrence in intermediate/high-risk DTC", 1),
            ("Risks of over-suppression: AF, osteoporosis — balance risk/benefit", 1),
            ("Dynamic risk restratification at 12–24 months post-treatment", 0),
        ],
        num=24,
        subtitle="ATA Management Guidelines 2015 | Sabiston 21st Ed., Ch. 36"
    )

    # ── Slide 24: EBRT & Targeted Therapy ────────────────────────────────
    content_slide(
        "External Beam Radiotherapy, Chemotherapy & Targeted Therapy",
        [
            ("EXTERNAL BEAM RADIOTHERAPY (EBRT):", 0),
            ("ATC: EBRT + concurrent chemotherapy (doxorubicin) — standard of care", 1),
            ("DTC: post-operative EBRT if RAI-refractory with gross residual disease", 1),
            ("MTC: adjuvant EBRT if positive margins/extensive nodal disease", 1),
            ("CONVENTIONAL CHEMOTHERAPY:", 0),
            ("Doxorubicin: historically used in ATC — limited efficacy", 1),
            ("Docetaxel + doxorubicin: some studies in ATC", 1),
            ("TARGETED THERAPY — KINASE INHIBITORS:", 0),
            ("RAI-REFRACTORY DTC:", 0),
            ("Sorafenib (Nexavar®): BRAF/VEGFR inhibitor; DECISION trial — PFS benefit", 1),
            ("Lenvatinib (Lenvima®): VEGFR 1–3, FGFR, PDGFR; SELECT trial — superior PFS", 1),
            ("MTC:", 0),
            ("Vandetanib (Caprelsa®): RET/VEGFR/EGFR inhibitor — ZETA trial", 1),
            ("Cabozantinib (Cometriq®): RET/MET/VEGFR2 inhibitor — EXAM trial", 1),
            ("ATC with BRAF V600E:", 0),
            ("Dabrafenib + trametinib: FDA-approved 2018 for BRAF+ ATC", 1),
            ("IMMUNOTHERAPY: Pembrolizumab — clinical trials in ATC/RAI-refractory DTC", 0),
        ],
        num=25,
        subtitle="Schwartz's 11th Ed., Ch. 38 | ATA ATC Guidelines 2021"
    )

    # ── Slide 25: Follow-Up ───────────────────────────────────────────────
    content_slide(
        "Follow-Up & Surveillance after Thyroid Cancer Treatment",
        [
            ("DIFFERENTIATED THYROID CANCER (DTC) — ATA 2015 Framework:", 0),
            ("Dynamic risk stratification at 12–24 months (replaces static staging for surveillance)", 1),
            ("SERUM THYROGLOBULIN (Tg):", 0),
            ("Tumour marker for PTC/FTC; measured at 6–12 months post-ablation", 1),
            ("Stimulated Tg (after thyroid hormone withdrawal or rhTSH) — more sensitive", 1),
            ("Tg >2 ng/mL on TSH stimulation → suspicion of residual/recurrent disease", 1),
            ("Anti-Tg antibodies: falsely lower Tg — trend more important than absolute value", 1),
            ("NECK ULTRASOUND:", 0),
            ("At 6 and 12 months post-thyroidectomy → annually for 5 years if no evidence of disease", 1),
            ("WHOLE-BODY SCAN (WBS):", 0),
            ("Diagnostic WBS post-RAI ablation: documents functional remnant", 1),
            ("Surveillance WBS: used if elevated Tg with negative USS", 1),
            ("PET-CT: Tg-positive, WBS-negative DTC (RAI-refractory disease)", 0),
            ("MTC FOLLOW-UP:", 0),
            ("Calcitonin & CEA every 6 months; doubling time correlates with prognosis", 1),
            ("Calcitonin doubling time <6 months: poor prognosis", 1),
        ],
        num=26,
        subtitle="ATA Guidelines 2015 | BTA Guidelines 2016"
    )

    # ── Slide 26: Prognosis ───────────────────────────────────────────────
    content_slide(
        "Prognosis & Scoring Systems",
        [
            ("10-YEAR DISEASE-SPECIFIC SURVIVAL (approximate):", 0),
            ("PTC: >95% (Stage I/II); intermediate Stage III; 50–60% Stage IV", 1),
            ("FTC: ~85–90% minimally invasive; 60–70% widely invasive", 1),
            ("MTC: ~80% localised; ~25% distant metastases", 1),
            ("ATC: <10% at 1 year; median survival 3–6 months", 1),
            ("MACIS SCORE (Mayo Clinic — PTC, Hay et al. 1993):", 0),
            ("MACIS = 3.1 (if age <39) or 0.08×age (if ≥40) + 0.3×size(cm) + 1(if incomplete excision) + 1(if locally invasive) + 3(if distant metastases)", 1),
            ("MACIS <6: 99% 20-yr CSS; 6–6.99: 89%; 7–7.99: 56%; ≥8: 24%", 1),
            ("AGES SCORE (Mayo): Age + Grade + Extent + Size", 0),
            ("AMES (Lahey): Age + Metastases + Extent + Size — stratifies low vs high risk", 0),
            ("PROGNOSTIC FACTORS — ADVERSE:", 0),
            ("Age >55, male sex, tumour >4 cm, extrathyroidal extension, distant metastases", 1),
            ("BRAF V600E + TERT promoter co-mutation: significantly worse prognosis in PTC", 1),
            ("Tall-cell / poorly differentiated variant", 1),
            ("Positive margins, vascular invasion, RAI-refractory disease", 1),
        ],
        num=27,
        subtitle="Schwartz's 11th Ed., Ch. 38 | Sabiston 21st Ed., Ch. 36 | AJCC 8th Ed."
    )

    # ── Slide 27: Summary ─────────────────────────────────────────────────
    content_slide(
        "Summary & Key Points for Surgical Residents",
        [
            ("Know the RLN course intimately — the #1 preventable complication in thyroid surgery", 0),
            ("Berry's ligament and Zuckerkandl's tubercle are the key RLN landmarks", 0),
            ("Always identify all 4 parathyroid glands; autotransplant any devascularised gland", 0),
            ("FNAC cannot distinguish follicular carcinoma from adenoma — histology is mandatory", 0),
            ("PTC: excellent prognosis; Orphan Annie nuclei + psammoma bodies on histology", 0),
            ("MTC: ALL patients need germline RET testing; exclude phaeochromocytoma first!", 0),
            ("ATC: median survival 3–6 months; BRAF+ → dabrafenib + trametinib", 0),
            ("Central neck dissection for cN1a; therapeutic lateral for biopsy-proven cN1b", 0),
            ("RAI: effective for PTC/FTC; not useful for MTC/ATC", 0),
            ("TSH suppression therapy reduces recurrence in intermediate/high-risk DTC", 0),
            ("Dynamic risk stratification (ATA 2015) — better than static TNM for follow-up", 0),
            ("Thyroglobulin is the tumour marker for differentiated thyroid cancer post-thyroidectomy", 0),
            ("MACIS/AGES/AMES scores — use for prognostication in PTC", 0),
            ("Thyroid storm: life-threatening — pre-operative euthyroid state is non-negotiable", 0),
            ("Post-op neck haematoma → open wound immediately → emergency return to theatre", 0),
        ],
        num=28,
        subtitle="Board-relevant key points | Study Bailey & Love Ch. 54–55 thoroughly"
    )

    # ── Slide 28: References ──────────────────────────────────────────────
    slide = prs.slides.add_slide(BLANK)
    bg(slide, NAVY)
    title_bar(slide, "References", "Authenticated Surgical Textbooks & Guidelines")

    refs = [
        ("1.", "Williams NS, O'Connell PR, McCaskie AW. Bailey & Love's Short Practice of Surgery, 27th Edition. CRC Press/Taylor & Francis, 2018. Chapters 54–55."),
        ("2.", "Brunicardi FC, Andersen DK, Billiar TR et al. Schwartz's Principles of Surgery, 11th Edition. McGraw-Hill Education, 2019. Chapter 38: Thyroid, Parathyroid & Adrenal."),
        ("3.", "Townsend CM, Beauchamp RD, Evers BM, Mattox KL. Sabiston Textbook of Surgery: The Biological Basis of Modern Surgical Practice, 21st Edition. Elsevier, 2022. Chapter 36."),
        ("4.", "Amin MB et al. (Eds). AJCC Cancer Staging Manual, 8th Edition. Springer, 2017. Thyroid — Differentiated, Medullary & Anaplastic Carcinoma."),
        ("5.", "Perros P et al. Guidelines for the Management of Thyroid Cancer. British Thyroid Association. Clinical Endocrinology 2014; 81 (Suppl 1): 1–122. Updated 2016."),
        ("6.", "Haugen BR et al. 2015 American Thyroid Association Management Guidelines for Adult Patients with Thyroid Nodules and Differentiated Thyroid Cancer. Thyroid 2016; 26(1): 1–133."),
        ("7.", "Cibas ES, Ali SZ. The 2017 Bethesda System for Reporting Thyroid Cytopathology. Thyroid 2017; 27(11): 1341–1346."),
        ("8.", "WHO Classification of Tumours Editorial Board. Endocrine and Neuroendocrine Tumours, 5th Edition. IARC Press, 2022."),
    ]

    txBox = slide.shapes.add_textbox(Inches(0.4), Inches(1.5),
                                     SLIDE_W - Inches(0.8), SLIDE_H - Inches(2.0))
    tf = txBox.text_frame
    tf.word_wrap = True

    first = True
    for num_str, ref_text in refs:
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
            p.space_before = Pt(5)

        r1 = p.add_run()
        r1.text = num_str + " "
        r1.font.size  = Pt(13)
        r1.font.bold  = True
        r1.font.color.rgb = GOLD

        r2 = p.add_run()
        r2.text = ref_text
        r2.font.size  = Pt(13)
        r2.font.color.rgb = WHITE

    slide_number(slide, 29)   # references = slide 29 of 30

    # ── Scan image slide (bonus visual) ──────────────────────────────────
    slide_scan = prs.slides.add_slide(BLANK)
    bg(slide_scan, LIGHT_GREY)
    title_bar(slide_scan, "Nuclear Medicine — Thyroid Scintigraphy",
              "Tc-99m or I-123 scan | Cold nodule ≠ malignant; Hot nodule = almost always benign")

    insert_image(slide_scan, SCAN_IMG,
                 Inches(2.5), Inches(1.6),
                 Inches(8.3), Inches(4.8),
                 caption="Thyroid scan — Open access image (Wikimedia Commons)")

    add_box(slide_scan, Inches(0.4), Inches(6.6), SLIDE_W - Inches(0.8), Inches(0.5),
            "Cold nodule: ↓ uptake — 5–15% malignancy risk → USS + FNAC required. "
            "Hot nodule: ↑ uptake — autonomous; almost always benign. "
            "Used in toxic goitre workup & post-thyroidectomy remnant ablation assessment.",
            size=12, colour=DARK_GREY)
    slide_number(slide_scan, 30)


# ─────────────────────────────────────────────────────────────────────────────
# BUILD PRESENTATION
# ─────────────────────────────────────────────────────────────────────────────
print("Building slides...")
slide_01_title()
slide_02_outline()
build_slides()

OUTPUT = "Thyroid_Carcinoma_Presentation.pptx"
prs.save(OUTPUT)
print(f"\n✅  Saved: {OUTPUT}  ({os.path.getsize(OUTPUT):,} bytes, {len(prs.slides)} slides)")
