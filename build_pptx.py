#!/usr/bin/env python3
"""Build the Healthcare Brochure as a .pptx file (8 slides = 8 pages)."""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
import copy

# --- Constants ---
SLIDE_W = Inches(8.5)
SLIDE_H = Inches(11)

# Colors
BLUE_DARK = RGBColor(0x1A, 0x36, 0x5D)
BLUE_MID = RGBColor(0x2B, 0x6C, 0xB0)
TEAL = RGBColor(0x31, 0x97, 0x95)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GRAY_50 = RGBColor(0xF7, 0xFA, 0xFC)
GRAY_100 = RGBColor(0xED, 0xF2, 0xF7)
GRAY_200 = RGBColor(0xE2, 0xE8, 0xF0)
GRAY_600 = RGBColor(0x71, 0x80, 0x96)
GRAY_700 = RGBColor(0x4A, 0x55, 0x68)
GRAY_800 = RGBColor(0x2D, 0x37, 0x48)
ORANGE = RGBColor(0xDD, 0x6B, 0x20)
GREEN = RGBColor(0x38, 0xA1, 0x69)
RED = RGBColor(0xE5, 0x3E, 0x3E)
PURPLE = RGBColor(0x80, 0x5A, 0xD5)

BLUE_LIGHT_BG = RGBColor(0xEB, 0xF8, 0xFF)
GREEN_LIGHT_BG = RGBColor(0xF0, 0xFF, 0xF4)
RED_LIGHT_BG = RGBColor(0xFF, 0xF5, 0xF5)
PURPLE_LIGHT_BG = RGBColor(0xFA, 0xF5, 0xFF)
ORANGE_LIGHT_BG = RGBColor(0xFF, 0xFE, 0xF0)
TEAL_LIGHT_BG = RGBColor(0xE6, 0xFF, 0xFA)

prs = Presentation()
prs.slide_width = SLIDE_W
prs.slide_height = SLIDE_H

# Use blank layout
blank_layout = prs.slide_layouts[6]


def add_shape(slide, left, top, width, height, fill_color=None, border_color=None, border_width=Pt(0)):
    """Add a rectangle shape."""
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.line.fill.background()
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if border_color:
        shape.line.fill.solid()
        shape.line.color.rgb = border_color
        shape.line.width = border_width
    else:
        shape.line.fill.background()
    return shape


def add_rounded_shape(slide, left, top, width, height, fill_color=None, border_color=None):
    """Add a rounded rectangle."""
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.line.fill.background()
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if border_color:
        shape.line.fill.solid()
        shape.line.color.rgb = border_color
        shape.line.width = Pt(1)
    else:
        shape.line.fill.background()
    return shape


def add_textbox(slide, left, top, width, height, text="", font_size=10, bold=False,
                color=GRAY_800, alignment=PP_ALIGN.LEFT, font_name="Calibri",
                word_wrap=True, vertical=MSO_ANCHOR.TOP):
    """Add a text box with a single run."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = word_wrap
    tf.auto_size = None
    p = tf.paragraphs[0]
    p.alignment = alignment
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font_name
    return txBox


def add_rich_textbox(slide, left, top, width, height, segments, font_size=10,
                     color=GRAY_700, alignment=PP_ALIGN.LEFT, font_name="Calibri",
                     line_spacing=1.15):
    """Add a text box with multiple styled segments.
    segments = [(text, bold, color_override), ...]
    """
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    p = tf.paragraphs[0]
    p.alignment = alignment
    p.space_after = Pt(2)
    for text, bold, clr in segments:
        run = p.add_run()
        run.text = text
        run.font.size = Pt(font_size)
        run.font.bold = bold
        run.font.color.rgb = clr if clr else color
        run.font.name = font_name
    return txBox


def add_multiline_textbox(slide, left, top, width, height, lines, font_size=10,
                          color=GRAY_700, font_name="Calibri", line_spacing=Pt(14),
                          bullet=False):
    """Add text box with multiple paragraphs (lines).
    lines = list of [(text, bold, color), ...] per paragraph
    """
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    tf.auto_size = None

    for i, segments in enumerate(lines):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.space_after = Pt(3)
        p.space_before = Pt(1)
        if bullet:
            p.level = 0
        for text, bold, clr in segments:
            run = p.add_run()
            run.text = text
            run.font.size = Pt(font_size)
            run.font.bold = bold
            run.font.color.rgb = clr if clr else color
            run.font.name = font_name
    return txBox


def add_footer(slide, page_num, y_pos=Inches(10.55)):
    """Add footer row."""
    # Line
    add_shape(slide, Inches(0.5), y_pos, Inches(7.5), Pt(1), fill_color=GRAY_200)
    # Footer text
    add_textbox(slide, Inches(0.5), y_pos + Pt(4), Inches(5), Inches(0.2),
                "Navigating the U.S. Healthcare System for Immigrants",
                font_size=7, color=GRAY_600)
    # Page number
    add_textbox(slide, Inches(7.0), y_pos + Pt(4), Inches(1), Inches(0.2),
                str(page_num), font_size=7, color=GRAY_600,
                alignment=PP_ALIGN.RIGHT)


def add_page_header(slide, icon, title, y=Inches(0.4)):
    """Add the section header with icon and title."""
    add_textbox(slide, Inches(0.5), y, Inches(0.4), Inches(0.35),
                icon, font_size=18, color=BLUE_MID)
    add_textbox(slide, Inches(0.95), y, Inches(6.5), Inches(0.35),
                title, font_size=18, bold=True, color=BLUE_DARK,
                font_name="Georgia")
    # Underline
    add_shape(slide, Inches(0.5), y + Inches(0.4), Inches(7.5), Pt(2.5),
              fill_color=BLUE_MID)
    return y + Inches(0.52)


def add_intro_box(slide, text, y, width=Inches(7.5)):
    """Add the blue intro box."""
    # Background
    add_rounded_shape(slide, Inches(0.5), y, width, Inches(0.5),
                      fill_color=BLUE_LIGHT_BG, border_color=BLUE_MID)
    # Left accent bar
    add_shape(slide, Inches(0.5), y + Inches(0.03), Pt(3), Inches(0.44),
              fill_color=BLUE_MID)
    # Text
    add_textbox(slide, Inches(0.7), y + Inches(0.06), width - Inches(0.3), Inches(0.4),
                text, font_size=9, color=BLUE_DARK)
    return y + Inches(0.56)


def add_card(slide, left, top, width, height, title_icon, title_text, body_text,
             bg_color=GRAY_50, border_color=GRAY_200):
    """Add a content card."""
    add_rounded_shape(slide, left, top, width, height,
                      fill_color=bg_color, border_color=border_color)
    add_rich_textbox(slide, left + Inches(0.08), top + Inches(0.05),
                     width - Inches(0.16), Inches(0.18),
                     [(f"{title_icon} {title_text}", True, BLUE_DARK)],
                     font_size=9, color=BLUE_DARK)
    add_textbox(slide, left + Inches(0.08), top + Inches(0.22),
                width - Inches(0.16), height - Inches(0.28),
                body_text, font_size=8, color=GRAY_700)


def add_tip_box(slide, text_segments, y, accent_color=ORANGE,
                bg_color=ORANGE_LIGHT_BG, width=Inches(7.5)):
    """Add a tip/callout box."""
    h = Inches(0.55)
    add_rounded_shape(slide, Inches(0.5), y, width, h,
                      fill_color=bg_color)
    add_shape(slide, Inches(0.5), y + Inches(0.03), Pt(3), h - Inches(0.06),
              fill_color=accent_color)
    add_rich_textbox(slide, Inches(0.7), y + Inches(0.05),
                     width - Inches(0.3), h - Inches(0.1),
                     text_segments, font_size=8, color=GRAY_700)
    return y + h + Inches(0.08)


# ============================================================
# SLIDE 1: COVER
# ============================================================
slide = prs.slides.add_slide(blank_layout)

# Full-page gradient background (solid approximation)
add_shape(slide, 0, 0, SLIDE_W, SLIDE_H, fill_color=BLUE_DARK)
# Lighter overlay in center
add_shape(slide, Inches(1), Inches(2), Inches(6.5), Inches(5),
          fill_color=BLUE_MID)
# Make it look like gradient with overlapping shapes
add_shape(slide, Inches(0), Inches(0), SLIDE_W, Inches(3),
          fill_color=BLUE_DARK)
add_shape(slide, Inches(0), Inches(8), SLIDE_W, Inches(3),
          fill_color=BLUE_DARK)

# Hospital icon
add_textbox(slide, Inches(0), Inches(3.0), SLIDE_W, Inches(1),
            "🏥", font_size=60, color=WHITE,
            alignment=PP_ALIGN.CENTER)

# Title
add_textbox(slide, Inches(1), Inches(4.0), Inches(6.5), Inches(1.2),
            "Navigating the U.S.\nHealthcare System",
            font_size=32, bold=True, color=WHITE,
            alignment=PP_ALIGN.CENTER, font_name="Georgia")

# Subtitle
add_textbox(slide, Inches(1.5), Inches(5.3), Inches(5.5), Inches(0.6),
            "A Simple Guide for Immigrants & Newcomers\nto the United States",
            font_size=14, color=WHITE,
            alignment=PP_ALIGN.CENTER)

# Tagline line
add_shape(slide, Inches(2.5), Inches(6.3), Inches(3.5), Pt(0.75),
          fill_color=RGBColor(0x6B, 0x9C, 0xD0))
add_textbox(slide, Inches(1), Inches(6.45), Inches(6.5), Inches(0.3),
            "UNDERSTANDING INSURANCE  ·  FINDING CARE  ·  KNOWING YOUR RIGHTS",
            font_size=8, color=RGBColor(0xA0, 0xC4, 0xE8),
            alignment=PP_ALIGN.CENTER)


# ============================================================
# SLIDE 2: TYPES OF CARE
# ============================================================
slide = prs.slides.add_slide(blank_layout)
y = add_page_header(slide, "🩺", "Types of Care — Where Do I Go?")
y = add_intro_box(slide, "The U.S. healthcare system may work differently from what you're used to back home. In many countries, you can walk into any hospital or see a specialist directly. In the U.S., care is organized into levels — and knowing where to go can save you time, money, and stress.", y)

# Care cards - 2x2 grid + 1 full width
card_w = Inches(3.65)
card_h = Inches(0.72)
cards = [
    ("👨‍⚕️", "Primary Care", "Your first stop for most health issues. Visit a family doctor (PCP) for checkups, minor illness, prescriptions, and referrals to specialists."),
    ("⚡", "Urgent Care", "For issues that need same-day attention but aren't emergencies — fever, sprains, minor cuts. Walk-in, no appointment needed."),
    ("🚑", "Emergency Care (ER)", "Life-threatening situations only — chest pain, severe bleeding, difficulty breathing, stroke symptoms. Call 911 or go to the nearest ER."),
    ("🔬", "Specialist Care", "Doctors focused on specific areas (heart, skin, bones, etc.). Your PCP usually refers you to a specialist when needed."),
]

for i, (icon, title, body) in enumerate(cards):
    col = i % 2
    row = i // 2
    x = Inches(0.5) + col * (card_w + Inches(0.2))
    cy = y + row * (card_h + Inches(0.1))
    add_card(slide, x, cy, card_w, card_h, icon, title, body)

y = y + 2 * (card_h + Inches(0.1))

# Full width card
add_card(slide, Inches(0.5), y, Inches(7.5), Inches(0.52),
         "🏠", "Home & Community Care",
         "Nursing homes, home health aides, rehab centers, and community health centers — for ongoing or long-term care needs.")
y += Inches(0.6)

# Tip box
y = add_tip_box(slide, [
    ("💡 Key Difference: ", True, ORANGE),
    ("In many countries, you go directly to a specialist. In the U.S., your Primary Care Physician (PCP) is your \"gateway.\" They examine you first and refer you to a specialist if needed. Some insurance plans require this referral, or they won't cover the visit.", False, GRAY_700)
], y)

# Divider
add_shape(slide, Inches(0.5), y, Inches(7.5), Pt(0.75), fill_color=GRAY_200)
y += Inches(0.12)

# Inpatient vs Outpatient
add_textbox(slide, Inches(0.5), y, Inches(5), Inches(0.22),
            "Inpatient vs. Outpatient", font_size=11, bold=True, color=BLUE_DARK)
y += Inches(0.22)
add_textbox(slide, Inches(0.5), y, Inches(7.5), Inches(0.18),
            "You'll see these terms a lot. Here's the simple difference:",
            font_size=8.5, color=GRAY_700)
y += Inches(0.2)

# IO cards side by side
io_w = Inches(3.65)
io_h = Inches(0.7)
# Inpatient
add_rounded_shape(slide, Inches(0.5), y, io_w, io_h,
                  fill_color=RED_LIGHT_BG, border_color=RGBColor(0xFE, 0xD7, 0xD7))
add_textbox(slide, Inches(0.65), y + Inches(0.05), io_w - Inches(0.3), Inches(0.2),
            "🛏️ Inpatient", font_size=10, bold=True, color=GRAY_800,
            alignment=PP_ALIGN.CENTER)
add_textbox(slide, Inches(0.65), y + Inches(0.25), io_w - Inches(0.3), Inches(0.4),
            "You are admitted to the hospital and stay overnight or longer. (Surgeries, serious illness, extended treatment.)",
            font_size=8, color=GRAY_700, alignment=PP_ALIGN.CENTER)

# Outpatient
add_rounded_shape(slide, Inches(4.35), y, io_w, io_h,
                  fill_color=GREEN_LIGHT_BG, border_color=RGBColor(0xC6, 0xF6, 0xD5))
add_textbox(slide, Inches(4.5), y + Inches(0.05), io_w - Inches(0.3), Inches(0.2),
            "🚶 Outpatient", font_size=10, bold=True, color=GRAY_800,
            alignment=PP_ALIGN.CENTER)
add_textbox(slide, Inches(4.5), y + Inches(0.25), io_w - Inches(0.3), Inches(0.4),
            "You visit, get treated, and go home the same day. (Doctor visits, lab tests, minor procedures.)",
            font_size=8, color=GRAY_700, alignment=PP_ALIGN.CENTER)

add_footer(slide, 2)


# ============================================================
# SLIDE 3: HEALTH INSURANCE
# ============================================================
slide = prs.slides.add_slide(blank_layout)
y = add_page_header(slide, "💳", "Health Insurance — How Does It Work?")
y = add_intro_box(slide, "In the U.S., healthcare is not free. Most people use health insurance to help pay for medical services. Without insurance, even a simple doctor visit can cost hundreds of dollars.", y)

# How Do You Get Insurance?
add_textbox(slide, Inches(0.5), y, Inches(5), Inches(0.22),
            "How Do You Get Insurance?", font_size=11, bold=True, color=BLUE_DARK)
y += Inches(0.25)

ins_cards = [
    ("🏢", "Through Your Employer", "Most common way. Your company buys a group plan and deducts your share (the premium) from your paycheck each month."),
    ("🛒", "On Your Own", "Buy a plan directly from an insurance company or through the Healthcare Marketplace at healthcare.gov."),
    ("🏛️", "Government Programs", "Medicare (65+), Medicaid (low income), and CHIP (children). Eligibility depends on your status."),
    ("💵", "Self-Pay", "If you have no insurance, you pay the full bill yourself. Many clinics offer sliding-scale fees based on income."),
]
for i, (icon, title, body) in enumerate(ins_cards):
    col = i % 2
    row = i // 2
    x = Inches(0.5) + col * (card_w + Inches(0.2))
    cy = y + row * (card_h + Inches(0.1))
    add_card(slide, x, cy, card_w, Inches(0.65), icon, title, body)
y += 2 * (Inches(0.65) + Inches(0.1))

# Key Players
add_textbox(slide, Inches(0.5), y, Inches(5), Inches(0.22),
            "Key Players in the System", font_size=11, bold=True, color=BLUE_DARK)
y += Inches(0.26)

players = [
    ("🧑", "You (the Member / Patient)", "You buy or receive an insurance plan. If you hold the policy, you're the subscriber. Your spouse and children covered under your plan are dependents."),
    ("🏥", "Providers (Doctors, Hospitals, Clinics)", "Anyone licensed to give you medical care. They treat you and then send the bill (claim) to your insurance company."),
    ("🏦", "Payers (Insurance Companies)", "Companies like Aetna, United Healthcare, Blue Cross Blue Shield. They review claims and pay providers based on your plan's benefits."),
]
for icon, name, desc in players:
    add_textbox(slide, Inches(0.5), y, Inches(0.35), Inches(0.25),
                icon, font_size=13, alignment=PP_ALIGN.CENTER)
    add_rich_textbox(slide, Inches(0.9), y, Inches(7.1), Inches(0.35),
                     [(name, True, BLUE_DARK), (" — " + desc, False, GRAY_700)],
                     font_size=8)
    y += Inches(0.38)

# Types of Insurance Plans
add_textbox(slide, Inches(0.5), y, Inches(5), Inches(0.22),
            "Types of Insurance Plans", font_size=11, bold=True, color=BLUE_DARK)
y += Inches(0.25)

plan_cards = [
    ("", "HMO Plan", "Must choose doctors within the network. Need a referral from your PCP to see specialists. Lower cost."),
    ("", "PPO Plan", "Can see doctors in or out of network (out-of-network costs more). No referral needed. Higher premiums."),
]
for i, (icon, title, body) in enumerate(plan_cards):
    x = Inches(0.5) + i * (card_w + Inches(0.2))
    add_card(slide, x, y, card_w, Inches(0.55), "", title, body)
y += Inches(0.62)

# Network tip
y = add_tip_box(slide, [
    ("💡 Network matters! ", True, GREEN),
    ("Insurance companies contract with specific doctors and hospitals (the \"network\"). Staying in-network is almost always cheaper. Before booking an appointment, check if the provider is in your plan's network.", False, GRAY_700)
], y, accent_color=GREEN, bg_color=GREEN_LIGHT_BG)

add_footer(slide, 3)


# ============================================================
# SLIDE 4: KEY TERMS
# ============================================================
slide = prs.slides.add_slide(blank_layout)
y = add_page_header(slide, "💰", "Key Terms You Need to Know")
y = add_intro_box(slide, "Understanding these terms will help you avoid surprise bills and make smarter healthcare decisions. These are the costs you share with your insurance company.", y)

terms = [
    ("📅", "Premium", "The monthly payment to keep your insurance active — like a subscription fee. You pay this whether or not you visit a doctor."),
    ("🏷️", "Copay (Co-payment)", "A fixed dollar amount you pay at each visit. Example: $25 every time you see your PCP, $50 for a specialist."),
    ("📊", "Deductible", "The amount you pay first before insurance starts covering costs. Example: With a $1,000 deductible, you pay the first $1,000 of medical bills each year."),
    ("📐", "Coinsurance", "After you meet your deductible, you pay a percentage of costs (e.g., 20%), and insurance pays the rest (80%)."),
    ("📋", "Claim", "The bill your doctor sends to the insurance company after your visit. You don't usually handle this — it's sent electronically."),
    ("📄", "EOB (Explanation of Benefits)", "A statement from your insurance showing what was billed, what they paid, and what you owe. This is NOT a bill — it's a summary."),
    ("🚫", "Benefit Limits", "Your plan may limit the number of visits or dollar amount covered for certain services per year."),
]

for icon, name, desc in terms:
    add_textbox(slide, Inches(0.5), y, Inches(0.35), Inches(0.2),
                icon, font_size=12, alignment=PP_ALIGN.CENTER)
    add_rich_textbox(slide, Inches(0.9), y, Inches(7.1), Inches(0.35),
                     [(name, True, BLUE_DARK), (" — " + desc, False, GRAY_700)],
                     font_size=8)
    # Separator line
    add_shape(slide, Inches(0.9), y + Inches(0.33), Inches(7.1), Pt(0.5),
              fill_color=GRAY_100)
    y += Inches(0.37)

y += Inches(0.05)

# Real-World Example box
ex_h = Inches(1.8)
add_rounded_shape(slide, Inches(0.5), y, Inches(7.5), ex_h,
                  fill_color=TEAL_LIGHT_BG, border_color=RGBColor(0xB2, 0xDF, 0xDB))
add_textbox(slide, Inches(0.7), y + Inches(0.08), Inches(7), Inches(0.2),
            "📖 Real-World Example", font_size=10, bold=True, color=TEAL)

add_textbox(slide, Inches(0.7), y + Inches(0.3), Inches(7), Inches(0.15),
            "John visits an urgent care center for chest pain. His plan has a $1,000 deductible and 10% coinsurance.",
            font_size=8.5, color=GRAY_700)

# Math box (white inner box)
math_y = y + Inches(0.55)
add_rounded_shape(slide, Inches(0.7), math_y, Inches(7.1), Inches(1.1),
                  fill_color=WHITE)
math_lines = [
    "Deductible (John pays first): $1,000",
    "Remaining bill: $5,000 − $1,000 = $4,000",
    "Coinsurance (10% of $4,000): $400",
    "",
    "✅ John pays: $1,400  |  Insurance pays: $3,600"
]
math_text = "\n".join(math_lines)
add_textbox(slide, Inches(0.85), math_y + Inches(0.08), Inches(6.8), Inches(0.95),
            math_text, font_size=9, color=GRAY_800, font_name="Consolas")

add_footer(slide, 4)


# ============================================================
# SLIDE 5: WHAT HAPPENS AT A VISIT
# ============================================================
slide = prs.slides.add_slide(blank_layout)
y = add_page_header(slide, "📋", "What Happens When You Visit a Doctor?")
y = add_intro_box(slide, "Knowing what to expect at a doctor's visit can reduce anxiety. Here's the typical process step by step.", y)

steps = [
    ("1", "Schedule an Appointment", "Call the doctor's office or use their online portal to book. For urgent care, you can walk in."),
    ("2", "Check In at the Front Desk", "Bring your insurance card and photo ID. Staff will verify your insurance coverage and eligibility."),
    ("3", "Pay Your Copay", "If your plan has a copay, you'll pay it at check-in (e.g., $25). This is your fixed cost per visit."),
    ("4", "See the Doctor", "The doctor examines you, makes a diagnosis, and records everything in your Electronic Medical Record (EMR)."),
    ("5", "Tests & Prescriptions (if needed)", "The doctor may order lab tests, radiology (X-ray, ultrasound), or send a prescription to your pharmacy."),
    ("6", "After Your Visit — Behind the Scenes", "The provider's billing system compiles all charges and sends a claim to your insurance company."),
    ("7", "Insurance Reviews the Claim", "Your insurance checks: Is the member active? Is the provider in-network? Are the services covered?"),
    ("8", "Payment & EOB", "Insurance pays the provider. You receive an EOB showing what was covered. If you owe more, you get a separate bill."),
]

for num, title, desc in steps:
    # Circle with number
    circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.5), y + Inches(0.02),
                                     Inches(0.28), Inches(0.28))
    circle.fill.solid()
    circle.fill.fore_color.rgb = BLUE_MID
    circle.line.fill.background()
    tf = circle.text_frame
    tf.word_wrap = False
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = num
    run.font.size = Pt(9)
    run.font.bold = True
    run.font.color.rgb = WHITE
    run.font.name = "Calibri"

    add_rich_textbox(slide, Inches(0.88), y, Inches(7.1), Inches(0.35),
                     [(title, True, BLUE_DARK), (" — " + desc, False, GRAY_700)],
                     font_size=8.5)
    y += Inches(0.4)

y += Inches(0.08)

# Tip box
y = add_tip_box(slide, [
    ("💡 Always bring: ", True, ORANGE),
    ("Your insurance card, a photo ID, a list of current medications, and any medical records from your home country. If English isn't your first language, you have the right to request an interpreter — most hospitals provide this service for free.", False, GRAY_700)
], y)

add_footer(slide, 5)


# ============================================================
# SLIDE 6: GOVERNMENT PROGRAMS
# ============================================================
slide = prs.slides.add_slide(blank_layout)
y = add_page_header(slide, "🏛️", "Government Healthcare Programs")
y = add_intro_box(slide, "The U.S. government offers healthcare programs for specific groups. Eligibility depends on age, income, disability status, and immigration status.", y)

# Medicare card
med_h = Inches(1.55)
add_rounded_shape(slide, Inches(0.5), y, Inches(7.5), med_h,
                  fill_color=BLUE_LIGHT_BG, border_color=RGBColor(0xBE, 0xE3, 0xF8))
add_textbox(slide, Inches(0.7), y + Inches(0.06), Inches(6.5), Inches(0.2),
            "🔵 Medicare — For Seniors & Disabled", font_size=10, bold=True, color=GRAY_800)
add_textbox(slide, Inches(0.7), y + Inches(0.28), Inches(7), Inches(0.18),
            "A federal program for people 65 years or older, or under 65 with long-term disabilities.",
            font_size=8, color=GRAY_700)

# Parts grid 2x2
parts = [
    ("Part A — Hospital", "Covers hospital stays, skilled nursing, home health, hospice care."),
    ("Part B — Medical", "Covers doctor visits, outpatient care, preventive services."),
    ("Part C — Advantage", "Private plans offering Part A + B benefits, often with extras."),
    ("Part D — Prescriptions", "Covers prescription drug costs. Optional, separate enrollment."),
]
part_w = Inches(3.45)
part_h = Inches(0.42)
py = y + Inches(0.5)
for i, (label, desc) in enumerate(parts):
    col = i % 2
    row = i // 2
    px = Inches(0.7) + col * (part_w + Inches(0.15))
    ppy = py + row * (part_h + Inches(0.06))
    add_rounded_shape(slide, px, ppy, part_w, part_h,
                      fill_color=WHITE, border_color=RGBColor(0xBE, 0xE3, 0xF8))
    add_rich_textbox(slide, px + Inches(0.06), ppy + Inches(0.03),
                     part_w - Inches(0.12), Inches(0.15),
                     [(label, True, BLUE_MID)], font_size=8)
    add_textbox(slide, px + Inches(0.06), ppy + Inches(0.2),
                part_w - Inches(0.12), Inches(0.18),
                desc, font_size=7.5, color=GRAY_700)
y += med_h + Inches(0.1)

# Medicaid card
mcaid_h = Inches(1.1)
add_rounded_shape(slide, Inches(0.5), y, Inches(7.5), mcaid_h,
                  fill_color=GREEN_LIGHT_BG, border_color=RGBColor(0xC6, 0xF6, 0xD5))
add_textbox(slide, Inches(0.7), y + Inches(0.06), Inches(6.5), Inches(0.2),
            "🟢 Medicaid — For Low-Income Individuals & Families",
            font_size=10, bold=True, color=GRAY_800)
add_textbox(slide, Inches(0.7), y + Inches(0.28), Inches(7), Inches(0.15),
            "A federal + state program for people with low income. Also covers pregnant women, children, elderly, and people with disabilities.",
            font_size=8, color=GRAY_700)
bullets = "• Each state runs its own program — rules and benefits vary by state\n• States determine eligibility, covered services, and reimbursement rates\n• Dual Eligible: Some people qualify for both Medicare and Medicaid"
add_textbox(slide, Inches(0.9), y + Inches(0.48), Inches(6.8), Inches(0.55),
            bullets, font_size=7.5, color=GRAY_700)
y += mcaid_h + Inches(0.08)

# CHIP card
chip_h = Inches(0.55)
add_rounded_shape(slide, Inches(0.5), y, Inches(7.5), chip_h,
                  fill_color=PURPLE_LIGHT_BG, border_color=RGBColor(0xE9, 0xD8, 0xFD))
add_textbox(slide, Inches(0.7), y + Inches(0.06), Inches(6.5), Inches(0.2),
            "🟣 CHIP — Children's Health Insurance",
            font_size=10, bold=True, color=GRAY_800)
add_textbox(slide, Inches(0.7), y + Inches(0.26), Inches(7), Inches(0.25),
            "For children in families that earn too much for Medicaid but can't afford private insurance. Covers doctor visits, prescriptions, dental, vision, and more.",
            font_size=8, color=GRAY_700)
y += chip_h + Inches(0.1)

# Immigration warning
y = add_tip_box(slide, [
    ("⚠️ Immigration Status & Eligibility: ", True, RED),
    ("Lawful permanent residents, refugees, and asylees may qualify. Undocumented immigrants generally cannot enroll in Medicaid or Marketplace plans, but Emergency Medicaid covers emergency services regardless of status.", False, GRAY_700)
], y, accent_color=RED, bg_color=RED_LIGHT_BG)

# ACA section
add_textbox(slide, Inches(0.5), y, Inches(6), Inches(0.22),
            "Affordable Care Act (ACA / \"Obamacare\")", font_size=11, bold=True, color=BLUE_DARK)
y += Inches(0.22)
add_textbox(slide, Inches(0.5), y, Inches(7.5), Inches(0.15),
            "This law created the Healthcare Marketplace where individuals and families can shop for and buy insurance plans online. Key protections:",
            font_size=8, color=GRAY_700)
y += Inches(0.18)
aca_bullets = "• Insurance companies cannot deny coverage for pre-existing conditions\n• All plans must include essential health benefits (hospitalization, prescriptions, maternity, mental health)\n• Financial assistance (subsidies) available based on income"
add_textbox(slide, Inches(0.7), y, Inches(7.1), Inches(0.5),
            aca_bullets, font_size=7.5, color=GRAY_700)

add_footer(slide, 6)


# ============================================================
# SLIDE 7: YOUR RIGHTS & PRIVACY
# ============================================================
slide = prs.slides.add_slide(blank_layout)
y = add_page_header(slide, "🔒", "Your Rights & Privacy")
y = add_intro_box(slide, "Even as a newcomer, you have important healthcare rights in the United States. Understanding these protections helps you advocate for yourself and your family.", y)

rights = [
    ("🛡️", "HIPAA — Your Health Information Is Private",
     "The Health Insurance Portability and Accountability Act (HIPAA) protects your medical information. Doctors, hospitals, and insurance companies cannot share your health data without your permission. You also have the right to access your own medical records."),
    ("🌐", "Right to an Interpreter",
     "If English isn't your primary language, hospitals and clinics that receive federal funding are required to provide language assistance services at no cost to you. Always ask for an interpreter."),
    ("🚨", "Emergency Care for Everyone",
     "Under the EMTALA law, hospital emergency rooms must treat anyone with an emergency condition regardless of insurance status, ability to pay, or immigration status."),
    ("✅", "No Discrimination",
     "Healthcare providers cannot discriminate based on race, color, national origin, sex, age, or disability. You can file a complaint with the Office for Civil Rights (OCR)."),
]

for icon, title, desc in rights:
    add_textbox(slide, Inches(0.5), y, Inches(0.4), Inches(0.25),
                icon, font_size=15)
    add_rich_textbox(slide, Inches(0.95), y, Inches(7.05), Inches(0.2),
                     [(title, True, BLUE_DARK)], font_size=9.5)
    add_textbox(slide, Inches(0.95), y + Inches(0.22), Inches(7.05), Inches(0.45),
                desc, font_size=8, color=GRAY_700)
    y += Inches(0.7)

# Divider
add_shape(slide, Inches(0.5), y, Inches(7.5), Pt(0.75), fill_color=GRAY_200)
y += Inches(0.15)

# Comparing Healthcare Systems
add_textbox(slide, Inches(0.5), y, Inches(5), Inches(0.22),
            "Comparing Healthcare Systems", font_size=11, bold=True, color=BLUE_DARK)
y += Inches(0.28)

# Two-column comparison
comp_w = Inches(3.65)
comp_h = Inches(1.3)

# Left: Other Countries
add_rounded_shape(slide, Inches(0.5), y, comp_w, comp_h,
                  fill_color=TEAL_LIGHT_BG)
add_textbox(slide, Inches(0.65), y + Inches(0.05), comp_w - Inches(0.3), Inches(0.2),
            "🌍 Many Other Countries", font_size=9.5, bold=True, color=GRAY_800)
other_items = "• Government-funded (universal) healthcare\n• Little or no out-of-pocket cost\n• Can see any doctor directly\n• Funded through taxes\n• One system for everyone"
add_textbox(slide, Inches(0.7), y + Inches(0.28), comp_w - Inches(0.35), comp_h - Inches(0.35),
            other_items, font_size=8, color=GRAY_700)

# Right: US
add_rounded_shape(slide, Inches(4.35), y, comp_w, comp_h,
                  fill_color=BLUE_LIGHT_BG)
add_textbox(slide, Inches(4.5), y + Inches(0.05), comp_w - Inches(0.3), Inches(0.2),
            "🇺🇸 United States", font_size=9.5, bold=True, color=GRAY_800)
us_items = "• Mostly private insurance-based\n• Premiums, copays, deductibles apply\n• Usually need PCP referral for specialists\n• Multiple insurance companies & plans\n• Government programs only for qualifying groups"
add_textbox(slide, Inches(4.55), y + Inches(0.28), comp_w - Inches(0.35), comp_h - Inches(0.35),
            us_items, font_size=8, color=GRAY_700)

y += comp_h + Inches(0.1)

# Key takeaway
y = add_tip_box(slide, [
    ("💡 Key takeaway: ", True, PURPLE),
    ("The biggest adjustment for most immigrants is that you must actively manage your insurance — know your plan, stay in-network, understand your costs, and keep your insurance card with you at all times.", False, GRAY_700)
], y, accent_color=PURPLE, bg_color=PURPLE_LIGHT_BG)

add_footer(slide, 7)


# ============================================================
# SLIDE 8: BACK COVER (Resources)
# ============================================================
slide = prs.slides.add_slide(blank_layout)

# Light gradient background (solid approximation)
add_shape(slide, 0, 0, SLIDE_W, SLIDE_H, fill_color=RGBColor(0xF7, 0xFA, 0xFF))

y = Inches(0.4)
add_textbox(slide, Inches(0), y, SLIDE_W, Inches(0.4),
            "📌 Quick Reference & Resources",
            font_size=18, bold=True, color=BLUE_DARK,
            alignment=PP_ALIGN.CENTER, font_name="Georgia")
y += Inches(0.55)

# Emergency banner
em_h = Inches(0.6)
add_rounded_shape(slide, Inches(0.5), y, Inches(7.5), em_h,
                  fill_color=RED)
add_textbox(slide, Inches(0.5), y + Inches(0.06), Inches(7.5), Inches(0.28),
            "🚨 IN AN EMERGENCY, CALL 911",
            font_size=14, bold=True, color=WHITE,
            alignment=PP_ALIGN.CENTER)
add_textbox(slide, Inches(0.5), y + Inches(0.35), Inches(7.5), Inches(0.2),
            "Emergency rooms must treat you regardless of insurance or immigration status.",
            font_size=8, color=WHITE, alignment=PP_ALIGN.CENTER)
y += em_h + Inches(0.2)

# Resource cards 2x2
resources = [
    ("🛒", "Healthcare Marketplace", "Shop for insurance plans", "healthcare.gov", "📞 1-800-318-2596"),
    ("🔵", "Medicare", "For seniors 65+ & disabled", "medicare.gov", "📞 1-800-633-4227"),
    ("🟢", "Medicaid / CHIP", "For low-income & children", "medicaid.gov", "Search \"[your state] Medicaid\""),
    ("🏥", "Community Health Centers", "Low-cost care near you", "findahealthcenter.hrsa.gov", "Sliding-scale fees available"),
]

rc_w = Inches(3.55)
rc_h = Inches(0.95)
for i, (icon, title, desc, url, extra) in enumerate(resources):
    col = i % 2
    row = i // 2
    rx = Inches(0.5) + col * (rc_w + Inches(0.4))
    ry = y + row * (rc_h + Inches(0.12))
    add_rounded_shape(slide, rx, ry, rc_w, rc_h,
                      fill_color=WHITE, border_color=GRAY_200)
    add_textbox(slide, rx, ry + Inches(0.05), rc_w, Inches(0.3),
                icon, font_size=22, alignment=PP_ALIGN.CENTER)
    add_textbox(slide, rx, ry + Inches(0.35), rc_w, Inches(0.15),
                title, font_size=9, bold=True, color=BLUE_DARK,
                alignment=PP_ALIGN.CENTER)
    add_textbox(slide, rx, ry + Inches(0.5), rc_w, Inches(0.13),
                desc, font_size=7.5, color=GRAY_600,
                alignment=PP_ALIGN.CENTER)
    add_textbox(slide, rx, ry + Inches(0.63), rc_w, Inches(0.13),
                url, font_size=8, bold=True, color=BLUE_MID,
                alignment=PP_ALIGN.CENTER)
    add_textbox(slide, rx, ry + Inches(0.76), rc_w, Inches(0.13),
                extra, font_size=7, color=GRAY_600,
                alignment=PP_ALIGN.CENTER)

y += 2 * (rc_h + Inches(0.12)) + Inches(0.15)

# Quick Glossary
gloss_h = Inches(1.7)
add_rounded_shape(slide, Inches(0.5), y, Inches(7.5), gloss_h,
                  fill_color=WHITE, border_color=GRAY_200)
add_textbox(slide, Inches(0.5), y + Inches(0.06), Inches(7.5), Inches(0.22),
            "📖 Quick Glossary", font_size=11, bold=True, color=BLUE_DARK,
            alignment=PP_ALIGN.CENTER)

glossary = [
    ("PCP", "Primary Care Physician (your main doctor)"),
    ("Premium", "Monthly insurance payment"),
    ("Copay", "Fixed fee you pay per visit"),
    ("Deductible", "Amount you pay before insurance kicks in"),
    ("Coinsurance", "Your % share after deductible"),
    ("Claim", "Bill sent from provider to insurance"),
    ("EOB", "Explanation of Benefits (summary, not a bill)"),
    ("Network", "Doctors/hospitals your plan covers"),
    ("HMO", "Plan requiring in-network care + referrals"),
    ("PPO", "Flexible plan, in or out of network"),
    ("HIPAA", "Law protecting your health data privacy"),
    ("EMR", "Your digital medical record"),
]

gy = y + Inches(0.32)
col_w = Inches(3.55)
for i, (term, defn) in enumerate(glossary):
    col = i % 2
    row = i // 2
    gx = Inches(0.7) + col * col_w
    gyy = gy + row * Inches(0.2)
    add_rich_textbox(slide, gx, gyy, col_w - Inches(0.2), Inches(0.18),
                     [(f"{term} — ", True, BLUE_DARK), (defn, False, GRAY_700)],
                     font_size=7.5)

y += gloss_h + Inches(0.15)

# Final message
final_h = Inches(0.55)
add_rounded_shape(slide, Inches(0.5), y, Inches(7.5), final_h,
                  fill_color=BLUE_LIGHT_BG, border_color=BLUE_MID)
add_shape(slide, Inches(0.5), y + Inches(0.03), Pt(3), final_h - Inches(0.06),
          fill_color=BLUE_MID)
add_rich_textbox(slide, Inches(0.7), y + Inches(0.08),
                 Inches(7.1), final_h - Inches(0.16),
                 [("You belong here. ", True, BLUE_DARK),
                  ("Don't be afraid to ask questions, request an interpreter, or seek help navigating the system. Community health centers and social workers can guide you through enrollment and finding affordable care.", False, GRAY_700)],
                 font_size=8.5, alignment=PP_ALIGN.CENTER)


# Save
output_path = "/home/john/.openclaw/workspace-guest/us-healthcare-brochure/healthcare-brochure.pptx"
prs.save(output_path)
print(f"Saved to {output_path}")
