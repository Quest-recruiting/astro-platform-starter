"""Build WeLaunch Investor Pitch Deck — 23 slides."""
import traceback
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
import os

LOGO_PATH = "/home/user/astro-platform-starter/welaunch_logo.png"
OUT_PATH = "/home/user/astro-platform-starter/WeLaunch_Investor_Deck_v2.pptx"

# ── Colours ──────────────────────────────────────────────────────────────────
C_PURPLE   = RGBColor(0x7B, 0x2F, 0xBE)
C_YELLOW   = RGBColor(0xF5, 0xC5, 0x18)
C_WHITE    = RGBColor(0xFF, 0xFF, 0xFF)
C_BLACK    = RGBColor(0x1A, 0x1A, 0x1A)
C_LAVEN    = RGBColor(0xED, 0xE7, 0xF6)
C_DPURPLE  = RGBColor(0x3D, 0x1A, 0x78)
C_GREEN    = RGBColor(0x2E, 0x7D, 0x32)
C_GREY     = RGBColor(0x88, 0x88, 0x88)
C_MID_GREY = RGBColor(0x55, 0x55, 0x55)
C_RED      = RGBColor(0xCC, 0x00, 0x00)

SW = Inches(13.33)
SH = Inches(7.5)

prs = Presentation()
prs.slide_width  = SW
prs.slide_height = SH

BLANK_LAYOUT = prs.slide_layouts[6]   # completely blank

# ── Helpers ──────────────────────────────────────────────────────────────────

def rgb(r, g, b):
    return RGBColor(r, g, b)

def add_rect(slide, l, t, w, h, fill_color=None, line_color=None, line_width=Pt(0)):
    from pptx.util import Pt
    shape = slide.shapes.add_shape(1, l, t, w, h)  # MSO_SHAPE_TYPE.RECTANGLE=1
    shape.line.width = line_width
    if fill_color:
        shape.fill.solid()
        shape.fill.fore_color.rgb = fill_color
    else:
        shape.fill.background()
    if line_color:
        shape.line.color.rgb = line_color
        if line_width == Pt(0):
            shape.line.width = Pt(1)
    else:
        shape.line.fill.background()
    return shape

def add_textbox(slide, l, t, w, h, text, size=Pt(12), bold=False, italic=False,
                color=C_BLACK, align=PP_ALIGN.LEFT, wrap=True, font_name="Calibri"):
    txb = slide.shapes.add_textbox(l, t, w, h)
    txb.word_wrap = wrap
    tf = txb.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = size
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txb

def add_para(tf, text, size=Pt(12), bold=False, italic=False,
             color=C_BLACK, align=PP_ALIGN.LEFT, font_name="Calibri", space_before=Pt(0)):
    p = tf.add_paragraph()
    p.alignment = align
    p.space_before = space_before
    run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = size
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return p

def set_first_para(tf, text, size=Pt(12), bold=False, italic=False,
                   color=C_BLACK, align=PP_ALIGN.LEFT, font_name="Calibri"):
    p = tf.paragraphs[0]
    p.alignment = align
    if p.runs:
        run = p.runs[0]
    else:
        run = p.add_run()
    run.text = text
    run.font.name = font_name
    run.font.size = size
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color

def add_logo(slide):
    """Embed logo top-right; fall back to text if missing."""
    if os.path.exists(LOGO_PATH):
        try:
            slide.shapes.add_picture(
                LOGO_PATH,
                left=Inches(11.8), top=Inches(0.12),
                width=Inches(1.4), height=Inches(0.42),
            )
            return
        except Exception:
            pass
    # Fallback text
    add_textbox(slide, Inches(11.6), Inches(0.1), Inches(1.6), Inches(0.5),
                "WeLaunch", size=Pt(18), bold=True, italic=True, color=C_PURPLE,
                align=PP_ALIGN.RIGHT)

def add_yellow_footer(slide):
    add_rect(slide, 0, SH - Pt(20), SW, Pt(20), fill_color=C_YELLOW)

def add_section_pill(slide, text):
    pill = add_rect(slide, Inches(0.35), Inches(0.18),
                    Inches(2.6), Inches(0.38), fill_color=C_PURPLE)
    tf = pill.text_frame
    tf.word_wrap = False
    set_first_para(tf, text.upper(), size=Pt(9), bold=True,
                   color=C_WHITE, align=PP_ALIGN.CENTER)

def add_content_chrome(slide, section_label):
    add_logo(slide)
    add_yellow_footer(slide)
    add_section_pill(slide, section_label)

def bullet_frame(slide, l, t, w, h, items, size=Pt(12), color=C_BLACK,
                 bold_first=False, font_name="Calibri"):
    txb = slide.shapes.add_textbox(l, t, w, h)
    txb.word_wrap = True
    tf = txb.text_frame
    tf.word_wrap = True
    first = True
    for item in items:
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        p.space_before = Pt(3)
        run = p.add_run()
        run.text = "• " + item
        run.font.name = font_name
        run.font.size = size
        run.font.color.rgb = color
        run.font.bold = bold_first and (item == items[0])
    return txb

def add_table(slide, l, t, w, h, headers, rows,
              header_fill=C_PURPLE, header_text=C_WHITE,
              alt_fill=C_LAVEN, text_color=C_BLACK,
              row_height=Pt(24), header_height=Pt(28)):
    """Add a simple table."""
    from pptx.util import Pt
    ncols = len(headers)
    nrows = len(rows) + 1
    tbl = slide.shapes.add_table(nrows, ncols, l, t, w, h).table
    col_w = w // ncols
    for i in range(ncols):
        tbl.columns[i].width = col_w
    # header row
    for ci, hdr in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = header_fill
        cell.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        run = cell.text_frame.paragraphs[0].add_run()
        run.text = hdr
        run.font.bold = True
        run.font.size = Pt(11)
        run.font.color.rgb = header_text
        run.font.name = "Calibri"
    for ri, row in enumerate(rows):
        fill = C_WHITE if ri % 2 == 0 else alt_fill
        for ci, val in enumerate(row):
            cell = tbl.cell(ri + 1, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = fill
            cell.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
            run = cell.text_frame.paragraphs[0].add_run()
            run.text = str(val)
            run.font.size = Pt(11)
            run.font.color.rgb = text_color
            run.font.name = "Calibri"
    return tbl


# ═══════════════════════════════════════════════════════════════════════════
# CHAPTER DIVIDER FACTORY
# ═══════════════════════════════════════════════════════════════════════════
def chapter_divider(num_str, title, subtitle):
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    # Full purple background
    add_rect(slide, 0, 0, SW, SH, fill_color=C_PURPLE)
    # Yellow rule
    rule_y = SH // 2 - Inches(0.6)
    add_rect(slide, Inches(4), rule_y, Inches(5.33), Pt(3), fill_color=C_YELLOW)
    # Number
    add_textbox(slide, 0, Inches(1.5), SW, Inches(1.4),
                num_str, size=Pt(72), bold=True, color=C_YELLOW,
                align=PP_ALIGN.CENTER)
    # Title
    add_textbox(slide, 0, Inches(3.0), SW, Inches(1.0),
                title, size=Pt(48), bold=True, color=C_WHITE,
                align=PP_ALIGN.CENTER)
    # Subtitle
    add_textbox(slide, 0, Inches(4.1), SW, Inches(0.7),
                subtitle, size=Pt(24), color=C_WHITE,
                align=PP_ALIGN.CENTER)
    return slide


# ═══════════════════════════════════════════════════════════════════════════
# SLIDE BUILDERS
# ═══════════════════════════════════════════════════════════════════════════

def slide_cover():
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    add_rect(slide, 0, 0, SW, SH, fill_color=C_WHITE)
    # Large logo centre-top
    if os.path.exists(LOGO_PATH):
        try:
            slide.shapes.add_picture(LOGO_PATH,
                left=SW//2 - Inches(1.8), top=Inches(0.3),
                width=Inches(3.6), height=Inches(1.08))
        except Exception:
            add_textbox(slide, 0, Inches(0.3), SW, Inches(1.0),
                        "WeLaunch", size=Pt(40), bold=True, italic=True,
                        color=C_PURPLE, align=PP_ALIGN.CENTER)
    # Headline
    txb = slide.shapes.add_textbox(Inches(1), Inches(1.7), Inches(11.33), Inches(1.5))
    txb.word_wrap = True
    tf = txb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r1 = p.add_run()
    r1.text = "The platform that connects founders "
    r1.font.name = "Calibri"; r1.font.size = Pt(28); r1.font.bold = True; r1.font.color.rgb = C_BLACK
    r2 = p.add_run()
    r2.text = "with the right service providers,"
    r2.font.name = "Calibri"; r2.font.size = Pt(28); r2.font.bold = True; r2.font.color.rgb = C_PURPLE
    r3 = p.add_run()
    r3.text = " talent and investors in one place."
    r3.font.name = "Calibri"; r3.font.size = Pt(28); r3.font.bold = True; r3.font.color.rgb = C_BLACK

    # Subhead
    add_textbox(slide, Inches(1), Inches(3.0), Inches(11.33), Inches(0.5),
                "The right people. The right support. The right time.",
                size=Pt(18), bold=True, color=C_BLACK, align=PP_ALIGN.CENTER)
    # Categories
    add_textbox(slide, Inches(1), Inches(3.6), Inches(11.33), Inches(0.4),
                "Legal & Compliance  ·  Hiring & Talent  ·  Tech & Product  ·  Marketing & Brand  ·  Investment & Funding",
                size=Pt(11), italic=True, color=C_MID_GREY, align=PP_ALIGN.CENTER)
    # Divider
    add_rect(slide, Inches(1), Inches(4.15), Inches(11.33), Pt(2), fill_color=C_LAVEN)
    # Stat
    txb2 = slide.shapes.add_textbox(Inches(1.5), Inches(4.35), Inches(10), Inches(0.9))
    txb2.word_wrap = True
    tf2 = txb2.text_frame
    tf2.word_wrap = True
    p2 = tf2.paragraphs[0]
    p2.alignment = PP_ALIGN.CENTER
    r4 = p2.add_run(); r4.text = "90%"
    r4.font.name = "Calibri"; r4.font.size = Pt(42); r4.font.bold = True; r4.font.color.rgb = C_PURPLE
    r5 = p2.add_run(); r5.text = "  of startups fail and poor execution is the leading cause"
    r5.font.name = "Calibri"; r5.font.size = Pt(22); r5.font.bold = True; r5.font.color.rgb = C_BLACK

    # Bottom right
    add_textbox(slide, Inches(9.5), Inches(6.9), Inches(3.6), Inches(0.4),
                "we-launch.co.uk  |  Global platform. Welsh-rooted.",
                size=Pt(9), italic=True, color=C_GREY, align=PP_ALIGN.RIGHT)
    add_yellow_footer(slide)
    return slide


def slide_problem():
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    add_rect(slide, 0, 0, SW, SH, fill_color=C_WHITE)
    add_content_chrome(slide, "THE PROBLEM")

    # Left column
    lx, ly, lw = Inches(0.3), Inches(0.7), Inches(6.1)
    add_textbox(slide, lx, ly, lw, Inches(0.8),
                "WeLaunch", size=Pt(40), bold=True, italic=True, color=C_BLACK)
    add_textbox(slide, lx, ly+Inches(0.9), lw, Inches(0.8),
                "Founders and business owners are forced to navigate a fragmented ecosystem — "
                "wasted time, wasted money and failed execution.",
                size=Pt(12), color=C_BLACK, wrap=True)
    add_textbox(slide, lx, ly+Inches(1.8), lw, Inches(0.9),
                "Founders are entering one of the hardest journeys of their lives with no map, "
                "no infrastructure, and no trusted starting point. The resources exist but "
                "they're scattered, expensive, and impossible to navigate without the right network.",
                size=Pt(12), color=C_BLACK, wrap=True)
    # Callout
    cb = add_rect(slide, lx, ly+Inches(2.8), lw, Inches(1.5), fill_color=C_LAVEN)
    add_rect(slide, lx, ly+Inches(2.8), Pt(5), Inches(1.5), fill_color=C_PURPLE)
    add_textbox(slide, lx+Pt(12), ly+Inches(2.85), lw-Pt(16), Inches(0.4),
                "90% of Startups Fail due to poor execution.", size=Pt(12), bold=True, color=C_BLACK)
    add_textbox(slide, lx+Pt(12), ly+Inches(3.3), lw-Pt(16), Inches(0.8),
                "The problem isn't ambition, it's the paralysis that sets in when you're staring at "
                "everything you need to build and don't know where to start.",
                size=Pt(11), color=C_BLACK, wrap=True)

    # Right column — 3 cards
    rx = Inches(6.7)
    card_w = Inches(6.3)
    for i, (bold_txt, src, body) in enumerate([
        ("£12.6B wasted annually by UK SMEs on poor professional services",
         "Source: UK SME Professional Services Report",
         "They're not making bad decisions on purpose — they just have no reliable way to find the right people for the right job at the right stage."),
        ("23% fail because they hire the wrong team",
         "Source: CB Insights",
         "Not because they didn't care — because they had no reliable way to know who the right hire actually was."),
        ("Founders burn runway stitching together 10+ disconnected tools",
         "",
         "Every hour spent on the wrong tool is an hour not spent on the product, the customer, or the pitch."),
    ]):
        cy = Inches(0.65) + i * Inches(2.15)
        add_rect(slide, rx, cy, card_w, Inches(1.95), fill_color=C_LAVEN)
        add_textbox(slide, rx+Inches(0.15), cy+Inches(0.1), card_w-Inches(0.3), Inches(0.5),
                    bold_txt, size=Pt(12), bold=True, color=C_BLACK, wrap=True)
        if src:
            add_textbox(slide, rx+Inches(0.15), cy+Inches(0.6), card_w-Inches(0.3), Inches(0.28),
                        src, size=Pt(9), italic=True, color=C_GREY)
        add_textbox(slide, rx+Inches(0.15), cy+Inches(0.9) if src else cy+Inches(0.6),
                    card_w-Inches(0.3), Inches(0.9),
                    body, size=Pt(11), color=C_BLACK, wrap=True)
    return slide


def slide_solution():
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    add_rect(slide, 0, 0, SW, SH, fill_color=C_WHITE)
    add_content_chrome(slide, "THE SOLUTION")

    lx, ly, lw = Inches(0.3), Inches(0.7), Inches(6.0)
    add_textbox(slide, lx, ly, lw, Inches(0.75),
                "WeLaunch", size=Pt(40), bold=True, italic=True, color=C_BLACK)
    add_textbox(slide, lx, ly+Inches(0.85), lw, Inches(0.7),
                "The go-to platform for founders and business owners to find the services and people they need to grow. "
                "Less noise, less chaos, vetted providers, transparent pricing.",
                size=Pt(12), italic=True, color=C_PURPLE, wrap=True)
    add_textbox(slide, lx, ly+Inches(1.65), lw, Inches(0.6),
                "No business exists without people. We connect you with actual humans who can support you "
                "through legal, hiring, grants and investment.",
                size=Pt(12), color=C_BLACK, wrap=True)
    add_textbox(slide, lx, ly+Inches(2.35), lw, Inches(0.5),
                "These decisions require human judgement, not anything artificial.",
                size=Pt(12), color=C_BLACK, wrap=True)
    # Callout
    add_rect(slide, lx, ly+Inches(2.95), lw, Inches(1.4), fill_color=C_LAVEN)
    add_rect(slide, lx, ly+Inches(2.95), Pt(5), Inches(1.4), fill_color=C_PURPLE)
    add_textbox(slide, lx+Pt(12), ly+Inches(3.0), lw-Pt(16), Inches(0.35),
                "Not just a platform.", size=Pt(12), bold=True, color=C_BLACK)
    add_textbox(slide, lx+Pt(12), ly+Inches(3.4), lw-Pt(16), Inches(0.85),
                "An operating system for building a business. The right people, the right tools, and the right support "
                "at every stage, from first idea through to exit.",
                size=Pt(11), color=C_BLACK, wrap=True)

    # Right cards
    rx = Inches(6.6)
    cw = Inches(6.4)
    features = [
        ("Ethical AI", "Used to vet and profile service providers, support matching and surface guidance. The final judgement always stays with a human."),
        ("Human Expertise", "Real experts in their field at every critical decision point. Where the real value is created and delivered."),
        ("Structured Platform", "A structured, transparent platform that works with you from day one through to exit."),
    ]
    for i, (title, body) in enumerate(features):
        cy = Inches(0.65) + i * Inches(2.1)
        add_rect(slide, rx, cy, cw, Inches(1.95), fill_color=C_LAVEN)
        add_rect(slide, rx, cy, cw, Pt(4), fill_color=C_YELLOW)
        add_textbox(slide, rx+Inches(0.15), cy+Inches(0.15), cw-Inches(0.3), Inches(0.4),
                    title, size=Pt(14), bold=True, color=C_PURPLE)
        add_textbox(slide, rx+Inches(0.15), cy+Inches(0.6), cw-Inches(0.3), Inches(1.1),
                    body, size=Pt(11), color=C_BLACK, wrap=True)
    return slide


def slide_how_it_works():
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    add_rect(slide, 0, 0, SW, SH, fill_color=C_WHITE)
    add_content_chrome(slide, "HOW IT WORKS")

    add_textbox(slide, Inches(0.3), Inches(0.65), Inches(12), Inches(0.6),
                "A Three-Sided Platform.", size=Pt(32), bold=True, color=C_BLACK)
    add_textbox(slide, Inches(0.3), Inches(1.25), Inches(12), Inches(0.5),
                "Connecting founders and business owners, service providers and candidates in one integrated ecosystem.",
                size=Pt(14), bold=True, color=C_BLACK, wrap=True)

    col_w = Inches(4.1)
    col_h = Inches(4.5)
    col_y = Inches(1.85)
    cols = [
        (Inches(0.2), C_LAVEN, C_PURPLE,
         "Founders & Business Owners",
         "FREE FOUNDER PROFILE", C_YELLOW, C_BLACK,
         "Platform access is always free. When hiring, a flat £2,500 placement fee applies.",
         C_PURPLE,
         ["Full access to the platform",
          "Ethical AI matching engine",
          "Vetted service provider directory",
          "Candidate search & hiring support",
          "Transparent pricing, no hidden fees"],
         C_BLACK),
        (Inches(4.5), C_PURPLE, C_PURPLE,
         "Service Providers",
         "LICENSED ACCESS", C_YELLOW, C_BLACK,
         "Providers pay because WeLaunch delivers clients they would never have found otherwise.",
         C_WHITE,
         ["Appear as a vetted, verified provider",
          "Access to pre-qualified, founder-ready clients",
          "Lead generation, replaces costly marketing",
          "Transparent performance insights",
          "Min 3-month contract at launch",
          "Transitions to 12-month at Month 6"],
         C_WHITE),
        (Inches(8.8), C_LAVEN, C_PURPLE,
         "Candidates",
         "ALWAYS FREE", C_LAVEN, C_PURPLE,
         "Candidates should never pay to access opportunity. Inclusion by design, not by exception.",
         C_PURPLE,
         ["Opportunities find you, no job board scrolling",
          "Stay anonymous until you choose to engage",
          "Get matched to roles that fit your stage and skills",
          "No cold applications, no wasted conversations",
          "Passive visibility, active opportunity"],
         C_BLACK),
    ]
    border_colors = [C_PURPLE, C_YELLOW, C_PURPLE]
    for idx, (cx, bg, _, header, badge, badge_bg, badge_fg,
               sub, sub_color, bullets, bullet_color) in enumerate(cols):
        add_rect(slide, cx, col_y, col_w, col_h, fill_color=bg)
        add_rect(slide, cx, col_y, col_w, Pt(5), fill_color=border_colors[idx])
        add_textbox(slide, cx+Inches(0.15), col_y+Inches(0.1), col_w-Inches(0.3), Inches(0.4),
                    header, size=Pt(13), bold=True,
                    color=C_WHITE if bg == C_PURPLE else C_BLACK)
        # badge
        badge_rect = add_rect(slide, cx+Inches(0.15), col_y+Inches(0.55),
                               col_w-Inches(0.3), Inches(0.3), fill_color=badge_bg)
        add_textbox(slide, cx+Inches(0.15), col_y+Inches(0.55), col_w-Inches(0.3), Inches(0.3),
                    badge, size=Pt(9), bold=True, color=badge_fg, align=PP_ALIGN.CENTER)
        add_textbox(slide, cx+Inches(0.15), col_y+Inches(0.95), col_w-Inches(0.3), Inches(0.55),
                    sub, size=Pt(10), italic=True, color=sub_color, wrap=True)
        bullet_frame(slide, cx+Inches(0.15), col_y+Inches(1.6), col_w-Inches(0.3), Inches(2.6),
                     bullets, size=Pt(10), color=bullet_color)

    # Footer strip
    footer_y = SH - Inches(0.65)
    add_rect(slide, 0, footer_y, SW, Inches(0.55), fill_color=C_DPURPLE)
    add_textbox(slide, Inches(0.3), footer_y+Pt(4), SW-Inches(0.6), Inches(0.45),
                "Biz Stacks + WE AI: Our built-in intelligence helps founders identify whether they need a "
                "service provider, a fractional hire or a full-time employee, and connects them with the right match automatically.",
                size=Pt(9), italic=True, color=C_WHITE, wrap=True)
    add_yellow_footer(slide)
    return slide


def slide_dashboard():
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    add_rect(slide, 0, 0, SW, SH, fill_color=C_WHITE)
    add_content_chrome(slide, "THE FOUNDER DASHBOARD")

    add_textbox(slide, Inches(0.3), Inches(0.65), Inches(12), Inches(0.5),
                "The Dashboard Is the Retention Engine.", size=Pt(28), bold=True, color=C_BLACK)
    add_textbox(slide, Inches(0.3), Inches(1.15), Inches(12), Inches(0.5),
                "Founders don't just use WeLaunch to find a provider — they run their startup from it. "
                "This is how WeLaunch becomes indispensable.",
                size=Pt(12), color=C_BLACK, wrap=True)

    # Mock browser
    bx, by, bw, bh = Inches(0.25), Inches(1.7), Inches(12.83), Inches(5.35)
    add_rect(slide, bx, by, bw, bh, fill_color=RGBColor(0xF5, 0xF5, 0xF5),
             line_color=RGBColor(0xCC, 0xCC, 0xCC), line_width=Pt(1))
    # Browser chrome
    add_rect(slide, bx, by, bw, Inches(0.35), fill_color=RGBColor(0xE0, 0xE0, 0xE0))
    for ci, cc in enumerate([RGBColor(0xFF,0x60,0x57), RGBColor(0xFF,0xBD,0x2E), RGBColor(0x28,0xC8,0x41)]):
        add_rect(slide, bx+Inches(0.1)+ci*Inches(0.28), by+Inches(0.08),
                 Inches(0.2), Inches(0.2), fill_color=cc)
    add_rect(slide, bx+Inches(1.1), by+Inches(0.07), Inches(8), Inches(0.22),
             fill_color=C_WHITE, line_color=RGBColor(0xCC,0xCC,0xCC), line_width=Pt(1))
    add_textbox(slide, bx+Inches(1.15), by+Inches(0.08), Inches(7.9), Inches(0.2),
                "app.we-launch.co.uk/dashboard", size=Pt(9), color=C_GREY)

    # Sidebar
    sb_x, sb_w = bx, Inches(1.6)
    add_rect(slide, sb_x, by+Inches(0.35), sb_w, bh-Inches(0.35), fill_color=C_PURPLE)
    if os.path.exists(LOGO_PATH):
        try:
            slide.shapes.add_picture(LOGO_PATH, sb_x+Inches(0.05), by+Inches(0.4),
                                     Inches(1.5), Inches(0.45))
        except Exception:
            add_textbox(slide, sb_x+Inches(0.05), by+Inches(0.4), sb_w, Inches(0.4),
                        "WeLaunch", size=Pt(14), bold=True, color=C_WHITE)
    nav_items = ["Dashboard", "WeSource", "WeInvest", "WeBuild", "Biz Stacks", "WeScale"]
    for i, item in enumerate(nav_items):
        ny = by + Inches(1.0) + i * Inches(0.55)
        if i == 0:
            add_rect(slide, sb_x, ny, Pt(4), Inches(0.45), fill_color=C_YELLOW)
        add_textbox(slide, sb_x+Inches(0.2), ny+Pt(4), sb_w-Inches(0.25), Inches(0.38),
                    item, size=Pt(11), color=C_YELLOW if i == 0 else C_WHITE)

    # Main area
    mx, my = bx+sb_w+Inches(0.15), by+Inches(0.45)
    mw = bw - sb_w - Inches(0.3)
    # Stage pill + greeting
    add_rect(slide, mx, my, Inches(0.8), Inches(0.3), fill_color=C_PURPLE)
    add_textbox(slide, mx, my, Inches(0.8), Inches(0.3),
                "Pre-Seed", size=Pt(8), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    add_textbox(slide, mx+Inches(0.9), my-Pt(2), Inches(6), Inches(0.4),
                "Good morning, Katie →", size=Pt(16), bold=True, color=C_BLACK)

    # Left panel — Startup Health
    lp_x, lp_y, lp_w, lp_h = mx, my+Inches(0.5), Inches(3.4), Inches(2.0)
    add_rect(slide, lp_x, lp_y, lp_w, Inches(0.35), fill_color=C_PURPLE)
    add_textbox(slide, lp_x+Inches(0.1), lp_y+Pt(2), lp_w, Inches(0.32),
                "Startup Health Snapshot", size=Pt(11), bold=True, color=C_WHITE)
    health = [("Stage", "Pre-Seed"), ("Focus", "Hiring + Funding"),
              ("Active Providers", "3"), ("Funding Status", "Raising £400K")]
    for i, (k, v) in enumerate(health):
        hy = lp_y + Inches(0.45) + i * Inches(0.35)
        add_textbox(slide, lp_x+Inches(0.1), hy, lp_w/2-Inches(0.1), Inches(0.32),
                    k, size=Pt(10), bold=True, color=C_BLACK)
        add_textbox(slide, lp_x+lp_w/2, hy, lp_w/2-Inches(0.1), Inches(0.32),
                    v, size=Pt(10), color=C_PURPLE)

    # Active engagements
    ae_y = lp_y + lp_h + Inches(0.1)
    add_rect(slide, lp_x, ae_y, lp_w, Inches(0.3), fill_color=C_LAVEN)
    add_textbox(slide, lp_x+Inches(0.1), ae_y+Pt(3), lp_w, Inches(0.25),
                "Active Engagements", size=Pt(10), bold=True, color=C_PURPLE)
    engs = [("Nexus Legal", "IP filing — in progress"),
            ("Brand Craft", "Brand identity — delivered"),
            ("DevLabs", "MVP scoping — week 2 of 4")]
    for i, (name, detail) in enumerate(engs):
        ey = ae_y + Inches(0.35) + i * Inches(0.4)
        add_textbox(slide, lp_x+Inches(0.1), ey, lp_w/2, Inches(0.35),
                    name, size=Pt(10), bold=True, color=C_BLACK)
        add_textbox(slide, lp_x+lp_w/2, ey, lp_w/2, Inches(0.35),
                    detail, size=Pt(9), italic=True, color=C_GREY)

    # Right panel — WE AI
    rp_x = mx + Inches(3.6)
    rp_w = mw - Inches(3.75)
    rp_y = my + Inches(0.5)
    rp_h = Inches(2.3)
    add_rect(slide, rp_x, rp_y, rp_w, rp_h, fill_color=C_YELLOW)
    add_textbox(slide, rp_x+Inches(0.15), rp_y+Inches(0.1), rp_w-Inches(0.3), Inches(0.4),
                "⚡ WE AI — Recommended Next", size=Pt(13), bold=True, color=C_BLACK)
    add_textbox(slide, rp_x+Inches(0.15), rp_y+Inches(0.55), rp_w-Inches(0.3), Inches(0.3),
                "You've sorted legal and design.", size=Pt(10), color=C_BLACK)
    add_textbox(slide, rp_x+Inches(0.15), rp_y+Inches(0.85), rp_w-Inches(0.3), Inches(0.8),
                "Founders at your stage typically tackle WeSource next — getting your first hire "
                "right is the most critical decision of the next 6 months.",
                size=Pt(10), color=C_BLACK, wrap=True)
    btn = add_rect(slide, rp_x+Inches(0.15), rp_y+Inches(1.75), rp_w-Inches(0.3), Inches(0.38),
                   fill_color=C_PURPLE)
    add_textbox(slide, rp_x+Inches(0.15), rp_y+Inches(1.78), rp_w-Inches(0.3), Inches(0.33),
                "Activate WeSource →", size=Pt(11), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)

    # Progress milestones
    pm_y = rp_y + rp_h + Inches(0.1)
    add_rect(slide, rp_x, pm_y, rp_w, Inches(1.75), fill_color=C_WHITE,
             line_color=C_LAVEN, line_width=Pt(1))
    add_textbox(slide, rp_x+Inches(0.1), pm_y+Inches(0.05), rp_w, Inches(0.3),
                "Progress Milestones", size=Pt(11), bold=True, color=C_GREEN)
    milestones = ["✓ Business registered", "✓ Brand identity complete",
                  "✓ Legal docs in place", "○ First hire sourced", "○ Investor deck ready"]
    for i, m in enumerate(milestones):
        mc = C_GREEN if m.startswith("✓") else C_GREY
        add_textbox(slide, rp_x+Inches(0.1), pm_y+Inches(0.4)+i*Inches(0.26),
                    rp_w-Inches(0.2), Inches(0.25), m, size=Pt(10), color=mc)

    add_yellow_footer(slide)
    return slide


def slide_biz_stacks():
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    add_rect(slide, 0, 0, SW, SH, fill_color=C_WHITE)
    add_content_chrome(slide, "BIZ STACKS")

    add_textbox(slide, Inches(0.3), Inches(0.65), Inches(12), Inches(0.55),
                "Biz Stacks.", size=Pt(32), bold=True, color=C_BLACK)
    add_textbox(slide, Inches(0.3), Inches(1.2), Inches(12), Inches(0.45),
                "You can't build a Tech product without a Tech Stack — so why should you build your business without a Biz Stack?",
                size=Pt(13), bold=True, color=C_BLACK, wrap=True)
    add_textbox(slide, Inches(0.3), Inches(1.7), Inches(12), Inches(0.35),
                "A starting point, not a ceiling. Every stack is fully customisable — mix, match or go standalone, examples below.",
                size=Pt(11), italic=True, color=C_MID_GREY, wrap=True)

    cards = [
        (C_WHITE, C_PURPLE, None, "Foundation / Pre-Seed", "Entry Stack",
         "Everything needed to officially launch your startup",
         ["Business registration (Ltd/LLP)", "Domain & professional email",
          "Social handles secured", "Landing page website",
          "Basic branding package", "HMRC registration"]),
        (C_PURPLE, C_PURPLE, "Most Popular", "Pre-Seed – Seed", "Launch Stack",
         "Build momentum with professional infrastructure",
         ["Everything in Entry Stack", "MVP development planning",
          "Full brand identity design", "Professional website (5–10 pages)",
          "Investor pitch deck template", "Legal documents (T&Cs, Privacy)"]),
        (C_WHITE, C_PURPLE, None, "Series A Ready", "Scale Stack",
         "Scale with confidence and professional support",
         ["Everything in Launch Stack", "Full product/MVP development",
          "Technical architecture review", "10+ strategic hires placed",
          "Series A pitch preparation", "Financial modelling & projections"]),
        (C_WHITE, C_PURPLE, None, "Series A+", "Growth Stack",
         "Enterprise-grade infrastructure for hypergrowth",
         ["Everything in Scale Stack", "Advanced technical scaling",
          "Executive team building", "International expansion support",
          "Advanced fundraising strategy", "Board advisory support"]),
    ]
    cw = Inches(3.1)
    for i, (bg, border, badge, label, title, subtitle, bullets) in enumerate(cards):
        cx = Inches(0.2) + i * Inches(3.25)
        cy = Inches(2.1)
        ch = Inches(4.6)
        add_rect(slide, cx, cy, cw, ch, fill_color=bg,
                 line_color=border, line_width=Pt(2))
        if badge:
            add_rect(slide, cx, cy, cw, Inches(0.3), fill_color=C_YELLOW)
            add_textbox(slide, cx, cy+Pt(3), cw, Inches(0.25),
                        badge, size=Pt(9), bold=True, color=C_BLACK, align=PP_ALIGN.CENTER)
        off = Inches(0.35) if badge else Inches(0.1)
        tc = C_WHITE if bg == C_PURPLE else C_GREY
        add_textbox(slide, cx+Inches(0.15), cy+off, cw-Inches(0.3), Inches(0.3),
                    label, size=Pt(10), color=tc if bg == C_PURPLE else C_MID_GREY)
        tc2 = C_WHITE if bg == C_PURPLE else C_BLACK
        add_textbox(slide, cx+Inches(0.15), cy+off+Inches(0.3), cw-Inches(0.3), Inches(0.45),
                    title, size=Pt(15), bold=True, color=tc2)
        add_textbox(slide, cx+Inches(0.15), cy+off+Inches(0.8), cw-Inches(0.3), Inches(0.55),
                    subtitle, size=Pt(10), color=tc if bg == C_PURPLE else C_GREY, wrap=True)
        add_rect(slide, cx+Inches(0.15), cy+off+Inches(1.45), cw-Inches(0.3), Pt(1),
                 fill_color=tc if bg == C_PURPLE else C_LAVEN)
        for j, b in enumerate(bullets):
            by2 = cy+off+Inches(1.6)+j*Inches(0.42)
            add_textbox(slide, cx+Inches(0.15), by2, cw-Inches(0.3), Inches(0.38),
                        "• "+b, size=Pt(10), color=tc2, wrap=True)

    # Footer
    add_rect(slide, 0, SH-Inches(0.55), SW, Inches(0.35), fill_color=C_LAVEN)
    add_textbox(slide, Inches(0.3), SH-Inches(0.52), SW-Inches(0.6), Inches(0.3),
                "Every stack includes WE AI and pre-vetted service providers. Biz Stacks are not compulsory — "
                "founders and business owners can opt for standalone services at any time. Always flexible.",
                size=Pt(9), italic=True, color=C_MID_GREY, wrap=True)
    add_yellow_footer(slide)
    return slide


def slide_key_benefits():
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    add_rect(slide, 0, 0, SW, SH, fill_color=C_WHITE)
    add_content_chrome(slide, "KEY BENEFITS")

    add_textbox(slide, Inches(0.3), Inches(0.65), Inches(12), Inches(0.6),
                "Why Founders, Providers and Candidates Choose WeLaunch.", size=Pt(28), bold=True, color=C_BLACK)
    add_textbox(slide, Inches(0.3), Inches(1.3), Inches(12), Inches(0.4),
                "One platform. Three audiences. Clear value for each.", size=Pt(14), color=C_PURPLE)

    cols = [
        (C_LAVEN, C_PURPLE, "For Founders", C_PURPLE, C_BLACK,
         ["Save weeks of research — vetted providers found in minutes, not months",
          "One platform replaces 10+ disconnected tools",
          "Stage-specific guidance so you always know what to do next",
          "AI matching means the right person finds you",
          "Free to access — you only pay when you hire"]),
        (C_PURPLE, C_YELLOW, "For Service Providers", C_WHITE, C_WHITE,
         ["Direct access to pre-qualified, founder-ready clients",
          "Replaces costly marketing and cold outreach spend",
          "Transparent performance insights",
          "Vetted and verified status builds instant credibility",
          "Predictable pipeline from day one"]),
        (C_LAVEN, C_PURPLE, "For Candidates", C_PURPLE, C_BLACK,
         ["Opportunities find you — no job board scrolling",
          "Stay anonymous until you choose to engage",
          "Matched to roles that fit your skills and stage",
          "No cold applications, no wasted conversations",
          "Always free — inclusion by design, not by exception"]),
    ]
    cw = Inches(4.1)
    for i, (bg, border_c, header, header_c, bullet_c, bullets) in enumerate(cols):
        cx = Inches(0.25) + i * Inches(4.35)
        cy = Inches(1.85)
        ch = Inches(4.85)
        add_rect(slide, cx, cy, cw, ch, fill_color=bg)
        add_rect(slide, cx, cy, cw, Pt(5), fill_color=border_c)
        add_textbox(slide, cx+Inches(0.15), cy+Inches(0.15), cw-Inches(0.3), Inches(0.4),
                    header, size=Pt(14), bold=True, color=header_c)
        bullet_frame(slide, cx+Inches(0.15), cy+Inches(0.65), cw-Inches(0.3), Inches(4.0),
                     bullets, size=Pt(11), color=bullet_c)
    add_yellow_footer(slide)
    return slide


def slide_competitive():
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    add_rect(slide, 0, 0, SW, SH, fill_color=C_WHITE)
    add_content_chrome(slide, "COMPETITIVE LANDSCAPE")

    add_textbox(slide, Inches(0.3), Inches(0.65), Inches(12), Inches(0.55),
                "No One Does What We Do.", size=Pt(32), bold=True, color=C_BLACK)
    add_textbox(slide, Inches(0.3), Inches(1.2), Inches(12), Inches(0.45),
                "WeLaunch is the only platform that covers all six dimensions, connecting founders, providers, investors and candidates in a single ecosystem.",
                size=Pt(13), color=C_BLACK, wrap=True)

    headers = ["Platform", "Talent", "Investors", "Services", "Comparison", "AI Agent", "Education"]
    rows = [
        ["LinkedIn",   "✓", "✗", "✗", "✗", "✗", "✗"],
        ["Crunchbase", "✗", "✓", "✗", "✗", "✗", "✗"],
        ["UpWork",     "✓", "✗", "✗", "✗", "✗", "✗"],
        ["Fiverr",     "✗", "✗", "✓", "✗", "✗", "✗"],
        ["WeLaunch",   "✓", "✓", "✓", "✓", "✓", "✓"],
    ]
    tbl = add_table(slide, Inches(0.3), Inches(1.75), Inches(12.7), Inches(3.6),
                    headers, rows)
    # Style WeLaunch row
    for ci in range(7):
        cell = tbl.cell(5, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_PURPLE
        p = cell.text_frame.paragraphs[0]
        if p.runs:
            p.runs[0].font.color.rgb = C_WHITE
            p.runs[0].font.bold = True

    # Colour ✓ / ✗ in regular rows
    for ri in range(1, 5):
        for ci in range(1, 7):
            cell = tbl.cell(ri, ci)
            if cell.text_frame.paragraphs[0].runs:
                val = cell.text_frame.paragraphs[0].runs[0].text
                cell.text_frame.paragraphs[0].runs[0].font.color.rgb = \
                    C_GREEN if val == "✓" else C_RED

    # Footer
    foot_y = Inches(5.5)
    add_rect(slide, 0, foot_y, SW, Inches(0.6), fill_color=C_YELLOW)
    add_textbox(slide, Inches(0.3), foot_y+Inches(0.1), SW-Inches(0.6), Inches(0.4),
                "🔗 WeLaunch is the only platform that covers all six dimensions, "
                "connecting founders, providers, investors and candidates in a single ecosystem.",
                size=Pt(12), bold=True, color=C_BLACK, wrap=True)
    add_yellow_footer(slide)
    return slide


def slide_team():
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    add_rect(slide, 0, 0, SW, SH, fill_color=C_WHITE)
    add_content_chrome(slide, "THE TEAM")

    add_textbox(slide, Inches(0.3), Inches(0.65), Inches(12), Inches(0.5),
                "Why We Will Deliver.", size=Pt(32), bold=True, color=C_BLACK)
    add_textbox(slide, Inches(0.3), Inches(1.15), Inches(12), Inches(0.45),
                "A team with lived experience of the exact problem WeLaunch solves.",
                size=Pt(14), color=C_PURPLE)

    members = [
        ("Katie Fernquest", "Founder & CEO", C_PURPLE,
         ["10+ years in tech recruitment for startups and scale-ups",
          "Scaled recruitment division from £19K to £247K revenue in 9 months",
          "Hi Mum! Said Dad (LEK acquisition) — 1 of 3 VC-backed startups scaled",
          "Wales Start-Up Awards, Business & Consulting Winner",
          "Shortlisted: UK Digital Start-Up of the Year 2026"]),
        ("Liam Betsworth", "Technical Lead", C_YELLOW,
         ["PhD in Human-Computer Interaction, R&D spanning BBC, IBM & Swansea University",
          "Former CTO, Cardiff AI SaaS platform, 3x revenue growth, 75% cost reduction, 30+ engineering team",
          "Platform V1 scoped and live within 30 days of engagement",
          "Full-time engineering hire built into the plan from month 6",
          "Deep VC and enterprise technology network"]),
        ("Blanche Sainsbury", "Non-Executive Director", C_PURPLE,
         ["Led commercial & marketing strategy across Northcliffe Media, Local World & Trinity Mirror",
          "Multiple MD roles: brand, audience growth, advertising & regional market positioning",
          "Founded Child of Wales & Child of Britain Awards — nationally recognised brands",
          "Investor lead for this raise with deep investor & commercial networks across Wales and the UK",
          "Brings board-level governance, PR strategy and media reach to WeLaunch"]),
    ]
    border_colors = [C_PURPLE, C_YELLOW, C_PURPLE]
    cw = Inches(4.1)
    for i, (name, role, _, bullets) in enumerate(members):
        cx = Inches(0.25) + i * Inches(4.35)
        cy = Inches(1.7)
        ch = Inches(4.6)
        add_rect(slide, cx, cy, cw, ch, fill_color=C_LAVEN)
        add_rect(slide, cx, cy, cw, Pt(5), fill_color=border_colors[i])
        add_textbox(slide, cx+Inches(0.15), cy+Inches(0.15), cw-Inches(0.3), Inches(0.4),
                    name, size=Pt(15), bold=True, color=C_BLACK)
        add_textbox(slide, cx+Inches(0.15), cy+Inches(0.58), cw-Inches(0.3), Inches(0.35),
                    role, size=Pt(12), italic=True, color=C_PURPLE)
        bullet_frame(slide, cx+Inches(0.15), cy+Inches(1.0), cw-Inches(0.3), Inches(3.4),
                     bullets, size=Pt(10), color=C_BLACK)

    # Footer
    foot_y = SH - Inches(0.7)
    add_rect(slide, 0, foot_y, SW, Inches(0.52), fill_color=C_DPURPLE)
    add_textbox(slide, Inches(0.3), foot_y+Pt(4), SW-Inches(0.6), Inches(0.45),
                "MVP nearing completion  ·  Beta launch targeted June 2026  ·  Early traction: founders & service providers now onboarding"
                "   |   Next hires: Software Engineer  ·  Software Developer  ·  Social Media Executive",
                size=Pt(9), italic=True, color=C_YELLOW, wrap=True)
    add_yellow_footer(slide)
    return slide


def slide_traction():
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    add_rect(slide, 0, 0, SW, SH, fill_color=C_WHITE)
    add_content_chrome(slide, "EARLY TRACTION")

    add_textbox(slide, Inches(0.3), Inches(0.65), Inches(12), Inches(0.5),
                "The Ecosystem Is Already Paying Attention.", size=Pt(28), bold=True, color=C_BLACK)
    add_textbox(slide, Inches(0.3), Inches(1.15), Inches(12), Inches(0.4),
                "Genuine interest from ecosystem partners, investors and strategic collaborators, "
                "before a single pound of investment has been raised.",
                size=Pt(12), color=C_BLACK, wrap=True)

    cols = [
        (C_PURPLE, "ECOSYSTEM PARTNERS",
         [("PARTNERSHIP", "Chris Skinner", "Chief Executive Officer · FinTech Wales",
           "Keen to roll WeLaunch across UK accelerator programmes, national reach and network."),
          ("EXCLUSIVE PARTNERSHIP", "Sophie Webber & Lizzie Williams",
           "Head of Ventures & Head of Partnerships · Tramshed Tech",
           "Active exclusive partnership conversations. Louise Harris MBE also engaged."),
          ("PARTNERSHIP", "Sarah Williams", "Chief Executive Officer · FinTech Wales",
           "Something the startup ecosystem has been missing. Sharing deck with their portfolio.")]),
        (C_GREEN, "INVESTMENT & CAPITAL",
         [("INVESTMENT INTEREST", "Angel Invest Wales", "200+ active investors · Investment Network",
           "Profile live. Actively sharing pitch deck across their portfolio of 200+ investors."),
          ("INVESTMENT INTEREST", "Women Angels Wales", "Investment Network",
           "Invited to pitch. Introduction made by Belinda Houghton who expressed personal interest."),
          ("CALLOUT", "", "", "")]),
        (C_DPURPLE, "STRATEGIC & COMMERCIAL",
         [("JOINT VENTURE / STRATEGIC", "Kevin Smith",
           "Founder (exited founder of Credas) · Venture Comet",
           "Originally explored a joint venture. Now keen to explore taking businesses to exit together."),
          ("STRATEGIC SUPPORT", "Alexis Labone", "Group GenAI Principal · Admiral Group",
           "Recognises the gap in the market. Open to supporting WeLaunch with AI functionality."),
          ("EARLY VALIDATION", "Alacrity Foundation",
           "Early validation — pre-build · Graduate Startup Programme",
           "Approached to purchase the business plan for their team to build — 12+ months before launch.")]),
    ]
    cw = Inches(4.1)
    for col_i, (hdr_bg, hdr_text, cards) in enumerate(cols):
        cx = Inches(0.25) + col_i * Inches(4.35)
        # Header
        add_rect(slide, cx, Inches(1.65), cw, Inches(0.38), fill_color=hdr_bg)
        add_textbox(slide, cx+Inches(0.1), Inches(1.67), cw-Inches(0.2), Inches(0.34),
                    hdr_text, size=Pt(11), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
        for ci2, (badge, name, role, body) in enumerate(cards):
            cy = Inches(2.1) + ci2 * Inches(1.5)
            if badge == "CALLOUT":
                # Special yellow callout for 200+ investors
                add_rect(slide, cx, cy, cw, Inches(1.35), fill_color=C_YELLOW)
                add_textbox(slide, cx+Inches(0.1), cy+Inches(0.1), cw-Inches(0.2), Inches(0.65),
                            "200+", size=Pt(42), bold=True, color=C_BLACK, align=PP_ALIGN.CENTER)
                add_textbox(slide, cx+Inches(0.1), cy+Inches(0.75), cw-Inches(0.2), Inches(0.5),
                            "Investors actively receiving the WeLaunch pitch deck",
                            size=Pt(10), bold=True, color=C_BLACK, align=PP_ALIGN.CENTER, wrap=True)
                continue
            card_bg = C_LAVEN if col_i != 2 else C_DPURPLE
            add_rect(slide, cx, cy, cw, Inches(1.35), fill_color=card_bg)
            add_rect(slide, cx+Inches(0.1), cy+Inches(0.08), Inches(1.6), Inches(0.25),
                     fill_color=hdr_bg)
            add_textbox(slide, cx+Inches(0.1), cy+Inches(0.09), Inches(1.6), Inches(0.22),
                        badge, size=Pt(7), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
            nc = C_WHITE if col_i == 2 else C_BLACK
            rc = C_YELLOW if col_i == 2 else C_PURPLE
            add_textbox(slide, cx+Inches(0.1), cy+Inches(0.38), cw-Inches(0.2), Inches(0.3),
                        name, size=Pt(11), bold=True, color=nc)
            add_textbox(slide, cx+Inches(0.1), cy+Inches(0.68), cw-Inches(0.2), Inches(0.28),
                        role, size=Pt(9), italic=True, color=rc)
            add_textbox(slide, cx+Inches(0.1), cy+Inches(0.95), cw-Inches(0.2), Inches(0.35),
                        body, size=Pt(9), color=nc, wrap=True)

    # Footer
    foot_y = SH - Inches(0.65)
    add_rect(slide, 0, foot_y, SW, Inches(0.47), fill_color=C_DPURPLE)
    add_textbox(slide, Inches(0.3), foot_y+Pt(4), SW-Inches(0.6), Inches(0.4),
                "8 organisations and individuals have expressed genuine interest across partnership, "
                "investment and strategic collaboration — before a single pound of external investment has been raised.",
                size=Pt(9), bold=True, color=C_WHITE, wrap=True)
    add_yellow_footer(slide)
    return slide


def slide_gtm():
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    add_rect(slide, 0, 0, SW, SH, fill_color=C_WHITE)
    add_content_chrome(slide, "GO TO MARKET")

    add_textbox(slide, Inches(0.3), Inches(0.65), Inches(12), Inches(0.5),
                "Execution Ready. How We Grow.", size=Pt(32), bold=True, color=C_BLACK)
    add_textbox(slide, Inches(0.3), Inches(1.15), Inches(12), Inches(0.45),
                "Three channels working in parallel from day one — partnerships secured, audience built, plan already in motion. "
                "We are not waiting for funding to start.",
                size=Pt(12), color=C_BLACK, wrap=True)

    gtm_cols = [
        ("01", C_PURPLE, C_PURPLE, "Founder waitlist live", "Organic & Social",
         ["Katie's personal LinkedIn audience of 25,000 founders, providers and candidates — immediate warm launch base",
          "Founder waitlist already live and converting",
          "Full content strategy across all channels active from day one",
          "UK-wide press & media coverage led by Blanche Sainsbury (NED)",
          "Awards strategy live — shortlisted for UK Digital Start-Up of the Year"]),
        ("02", C_YELLOW, C_GREEN, "Onboarding now", "Accelerator Partnerships",
         ["Tramshed Tech — Exclusive Partnership Offered",
          "Barclays Eagle Labs — WeLaunch embedded directly into founder cohort programmes being discussed",
          "Free platform access for cohort founders drives supply and demand simultaneously",
          "Events, speaking and in-person presence at partner accelerator events",
          "Pipeline of founders and service providers already in conversation"]),
        ("03", C_PURPLE, C_YELLOW, "Month 4+ · £20K budget", "Paid Acquisition",
         ["£20K deployed from Month 4, organic foundations proven before paid spend begins",
          "Google Ads and LinkedIn Ads targeting founders actively searching for services",
          "Retargeting against the existing founder waitlist database for warm conversion",
          "Referral flywheel — every satisfied founder and placed candidate becomes an advocate"]),
    ]
    border_colors = [C_PURPLE, C_YELLOW, C_PURPLE]
    badge_text_colors = [C_WHITE, C_WHITE, C_BLACK]
    cw = Inches(4.1)
    for i, (num, border_c, badge_bg, badge_txt, headline, bullets) in enumerate(gtm_cols):
        cx = Inches(0.25) + i * Inches(4.35)
        cy = Inches(1.7)
        ch = Inches(3.9)
        add_rect(slide, cx, cy, cw, ch, fill_color=C_LAVEN)
        add_rect(slide, cx, cy, cw, Pt(5), fill_color=border_c)
        add_textbox(slide, cx+Inches(0.15), cy+Inches(0.1), cw-Inches(0.3), Inches(0.55),
                    num, size=Pt(32), bold=True, color=C_PURPLE)
        add_rect(slide, cx+Inches(0.15), cy+Inches(0.7), Inches(1.5), Inches(0.28),
                 fill_color=badge_bg)
        add_textbox(slide, cx+Inches(0.15), cy+Inches(0.71), Inches(1.5), Inches(0.25),
                    badge_txt, size=Pt(8), bold=True,
                    color=badge_text_colors[i], align=PP_ALIGN.CENTER)
        add_textbox(slide, cx+Inches(0.15), cy+Inches(1.05), cw-Inches(0.3), Inches(0.4),
                    headline, size=Pt(14), bold=True, color=C_BLACK)
        bullet_frame(slide, cx+Inches(0.15), cy+Inches(1.5), cw-Inches(0.3), Inches(2.2),
                     bullets, size=Pt(10), color=C_BLACK)

    # Phased launch plan bar
    bar_y = Inches(5.7)
    add_rect(slide, 0, bar_y, SW, Inches(0.95), fill_color=C_DPURPLE)
    add_rect(slide, Inches(0.2), bar_y+Inches(0.15), Inches(1.5), Inches(0.65),
             fill_color=C_PURPLE)
    add_textbox(slide, Inches(0.2), bar_y+Inches(0.2), Inches(1.5), Inches(0.55),
                "PHASED LAUNCH PLAN", size=Pt(9), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    phases = [
        ("01", "Months 1–3", "Build & Onboard",
         "Platform live. Partnerships formalised. Agency and waitlist activated."),
        ("02", "Months 4–6", "Launch & Activate",
         "First cohorts live. PR launches. Waitlist converted. Paid ads begin."),
        ("03", "Months 7–12", "Scale & Grow",
         "Paid marketing scaling. Awards, events and speaking presence active."),
    ]
    for i, (n, when, title, desc) in enumerate(phases):
        px = Inches(1.9) + i * Inches(3.7)
        add_textbox(slide, px, bar_y+Inches(0.05), Inches(0.35), Inches(0.3),
                    n, size=Pt(13), bold=True, color=C_YELLOW)
        add_textbox(slide, px+Inches(0.4), bar_y+Inches(0.05), Inches(3.0), Inches(0.25),
                    when, size=Pt(10), color=C_WHITE)
        add_textbox(slide, px+Inches(0.4), bar_y+Inches(0.3), Inches(3.0), Inches(0.28),
                    title, size=Pt(11), bold=True, color=C_WHITE)
        add_textbox(slide, px+Inches(0.4), bar_y+Inches(0.58), Inches(3.1), Inches(0.28),
                    desc, size=Pt(9), color=C_WHITE, wrap=True)

    add_textbox(slide, Inches(0.3), SH-Inches(0.55), SW-Inches(0.6), Inches(0.3),
                "The foundations are already in place. This funding accelerates what's already moving.",
                size=Pt(11), bold=True, color=C_BLACK)
    add_yellow_footer(slide)
    return slide


def slide_revenue_model():
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    add_rect(slide, 0, 0, SW, SH, fill_color=C_WHITE)
    add_content_chrome(slide, "REVENUE MODEL")

    add_textbox(slide, Inches(0.3), Inches(0.65), Inches(12), Inches(0.5),
                "Two Revenue Levers.", size=Pt(32), bold=True, color=C_BLACK)
    add_textbox(slide, Inches(0.3), Inches(1.15), Inches(12), Inches(0.4),
                "Simple, transparent and built to scale. Subscription provides recurring baseline, recruitment drives growth.",
                size=Pt(13), bold=True, color=C_BLACK, wrap=True)

    panel_y = Inches(1.65)
    panel_h = Inches(5.0)
    for pi, (bg, border_c, sub, stat, stat_c, label, ctx_bold, ctx_italic,
              hdr_c, hdr_tc, rows) in enumerate([
        (C_LAVEN, C_PURPLE, "Service Provider Subscription", "£149", C_PURPLE,
         "per provider / per month — Monthly Recurring",
         "Market rate: UK SMEs spend £1,250–£3,500/month on lead gen & marketing",
         "Chartered Institute of Marketing, 2025",
         C_PURPLE, C_WHITE,
         [["2026","90","£67,050"],["2027","257","£352,348"],
          ["2028","473","£793,678"],["2029","743","£1,444,529"],["2030","1,013","£2,115,072"]]),
        (C_LAVEN, C_YELLOW, "Recruitment Transaction Fee", "£2,500", C_YELLOW,
         "flat fee per hire — Fixed & Transparent",
         "Market rate: Traditional agencies charge 15–20% of salary — £6K–£8K on a £40K hire",
         "Recruitment & Employment Confederation (REC), 2024",
         C_YELLOW, C_BLACK,
         [["2026","37","£94,500"],["2027","274","£531,563"],
          ["2028","715","£1,511,250"],["2029","1,314","£3,007,500"],["2030","1,962","£4,628,438"]]),
    ]):
        px = Inches(0.2) + pi * Inches(6.65)
        pw = Inches(6.5)
        add_rect(slide, px, panel_y, pw, panel_h, fill_color=bg)
        add_rect(slide, px, panel_y, pw, Pt(5), fill_color=border_c)
        add_textbox(slide, px+Inches(0.2), panel_y+Inches(0.1), pw-Inches(0.4), Inches(0.4),
                    sub, size=Pt(14), bold=True, color=C_BLACK)
        add_textbox(slide, px+Inches(0.2), panel_y+Inches(0.55), pw-Inches(0.4), Inches(0.7),
                    stat, size=Pt(48), bold=True, color=stat_c)
        add_textbox(slide, px+Inches(0.2), panel_y+Inches(1.25), pw-Inches(0.4), Inches(0.35),
                    label, size=Pt(11), color=C_GREY)
        # Context box
        add_rect(slide, px+Inches(0.2), panel_y+Inches(1.65), pw-Inches(0.4), Inches(0.7),
                 fill_color=C_WHITE, line_color=border_c, line_width=Pt(2))
        add_textbox(slide, px+Inches(0.35), panel_y+Inches(1.7), pw-Inches(0.7), Inches(0.35),
                    ctx_bold, size=Pt(10), bold=True, color=C_BLACK, wrap=True)
        add_textbox(slide, px+Inches(0.35), panel_y+Inches(2.05), pw-Inches(0.7), Inches(0.25),
                    ctx_italic, size=Pt(9), italic=True, color=C_GREY)
        # Table
        add_table(slide, px+Inches(0.2), panel_y+Inches(2.5), pw-Inches(0.4), Inches(2.3),
                  ["Year", "Number", "Revenue"], rows,
                  header_fill=hdr_c, header_text=hdr_tc)

    # Footer
    foot_y = SH - Inches(0.65)
    add_rect(slide, 0, foot_y, SW, Inches(0.47), fill_color=C_DPURPLE)
    add_textbox(slide, Inches(0.3), foot_y+Pt(3), SW-Inches(0.6), Inches(0.4),
                "Combined Revenue:  2026: £161,550  |  2027: £883,911  |  2028: £2,304,928  |  2029: £4,452,029  |  2030: £6,743,510",
                size=Pt(11), bold=True, color=C_YELLOW, wrap=True)
    add_yellow_footer(slide)
    return slide


def slide_market():
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    add_rect(slide, 0, 0, SW, SH, fill_color=C_WHITE)
    add_content_chrome(slide, "MARKET OPPORTUNITY")

    add_textbox(slide, Inches(0.3), Inches(0.65), Inches(12), Inches(0.5),
                "A Multi-Billion Pound UK Opportunity.", size=Pt(28), bold=True, color=C_BLACK)
    add_textbox(slide, Inches(0.3), Inches(1.15), Inches(12), Inches(0.4),
                "Founders don't have a shortage of options, they have a shortage of clarity. "
                "WeLaunch connects them to the right people, at the right time.",
                size=Pt(12), color=C_BLACK, wrap=True)

    # Banner
    add_rect(slide, 0, Inches(1.6), SW, Inches(0.55), fill_color=C_DPURPLE)
    txb = slide.shapes.add_textbox(Inches(0.3), Inches(1.64), SW-Inches(0.6), Inches(0.45))
    txb.word_wrap = True
    tf = txb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r1 = p.add_run(); r1.text = "Google & AI returns thousands of results, just like a directory.  "
    r1.font.name = "Calibri"; r1.font.size = Pt(12); r1.font.bold = True; r1.font.color.rgb = C_YELLOW
    r2 = p.add_run()
    r2.text = "WeLaunch returns the right one, cutting through the noise so founders know exactly where to start."
    r2.font.name = "Calibri"; r2.font.size = Pt(12); r2.font.color.rgb = C_WHITE

    # Market cards
    markets = [
        ("Recruitment", "£24B", "IBISWorld, 2025",
         "Fees average 15–20% of salary, with no retention guarantee. Permanent placement agencies only."),
        ("Legal Services", "£26.5B", "ResearchAndMarkets, UK Legal Services Report 2025",
         "Business & commercial law is the legal segment every founder needs from day one."),
        ("Tech & Software", "£33B", "Statista / Netguru, 2025",
         "Finding a reliable developer or CTO-as-a-service is one of the biggest blockers for non-technical founders."),
        ("Digital Marketing", "£24.7B", "IBISWorld, 2026",
         "Founders spend hours googling agencies, getting wildly different quotes with no idea who's right for their stage."),
    ]
    border_alts = [C_PURPLE, C_YELLOW, C_PURPLE, C_YELLOW]
    cw = Inches(3.0)
    for i, (mkt, val, src, body) in enumerate(markets):
        cx = Inches(0.25) + i * Inches(3.25)
        cy = Inches(2.25)
        ch = Inches(2.2)
        add_rect(slide, cx, cy, cw, ch, fill_color=C_LAVEN)
        add_rect(slide, cx, cy, cw, Pt(4), fill_color=border_alts[i])
        add_textbox(slide, cx+Inches(0.1), cy+Inches(0.08), cw-Inches(0.2), Inches(0.35),
                    mkt, size=Pt(12), bold=True, color=C_PURPLE)
        add_textbox(slide, cx+Inches(0.1), cy+Inches(0.45), cw-Inches(0.2), Inches(0.5),
                    val, size=Pt(28), bold=True, color=C_PURPLE)
        add_textbox(slide, cx+Inches(0.1), cy+Inches(0.98), cw-Inches(0.2), Inches(0.25),
                    src, size=Pt(8), italic=True, color=C_GREY)
        add_textbox(slide, cx+Inches(0.1), cy+Inches(1.25), cw-Inches(0.2), Inches(0.85),
                    body, size=Pt(10), color=C_BLACK, wrap=True)

    # Bottom boxes
    box_y = Inches(4.6)
    box_defs = [
        (C_PURPLE, C_WHITE, "Total Addressable Market — ~£108B+",
         "Current, sourced segments across all four markets"),
        (C_LAVEN, C_PURPLE, "Serviceable Addressable Market — £8B",
         "UK VC-backed early-stage startups needing bundled services"),
        (C_YELLOW, C_BLACK, "Serviceable Obtainable Market — £50M",
         "Realistic 3-year target: 0.6% of SAM"),
    ]
    bw = Inches(4.2)
    for i, (bg, tc, h, sub) in enumerate(box_defs):
        bx = Inches(0.25) + i * Inches(4.4)
        add_rect(slide, bx, box_y, bw, Inches(0.85), fill_color=bg)
        add_textbox(slide, bx+Inches(0.15), box_y+Inches(0.05), bw-Inches(0.3), Inches(0.4),
                    h, size=Pt(12), bold=True, color=tc, wrap=True)
        add_textbox(slide, bx+Inches(0.15), box_y+Inches(0.48), bw-Inches(0.3), Inches(0.3),
                    sub, size=Pt(10), color=tc, wrap=True)

    add_textbox(slide, Inches(0.3), Inches(5.6), SW-Inches(0.6), Inches(0.25),
                "Sources: IBISWorld 2025/2026 · ResearchAndMarkets UK Legal Services Report 2025 · "
                "Statista / Netguru 2025 · NatWest / Beauhurst UK Startup Index 2025 · 846,000 new UK companies started in 2024",
                size=Pt(8), italic=True, color=C_GREY, wrap=True)
    add_yellow_footer(slide)
    return slide


def slide_financials_ask():
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    add_rect(slide, 0, 0, SW, SH, fill_color=C_WHITE)
    add_content_chrome(slide, "FINANCIALS & THE ASK")

    add_textbox(slide, Inches(0.3), Inches(0.65), Inches(12), Inches(0.5),
                "The Numbers. The Ask.", size=Pt(32), bold=True, color=C_BLACK)

    # Left panel
    lw = Inches(7.0)
    # Three stat boxes
    stat_defs = [
        (C_YELLOW, C_BLACK, "£6.74M", "Total Revenue by 2030", "Conservative forecast"),
        (C_PURPLE, C_WHITE, "£4.6M", "Recurring Revenue by 2030", "Licence & subscription"),
        (C_LAVEN, C_PURPLE, "£400K", "18–24 Month Runway", "Revenue generating from Month 4"),
    ]
    sw2 = Inches(2.1)
    for i, (bg, tc, big, lbl, sub) in enumerate(stat_defs):
        sx = Inches(0.25) + i * Inches(2.25)
        add_rect(slide, sx, Inches(1.2), sw2, Inches(0.9), fill_color=bg)
        add_textbox(slide, sx+Inches(0.1), Inches(1.23), sw2-Inches(0.2), Inches(0.45),
                    big, size=Pt(26), bold=True, color=tc)
        add_textbox(slide, sx+Inches(0.1), Inches(1.68), sw2-Inches(0.2), Inches(0.25),
                    lbl, size=Pt(9), bold=True, color=tc, wrap=True)
        add_textbox(slide, sx+Inches(0.1), Inches(1.93), sw2-Inches(0.2), Inches(0.2),
                    sub, size=Pt(8), italic=True, color=tc)

    # Financial table
    headers = ["Year", "Total Revenue", "Recruitment", "Licence"]
    rows = [
        ["2026", "£153K", "£95K", "£58K"],
        ["2027", "£884K", "£532K", "£352K"],
        ["2028", "£2.3M", "£1.51M", "£794K"],
        ["2029", "£4.45M", "£3.01M", "£1.44M"],
        ["2030", "£6.74M", "£4.63M", "£2.12M"],
    ]
    add_table(slide, Inches(0.25), Inches(2.25), lw, Inches(2.4), headers, rows)
    add_textbox(slide, Inches(0.25), Inches(4.75), lw, Inches(0.3),
                "100 service providers receive free platform access for the first 3 months to seed the marketplace. "
                "Licence revenue begins Month 4.",
                size=Pt(9), italic=True, color=C_GREY, wrap=True)

    # Right panel — THE ASK
    rx = Inches(7.5)
    rw = Inches(5.6)
    add_rect(slide, rx, Inches(1.15), rw, Inches(5.45), fill_color=C_WHITE,
             line_color=C_PURPLE, line_width=Pt(2))
    add_rect(slide, rx, Inches(1.15), rw, Pt(5), fill_color=C_PURPLE)
    add_textbox(slide, rx+Inches(0.2), Inches(1.2), rw-Inches(0.4), Inches(0.3),
                "THE ASK", size=Pt(10), bold=True, color=C_PURPLE)
    add_textbox(slide, rx+Inches(0.2), Inches(1.55), rw-Inches(0.4), Inches(0.7),
                "£400,000", size=Pt(48), bold=True, color=C_BLACK)

    # Equity / valuation boxes
    eq_y = Inches(2.35)
    add_rect(slide, rx+Inches(0.2), eq_y, Inches(2.5), Inches(0.7), fill_color=C_YELLOW)
    add_textbox(slide, rx+Inches(0.3), eq_y+Inches(0.05), Inches(2.3), Inches(0.35),
                "24%", size=Pt(26), bold=True, color=C_BLACK)
    add_textbox(slide, rx+Inches(0.3), eq_y+Inches(0.42), Inches(2.3), Inches(0.25),
                "Equity Offered", size=Pt(10), color=C_BLACK)

    add_rect(slide, rx+Inches(2.9), eq_y, Inches(2.5), Inches(0.7), fill_color=C_PURPLE)
    add_textbox(slide, rx+Inches(3.0), eq_y+Inches(0.05), Inches(2.3), Inches(0.35),
                "£1.25M", size=Pt(26), bold=True, color=C_WHITE)
    add_textbox(slide, rx+Inches(3.0), eq_y+Inches(0.42), Inches(2.3), Inches(0.25),
                "Pre-Money Valuation", size=Pt(10), color=C_WHITE)

    # SEIS/EIS bar
    add_rect(slide, rx+Inches(0.2), Inches(3.15), rw-Inches(0.4), Inches(0.35),
             fill_color=C_YELLOW)
    add_textbox(slide, rx+Inches(0.2), Inches(3.18), rw-Inches(0.4), Inches(0.28),
                "£250K SEIS eligible  ·  £150K EIS eligible",
                size=Pt(11), bold=True, color=C_BLACK, align=PP_ALIGN.CENTER)

    # Use of funds
    add_textbox(slide, rx+Inches(0.2), Inches(3.6), rw-Inches(0.4), Inches(0.28),
                "USE OF FUNDS", size=Pt(9), bold=True, color=C_PURPLE)
    fund_items = [
        ("Founder Salary", "£70,000"),
        ("Fractional CTO Salary", "£70,000"),
        ("Software Engineer Salary", "£45,000"),
        ("Software Developer Salary", "£55,000"),
        ("Social Media Executive Salary", "£35,000"),
        ("Admin", "£30,000"),
        ("Marketing & GTM Budget", "£60,000"),
        ("Platform Infrastructure & Tech", "£10,000"),
        ("Legal", "£25,000"),
    ]
    for i, (item, val) in enumerate(fund_items):
        fy = Inches(3.95) + i * Inches(0.25)
        add_textbox(slide, rx+Inches(0.2), fy, rw-Inches(1.4), Inches(0.24),
                    item, size=Pt(9), color=C_BLACK)
        add_textbox(slide, rx+rw-Inches(1.1), fy, Inches(0.9), Inches(0.24),
                    val, size=Pt(9), bold=True, color=C_PURPLE, align=PP_ALIGN.RIGHT)
    # Total row
    tot_y = Inches(3.95) + len(fund_items) * Inches(0.25)
    add_rect(slide, rx+Inches(0.1), tot_y, rw-Inches(0.2), Inches(0.3), fill_color=C_PURPLE)
    add_textbox(slide, rx+Inches(0.2), tot_y+Pt(3), rw-Inches(1.4), Inches(0.26),
                "Total", size=Pt(10), bold=True, color=C_WHITE)
    add_textbox(slide, rx+rw-Inches(1.1), tot_y+Pt(3), Inches(0.9), Inches(0.26),
                "£400,000", size=Pt(10), bold=True, color=C_WHITE, align=PP_ALIGN.RIGHT)

    add_yellow_footer(slide)
    return slide


def slide_cashflow():
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    add_rect(slide, 0, 0, SW, SH, fill_color=C_WHITE)
    add_content_chrome(slide, "5-YEAR CASH FLOW")

    add_textbox(slide, Inches(0.3), Inches(0.65), Inches(12), Inches(0.5),
                "5-Year Cash Flow Forecast.", size=Pt(32), bold=True, color=C_BLACK)
    add_textbox(slide, Inches(0.3), Inches(1.15), Inches(12), Inches(0.4),
                "Updated for £400K raise · 100 free provider places for first 3 months · "
                "Licence revenue begins Month 4 · Conservative forecast",
                size=Pt(12), italic=True, color=C_PURPLE)

    headers = ["", "2026", "2027", "2028", "2029", "2030"]
    rows = [
        ["REVENUE", "", "", "", "", ""],
        ["Total Revenue (bold)", "£153K", "£884K", "£2.3M", "£4.45M", "£6.74M"],
        ["Licence Revenue", "£58K", "£352K", "£794K", "£1.44M", "£2.12M"],
        ["Recruitment Revenue", "£95K", "£532K", "£1.51M", "£3.01M", "£4.63M"],
        ["COSTS", "", "", "", "", ""],
        ["Total Costs (bold)", "£400K", "£470K", "£680K", "£910K", "£1.16M"],
        ["People", "£260K", "£420K", "£580K", "£780K", "£1.02M"],
        ["Ops & Other", "£140K", "£50K", "£100K", "£130K", "£140K"],
        ["NET PROFIT/(LOSS)", "(£247K)", "£414K", "£1.62M", "£3.54M", "£5.58M"],
        ["Headcount", "5", "12", "18", "24", "30"],
    ]
    tbl = add_table(slide, Inches(0.25), Inches(1.65), SW-Inches(0.5), Inches(3.4),
                    headers, rows)
    # Style special rows
    section_rows = {"REVENUE": (C_LAVEN, C_PURPLE), "COSTS": (C_LAVEN, C_PURPLE),
                    "NET PROFIT/(LOSS)": (C_DPURPLE, C_YELLOW),
                    "Headcount": (C_LAVEN, C_GREY)}
    bold_rows = {"Total Revenue (bold)", "Total Costs (bold)"}
    for ri, row in enumerate(rows):
        for ci in range(6):
            cell = tbl.cell(ri + 1, ci)
            label = row[0]
            if label in section_rows:
                bg, tc = section_rows[label]
                cell.fill.solid()
                cell.fill.fore_color.rgb = bg
                if cell.text_frame.paragraphs[0].runs:
                    cell.text_frame.paragraphs[0].runs[0].font.color.rgb = tc
                    cell.text_frame.paragraphs[0].runs[0].font.bold = True
            elif label in bold_rows:
                if cell.text_frame.paragraphs[0].runs:
                    cell.text_frame.paragraphs[0].runs[0].font.bold = True
            # Fix display names
            if ci == 0 and label.endswith("(bold)"):
                display = label.replace(" (bold)", "")
                if cell.text_frame.paragraphs[0].runs:
                    cell.text_frame.paragraphs[0].runs[0].text = display

    # Callout boxes
    box_defs = [
        (C_YELLOW, C_BLACK, "£6.74M", "Total Revenue by 2030"),
        (C_PURPLE, C_WHITE, "£2.12M", "Recurring Licence by 2030"),
        (C_GREEN, C_WHITE, "£5.58M", "Net Profit by 2030"),
        (C_DPURPLE, C_WHITE, "3 Months", "Free Provider Period"),
    ]
    bw = Inches(3.0)
    by2 = Inches(5.2)
    for i, (bg, tc, big, lbl) in enumerate(box_defs):
        bx2 = Inches(0.25) + i * Inches(3.22)
        add_rect(slide, bx2, by2, bw, Inches(0.65), fill_color=bg)
        add_textbox(slide, bx2+Inches(0.15), by2+Inches(0.05), bw-Inches(0.3), Inches(0.32),
                    big, size=Pt(22), bold=True, color=tc)
        add_textbox(slide, bx2+Inches(0.15), by2+Inches(0.38), bw-Inches(0.3), Inches(0.22),
                    lbl, size=Pt(10), color=tc)

    add_textbox(slide, Inches(0.3), Inches(6.0), SW-Inches(0.6), Inches(0.3),
                "100 service providers receive 3 months free access to seed the platform · "
                "Licence revenue begins Month 4 · People costs reflect new team structure · Conservative forecast",
                size=Pt(8), italic=True, color=C_GREY, wrap=True)
    add_yellow_footer(slide)
    return slide


def slide_downside():
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    add_rect(slide, 0, 0, SW, SH, fill_color=C_WHITE)
    add_content_chrome(slide, "DOWNSIDE SCENARIO")

    add_textbox(slide, Inches(0.3), Inches(0.65), Inches(12), Inches(0.5),
                "What If Things Don't Go To Plan?", size=Pt(32), bold=True, color=C_BLACK)

    # Banner
    add_rect(slide, 0, Inches(1.2), SW, Inches(0.5), fill_color=C_DPURPLE)
    txb = slide.shapes.add_textbox(Inches(0.3), Inches(1.24), SW-Inches(0.6), Inches(0.42))
    txb.word_wrap = True
    tf = txb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r1 = p.add_run(); r1.text = "Recruitment fees represent ~60% of Y1–Y2 revenue — this is the primary risk.  "
    r1.font.name = "Calibri"; r1.font.size = Pt(11); r1.font.bold = True; r1.font.color.rgb = C_YELLOW
    r2 = p.add_run()
    r2.text = "Stress-tested below: 50% of projected hires in Y1 & Y2, with 25% higher delivery costs."
    r2.font.name = "Calibri"; r2.font.size = Pt(11); r2.font.color.rgb = C_WHITE

    # Left panel
    lw = Inches(6.0)
    add_textbox(slide, Inches(0.3), Inches(1.85), lw, Inches(0.35),
                "Why Delivery Costs Are Low", size=Pt(14), bold=True, color=C_BLACK)
    add_textbox(slide, Inches(0.3), Inches(2.2), lw, Inches(0.25),
                "Addressing the cost of finding & fulfilling recruitment contracts",
                size=Pt(10), italic=True, color=C_GREY)
    items = [
        ("⚙", "Platform-led matchmaking",
         "Candidates come to us, the platform automates matching. No agency sourcing spend required."),
        ("👥", "10,000-strong candidate database",
         "Ready from day one. Built over 10 years. Zero cost to activate."),
        ("🔍", "Founder-led selection",
         "Founders search profiles and shortlist directly, minimal manual intervention required from us."),
        ("✓", "1 Account Manager onboarded",
         "Quality assurance and client support. One hire. Contained cost."),
        ("★", "Led by Katie Fernquest",
         "10 years specialist recruitment expertise. 89% placement retention. Execution risk is mitigated by lived experience."),
    ]
    for i, (icon, bold_t, body_t) in enumerate(items):
        iy = Inches(2.5) + i * Inches(0.82)
        add_rect(slide, Inches(0.3), iy, Inches(0.38), Inches(0.38), fill_color=C_PURPLE)
        add_textbox(slide, Inches(0.3), iy+Pt(2), Inches(0.38), Inches(0.34),
                    icon, size=Pt(14), color=C_WHITE, align=PP_ALIGN.CENTER)
        add_textbox(slide, Inches(0.8), iy, lw-Inches(0.6), Inches(0.3),
                    bold_t, size=Pt(11), bold=True, color=C_BLACK)
        add_textbox(slide, Inches(0.8), iy+Inches(0.32), lw-Inches(0.6), Inches(0.45),
                    body_t, size=Pt(10), color=C_BLACK, wrap=True)

    # Right panel — tables
    rx = Inches(6.5)
    rw = Inches(6.6)
    for ti, (title, rows2) in enumerate([
        ("YEAR 1 (Apr–Dec 2026)",
         [["Recruitment Hires", "38", "19"],
          ["Recruitment Revenue", "£95,000", "£47,500"],
          ["Subscription Revenue", "£67,050", "£40,230"],
          ["Total Revenue", "£162,050", "£87,730"],
          ["Total Costs", "£300,000", "£375,000"],
          ["Net Position", "(£137,950)", "(£287,270)"]]),
        ("YEAR 2 (Jan–Dec 2027)",
         [["Recruitment Hires", "213", "107"],
          ["Recruitment Revenue", "£531,356", "£267,500"],
          ["Subscription Revenue", "£352,348", "£211,408"],
          ["Total Revenue", "£883,704", "£478,908"],
          ["Total Costs", "£450,000", "£562,500"],
          ["Net Position", "£433,704", "(£83,592)"]]),
    ]):
        ty = Inches(1.85) + ti * Inches(2.3)
        add_table(slide, rx, ty, rw, Inches(2.0),
                  [title, "BASE CASE", "BEAR CASE ▼ 50% hires, +25% costs"],
                  rows2)

    # Footer
    foot_y = SH - Inches(0.65)
    add_rect(slide, 0, foot_y, SW, Inches(0.47), fill_color=C_GREEN)
    add_textbox(slide, Inches(0.3), foot_y+Pt(4), SW-Inches(0.6), Inches(0.4),
                "Key finding: Even in the full bear case, the £400K raise sustains the business through both Y1 and Y2 — "
                "£212K remaining after Y1 · £129K remaining after Y2. The business enters Y3 solvent.",
                size=Pt(10), bold=True, color=C_WHITE, wrap=True)
    add_yellow_footer(slide)
    return slide


def slide_exit():
    slide = prs.slides.add_slide(BLANK_LAYOUT)
    add_rect(slide, 0, 0, SW, SH, fill_color=C_WHITE)
    add_content_chrome(slide, "EXIT STRATEGY")

    add_textbox(slide, Inches(0.3), Inches(0.65), Inches(12), Inches(0.5),
                "Built to Build. Built to Exit.", size=Pt(32), bold=True, color=C_BLACK)
    add_textbox(slide, Inches(0.3), Inches(1.15), Inches(12), Inches(0.4),
                "WeLaunch is designed with optionality — multiple credible exit pathways as the platform scales.",
                size=Pt(14), color=C_PURPLE)

    exits = [
        ("Year 3–4", "Strategic Acquisition", "£15M–£30M",
         "LinkedIn, Fiverr, Indeed or a major HR tech platform acquires WeLaunch to gain the three-sided "
         "marketplace model, proprietary matching engine and established UK startup community. "
         "Comparable: Workable acquired for $220M (2022).", "HIGH", C_GREEN),
        ("Year 4–5", "Private Equity Buyout", "£25M–£50M",
         "Platform reaches £8M revenue with strong EBITDA margins. PE house acquires majority stake "
         "to fuel international expansion across EU and US markets. Multiple expansion driven by "
         "recurring SaaS revenue model.", "MEDIUM", C_YELLOW),
        ("Year 5+", "Global Franchise Licensing", "£50M+",
         "WeLaunch OS licensed as a white-label platform to accelerators, VC networks and enterprise "
         "partners globally. Franchise model generates high-margin royalty revenue with minimal capital "
         "deployment. Domain-agnostic expansion.", "HIGH", C_GREEN),
    ]
    cw = Inches(4.1)
    for i, (year, title, ev, body, likelihood, lik_bg) in enumerate(exits):
        cx = Inches(0.25) + i * Inches(4.35)
        cy = Inches(1.65)
        ch = Inches(4.9)
        add_rect(slide, cx, cy, cw, ch, fill_color=C_DPURPLE)
        # Year badge
        add_rect(slide, cx+Inches(0.15), cy+Inches(0.15), Inches(0.9), Inches(0.28),
                 fill_color=C_GREY)
        add_textbox(slide, cx+Inches(0.15), cy+Inches(0.16), Inches(0.9), Inches(0.25),
                    year, size=Pt(9), color=C_WHITE, align=PP_ALIGN.CENTER)
        add_textbox(slide, cx+Inches(0.15), cy+Inches(0.52), cw-Inches(0.3), Inches(0.5),
                    title, size=Pt(18), bold=True, color=C_WHITE)
        # EV pill
        add_rect(slide, cx+Inches(0.15), cy+Inches(1.08), Inches(1.8), Inches(0.32),
                 fill_color=RGBColor(0x5C, 0x35, 0x9E))
        add_textbox(slide, cx+Inches(0.15), cy+Inches(1.1), Inches(1.8), Inches(0.28),
                    ev, size=Pt(11), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
        add_textbox(slide, cx+Inches(0.15), cy+Inches(1.5), cw-Inches(0.3), Inches(2.5),
                    body, size=Pt(10), color=C_WHITE, wrap=True)
        # Likelihood badge
        lik_tc = C_WHITE if lik_bg == C_GREEN else C_BLACK
        add_rect(slide, cx+Inches(0.15), cy+Inches(4.4), Inches(0.9), Inches(0.3),
                 fill_color=lik_bg)
        add_textbox(slide, cx+Inches(0.15), cy+Inches(4.42), Inches(0.9), Inches(0.26),
                    likelihood, size=Pt(9), bold=True, color=lik_tc, align=PP_ALIGN.CENTER)

    # Footer
    foot_y = SH - Inches(0.62)
    add_rect(slide, 0, foot_y, SW, Inches(0.44), fill_color=C_DPURPLE)
    txb = slide.shapes.add_textbox(Inches(0.3), foot_y+Pt(4), SW-Inches(0.6), Inches(0.38))
    txb.word_wrap = True
    tf = txb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r1 = p.add_run(); r1.text = "🔗 Investor horizon:  "
    r1.font.name = "Calibri"; r1.font.size = Pt(10); r1.font.bold = True; r1.font.color.rgb = C_YELLOW
    r2 = p.add_run()
    r2.text = "We are now progressing conversations with aligned investors as we prepare for beta launch and early partner onboarding."
    r2.font.name = "Calibri"; r2.font.size = Pt(10); r2.font.color.rgb = C_WHITE
    add_yellow_footer(slide)
    return slide


# ═══════════════════════════════════════════════════════════════════════════
# BUILD ALL 23 SLIDES
# ═══════════════════════════════════════════════════════════════════════════

slide_fns = [
    ("Chapter 1 Divider",   lambda: chapter_divider("01", "Why We Exist", "Purpose")),
    ("Slide 1 — Cover",     slide_cover),
    ("Slide 2 — Problem",   slide_problem),
    ("Chapter 2 Divider",   lambda: chapter_divider("02", "What We Do", "Description & Business Scope")),
    ("Slide 3 — Solution",  slide_solution),
    ("Slide 4 — How It Works", slide_how_it_works),
    ("Slide 5 — Dashboard", slide_dashboard),
    ("Slide 6 — Biz Stacks", slide_biz_stacks),
    ("Chapter 3 Divider",   lambda: chapter_divider("03", "Key Benefits", "Why People Will Engage")),
    ("Slide 7 — Key Benefits", slide_key_benefits),
    ("Chapter 4 Divider",   lambda: chapter_divider("04", "Point of Difference", "First to Market")),
    ("Slide 8 — Competitive", slide_competitive),
    ("Chapter 5 Divider",   lambda: chapter_divider("05", "Tangible Proof Points", "Team, Traction & Go To Market")),
    ("Slide 9 — Team",      slide_team),
    ("Slide 10 — Traction", slide_traction),
    ("Slide 11 — GTM",      slide_gtm),
    ("Chapter 6 Divider",   lambda: chapter_divider("06", "Financial Predictions", "Revenue, Forecast & Exit")),
    ("Slide 12 — Revenue Model", slide_revenue_model),
    ("Slide 13 — Market",   slide_market),
    ("Slide 14 — Financials & Ask", slide_financials_ask),
    ("Slide 15 — Cash Flow", slide_cashflow),
    ("Slide 16 — Downside", slide_downside),
    ("Slide 17 — Exit",     slide_exit),
]

print(f"Building {len(slide_fns)} slides…")
for i, (name, fn) in enumerate(slide_fns, 1):
    try:
        fn()
        print(f"  [{i:02d}/{len(slide_fns)}] ✓ {name}")
    except Exception as e:
        print(f"  [{i:02d}/{len(slide_fns)}] ✗ {name}: {e}")
        traceback.print_exc()

prs.save(OUT_PATH)
print(f"\n✅ WeLaunch deck saved: {OUT_PATH} — {len(slide_fns)} slides total")
