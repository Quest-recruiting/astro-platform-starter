"""WeLaunch Investor Deck v2 — exactly 16 slides, no chapter dividers."""
import traceback
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

OUT = "/home/user/astro-platform-starter/WeLaunch_Investor_Deck_v2.pptx"

# ── Colours ───────────────────────────────────────────────────────────────
C_PURPLE  = RGBColor(0x7B, 0x2F, 0xBE)
C_YELLOW  = RGBColor(0xF5, 0xC5, 0x18)
C_WHITE   = RGBColor(0xFF, 0xFF, 0xFF)
C_BLACK   = RGBColor(0x1A, 0x1A, 0x1A)
C_LAVEN   = RGBColor(0xED, 0xE7, 0xF6)
C_DPURPLE = RGBColor(0x3D, 0x1A, 0x78)
C_GREY    = RGBColor(0x88, 0x88, 0x88)
C_MIDGREY = RGBColor(0x55, 0x55, 0x55)

SW = Inches(13.33)
SH = Inches(7.5)

prs = Presentation()
prs.slide_width  = SW
prs.slide_height = SH
BLANK = prs.slide_layouts[6]

# ── Primitive helpers ─────────────────────────────────────────────────────

def rect(slide, l, t, w, h, fill=None, line=None, lw=Pt(0)):
    s = slide.shapes.add_shape(1, l, t, w, h)
    s.line.width = lw
    if fill:
        s.fill.solid(); s.fill.fore_color.rgb = fill
    else:
        s.fill.background()
    if line:
        s.line.color.rgb = line
        if lw == Pt(0): s.line.width = Pt(1)
    else:
        s.line.fill.background()
    return s

def tb(slide, l, t, w, h, text, sz=Pt(12), bold=False, italic=False,
       color=C_BLACK, align=PP_ALIGN.LEFT, name="Calibri"):
    box = slide.shapes.add_textbox(l, t, w, h)
    box.word_wrap = True
    tf = box.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = align
    r = p.add_run(); r.text = text
    r.font.name = name; r.font.size = sz
    r.font.bold = bold; r.font.italic = italic
    r.font.color.rgb = color
    return box

def para(tf, text, sz=Pt(12), bold=False, italic=False,
         color=C_BLACK, align=PP_ALIGN.LEFT, space_before=Pt(2)):
    p = tf.add_paragraph(); p.alignment = align; p.space_before = space_before
    r = p.add_run(); r.text = text
    r.font.name = "Calibri"; r.font.size = sz
    r.font.bold = bold; r.font.italic = italic; r.font.color.rgb = color
    return p

def bullets(slide, l, t, w, h, items, sz=Pt(12), color=C_BLACK):
    box = slide.shapes.add_textbox(l, t, w, h)
    box.word_wrap = True; tf = box.text_frame; tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_before = Pt(4)
        r = p.add_run(); r.text = "• " + item
        r.font.name = "Calibri"; r.font.size = sz; r.font.color.rgb = color
    return box

def tbl(slide, l, t, w, h, headers, rows,
        hfill=C_PURPLE, htc=C_WHITE, alt=C_LAVEN):
    nc = len(headers); nr = len(rows) + 1
    t_ = slide.shapes.add_table(nr, nc, l, t, w, h).table
    cw = w // nc
    for i in range(nc): t_.columns[i].width = cw
    for ci, hdr in enumerate(headers):
        c = t_.cell(0, ci); c.fill.solid(); c.fill.fore_color.rgb = hfill
        c.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
        r = c.text_frame.paragraphs[0].add_run(); r.text = hdr
        r.font.bold = True; r.font.size = Pt(10); r.font.color.rgb = htc
        r.font.name = "Calibri"
    for ri, row in enumerate(rows):
        bg = C_WHITE if ri % 2 == 0 else alt
        for ci, val in enumerate(row):
            c = t_.cell(ri+1, ci); c.fill.solid(); c.fill.fore_color.rgb = bg
            c.text_frame.paragraphs[0].alignment = PP_ALIGN.CENTER
            r = c.text_frame.paragraphs[0].add_run(); r.text = str(val)
            r.font.size = Pt(10); r.font.color.rgb = C_BLACK; r.font.name = "Calibri"
    return t_

def chrome(slide, chapter, section_label=None):
    """Standard slide chrome: bg, top labels, bottom strip."""
    rect(slide, 0, 0, SW, SH, fill=C_WHITE)
    # Top-right WeLaunch text
    tb(slide, Inches(11.0), Inches(0.1), Inches(2.2), Inches(0.38),
       "WeLaunch", sz=Pt(16), bold=True, italic=True, color=C_PURPLE,
       align=PP_ALIGN.RIGHT)
    # Top-left chapter indicator
    tb(slide, Inches(0.25), Inches(0.12), Inches(7), Inches(0.32),
       chapter, sz=Pt(9), italic=True, color=C_GREY)
    # Bottom yellow strip
    rect(slide, 0, SH - Pt(18), SW, Pt(18), fill=C_YELLOW)
    # Section pill
    if section_label:
        pill = rect(slide, Inches(0.25), Inches(0.48),
                    Inches(2.8), Inches(0.36), fill=C_PURPLE)
        tb(slide, Inches(0.25), Inches(0.49), Inches(2.8), Inches(0.34),
           section_label.upper(), sz=Pt(9), bold=True, color=C_WHITE,
           align=PP_ALIGN.CENTER)

CONTENT_TOP = Inches(1.0)  # y below chrome elements


# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 1 — COVER
# ═══════════════════════════════════════════════════════════════════════════
def s1_cover():
    slide = prs.slides.add_slide(BLANK)
    chrome(slide, "Chapter 01 — Why We Exist")

    # Large WeLaunch wordmark
    tb(slide, 0, Inches(0.95), SW, Inches(0.7),
       "WeLaunch", sz=Pt(36), bold=True, italic=True,
       color=C_PURPLE, align=PP_ALIGN.CENTER)

    # Headline with mixed colours
    box = slide.shapes.add_textbox(Inches(1), Inches(1.75), Inches(11.33), Inches(1.4))
    box.word_wrap = True; tf = box.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    for txt, clr in [
        ("The platform that connects founders ", C_BLACK),
        ("with the right service providers,", C_PURPLE),
        (" talent and investors in one place.", C_BLACK),
    ]:
        r = p.add_run(); r.text = txt
        r.font.name = "Calibri"; r.font.size = Pt(28)
        r.font.bold = True; r.font.color.rgb = clr

    tb(slide, Inches(1), Inches(3.05), Inches(11.33), Inches(0.45),
       "The right people. The right support. The right time.",
       sz=Pt(18), bold=True, color=C_BLACK, align=PP_ALIGN.CENTER)

    tb(slide, Inches(1), Inches(3.6), Inches(11.33), Inches(0.38),
       "Legal & Compliance  ·  Hiring & Talent  ·  Tech & Product  ·  Marketing & Brand  ·  Investment & Funding",
       sz=Pt(11), italic=True, color=C_MIDGREY, align=PP_ALIGN.CENTER)

    rect(slide, Inches(1.5), Inches(4.1), Inches(10.33), Pt(2), fill=C_LAVEN)

    # Stat row
    stat = slide.shapes.add_textbox(Inches(1), Inches(4.2), Inches(11.33), Inches(0.85))
    stat.word_wrap = True; tf2 = stat.text_frame; tf2.word_wrap = True
    p2 = tf2.paragraphs[0]; p2.alignment = PP_ALIGN.CENTER
    r1 = p2.add_run(); r1.text = "90%"
    r1.font.name = "Calibri"; r1.font.size = Pt(42); r1.font.bold = True; r1.font.color.rgb = C_PURPLE
    r2 = p2.add_run(); r2.text = "  of startups fail and poor execution is the leading cause"
    r2.font.name = "Calibri"; r2.font.size = Pt(22); r2.font.bold = True; r2.font.color.rgb = C_BLACK

    tb(slide, Inches(9.2), Inches(6.85), Inches(3.9), Inches(0.38),
       "we-launch.co.uk  |  Global platform. Welsh-rooted.",
       sz=Pt(10), italic=True, color=C_GREY, align=PP_ALIGN.RIGHT)


# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 2 — THE PROBLEM
# ═══════════════════════════════════════════════════════════════════════════
def s2_problem():
    slide = prs.slides.add_slide(BLANK)
    chrome(slide, "Chapter 01 — Why We Exist", "THE PROBLEM")

    lx, ly, lw = Inches(0.25), Inches(1.0), Inches(7.0)
    tb(slide, lx, ly, lw, Inches(0.75),
       "WeLaunch", sz=Pt(40), bold=True, italic=True, color=C_BLACK)
    tb(slide, lx, ly+Inches(0.85), lw, Inches(0.72),
       "Founders and business owners are forced to navigate a fragmented ecosystem — "
       "wasted time, wasted money and failed execution.",
       sz=Pt(13), color=C_BLACK)
    tb(slide, lx, ly+Inches(1.65), lw, Inches(0.9),
       "Founders are entering one of the hardest journeys of their lives with no map, "
       "no infrastructure, and no trusted starting point. The resources exist but they're "
       "scattered, expensive, and impossible to navigate without the right network.",
       sz=Pt(13), color=C_BLACK)

    # Callout
    rect(slide, lx, ly+Inches(2.65), lw, Inches(1.6), fill=C_LAVEN)
    rect(slide, lx, ly+Inches(2.65), Pt(5), Inches(1.6), fill=C_PURPLE)
    tb(slide, lx+Pt(12), ly+Inches(2.72), lw-Pt(16), Inches(0.38),
       "90% of Startups Fail due to poor execution.", sz=Pt(13), bold=True, color=C_BLACK)
    tb(slide, lx+Pt(12), ly+Inches(3.15), lw-Pt(16), Inches(0.95),
       "The problem isn't ambition, it's the paralysis that sets in when you're staring at "
       "everything you need to build and don't know where to start.", sz=Pt(12), color=C_BLACK)

    # Right cards
    rx = Inches(7.5); cw = Inches(5.6)
    cards = [
        ("£12.6B wasted annually by UK SMEs on poor professional services",
         "Source: UK SME Professional Services Report",
         "They're not making bad decisions on purpose — they just have no reliable way to find the right people."),
        ("23% fail because they hire the wrong team",
         "Source: CB Insights",
         "Not because they didn't care — because they had no reliable way to know who the right hire was."),
        ("Founders burn runway stitching together 10+ disconnected tools",
         "",
         "Every hour spent on the wrong tool is an hour not spent on the product, the customer, or the pitch."),
    ]
    for i, (bold_t, src, body) in enumerate(cards):
        cy = Inches(1.0) + i * Inches(2.1)
        rect(slide, rx, cy, cw, Inches(1.95), fill=C_LAVEN)
        rect(slide, rx, cy, cw, Pt(3), fill=C_PURPLE)
        tb(slide, rx+Inches(0.15), cy+Inches(0.12), cw-Inches(0.3), Inches(0.48),
           bold_t, sz=Pt(12), bold=True, color=C_BLACK)
        off = Inches(0.65)
        if src:
            tb(slide, rx+Inches(0.15), cy+off, cw-Inches(0.3), Inches(0.26),
               src, sz=Pt(9), italic=True, color=C_GREY)
            off += Inches(0.28)
        tb(slide, rx+Inches(0.15), cy+off, cw-Inches(0.3), Inches(0.9),
           body, sz=Pt(11), color=C_BLACK)


# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 3 — THE SOLUTION
# ═══════════════════════════════════════════════════════════════════════════
def s3_solution():
    slide = prs.slides.add_slide(BLANK)
    chrome(slide, "Chapter 02 — What We Do", "THE SOLUTION")

    lx, ly, lw = Inches(0.25), Inches(1.0), Inches(7.0)
    tb(slide, lx, ly, lw, Inches(0.7), "WeLaunch", sz=Pt(40), bold=True, italic=True, color=C_BLACK)
    tb(slide, lx, ly+Inches(0.8), lw, Inches(0.72),
       "The go-to platform for founders and business owners to find the services and people they need to grow. "
       "Less noise, less chaos, vetted providers, transparent pricing.",
       sz=Pt(13), italic=True, color=C_PURPLE)
    tb(slide, lx, ly+Inches(1.62), lw, Inches(0.58),
       "No business exists without people. We connect you with actual humans who can support you "
       "through legal, hiring, grants and investment.", sz=Pt(13), color=C_BLACK)
    tb(slide, lx, ly+Inches(2.3), lw, Inches(0.4),
       "These decisions require human judgement, not anything artificial.", sz=Pt(13), color=C_BLACK)
    rect(slide, lx, ly+Inches(2.82), lw, Inches(1.55), fill=C_LAVEN)
    rect(slide, lx, ly+Inches(2.82), Pt(5), Inches(1.55), fill=C_PURPLE)
    tb(slide, lx+Pt(12), ly+Inches(2.9), lw-Pt(16), Inches(0.36),
       "Not just a platform.", sz=Pt(13), bold=True, color=C_BLACK)
    tb(slide, lx+Pt(12), ly+Inches(3.32), lw-Pt(16), Inches(0.9),
       "An operating system for building a business. The right people, the right tools, and the right support "
       "at every stage, from first idea through to exit.", sz=Pt(12), color=C_BLACK)

    features = [
        ("Ethical AI", "Used to vet and profile service providers, support matching and surface guidance. "
         "The final judgement always stays with a human."),
        ("Human Expertise", "Real experts in their field at every critical decision point. Where the real value is created and delivered."),
        ("Structured Platform", "A structured, transparent platform that works with you from day one through to exit."),
    ]
    rx = Inches(7.5); cw = Inches(5.6)
    for i, (title, body) in enumerate(features):
        cy = Inches(1.0) + i * Inches(2.1)
        rect(slide, rx, cy, cw, Inches(1.95), fill=C_LAVEN)
        rect(slide, rx, cy, cw, Pt(4), fill=C_YELLOW)
        tb(slide, rx+Inches(0.15), cy+Inches(0.15), cw-Inches(0.3), Inches(0.4),
           title, sz=Pt(14), bold=True, color=C_PURPLE)
        tb(slide, rx+Inches(0.15), cy+Inches(0.62), cw-Inches(0.3), Inches(1.15),
           body, sz=Pt(12), color=C_BLACK)


# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 4 — HOW IT WORKS
# ═══════════════════════════════════════════════════════════════════════════
def s4_how():
    slide = prs.slides.add_slide(BLANK)
    chrome(slide, "Chapter 02 — What We Do", "HOW IT WORKS")

    tb(slide, Inches(0.25), Inches(1.0), Inches(12), Inches(0.55),
       "A Three-Sided Platform.", sz=Pt(32), bold=True, color=C_BLACK)
    tb(slide, Inches(0.25), Inches(1.55), Inches(12), Inches(0.45),
       "Connecting founders and business owners, service providers and candidates in one integrated ecosystem.",
       sz=Pt(14), bold=True, color=C_BLACK)

    cw = Inches(4.1); col_y = Inches(2.1); ch = Inches(4.45)
    cols = [
        (Inches(0.25), C_LAVEN, C_PURPLE, "Founders & Business Owners",
         "FREE FOUNDER PROFILE", C_YELLOW, C_BLACK,
         "Platform access is always free. When hiring, a flat £2,500 placement fee applies.", C_PURPLE,
         ["Full access to the platform", "Ethical AI matching engine",
          "Vetted service provider directory", "Candidate search & hiring support",
          "Transparent pricing, no hidden fees"], C_BLACK),
        (Inches(4.62), C_PURPLE, C_YELLOW, "Service Providers",
         "LICENSED ACCESS", C_YELLOW, C_BLACK,
         "Providers pay because WeLaunch delivers clients they would never have found otherwise.", C_WHITE,
         ["Appear as a vetted, verified provider", "Access to pre-qualified, founder-ready clients",
          "Lead generation, replaces costly marketing", "Transparent performance insights",
          "Min 3-month contract at launch", "Transitions to 12-month at Month 6"], C_WHITE),
        (Inches(8.99), C_LAVEN, C_PURPLE, "Candidates",
         "ALWAYS FREE", C_LAVEN, C_PURPLE,
         "Candidates should never pay to access opportunity. Inclusion by design, not by exception.", C_PURPLE,
         ["Opportunities find you, no job board scrolling", "Stay anonymous until you choose to engage",
          "Get matched to roles that fit your stage and skills",
          "No cold applications, no wasted conversations", "Passive visibility, active opportunity"], C_BLACK),
    ]
    for (cx, bg, border_c, header, badge, badge_bg, badge_fg,
         sub, sub_c, bul, bul_c) in cols:
        rect(slide, cx, col_y, cw, ch, fill=bg)
        rect(slide, cx, col_y, cw, Pt(5), fill=border_c)
        hc = C_WHITE if bg == C_PURPLE else C_BLACK
        tb(slide, cx+Inches(0.12), col_y+Inches(0.1), cw-Inches(0.25), Inches(0.4),
           header, sz=Pt(12), bold=True, color=hc)
        rect(slide, cx+Inches(0.12), col_y+Inches(0.55), cw-Inches(0.25), Inches(0.28), fill=badge_bg)
        tb(slide, cx+Inches(0.12), col_y+Inches(0.55), cw-Inches(0.25), Inches(0.28),
           badge, sz=Pt(8), bold=True, color=badge_fg, align=PP_ALIGN.CENTER)
        tb(slide, cx+Inches(0.12), col_y+Inches(0.9), cw-Inches(0.25), Inches(0.58),
           sub, sz=Pt(10), italic=True, color=sub_c)
        bullets(slide, cx+Inches(0.12), col_y+Inches(1.55), cw-Inches(0.25), Inches(2.7),
                bul, sz=Pt(10), color=bul_c)

    # Footer bar
    fy = SH - Inches(0.62)
    rect(slide, 0, fy, SW, Inches(0.44), fill=C_DPURPLE)
    tb(slide, Inches(0.25), fy+Pt(4), SW-Inches(0.5), Inches(0.38),
       "Biz Stacks + WE AI: Our built-in intelligence helps founders identify whether they need a service "
       "provider, a fractional hire or a full-time employee, and connects them with the right match automatically.",
       sz=Pt(9), italic=True, color=C_WHITE)


# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 5 — THE FOUNDER DASHBOARD
# ═══════════════════════════════════════════════════════════════════════════
def s5_dashboard():
    slide = prs.slides.add_slide(BLANK)
    chrome(slide, "Chapter 02 — What We Do", "THE FOUNDER DASHBOARD")

    tb(slide, Inches(0.25), Inches(1.0), Inches(12), Inches(0.5),
       "The Dashboard Is the Retention Engine.", sz=Pt(28), bold=True, color=C_BLACK)
    tb(slide, Inches(0.25), Inches(1.5), Inches(12), Inches(0.42),
       "Founders don't just use WeLaunch to find a provider — they run their startup from it. "
       "This is how WeLaunch becomes indispensable.", sz=Pt(12), color=C_BLACK)

    # Browser frame
    bx, by, bw, bh = Inches(0.2), Inches(2.0), Inches(12.93), Inches(5.1)
    rect(slide, bx, by, bw, bh, fill=RGBColor(0xF5, 0xF5, 0xF5),
         line=RGBColor(0xCC, 0xCC, 0xCC), lw=Pt(1))
    rect(slide, bx, by, bw, Inches(0.32), fill=RGBColor(0xE0, 0xE0, 0xE0))
    for ci, cc in enumerate([RGBColor(0xFF,0x60,0x57), RGBColor(0xFF,0xBD,0x2E), RGBColor(0x28,0xC8,0x41)]):
        rect(slide, bx+Inches(0.1)+ci*Inches(0.26), by+Inches(0.07),
             Inches(0.18), Inches(0.18), fill=cc)
    rect(slide, bx+Inches(1.0), by+Inches(0.06), Inches(8), Inches(0.2),
         fill=C_WHITE, line=RGBColor(0xCC,0xCC,0xCC), lw=Pt(1))
    tb(slide, bx+Inches(1.05), by+Inches(0.07), Inches(7.8), Inches(0.18),
       "app.we-launch.co.uk/dashboard", sz=Pt(8), color=C_GREY)

    # Sidebar
    sb_w = Inches(1.5)
    rect(slide, bx, by+Inches(0.32), sb_w, bh-Inches(0.32), fill=C_PURPLE)
    tb(slide, bx+Inches(0.08), by+Inches(0.38), sb_w-Inches(0.1), Inches(0.38),
       "WeLaunch", sz=Pt(13), bold=True, italic=True, color=C_WHITE)
    nav = ["Dashboard", "WeSource", "WeInvest", "WeBuild", "Biz Stacks", "WeScale"]
    for i, item in enumerate(nav):
        ny = by+Inches(0.9)+i*Inches(0.52)
        if i == 0:
            rect(slide, bx, ny, Pt(4), Inches(0.42), fill=C_YELLOW)
        tb(slide, bx+Inches(0.18), ny+Pt(3), sb_w-Inches(0.2), Inches(0.38),
           item, sz=Pt(10), color=C_YELLOW if i == 0 else C_WHITE)

    # Main area
    mx = bx+sb_w+Inches(0.15); my = by+Inches(0.38)
    mw = bw-sb_w-Inches(0.3)

    # Stage pill + greeting
    rect(slide, mx, my, Inches(0.75), Inches(0.27), fill=C_PURPLE)
    tb(slide, mx, my, Inches(0.75), Inches(0.27),
       "Pre-Seed", sz=Pt(7), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    tb(slide, mx+Inches(0.85), my-Pt(1), Inches(6), Inches(0.35),
       "Good morning, Katie →", sz=Pt(15), bold=True, color=C_BLACK)

    # Health snapshot
    lp_x = mx; lp_y = my+Inches(0.38); lp_w = Inches(3.2); lp_h = Inches(2.0)
    rect(slide, lp_x, lp_y, lp_w, Inches(0.32), fill=C_PURPLE)
    tb(slide, lp_x+Inches(0.08), lp_y+Pt(2), lp_w, Inches(0.28),
       "Startup Health Snapshot", sz=Pt(10), bold=True, color=C_WHITE)
    for i, (k, v) in enumerate([("Stage","Pre-Seed"),("Focus","Hiring + Funding"),
                                  ("Active Providers","3"),("Funding Status","Raising £400K")]):
        hy = lp_y+Inches(0.38)+i*Inches(0.36)
        tb(slide, lp_x+Inches(0.08), hy, lp_w/2-Inches(0.08), Inches(0.32),
           k, sz=Pt(10), bold=True, color=C_BLACK)
        tb(slide, lp_x+lp_w/2, hy, lp_w/2-Inches(0.08), Inches(0.32),
           v, sz=Pt(10), color=C_PURPLE)

    # Active engagements
    ae_y = lp_y+lp_h+Inches(0.08)
    rect(slide, lp_x, ae_y, lp_w, Inches(0.28), fill=C_LAVEN)
    tb(slide, lp_x+Inches(0.08), ae_y+Pt(2), lp_w, Inches(0.24),
       "Active Engagements", sz=Pt(9), bold=True, color=C_PURPLE)
    for i, (name, detail) in enumerate([
        ("Nexus Legal","IP filing — in progress"),
        ("Brand Craft","Brand identity — delivered"),
        ("DevLabs","MVP scoping — week 2 of 4")
    ]):
        ey = ae_y+Inches(0.32)+i*Inches(0.38)
        tb(slide, lp_x+Inches(0.08), ey, lp_w/2, Inches(0.32),
           name, sz=Pt(9), bold=True, color=C_BLACK)
        tb(slide, lp_x+lp_w/2, ey, lp_w/2, Inches(0.32),
           detail, sz=Pt(9), italic=True, color=C_GREY)

    # WE AI panel
    rp_x = mx+Inches(3.4); rp_y = my+Inches(0.38)
    rp_w = mw-Inches(3.55); rp_h = Inches(2.2)
    rect(slide, rp_x, rp_y, rp_w, rp_h, fill=C_YELLOW)
    tb(slide, rp_x+Inches(0.12), rp_y+Inches(0.1), rp_w-Inches(0.25), Inches(0.38),
       "⚡ WE AI — Recommended Next", sz=Pt(12), bold=True, color=C_BLACK)
    tb(slide, rp_x+Inches(0.12), rp_y+Inches(0.52), rp_w-Inches(0.25), Inches(0.27),
       "You've sorted legal and design.", sz=Pt(10), color=C_BLACK)
    tb(slide, rp_x+Inches(0.12), rp_y+Inches(0.82), rp_w-Inches(0.25), Inches(0.75),
       "Founders at your stage typically tackle WeSource next — getting your first hire right "
       "is the most critical decision of the next 6 months.", sz=Pt(10), color=C_BLACK)
    btn = rect(slide, rp_x+Inches(0.12), rp_y+Inches(1.68), rp_w-Inches(0.25), Inches(0.36), fill=C_PURPLE)
    tb(slide, rp_x+Inches(0.12), rp_y+Inches(1.7), rp_w-Inches(0.25), Inches(0.32),
       "Activate WeSource →", sz=Pt(10), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)

    # Progress milestones
    pm_y = rp_y+rp_h+Inches(0.1)
    rect(slide, rp_x, pm_y, rp_w, Inches(1.72), fill=C_WHITE,
         line=C_LAVEN, lw=Pt(1))
    tb(slide, rp_x+Inches(0.1), pm_y+Inches(0.05), rp_w-Inches(0.2), Inches(0.28),
       "Progress Milestones", sz=Pt(10), bold=True, color=C_PURPLE)
    for i, m in enumerate(["✓ Business registered","✓ Brand identity complete",
                             "✓ Legal docs in place","○ First hire sourced","○ Investor deck ready"]):
        mc = C_PURPLE if m.startswith("✓") else C_GREY
        tb(slide, rp_x+Inches(0.1), pm_y+Inches(0.38)+i*Inches(0.25),
           rp_w-Inches(0.2), Inches(0.24), m, sz=Pt(9), color=mc)


# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 6 — BIZ STACKS
# ═══════════════════════════════════════════════════════════════════════════
def s6_bizstacks():
    slide = prs.slides.add_slide(BLANK)
    chrome(slide, "Chapter 02 — What We Do", "BIZ STACKS")

    tb(slide, Inches(0.25), Inches(1.0), Inches(12), Inches(0.52),
       "Biz Stacks.", sz=Pt(32), bold=True, color=C_BLACK)
    tb(slide, Inches(0.25), Inches(1.55), Inches(12), Inches(0.42),
       "You can't build a Tech product without a Tech Stack — so why should you build your business without a Biz Stack?",
       sz=Pt(13), bold=True, color=C_BLACK)
    tb(slide, Inches(0.25), Inches(2.0), Inches(12), Inches(0.35),
       "A starting point, not a ceiling. Every stack is fully customisable — mix, match or go standalone, examples below.",
       sz=Pt(11), italic=True, color=C_MIDGREY)

    cw = Inches(3.1)
    cards = [
        (C_WHITE, C_PURPLE, None, "Foundation / Pre-Seed", "Entry Stack",
         "Everything needed to officially launch your startup",
         ["Business registration (Ltd/LLP)","Domain & professional email",
          "Social handles secured","Landing page website",
          "Basic branding package","HMRC registration"]),
        (C_PURPLE, C_PURPLE, "Most Popular", "Pre-Seed – Seed", "Launch Stack",
         "Build momentum with professional infrastructure",
         ["Everything in Entry Stack","MVP development planning",
          "Full brand identity design","Professional website (5–10 pages)",
          "Investor pitch deck template","Legal documents (T&Cs, Privacy)"]),
        (C_WHITE, C_PURPLE, None, "Series A Ready", "Scale Stack",
         "Scale with confidence and professional support",
         ["Everything in Launch Stack","Full product/MVP development",
          "Technical architecture review","10+ strategic hires placed",
          "Series A pitch preparation","Financial modelling & projections"]),
        (C_WHITE, C_PURPLE, None, "Series A+", "Growth Stack",
         "Enterprise-grade infrastructure for hypergrowth",
         ["Everything in Scale Stack","Advanced technical scaling",
          "Executive team building","International expansion support",
          "Advanced fundraising strategy","Board advisory support"]),
    ]
    for i, (bg, border_c, badge, label, title, subtitle, bul) in enumerate(cards):
        cx = Inches(0.18) + i * Inches(3.28); cy = Inches(2.45); ch = Inches(4.55)
        rect(slide, cx, cy, cw, ch, fill=bg, line=border_c, lw=Pt(2))
        off = Inches(0.1)
        if badge:
            rect(slide, cx, cy, cw, Inches(0.28), fill=C_YELLOW)
            tb(slide, cx, cy+Pt(2), cw, Inches(0.26),
               badge, sz=Pt(9), bold=True, color=C_BLACK, align=PP_ALIGN.CENTER)
            off = Inches(0.35)
        tc = C_WHITE if bg == C_PURPLE else C_GREY
        tc2 = C_WHITE if bg == C_PURPLE else C_BLACK
        tb(slide, cx+Inches(0.12), cy+off, cw-Inches(0.25), Inches(0.28),
           label, sz=Pt(9), color=tc)
        tb(slide, cx+Inches(0.12), cy+off+Inches(0.3), cw-Inches(0.25), Inches(0.42),
           title, sz=Pt(15), bold=True, color=tc2)
        tb(slide, cx+Inches(0.12), cy+off+Inches(0.76), cw-Inches(0.25), Inches(0.55),
           subtitle, sz=Pt(10), color=tc)
        div_c = RGBColor(0x5B, 0x2F, 0x9E) if bg == C_PURPLE else C_LAVEN
        rect(slide, cx+Inches(0.12), cy+off+Inches(1.38), cw-Inches(0.25), Pt(1), fill=div_c)
        bullets(slide, cx+Inches(0.12), cy+off+Inches(1.5), cw-Inches(0.25), Inches(2.9),
                bul, sz=Pt(10), color=tc2)

    rect(slide, 0, SH-Inches(0.56), SW, Inches(0.38), fill=C_LAVEN)
    tb(slide, Inches(0.25), SH-Inches(0.54), SW-Inches(0.5), Inches(0.34),
       "Every stack includes WE AI and pre-vetted service providers. Biz Stacks are not compulsory — "
       "founders can opt for standalone services at any time. Always flexible.",
       sz=Pt(9), italic=True, color=C_MIDGREY)


# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 7 — KEY BENEFITS
# ═══════════════════════════════════════════════════════════════════════════
def s7_benefits():
    slide = prs.slides.add_slide(BLANK)
    chrome(slide, "Chapter 03 — Key Benefits", "KEY BENEFITS")

    tb(slide, Inches(0.25), Inches(1.0), Inches(12), Inches(0.55),
       "Why Founders, Providers and Candidates Choose WeLaunch.", sz=Pt(28), bold=True, color=C_BLACK)
    tb(slide, Inches(0.25), Inches(1.58), Inches(12), Inches(0.38),
       "One platform. Three audiences. Clear value for each.", sz=Pt(14), color=C_PURPLE)

    cw = Inches(4.1)
    col_defs = [
        (Inches(0.25), C_LAVEN, C_PURPLE, "For Founders", C_PURPLE, C_BLACK,
         ["Save weeks of research — vetted providers found in minutes, not months",
          "One platform replaces 10+ disconnected tools",
          "Stage-specific guidance so you always know what to do next",
          "AI matching means the right person finds you",
          "Free to access — you only pay when you hire"]),
        (Inches(4.62), C_PURPLE, C_YELLOW, "For Service Providers", C_WHITE, C_WHITE,
         ["Direct access to pre-qualified, founder-ready clients",
          "Replaces costly marketing and cold outreach spend",
          "Transparent performance insights",
          "Vetted and verified status builds instant credibility",
          "Predictable pipeline from day one"]),
        (Inches(8.99), C_LAVEN, C_PURPLE, "For Candidates", C_PURPLE, C_BLACK,
         ["Opportunities find you — no job board scrolling",
          "Stay anonymous until you choose to engage",
          "Matched to roles that fit your skills and stage",
          "No cold applications, no wasted conversations",
          "Always free — inclusion by design, not by exception"]),
    ]
    for (cx, bg, border_c, header, hc, bc, bul) in col_defs:
        cy = Inches(2.05); ch = Inches(5.05)
        rect(slide, cx, cy, cw, ch, fill=bg)
        rect(slide, cx, cy, cw, Pt(5), fill=border_c)
        tb(slide, cx+Inches(0.15), cy+Inches(0.15), cw-Inches(0.3), Inches(0.4),
           header, sz=Pt(14), bold=True, color=hc)
        bullets(slide, cx+Inches(0.15), cy+Inches(0.65), cw-Inches(0.3), Inches(4.1),
                bul, sz=Pt(12), color=bc)


# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 8 — COMPETITIVE LANDSCAPE
# ═══════════════════════════════════════════════════════════════════════════
def s8_competitive():
    slide = prs.slides.add_slide(BLANK)
    chrome(slide, "Chapter 04 — Point of Difference", "COMPETITIVE LANDSCAPE")

    tb(slide, Inches(0.25), Inches(1.0), Inches(12), Inches(0.52),
       "No One Does What We Do.", sz=Pt(32), bold=True, color=C_BLACK)
    tb(slide, Inches(0.25), Inches(1.55), Inches(12), Inches(0.42),
       "WeLaunch is the only platform covering all six dimensions — "
       "connecting founders, providers, investors and candidates in a single ecosystem.",
       sz=Pt(14), color=C_BLACK)

    headers = ["Platform", "Talent", "Investors", "Services", "Comparison", "AI Agent", "Education"]
    rows = [
        ["LinkedIn",   "✓", "✗", "✗", "✗", "✗", "✗"],
        ["Crunchbase", "✗", "✓", "✗", "✗", "✗", "✗"],
        ["UpWork",     "✓", "✗", "✗", "✗", "✗", "✗"],
        ["Fiverr",     "✗", "✗", "✓", "✗", "✗", "✗"],
        ["WeLaunch",   "✓", "✓", "✓", "✓", "✓", "✓"],
    ]
    t_ = tbl(slide, Inches(0.25), Inches(2.1), SW-Inches(0.5), Inches(3.2),
             headers, rows)
    for ci in range(7):
        c = t_.cell(5, ci); c.fill.solid(); c.fill.fore_color.rgb = C_PURPLE
        if c.text_frame.paragraphs[0].runs:
            c.text_frame.paragraphs[0].runs[0].font.color.rgb = C_WHITE
            c.text_frame.paragraphs[0].runs[0].font.bold = True
    for ri in range(1, 5):
        for ci in range(1, 7):
            c = t_.cell(ri, ci)
            if c.text_frame.paragraphs[0].runs:
                v = c.text_frame.paragraphs[0].runs[0].text
                c.text_frame.paragraphs[0].runs[0].font.color.rgb = \
                    RGBColor(0x1A, 0x8A, 0x1A) if v == "✓" else RGBColor(0xCC, 0x00, 0x00)

    foot_y = Inches(5.45)
    rect(slide, 0, foot_y, SW, Inches(0.6), fill=C_YELLOW)
    tb(slide, Inches(0.25), foot_y+Inches(0.1), SW-Inches(0.5), Inches(0.42),
       "🔗 WeLaunch is the only platform that covers all six dimensions, "
       "connecting founders, providers, investors and candidates in a single ecosystem.",
       sz=Pt(12), bold=True, color=C_BLACK)


# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 9 — THE TEAM
# ═══════════════════════════════════════════════════════════════════════════
def s9_team():
    slide = prs.slides.add_slide(BLANK)
    chrome(slide, "Chapter 05 — Tangible Proof Points", "THE TEAM")

    tb(slide, Inches(0.25), Inches(1.0), Inches(12), Inches(0.5),
       "Why We Will Deliver.", sz=Pt(32), bold=True, color=C_BLACK)
    tb(slide, Inches(0.25), Inches(1.52), Inches(12), Inches(0.38),
       "A team with lived experience of the exact problem WeLaunch solves.",
       sz=Pt(14), color=C_PURPLE)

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
    for i, (name, role, _, bul) in enumerate(members):
        cx = Inches(0.25)+i*Inches(4.37); cy = Inches(2.0); ch = Inches(4.6)
        rect(slide, cx, cy, cw, ch, fill=C_LAVEN)
        rect(slide, cx, cy, cw, Pt(5), fill=border_colors[i])
        tb(slide, cx+Inches(0.15), cy+Inches(0.15), cw-Inches(0.3), Inches(0.4),
           name, sz=Pt(15), bold=True, color=C_BLACK)
        tb(slide, cx+Inches(0.15), cy+Inches(0.6), cw-Inches(0.3), Inches(0.35),
           role, sz=Pt(12), italic=True, color=C_PURPLE)
        bullets(slide, cx+Inches(0.15), cy+Inches(1.05), cw-Inches(0.3), Inches(3.35),
                bul, sz=Pt(10), color=C_BLACK)

    fy = SH-Inches(0.65)
    rect(slide, 0, fy, SW, Inches(0.47), fill=C_DPURPLE)
    tb(slide, Inches(0.25), fy+Pt(4), SW-Inches(0.5), Inches(0.4),
       "MVP nearing completion  ·  Beta launch targeted June 2026  ·  Early traction: founders & service providers now onboarding"
       "   |   Next hires: Software Engineer  ·  Software Developer  ·  Social Media Executive",
       sz=Pt(9), italic=True, color=C_YELLOW)


# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 10 — EARLY TRACTION
# ═══════════════════════════════════════════════════════════════════════════
def s10_traction():
    slide = prs.slides.add_slide(BLANK)
    chrome(slide, "Chapter 05 — Tangible Proof Points", "EARLY TRACTION")

    tb(slide, Inches(0.25), Inches(1.0), Inches(12), Inches(0.5),
       "The Ecosystem Is Already Paying Attention.", sz=Pt(28), bold=True, color=C_BLACK)
    tb(slide, Inches(0.25), Inches(1.52), Inches(12), Inches(0.38),
       "Genuine interest from ecosystem partners, investors and strategic collaborators — "
       "before a single pound of investment has been raised.", sz=Pt(12), color=C_BLACK)

    cols = [
        (C_PURPLE, "ECOSYSTEM PARTNERS",
         [("PARTNERSHIP","Chris Skinner","Chief Executive Officer · FinTech Wales",
           "Keen to roll WeLaunch across UK accelerator programmes, national reach and network.",False),
          ("EXCLUSIVE PARTNERSHIP","Sophie Webber & Lizzie Williams",
           "Head of Ventures & Head of Partnerships · Tramshed Tech",
           "Active exclusive partnership conversations. Louise Harris MBE also engaged.",False),
          ("PARTNERSHIP","Sarah Williams","Chief Executive Officer · FinTech Wales",
           "Something the startup ecosystem has been missing. Sharing deck with their portfolio.",False)]),
        (C_PURPLE, "INVESTMENT & CAPITAL",
         [("INVESTMENT INTEREST","Angel Invest Wales","200+ active investors · Investment Network",
           "Profile live. Actively sharing pitch deck across their portfolio of 200+ investors.",False),
          ("INVESTMENT INTEREST","Women Angels Wales","Investment Network",
           "Invited to pitch. Introduction made by Belinda Houghton who expressed personal interest.",False),
          ("__CALLOUT__","","","",False)]),
        (C_DPURPLE, "STRATEGIC & COMMERCIAL",
         [("JOINT VENTURE","Kevin Smith","Founder (exited founder of Credas) · Venture Comet",
           "Originally explored a joint venture. Now keen to explore taking businesses to exit together.",True),
          ("STRATEGIC SUPPORT","Alexis Labone","Group GenAI Principal · Admiral Group",
           "Recognises the gap in the market. Open to supporting WeLaunch with AI functionality.",True),
          ("EARLY VALIDATION","Alacrity Foundation",
           "Early validation — pre-build · Graduate Startup Programme",
           "Approached to purchase the business plan for their team to build — 12+ months before launch.",True)]),
    ]
    cw = Inches(4.1)
    for ci, (hdr_bg, hdr_txt, cards) in enumerate(cols):
        cx = Inches(0.25)+ci*Inches(4.37)
        rect(slide, cx, Inches(2.0), cw, Inches(0.35), fill=hdr_bg)
        tb(slide, cx+Inches(0.1), Inches(2.02), cw-Inches(0.2), Inches(0.3),
           hdr_txt, sz=Pt(10), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
        for j, (badge, name, role, body, dark_bg) in enumerate(cards):
            cy2 = Inches(2.42)+j*Inches(1.62)
            if badge == "__CALLOUT__":
                rect(slide, cx, cy2, cw, Inches(1.5), fill=C_YELLOW)
                tb(slide, cx+Inches(0.1), cy2+Inches(0.1), cw-Inches(0.2), Inches(0.65),
                   "200+", sz=Pt(42), bold=True, color=C_BLACK, align=PP_ALIGN.CENTER)
                tb(slide, cx+Inches(0.1), cy2+Inches(0.82), cw-Inches(0.2), Inches(0.52),
                   "Investors actively receiving the WeLaunch pitch deck",
                   sz=Pt(10), bold=True, color=C_BLACK, align=PP_ALIGN.CENTER)
                continue
            card_bg = C_DPURPLE if dark_bg else C_LAVEN
            nc = C_WHITE if dark_bg else C_BLACK
            rc = C_YELLOW if dark_bg else C_PURPLE
            rect(slide, cx, cy2, cw, Inches(1.55), fill=card_bg)
            rect(slide, cx+Inches(0.1), cy2+Inches(0.07), Inches(1.6), Inches(0.23), fill=hdr_bg)
            tb(slide, cx+Inches(0.1), cy2+Inches(0.08), Inches(1.6), Inches(0.2),
               badge, sz=Pt(7), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
            tb(slide, cx+Inches(0.1), cy2+Inches(0.36), cw-Inches(0.2), Inches(0.28),
               name, sz=Pt(11), bold=True, color=nc)
            tb(slide, cx+Inches(0.1), cy2+Inches(0.65), cw-Inches(0.2), Inches(0.28),
               role, sz=Pt(9), italic=True, color=rc)
            tb(slide, cx+Inches(0.1), cy2+Inches(0.95), cw-Inches(0.2), Inches(0.52),
               body, sz=Pt(9), color=nc)

    fy = SH-Inches(0.62)
    rect(slide, 0, fy, SW, Inches(0.44), fill=C_DPURPLE)
    tb(slide, Inches(0.25), fy+Pt(4), SW-Inches(0.5), Inches(0.38),
       "8 organisations and individuals have expressed genuine interest across partnership, "
       "investment and strategic collaboration — before a single pound of external investment has been raised.",
       sz=Pt(9), bold=True, color=C_WHITE)


# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 11 — GO TO MARKET
# ═══════════════════════════════════════════════════════════════════════════
def s11_gtm():
    slide = prs.slides.add_slide(BLANK)
    chrome(slide, "Chapter 05 — Tangible Proof Points", "GO TO MARKET")

    tb(slide, Inches(0.25), Inches(1.0), Inches(12), Inches(0.5),
       "Execution Ready. How We Grow.", sz=Pt(32), bold=True, color=C_BLACK)
    tb(slide, Inches(0.25), Inches(1.52), Inches(12), Inches(0.42),
       "Three channels working in parallel from day one — partnerships secured, audience built, plan already in motion. "
       "We are not waiting for funding to start.", sz=Pt(12), color=C_BLACK)

    cols_data = [
        (C_PURPLE, C_PURPLE, "Founder waitlist live", C_WHITE, "01", "Organic & Social",
         ["Katie's personal LinkedIn audience of 25,000 founders, providers and candidates — immediate warm launch base",
          "Founder waitlist already live and converting",
          "Full content strategy across all channels active from day one",
          "UK-wide press & media coverage led by Blanche Sainsbury (NED)",
          "Awards strategy live — shortlisted for UK Digital Start-Up of the Year"]),
        (C_YELLOW, C_PURPLE, "Onboarding now", C_WHITE, "02", "Accelerator Partnerships",
         ["Tramshed Tech — Exclusive Partnership Offered",
          "Barclays Eagle Labs — WeLaunch embedded directly into founder cohort programmes being discussed",
          "Free platform access for cohort founders drives supply and demand simultaneously",
          "Events, speaking and in-person presence at partner accelerator events",
          "Pipeline of founders and service providers already in conversation"]),
        (C_PURPLE, C_YELLOW, "Month 4+ · £20K budget", C_BLACK, "03", "Paid Acquisition",
         ["£20K deployed from Month 4, organic foundations proven before paid spend begins",
          "Google Ads and LinkedIn Ads targeting founders actively searching for services",
          "Retargeting against existing founder waitlist database for warm conversion",
          "Referral flywheel — every satisfied founder and placed candidate becomes an advocate"]),
    ]
    border_colors = [C_PURPLE, C_YELLOW, C_PURPLE]
    cw = Inches(4.1)
    for i, (badge_bg, border_c, badge_txt, badge_tc, num, headline, bul) in enumerate(cols_data):
        cx = Inches(0.25)+i*Inches(4.37); cy = Inches(2.05); ch = Inches(3.75)
        rect(slide, cx, cy, cw, ch, fill=C_LAVEN)
        rect(slide, cx, cy, cw, Pt(5), fill=border_colors[i])
        tb(slide, cx+Inches(0.15), cy+Inches(0.08), cw-Inches(0.3), Inches(0.52),
           num, sz=Pt(32), bold=True, color=C_PURPLE)
        rect(slide, cx+Inches(0.15), cy+Inches(0.65), Inches(1.6), Inches(0.26), fill=badge_bg)
        tb(slide, cx+Inches(0.15), cy+Inches(0.66), Inches(1.6), Inches(0.24),
           badge_txt, sz=Pt(8), bold=True, color=badge_tc, align=PP_ALIGN.CENTER)
        tb(slide, cx+Inches(0.15), cy+Inches(1.0), cw-Inches(0.3), Inches(0.38),
           headline, sz=Pt(13), bold=True, color=C_BLACK)
        bullets(slide, cx+Inches(0.15), cy+Inches(1.45), cw-Inches(0.3), Inches(2.1),
                bul, sz=Pt(10), color=C_BLACK)

    # Phased bar
    bar_y = Inches(5.9)
    rect(slide, 0, bar_y, SW, Inches(0.9), fill=C_DPURPLE)
    rect(slide, Inches(0.18), bar_y+Inches(0.12), Inches(1.6), Inches(0.65), fill=C_PURPLE)
    tb(slide, Inches(0.18), bar_y+Inches(0.2), Inches(1.6), Inches(0.52),
       "PHASED\nLAUNCH PLAN", sz=Pt(8), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
    phases = [
        ("01","Months 1–3","Build & Onboard","Platform live. Partnerships formalised. Agency and waitlist activated."),
        ("02","Months 4–6","Launch & Activate","First cohorts live. PR launches. Waitlist converted. Paid ads begin."),
        ("03","Months 7–12","Scale & Grow","Paid marketing scaling. Awards, events and speaking presence active."),
    ]
    for i, (n, when, title, desc) in enumerate(phases):
        px = Inches(1.95)+i*Inches(3.7)
        tb(slide, px, bar_y+Inches(0.04), Inches(0.32), Inches(0.28),
           n, sz=Pt(12), bold=True, color=C_YELLOW)
        tb(slide, px+Inches(0.38), bar_y+Inches(0.04), Inches(3.0), Inches(0.24),
           when, sz=Pt(9), color=C_WHITE)
        tb(slide, px+Inches(0.38), bar_y+Inches(0.28), Inches(3.0), Inches(0.26),
           title, sz=Pt(10), bold=True, color=C_WHITE)
        tb(slide, px+Inches(0.38), bar_y+Inches(0.54), Inches(3.2), Inches(0.26),
           desc, sz=Pt(9), color=C_WHITE)


# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 12 — REVENUE MODEL
# ═══════════════════════════════════════════════════════════════════════════
def s12_revenue():
    slide = prs.slides.add_slide(BLANK)
    chrome(slide, "Chapter 06 — Financial Predictions", "REVENUE MODEL")

    tb(slide, Inches(0.25), Inches(1.0), Inches(12), Inches(0.5),
       "Two Revenue Levers.", sz=Pt(32), bold=True, color=C_BLACK)
    tb(slide, Inches(0.25), Inches(1.52), Inches(12), Inches(0.4),
       "Simple, transparent and built to scale. Subscription provides recurring baseline, recruitment drives growth.",
       sz=Pt(13), bold=True, color=C_BLACK)

    for pi, (border_c, sub, stat, stat_c, lbl, ctx_b, ctx_i, h_fill, h_tc, rows2) in enumerate([
        (C_PURPLE, "Service Provider Subscription", "£149", C_PURPLE,
         "per provider / per month — Monthly Recurring",
         "Market rate: UK SMEs spend £1,250–£3,500/month on lead gen & marketing",
         "Chartered Institute of Marketing, 2025",
         C_PURPLE, C_WHITE,
         [["2026","90","£67,050"],["2027","257","£352,348"],["2028","473","£793,678"],
          ["2029","743","£1,444,529"],["2030","1,013","£2,115,072"]]),
        (C_YELLOW, "Recruitment Transaction Fee", "£2,500", C_YELLOW,
         "flat fee per hire — Fixed & Transparent",
         "Market rate: Traditional agencies charge 15–20% of salary — £6K–£8K on a £40K hire",
         "Recruitment & Employment Confederation (REC), 2024",
         C_YELLOW, C_BLACK,
         [["2026","37","£94,500"],["2027","274","£531,563"],["2028","715","£1,511,250"],
          ["2029","1,314","£3,007,500"],["2030","1,962","£4,628,438"]]),
    ]):
        px = Inches(0.18)+pi*Inches(6.67); pw = Inches(6.5); py = Inches(2.0); ph = Inches(5.0)
        rect(slide, px, py, pw, ph, fill=C_LAVEN)
        rect(slide, px, py, pw, Pt(5), fill=border_c)
        tb(slide, px+Inches(0.18), py+Inches(0.12), pw-Inches(0.36), Inches(0.38),
           sub, sz=Pt(13), bold=True, color=C_BLACK)
        tb(slide, px+Inches(0.18), py+Inches(0.55), pw-Inches(0.36), Inches(0.65),
           stat, sz=Pt(44), bold=True, color=stat_c)
        tb(slide, px+Inches(0.18), py+Inches(1.22), pw-Inches(0.36), Inches(0.32),
           lbl, sz=Pt(11), color=C_GREY)
        rect(slide, px+Inches(0.18), py+Inches(1.6), pw-Inches(0.36), Inches(0.72),
             fill=C_WHITE, line=border_c, lw=Pt(2))
        tb(slide, px+Inches(0.32), py+Inches(1.65), pw-Inches(0.65), Inches(0.36),
           ctx_b, sz=Pt(10), bold=True, color=C_BLACK)
        tb(slide, px+Inches(0.32), py+Inches(2.02), pw-Inches(0.65), Inches(0.24),
           ctx_i, sz=Pt(9), italic=True, color=C_GREY)
        tbl(slide, px+Inches(0.18), py+Inches(2.42), pw-Inches(0.36), Inches(2.3),
            ["Year","Number","Revenue"], rows2, hfill=h_fill, htc=h_tc)

    fy = SH-Inches(0.6)
    rect(slide, 0, fy, SW, Inches(0.42), fill=C_DPURPLE)
    tb(slide, Inches(0.25), fy+Pt(4), SW-Inches(0.5), Inches(0.36),
       "Combined Revenue:  2026: £161,550  |  2027: £883,911  |  2028: £2,304,928  |  2029: £4,452,029  |  2030: £6,743,510",
       sz=Pt(11), bold=True, color=C_YELLOW)


# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 13 — MARKET OPPORTUNITY
# ═══════════════════════════════════════════════════════════════════════════
def s13_market():
    slide = prs.slides.add_slide(BLANK)
    chrome(slide, "Chapter 06 — Financial Predictions", "MARKET OPPORTUNITY")

    tb(slide, Inches(0.25), Inches(1.0), Inches(12), Inches(0.5),
       "A Multi-Billion Pound UK Opportunity.", sz=Pt(28), bold=True, color=C_BLACK)
    tb(slide, Inches(0.25), Inches(1.52), Inches(12), Inches(0.38),
       "Founders don't have a shortage of options — they have a shortage of clarity. "
       "WeLaunch connects them to the right people, at the right time.", sz=Pt(12), color=C_BLACK)

    rect(slide, 0, Inches(2.0), SW, Inches(0.52), fill=C_DPURPLE)
    box = slide.shapes.add_textbox(Inches(0.25), Inches(2.04), SW-Inches(0.5), Inches(0.44))
    box.word_wrap = True; tf = box.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]
    r1 = p.add_run(); r1.text = "Google & AI returns thousands of results, just like a directory.  "
    r1.font.name = "Calibri"; r1.font.size = Pt(11); r1.font.bold = True; r1.font.color.rgb = C_YELLOW
    r2 = p.add_run()
    r2.text = "WeLaunch returns the right one — cutting through the noise so founders know exactly where to start."
    r2.font.name = "Calibri"; r2.font.size = Pt(11); r2.font.color.rgb = C_WHITE

    markets = [
        ("Recruitment","(Permanent Placement Only)","£24B","IBISWorld, 2025",
         "Fees average 15–20% of salary, with no retention guarantee. Permanent placement agencies only."),
        ("Legal Services","(Business & Commercial Law)","£26.5B","ResearchAndMarkets, 2025",
         "Business & commercial law is the legal segment every founder needs from day one — 51% of the UK's £51.9B legal market."),
        ("Tech & Software","","£33B","Statista / Netguru, 2025",
         "Finding a reliable developer or CTO-as-a-service is one of the biggest blockers for non-technical founders."),
        ("Digital Marketing","(Agency Market)","£24.7B","IBISWorld, 2026",
         "Founders spend hours googling agencies, getting wildly different quotes with no idea who's right for their stage."),
    ]
    border_alts = [C_PURPLE, C_YELLOW, C_PURPLE, C_YELLOW]
    cw = Inches(3.1)
    for i, (mkt, sub_i, val, src, body) in enumerate(markets):
        cx = Inches(0.18)+i*Inches(3.28); cy = Inches(2.62); ch = Inches(2.25)
        rect(slide, cx, cy, cw, ch, fill=C_LAVEN)
        rect(slide, cx, cy, cw, Pt(4), fill=border_alts[i])
        tb(slide, cx+Inches(0.1), cy+Inches(0.08), cw-Inches(0.2), Inches(0.3),
           mkt+(f" {sub_i}" if sub_i else ""), sz=Pt(11), bold=True, color=C_PURPLE)
        tb(slide, cx+Inches(0.1), cy+Inches(0.42), cw-Inches(0.2), Inches(0.48),
           val, sz=Pt(28), bold=True, color=C_PURPLE)
        tb(slide, cx+Inches(0.1), cy+Inches(0.94), cw-Inches(0.2), Inches(0.24),
           src, sz=Pt(8), italic=True, color=C_GREY)
        tb(slide, cx+Inches(0.1), cy+Inches(1.2), cw-Inches(0.2), Inches(0.92),
           body, sz=Pt(9), color=C_BLACK)

    box_defs = [
        (C_PURPLE, C_WHITE, "Total Addressable Market — ~£108B+", "Current, sourced segments across all four markets"),
        (C_LAVEN, C_PURPLE, "Serviceable Addressable Market — £8B", "UK VC-backed early-stage startups needing bundled services"),
        (C_YELLOW, C_BLACK, "Serviceable Obtainable Market — £50M", "Realistic 3-year target: 0.6% of SAM"),
    ]
    bw = Inches(4.22)
    for i, (bg, tc, h, sub) in enumerate(box_defs):
        bx = Inches(0.18)+i*Inches(4.45)
        by = Inches(4.98)
        rect(slide, bx, by, bw, Inches(0.82), fill=bg)
        tb(slide, bx+Inches(0.15), by+Inches(0.05), bw-Inches(0.3), Inches(0.4),
           h, sz=Pt(11), bold=True, color=tc)
        tb(slide, bx+Inches(0.15), by+Inches(0.46), bw-Inches(0.3), Inches(0.3),
           sub, sz=Pt(10), color=tc)

    tb(slide, Inches(0.25), Inches(5.93), SW-Inches(0.5), Inches(0.24),
       "Sources: IBISWorld 2025/2026 · ResearchAndMarkets UK Legal Services Report 2025 · "
       "Statista / Netguru 2025 · NatWest / Beauhurst UK Startup Index 2025 · 846,000 new UK companies started in 2024",
       sz=Pt(8), italic=True, color=C_GREY)


# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 14 — FINANCIALS & THE ASK
# ═══════════════════════════════════════════════════════════════════════════
def s14_ask():
    slide = prs.slides.add_slide(BLANK)
    chrome(slide, "Chapter 06 — Financial Predictions", "FINANCIALS & THE ASK")

    tb(slide, Inches(0.25), Inches(1.0), Inches(12), Inches(0.5),
       "The Numbers. The Ask.", sz=Pt(32), bold=True, color=C_BLACK)

    # Stat boxes
    stats = [
        (C_YELLOW, C_BLACK, "£6.74M", "Total Revenue by 2030", "Conservative forecast"),
        (C_PURPLE, C_WHITE, "£4.6M", "Recurring Revenue by 2030", "Licence & subscription"),
        (C_LAVEN, C_PURPLE, "£400K", "18–24 Month Runway", "Revenue generating from Month 4"),
    ]
    sw2 = Inches(2.15)
    for i, (bg, tc, big, lbl, sub) in enumerate(stats):
        sx = Inches(0.25)+i*Inches(2.28)
        rect(slide, sx, Inches(1.6), sw2, Inches(0.88), fill=bg)
        tb(slide, sx+Inches(0.1), Inches(1.63), sw2-Inches(0.2), Inches(0.42),
           big, sz=Pt(26), bold=True, color=tc)
        tb(slide, sx+Inches(0.1), Inches(2.06), sw2-Inches(0.2), Inches(0.24),
           lbl, sz=Pt(9), bold=True, color=tc)
        tb(slide, sx+Inches(0.1), Inches(2.3), sw2-Inches(0.2), Inches(0.18),
           sub, sz=Pt(8), italic=True, color=tc)

    lw2 = Inches(7.0)
    tbl(slide, Inches(0.25), Inches(2.55), lw2, Inches(2.2),
        ["Year","Total Revenue","Recruitment","Licence"],
        [["2026","£153K","£95K","£58K"],["2027","£884K","£532K","£352K"],
         ["2028","£2.3M","£1.51M","£794K"],["2029","£4.45M","£3.01M","£1.44M"],
         ["2030","£6.74M","£4.63M","£2.12M"]])
    tb(slide, Inches(0.25), Inches(4.82), lw2, Inches(0.3),
       "100 service providers receive free platform access for the first 3 months to seed the marketplace. "
       "Licence revenue begins Month 4.", sz=Pt(9), italic=True, color=C_GREY)

    # THE ASK panel
    rx = Inches(7.55); rw = Inches(5.55)
    rect(slide, rx, Inches(1.55), rw, Inches(5.52), fill=C_WHITE,
         line=C_PURPLE, lw=Pt(2))
    rect(slide, rx, Inches(1.55), rw, Pt(5), fill=C_PURPLE)
    tb(slide, rx+Inches(0.18), Inches(1.6), rw-Inches(0.36), Inches(0.28),
       "THE ASK", sz=Pt(10), bold=True, color=C_PURPLE)
    tb(slide, rx+Inches(0.18), Inches(1.93), rw-Inches(0.36), Inches(0.65),
       "£400,000", sz=Pt(44), bold=True, color=C_BLACK)

    rect(slide, rx+Inches(0.18), Inches(2.65), Inches(2.55), Inches(0.68), fill=C_YELLOW)
    tb(slide, rx+Inches(0.28), Inches(2.68), Inches(2.3), Inches(0.35),
       "24%", sz=Pt(26), bold=True, color=C_BLACK)
    tb(slide, rx+Inches(0.28), Inches(3.03), Inches(2.3), Inches(0.24),
       "Equity Offered", sz=Pt(10), color=C_BLACK)

    rect(slide, rx+Inches(2.92), Inches(2.65), Inches(2.45), Inches(0.68), fill=C_PURPLE)
    tb(slide, rx+Inches(3.02), Inches(2.68), Inches(2.2), Inches(0.35),
       "£1.25M", sz=Pt(26), bold=True, color=C_WHITE)
    tb(slide, rx+Inches(3.02), Inches(3.03), Inches(2.2), Inches(0.24),
       "Pre-Money Valuation", sz=Pt(10), color=C_WHITE)

    rect(slide, rx+Inches(0.18), Inches(3.42), rw-Inches(0.36), Inches(0.32), fill=C_YELLOW)
    tb(slide, rx+Inches(0.18), Inches(3.45), rw-Inches(0.36), Inches(0.26),
       "£250K SEIS eligible  ·  £150K EIS eligible",
       sz=Pt(11), bold=True, color=C_BLACK, align=PP_ALIGN.CENTER)

    tb(slide, rx+Inches(0.18), Inches(3.85), rw-Inches(0.36), Inches(0.26),
       "USE OF FUNDS", sz=Pt(9), bold=True, color=C_PURPLE)
    fund = [("Founder Salary","£70,000"),("Fractional CTO Salary","£70,000"),
            ("Software Engineer Salary","£45,000"),("Software Developer Salary","£55,000"),
            ("Social Media Executive Salary","£35,000"),("Admin","£30,000"),
            ("Marketing & GTM Budget","£60,000"),("Platform Infrastructure & Tech","£10,000"),
            ("Legal","£25,000")]
    for i, (item, val) in enumerate(fund):
        fy2 = Inches(4.15)+i*Inches(0.24)
        tb(slide, rx+Inches(0.18), fy2, rw-Inches(1.2), Inches(0.22),
           item, sz=Pt(9), color=C_BLACK)
        tb(slide, rx+rw-Inches(1.05), fy2, Inches(0.88), Inches(0.22),
           val, sz=Pt(9), bold=True, color=C_PURPLE, align=PP_ALIGN.RIGHT)
    tot_y = Inches(4.15)+len(fund)*Inches(0.24)
    rect(slide, rx+Inches(0.1), tot_y, rw-Inches(0.2), Inches(0.28), fill=C_PURPLE)
    tb(slide, rx+Inches(0.18), tot_y+Pt(3), rw-Inches(1.2), Inches(0.24),
       "Total", sz=Pt(10), bold=True, color=C_WHITE)
    tb(slide, rx+rw-Inches(1.05), tot_y+Pt(3), Inches(0.88), Inches(0.24),
       "£400,000", sz=Pt(10), bold=True, color=C_WHITE, align=PP_ALIGN.RIGHT)


# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 15 — 5-YEAR CASH FLOW
# ═══════════════════════════════════════════════════════════════════════════
def s15_cashflow():
    slide = prs.slides.add_slide(BLANK)
    chrome(slide, "Chapter 06 — Financial Predictions", "5-YEAR CASH FLOW")

    tb(slide, Inches(0.25), Inches(1.0), Inches(12), Inches(0.5),
       "5-Year Cash Flow Forecast.", sz=Pt(32), bold=True, color=C_BLACK)
    tb(slide, Inches(0.25), Inches(1.52), Inches(12), Inches(0.38),
       "Updated for £400K raise · 100 free provider places for first 3 months · "
       "Licence revenue begins Month 4 · Conservative forecast",
       sz=Pt(12), italic=True, color=C_PURPLE)

    headers = ["", "2026", "2027", "2028", "2029", "2030"]
    rows2 = [
        ["REVENUE", "", "", "", "", ""],
        ["Total Revenue", "£153K", "£884K", "£2.3M", "£4.45M", "£6.74M"],
        ["Licence Revenue", "£58K", "£352K", "£794K", "£1.44M", "£2.12M"],
        ["Recruitment Revenue", "£95K", "£532K", "£1.51M", "£3.01M", "£4.63M"],
        ["COSTS", "", "", "", "", ""],
        ["Total Costs", "£400K", "£470K", "£680K", "£910K", "£1.16M"],
        ["People", "£260K", "£420K", "£580K", "£780K", "£1.02M"],
        ["Ops & Other", "£140K", "£50K", "£100K", "£130K", "£140K"],
        ["NET PROFIT/(LOSS)", "(£247K)", "£414K", "£1.62M", "£3.54M", "£5.58M"],
        ["Headcount", "5", "12", "18", "24", "30"],
    ]
    t_ = tbl(slide, Inches(0.25), Inches(2.05), SW-Inches(0.5), Inches(3.1), headers, rows2)
    section_styles = {
        "REVENUE": (C_LAVEN, C_PURPLE, True),
        "COSTS":   (C_LAVEN, C_PURPLE, True),
        "NET PROFIT/(LOSS)": (C_DPURPLE, C_YELLOW, True),
        "Headcount": (C_LAVEN, C_GREY, True),
    }
    bold_rows = {"Total Revenue", "Total Costs"}
    for ri, row in enumerate(rows2):
        lbl = row[0]
        for ci in range(6):
            c = t_.cell(ri+1, ci)
            if lbl in section_styles:
                bg, tc, b = section_styles[lbl]
                c.fill.solid(); c.fill.fore_color.rgb = bg
                if c.text_frame.paragraphs[0].runs:
                    c.text_frame.paragraphs[0].runs[0].font.color.rgb = tc
                    c.text_frame.paragraphs[0].runs[0].font.bold = b
            elif lbl in bold_rows:
                if c.text_frame.paragraphs[0].runs:
                    c.text_frame.paragraphs[0].runs[0].font.bold = True

    box_defs = [
        (C_YELLOW, C_BLACK, "£6.74M", "Total Revenue by 2030"),
        (C_PURPLE, C_WHITE, "£2.12M", "Recurring Licence by 2030"),
        (C_DPURPLE, C_WHITE, "£5.58M", "Net Profit by 2030"),
        (C_LAVEN, C_PURPLE, "3 Months", "Free Provider Period"),
    ]
    bw = Inches(3.0)
    for i, (bg, tc, big, lbl) in enumerate(box_defs):
        bx = Inches(0.25)+i*Inches(3.22)
        by = Inches(5.28)
        rect(slide, bx, by, bw, Inches(0.62), fill=bg)
        tb(slide, bx+Inches(0.12), by+Inches(0.04), bw-Inches(0.25), Inches(0.32),
           big, sz=Pt(22), bold=True, color=tc)
        tb(slide, bx+Inches(0.12), by+Inches(0.36), bw-Inches(0.25), Inches(0.22),
           lbl, sz=Pt(9), color=tc)

    tb(slide, Inches(0.25), Inches(6.02), SW-Inches(0.5), Inches(0.24),
       "100 service providers receive 3 months free access · Licence revenue begins Month 4 · "
       "People costs reflect new team structure · Conservative forecast",
       sz=Pt(8), italic=True, color=C_GREY)


# ═══════════════════════════════════════════════════════════════════════════
# SLIDE 16 — EXIT STRATEGY
# ═══════════════════════════════════════════════════════════════════════════
def s16_exit():
    slide = prs.slides.add_slide(BLANK)
    chrome(slide, "Chapter 06 — Financial Predictions", "EXIT STRATEGY")

    tb(slide, Inches(0.25), Inches(1.0), Inches(12), Inches(0.5),
       "Built to Build. Built to Exit.", sz=Pt(32), bold=True, color=C_BLACK)
    tb(slide, Inches(0.25), Inches(1.52), Inches(12), Inches(0.38),
       "WeLaunch is designed with optionality — multiple credible exit pathways as the platform scales.",
       sz=Pt(14), color=C_PURPLE)

    exits = [
        ("Year 3–4", "Strategic Acquisition", "Enterprise Value: £15M–£30M",
         "LinkedIn, Fiverr, Indeed or a major HR tech platform acquires WeLaunch to gain the three-sided "
         "marketplace model, proprietary matching engine and established UK startup community. "
         "Comparable: Workable acquired for $220M (2022).", "HIGH", C_PURPLE, C_YELLOW),
        ("Year 4–5", "Private Equity Buyout", "Enterprise Value: £25M–£50M",
         "Platform reaches £8M revenue with strong EBITDA margins. PE house acquires majority stake "
         "to fuel international expansion across EU and US markets. Multiple expansion driven by "
         "recurring SaaS revenue model.", "MEDIUM", C_YELLOW, C_BLACK),
        ("Year 5+", "Global Franchise Licensing", "Enterprise Value: £50M+",
         "WeLaunch OS licensed as a white-label platform to accelerators, VC networks and enterprise "
         "partners globally. Franchise model generates high-margin royalty revenue with minimal capital "
         "deployment. Domain-agnostic expansion.", "HIGH", C_PURPLE, C_YELLOW),
    ]
    cw = Inches(4.1)
    for i, (year, title, ev, body, likelihood, lik_bg, lik_tc) in enumerate(exits):
        cx = Inches(0.25)+i*Inches(4.37); cy = Inches(2.0); ch = Inches(4.95)
        rect(slide, cx, cy, cw, ch, fill=C_DPURPLE)
        # Year badge
        rect(slide, cx+Inches(0.15), cy+Inches(0.15), Inches(0.95), Inches(0.26), fill=C_GREY)
        tb(slide, cx+Inches(0.15), cy+Inches(0.16), Inches(0.95), Inches(0.24),
           year, sz=Pt(9), color=C_WHITE, align=PP_ALIGN.CENTER)
        tb(slide, cx+Inches(0.15), cy+Inches(0.5), cw-Inches(0.3), Inches(0.48),
           title, sz=Pt(18), bold=True, color=C_WHITE)
        # EV pill
        rect(slide, cx+Inches(0.15), cy+Inches(1.05), Inches(2.2), Inches(0.3),
             fill=C_PURPLE)
        tb(slide, cx+Inches(0.15), cy+Inches(1.07), Inches(2.2), Inches(0.26),
           ev, sz=Pt(9), bold=True, color=C_WHITE, align=PP_ALIGN.CENTER)
        tb(slide, cx+Inches(0.15), cy+Inches(1.45), cw-Inches(0.3), Inches(2.8),
           body, sz=Pt(10), color=C_WHITE)
        # Likelihood
        rect(slide, cx+Inches(0.15), cy+Inches(4.5), Inches(0.95), Inches(0.28), fill=lik_bg)
        tb(slide, cx+Inches(0.15), cy+Inches(4.52), Inches(0.95), Inches(0.24),
           likelihood, sz=Pt(9), bold=True, color=lik_tc, align=PP_ALIGN.CENTER)

    fy = SH-Inches(0.62)
    rect(slide, 0, fy, SW, Inches(0.44), fill=C_DPURPLE)
    box = slide.shapes.add_textbox(Inches(0.25), fy+Pt(4), SW-Inches(0.5), Inches(0.38))
    box.word_wrap = True; tf = box.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]
    r1 = p.add_run(); r1.text = "🔗 Investor horizon:  "
    r1.font.name = "Calibri"; r1.font.size = Pt(10); r1.font.bold = True; r1.font.color.rgb = C_YELLOW
    r2 = p.add_run()
    r2.text = "We are now progressing conversations with aligned investors as we prepare for beta launch and early partner onboarding."
    r2.font.name = "Calibri"; r2.font.size = Pt(10); r2.font.color.rgb = C_WHITE


# ═══════════════════════════════════════════════════════════════════════════
# BUILD
# ═══════════════════════════════════════════════════════════════════════════
slide_fns = [
    ("Slide 01 — Cover",               s1_cover),
    ("Slide 02 — The Problem",         s2_problem),
    ("Slide 03 — The Solution",        s3_solution),
    ("Slide 04 — How It Works",        s4_how),
    ("Slide 05 — Founder Dashboard",   s5_dashboard),
    ("Slide 06 — Biz Stacks",          s6_bizstacks),
    ("Slide 07 — Key Benefits",        s7_benefits),
    ("Slide 08 — Competitive",         s8_competitive),
    ("Slide 09 — The Team",            s9_team),
    ("Slide 10 — Early Traction",      s10_traction),
    ("Slide 11 — Go To Market",        s11_gtm),
    ("Slide 12 — Revenue Model",       s12_revenue),
    ("Slide 13 — Market Opportunity",  s13_market),
    ("Slide 14 — Financials & Ask",    s14_ask),
    ("Slide 15 — 5-Year Cash Flow",    s15_cashflow),
    ("Slide 16 — Exit Strategy",       s16_exit),
]

print(f"Building {len(slide_fns)} slides…")
for i, (name, fn) in enumerate(slide_fns, 1):
    try:
        fn()
        print(f"  [{i:02d}/16] ✓ {name}")
    except Exception as e:
        print(f"  [{i:02d}/16] ✗ {name}: {e}")
        traceback.print_exc()

assert len(prs.slides) == 16, f"Expected 16 slides, got {len(prs.slides)}"
prs.save(OUT)
print(f"\n✅ Done: WeLaunch_Investor_Deck_v2.pptx — {len(prs.slides)} slides")
