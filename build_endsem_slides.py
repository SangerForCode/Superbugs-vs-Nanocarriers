"""Build the RC end-semester presentation (combined deck for both RC papers).

Run:  python build_endsem_slides.py
Output: RC_EndSem_Presentation.pptx (next to this script)
"""
import os
import re

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

HERE = os.path.dirname(os.path.abspath(__file__))
FIG = os.path.join(HERE, "figures")
OUT = os.path.join(HERE, "RC_EndSem_Presentation.pptx")

FOREST = RGBColor(0x1C, 0x57, 0x39)
MID = RGBColor(0x3A, 0x7D, 0x5A)
MINT = RGBColor(0xE9, 0xED, 0xEC)
PALE = RGBColor(0xF4, 0xF7, 0xF5)
CHAR = RGBColor(0x1A, 0x2C, 0x22)
SLATE = RGBColor(0x48, 0x5A, 0x50)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GOLD = RGBColor(0xB7, 0x86, 0x2F)
LINE = RGBColor(0xC9, 0xD3, 0xCE)

FONT = "Calibri"
PRESENTER = "Ayush Sanger ([withheld])"
CAMPUS = "BITS Pilani, K K Birla Goa Campus"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
SLIDES = []  # (slide, section) for footer numbering


# ---------------------------------------------------------------- helpers
def add_runs(par, text, size, color=CHAR, bold=False):
    """Add text to a paragraph; **bold** and *italic* toggles (nestable)."""
    b, i = bold, False
    for part in re.split(r"(\*\*|\*)", text):
        if part == "**":
            b = not b if not bold else True
            continue
        if part == "*":
            i = not i
            continue
        if not part:
            continue
        run = par.add_run()
        run.text = part
        f = run.font
        f.name, f.size, f.bold, f.italic = FONT, Pt(size), b, i
        f.color.rgb = color


def text(slide, x, y, w, h, lines, size=16, color=CHAR, bold=False,
         align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, spacing=4, bullet=False):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.04)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    if isinstance(lines, str):
        lines = [lines]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(spacing)
        add_runs(p, ("•  " + line) if bullet else line, size, color, bold)
    return tb


def rect(slide, x, y, w, h, fill, line=None, shape=MSO_SHAPE.RECTANGLE):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(1)
    s.shadow.inherit = False
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = 0.06
    return s


def card(slide, x, y, w, h, title, body, fill=MINT, title_color=FOREST,
         size=14, title_size=17, bullet=False, accent=True):
    rect(slide, x, y, w, h, fill)
    if accent:
        rect(slide, x, y, 0.07, h, MID)
    text(slide, x + 0.2, y + 0.12, w - 0.32, 0.45, title, size=title_size,
         color=title_color, bold=True)
    text(slide, x + 0.2, y + 0.58, w - 0.32, h - 0.68, body, size=size,
         bullet=bullet, spacing=5)


def image(slide, name, x, y, w, h, border=False):
    """Place an image inside the box (x, y, w, h), keeping aspect ratio."""
    path = os.path.join(FIG, name)
    iw, ih = Image.open(path).size
    scale = min(w / iw, h / ih)
    pw, ph = iw * scale, ih * scale
    px, py = x + (w - pw) / 2, y + (h - ph) / 2
    pic = slide.shapes.add_picture(path, Inches(px), Inches(py), Inches(pw), Inches(ph))
    if border:
        pic.line.color.rgb = LINE
        pic.line.width = Pt(0.75)
    return pic


def caption(slide, x, y, w, s):
    text(slide, x, y, w, 0.3, s, size=11, color=SLATE, align=PP_ALIGN.CENTER)


def table(slide, x, y, w, rows, col_w, size=13, header_size=14, row_h=0.4,
          first_col_bold=True, zebra=True):
    nr, nc = len(rows), len(rows[0])
    shp = slide.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(w),
                                 Inches(row_h * nr))
    tbl = shp.table
    tbl.first_row = True
    for j, cw in enumerate(col_w):
        tbl.columns[j].width = Inches(cw)
    for i, row in enumerate(rows):
        tbl.rows[i].height = Inches(row_h)
        for j, val in enumerate(row):
            cell = tbl.cell(i, j)
            cell.margin_left = cell.margin_right = Inches(0.08)
            cell.margin_top = cell.margin_bottom = Inches(0.04)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            if i == 0:
                cell.fill.fore_color.rgb = FOREST
            else:
                cell.fill.fore_color.rgb = MINT if (zebra and i % 2 == 0) else WHITE
            tf = cell.text_frame
            tf.word_wrap = True
            lines = val if isinstance(val, list) else [val]
            for k, line in enumerate(lines):
                p = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
                p.space_after = Pt(1)
                if i == 0:
                    add_runs(p, line, header_size, WHITE, True)
                else:
                    add_runs(p, line, size, FOREST if (j == 0 and first_col_bold) else CHAR,
                             bold=(j == 0 and first_col_bold))
    return tbl


def new_slide(section, title, subtitle=None):
    s = prs.slides.add_slide(BLANK)
    rect(s, 0, 0, 13.333, 0.12, FOREST)
    text(s, 0.55, 0.3, 10.5, 0.32, section.upper(), size=12, color=MID, bold=True)
    text(s, 0.55, 0.58, 10.8, 0.7, title, size=28, color=FOREST, bold=True)
    if subtitle:
        text(s, 0.55, 1.2, 11.0, 0.4, subtitle, size=15, color=SLATE)
    s.shapes.add_picture(os.path.join(FIG, "bits_pilani_logo_transparent.png"),
                         Inches(12.05), Inches(0.28), Inches(0.82), Inches(0.82))
    SLIDES.append(s)
    return s


def footers():
    n = len(SLIDES)
    for i, s in enumerate(SLIDES, start=1):
        if i == 1:
            continue
        rect(s, 0.55, 6.98, 12.23, 0.012, LINE)
        text(s, 0.55, 7.03, 9.0, 0.3, f"{PRESENTER}   |   {CAMPUS}   |   End-Semester Presentation",
             size=11, color=SLATE)
        text(s, 11.3, 7.03, 1.48, 0.3, f"{i} / {n}", size=11, color=FOREST, bold=True,
             align=PP_ALIGN.RIGHT)


def stat(slide, x, y, w, h, number, label, fill=FOREST):
    rect(slide, x, y, w, h, fill)
    text(slide, x + 0.2, y + 0.15, w - 0.4, 0.75, number, size=34, color=WHITE, bold=True)
    text(slide, x + 0.2, y + 0.9, w - 0.4, h - 1.0, label, size=14, color=WHITE)


P1 = "Part A  ·  Paper 1  ·  WHO BPPL & AMR"
P2 = "Part B  ·  Paper 2  ·  Nano-based drug delivery"

# =========================================================== 1. Title slide
s = prs.slides.add_slide(BLANK)
SLIDES.append(s)
rect(s, 0, 0, 13.333, 7.5, FOREST)
rect(s, 0, 0, 0.25, 7.5, MID)
rect(s, 11.35, 0.45, 1.5, 1.5, WHITE, shape=MSO_SHAPE.OVAL)
s.shapes.add_picture(os.path.join(FIG, "bits_pilani_logo_transparent.png"),
                     Inches(11.47), Inches(0.57), Inches(1.26), Inches(1.26))
text(s, 0.8, 0.55, 10, 0.4, "END-SEMESTER PRESENTATION", size=16, color=MINT, bold=True)
text(s, 0.8, 1.0, 10.3, 1.4, "Antimicrobial Resistance and Nano-Based Drug Delivery",
     size=38, color=WHITE, bold=True)
text(s, 0.8, 2.35, 10.3, 0.5, "A review of two papers: WHO's priority pathogen lists, and nanocarriers for therapeutics",
     size=18, color=MINT)

for k, (tag, ttl, src) in enumerate([
    ("PAPER 1  ·  J Antimicrob Chemother, 2025",
     "WHO's Bacterial Pathogen Priority List (BPPL) 2017 and BPPL 2024 to combat global antimicrobial resistance crisis: 'challenges and opportunities'",
     "V. H. Krishnaprasad, V. Nayak & S. Kumar (BITS Pilani, K K Birla Goa Campus)  ·  doi:10.1093/jac/dkaf167"),
    ("PAPER 2  ·  RSC Pharmaceutics, 2026, 3, 43–59",
     "Advancements in nano-based drug delivery systems for therapeutics: a comprehensive review",
     "Joicy John (Kuwait College of Science and Technology)  ·  doi:10.1039/d5pm00179j"),
]):
    x = 0.8 + k * 6.0
    rect(s, x, 3.2, 5.7, 2.35, RGBColor(0x24, 0x66, 0x45))
    rect(s, x, 3.2, 0.07, 2.35, MINT)
    text(s, x + 0.25, 3.32, 5.3, 0.35, tag, size=13, color=MINT, bold=True)
    text(s, x + 0.25, 3.7, 5.3, 1.2, ttl, size=16, color=WHITE, bold=True)
    text(s, x + 0.25, 4.85, 5.3, 0.65, src, size=12, color=MINT)

text(s, 0.8, 5.85, 7.5, 0.4, "Presented by  **Ayush Sanger**   ·   ID [withheld]", size=17, color=WHITE)
text(s, 0.8, 6.3, 7.5, 0.4, "BITS F382 – Reading Course   ·   Instructor: Prof. Sanjay Kumar", size=15, color=MINT)
text(s, 8.0, 6.3, 4.85, 0.4, "BITS Pilani, K K Birla Goa Campus", size=15, color=MINT, align=PP_ALIGN.RIGHT)

# =========================================================== 2. Outline
s = new_slide("Overview", "Outline and why these papers belong together")
card(s, 0.55, 1.55, 3.9, 5.2, "Part A — AMR & WHO BPPL", [
    "The AMR problem", "Antibiotic history and the Gram-negative gap", "BPPL 2017 vs BPPL 2024",
    "Progress and challenges", "R&D strategies and policy measures", "Assessment of Paper 1"],
    bullet=True, size=15)
card(s, 4.65, 1.55, 3.9, 5.2, "Part B — Nanocarriers", [
    "Why nano-based delivery", "Platforms: lipid, polymeric, inorganic", "Controlled release and targeting",
    "Translational challenges", "Applications and future directions", "Assessment of Paper 2"],
    bullet=True, size=15)
rect(s, 8.75, 1.55, 4.03, 5.2, FOREST)
text(s, 8.98, 1.7, 3.6, 0.45, "The link", size=18, color=WHITE, bold=True)
text(s, 8.98, 2.2, 3.6, 1.6,
     "Paper 1 lists nanotechnology as one of nine R&D strategies against AMR. "
     "Paper 2 explains the carriers themselves: how they load, release and target drugs, and what stops them reaching the clinic.",
     size=15, color=WHITE)
text(s, 8.98, 4.15, 3.6, 2.4, [
    "Better antibiotic penetration; efflux-pump inhibition",
    "Biofilm disruption",
    "Nanobiosensors and quantum dots for rapid diagnosis"],
    size=15, color=MINT, bullet=True, spacing=8)

# =========================================================== 3. AMR
s = new_slide(P1, "Antimicrobial resistance: the problem")
stat(s, 0.55, 1.55, 3.0, 2.15, "4.95 M", "deaths associated with bacterial AMR worldwide (2019)")
stat(s, 3.75, 1.55, 3.0, 2.15, "1.27 M", "deaths directly attributable to resistant bacteria (2019)", fill=MID)
text(s, 0.55, 3.85, 6.2, 0.3, "Figures from the Lancet 2019 burden analysis, as cited in Paper 1.", size=12, color=SLATE)
card(s, 0.55, 4.35, 6.2, 2.4, "What AMR is", [
    "Microorganisms evolve to resist drugs that once treated them.",
    "A natural survival process, sped up by misuse and overuse of antimicrobials in humans, animals and plants."],
    bullet=True, size=16)
card(s, 7.0, 1.55, 5.78, 2.45, "Why hospitals worry", [
    "Most AMR-related bacterial infections are nosocomial (hospital-acquired).",
    "Surgery, organ transplants, cancer chemotherapy and caesarean sections all depend on prophylactic antibiotics."],
    bullet=True, size=16)
card(s, 7.0, 4.2, 5.78, 2.55, "The main cause, per the authors", [
    "A sharp fall in the discovery and approval of innovative antibiotics.",
    "Resistant strains have evolved faster than new drugs.",
    "\"The next pandemic is a matter of when, not if.\""],
    bullet=True, size=16)

# =========================================================== 4. Eras
s = new_slide(P1, "Three eras of antibiotics", "Most post-2000 drugs treat Gram-positive infections, leaving a Gram-negative gap")
eras = [("1930–1970  ·  Golden era", "Sulfonamides and β-lactams start it; most classes in use today are found."),
        ("1970–2000  ·  Innovation gap", "Mostly analogues of existing drugs. Exception: mupirocin (1985), topical, Gram-positive."),
        ("2000–2024  ·  New classes return", "Long-awaited new classes, but mostly for Gram-positive bacteria. Gram-negative options remain scarce.")]
for k, (t, b) in enumerate(eras):
    card(s, 0.55, 1.75 + k * 1.68, 4.15, 1.55, t, b, size=14, title_size=16)
image(s, "paper5_fig1_antibacterials.png", 4.9, 1.7, 3.45, 4.75, border=True)
caption(s, 4.75, 6.5, 3.75, "Paper 1, Fig. 1: antibacterials launched 2000–2024")
table(s, 8.6, 1.75, 4.18, [
    ["Year", "Drug (class)"],
    ["2000", "Linezolid (oxazolidinone)"],
    ["2003", "Daptomycin (lipopeptide)"],
    ["2005", "Tigecycline (glycylcycline)"],
    ["2007", "Retapamulin (pleuromutilin)"],
    ["2011", "Fidaxomicin (macrocycle)"],
    ["2012", "Bedaquiline (MDR-TB)"],
    ["2014", "Dalbavancin (glycopeptide)"],
    ["2019", "Lefamulin (pleuromutilin)"],
    ["2019", "Cefiderocol (Gram-negative)"],
    ["2024", "Zevtra (ceftobiprole)"]],
    col_w=[0.85, 3.33], size=13, header_size=14, row_h=0.43)

# =========================================================== 5. WHO response
s = new_slide(P1, "WHO's response: from a global warning to a priority list")
miles = [("2014", "First WHO global report on antibiotic resistance: \"happening right now in every region\""),
         ("2015", "World AMR Awareness Week begins (18–24 November each year)"),
         ("2017", "BPPL 2017: WHO's first-ever bacterial priority pathogen list"),
         ("17 May 2024", "BPPL 2024 released, built with an updated method")]
rect(s, 0.9, 2.42, 11.6, 0.05, MID)
for k, (yr, d) in enumerate(miles):
    x = 0.55 + k * 3.08
    rect(s, x + 1.25, 2.27, 0.35, 0.35, FOREST, shape=MSO_SHAPE.OVAL)
    text(s, x, 1.6, 2.85, 0.5, yr, size=20, color=FOREST, bold=True, align=PP_ALIGN.CENTER)
    text(s, x, 2.75, 2.85, 1.2, d, size=14, align=PP_ALIGN.CENTER)
text(s, 0.55, 4.05, 8, 0.4, "Purpose of BPPL 2017", size=18, color=FOREST, bold=True)
for k, (t, b) in enumerate([("R&D and investment", "Tell funders and companies where new antibiotics are needed most"),
                            ("Pipeline review", "Assess antibiotics in clinical development"),
                            ("Surveillance", "Guide resistance monitoring efforts worldwide"),
                            ("Infection control", "Guide prevention and control strategies")]):
    card(s, 0.55 + k * 3.08, 4.5, 2.9, 1.55, t, b, size=14, title_size=16)
text(s, 0.55, 6.2, 12.2, 0.6,
     "Focus: hospital-acquired **Gram-negative** pathogens. 12 listed (10 Gram-negative, 2 Gram-positive), e.g. carbapenem-resistant "
     "*A. baumannii* and Enterobacterales (*K. pneumoniae*, *E. coli*).", size=15)

# =========================================================== 6. BPPL table
s = new_slide(P1, "BPPL 2017 vs BPPL 2024 (Table 1 of Paper 1)")
table(s, 0.55, 1.45, 12.23, [
    ["Tier", "BPPL 2017 (12 pathogens)", "BPPL 2024"],
    ["Critical", ["*Acinetobacter baumannii*, carbapenem-R", "*Pseudomonas aeruginosa*, carbapenem-R",
                  "*Enterobacteriaceae*, carbapenem-R, ESBL-producing"],
     ["*Acinetobacter baumannii*, carbapenem-R", "*Enterobacterales*, 3rd-gen cephalosporin-R",
      "*Enterobacterales*, carbapenem-R", "**Mycobacterium tuberculosis*, rifampicin-R  (new)**"]],
    ["High", ["*Enterococcus faecium*, vancomycin-R", "*Staphylococcus aureus*, methicillin-R, vancomycin-intermediate",
              "*Helicobacter pylori*, clarithromycin-R", "*Campylobacter* spp., FQ-R", "*Salmonellae*, FQ-R",
              "*Neisseria gonorrhoeae*, cephalosporin-R, FQ-R"],
     ["*Salmonella* Typhi, FQ-R", "*Shigella* spp., FQ-R", "*Enterococcus faecium*, vancomycin-R",
      "*Pseudomonas aeruginosa*, carbapenem-R", "**Non-typhoidal *Salmonella*, FQ-R  (new)**",
      "*Neisseria gonorrhoeae*, 3rd-gen cephalosporin- and/or FQ-R", "*Staphylococcus aureus*, methicillin-R"]],
    ["Medium", ["*Streptococcus pneumoniae*, penicillin-non-susceptible", "*Haemophilus influenzae*, ampicillin-R",
                "*Shigella* spp., FQ-R"],
     ["**Group A streptococci, penicillin-R  (new)**", "***Streptococcus pneumoniae*, macrolide-R  (new)**",
      "*Haemophilus influenzae*, ampicillin-R", "Group B streptococci, penicillin-R"]]],
    col_w=[1.45, 5.39, 5.39], size=13, header_size=15, row_h=0.4, zebra=False)
text(s, 0.55, 6.6, 12.2, 0.35, "R = resistant; FQ = fluoroquinolone. Bold = additions named in Paper 1.", size=12, color=SLATE)

# =========================================================== 7. What changed
s = new_slide(P1, "What changed in BPPL 2024")
card(s, 0.55, 1.55, 5.6, 2.55, "How it was built", [
    "Multi-criteria decision analysis (MCDA), an updated version of the 2017 protocol.",
    "New inputs: better surveillance data, rifampicin-resistant TB data, 2019 global burden estimates."],
    bullet=True, size=15)
stat(s, 0.55, 4.3, 1.8, 1.75, "15", "families")
stat(s, 2.45, 4.3, 1.8, 1.75, "24", "pathogen–drug pairs", fill=MID)
stat(s, 4.35, 4.3, 1.8, 1.75, "3", "priority tiers")
text(s, 6.45, 1.55, 6.3, 0.45, "Four additions", size=18, color=FOREST, bold=True)
adds = [("*M. tuberculosis*, rifampicin-R", "Critical"), ("Non-typhoidal *Salmonella*, FQ-R", "High"),
        ("Group A streptococci, penicillin-R", "Medium"), ("*S. pneumoniae*, macrolide-R", "Medium")]
for k, (pth, tier) in enumerate(adds):
    y = 2.05 + k * 0.72
    rect(s, 6.45, y, 4.3, 0.58, MINT)
    text(s, 6.6, y + 0.1, 4.1, 0.4, pth, size=15)
    arrow = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(10.85), Inches(y + 0.14), Inches(0.4), Inches(0.3))
    arrow.fill.solid(); arrow.fill.fore_color.rgb = MID; arrow.line.fill.background()
    rect(s, 11.35, y, 1.43, 0.58, FOREST if tier == "Critical" else MID)
    text(s, 11.35, y + 0.1, 1.43, 0.4, tier, size=15, color=WHITE, bold=True, align=PP_ALIGN.CENTER)
card(s, 6.45, 5.0, 6.33, 1.75, "Other movements (comparing the two lists)", [
    "Five 2017 combinations removed, e.g. *H. pylori* and *Campylobacter* no longer appear.",
    "*P. aeruginosa* moved critical → high; *Shigella* moved medium → high."],
    bullet=True, size=14, title_size=16)

# =========================================================== 8. Progress
s = new_slide(P1, "Progress since BPPL 2017")
for k, (t, b) in enumerate([
    ("R&D collaboration", "Companies, institutes and governments redirected resources to new antibiotics, alternative treatments and diagnostics."),
    ("Stewardship (ASPs)", "\"Right antibiotic, right dose, right time, right duration\". Reduced overuse and misuse in hospitals."),
    ("Surveillance & policy", "Better monitoring of resistance and antibiotic use at local, national and global level; new guidelines.")]):
    card(s, 0.55 + k * 4.13, 1.55, 3.97, 2.2, t, b, size=15)
text(s, 0.55, 3.95, 6, 0.4, "Regional priority lists followed", size=17, color=FOREST, bold=True)
for k, lab in enumerate(["India: IPPL 2021", "USA: CDC", "Europe: ECDC", "Africa: WHO AFRO"]):
    rect(s, 0.55 + k * 1.52, 4.45, 1.42, 1.0, MID)
    text(s, 0.6 + k * 1.52, 4.55, 1.32, 0.8, lab, size=14, color=WHITE, bold=True, align=PP_ALIGN.CENTER,
         anchor=MSO_ANCHOR.MIDDLE)
text(s, 0.55, 5.6, 6.0, 1.2, "Regional lists rank pathogens that matter locally, guiding research, monitoring and intervention.",
     size=14, color=SLATE)
text(s, 6.95, 3.95, 5.8, 0.4, "India vs China in new drug discovery", size=17, color=FOREST, bold=True)
table(s, 6.95, 4.45, 5.83, [
    ["", "China", "India"],
    ["Share of global new drug launches (2018)", "~10%", "—"],
    ["Share of innovation pipeline (2018)", "7.8%", "—"],
    ["US FDA approvals of innovative drugs", "6", "First in 2024 (nafithromycin)"]],
    col_w=[2.75, 1.0, 2.08], size=13, header_size=14, row_h=0.5)
text(s, 6.95, 6.55, 5.8, 0.4, "Both are top consumers of antimicrobials and \"pharmacy of the world\".", size=12, color=SLATE)

# =========================================================== 9. Challenges
s = new_slide(P1, "Challenges ahead for BPPL 2024")
rect(s, 0.55, 1.5, 12.23, 0.7, FOREST)
text(s, 0.75, 1.6, 11.9, 0.5, "Scope: the list covers **bacteria only**. Fungi, viruses and parasites also drive AMR. Lists should also be reviewed more often.",
     size=15, color=WHITE)
for k, (t, b) in enumerate([
    ("1  Economics", "High costs, regulatory hurdles, clinical failures and low return. Fear that resistance will soon follow any new drug is the \"final nail in the coffin\"."),
    ("2  Uneven surveillance", "Low- and middle-income countries (LMICs) carry the highest infection burden with the weakest laboratories; resistance spills over globally."),
    ("3  Access", "IP-protected new antibiotics are costly and hard to supply where they are most needed. Stewardship needs strong health systems."),
    ("4  Awareness & regulation", "Public understanding varies; one set of rules for human, veterinary and farm use is hard across different political and economic systems.")]):
    x = 0.55 + (k % 2) * 6.2
    y = 2.4 + (k // 2) * 2.2
    card(s, x, y, 6.03, 2.05, t, b, size=16)

# =========================================================== 10. R&D overview
s = new_slide(P1, "Nine R&D strategies against AMR", "Paper 1, Fig. 2: research approaches alongside policy measures")
image(s, "paper5_fig2_approaches.png", 0.55, 1.7, 5.6, 4.9, border=True)
groups = [("Attack resistance itself", "Biofilm disruption  ·  resistance breakers  ·  CRISPR-Cas"),
          ("Deliver drugs better", "Nanotechnology  ·  antibody–antibiotic conjugates"),
          ("Diagnose faster", "Rapid diagnostic tools (ASSURED)"),
          ("Replace antibiotics", "Phage therapy  ·  antimicrobial peptides  ·  probiotics")]
for k, (t, b) in enumerate(groups):
    card(s, 6.45, 1.7 + k * 1.17, 6.33, 1.05, t, b, size=15, title_size=16)
text(s, 6.45, 6.42, 6.33, 0.5, "Grouping is mine. New targets under study: quorum sensing, effector proteins, biofilm development.",
     size=12, color=SLATE)

# =========================================================== 11. R&D 1-5
s = new_slide(P1, "R&D strategies (1–5): what each does and what blocks it")
rd1 = [("1  Biofilm disruption", "A self-made EPS matrix shields bacteria. Antibiofilm molecules exist, but none beyond *in vitro*.",
        "Polymicrobial biofilms; disruptors cannot get in."),
       ("2  Nanotechnology", "Metallic, organic or carbon-nanotube particles carry drugs or kill bacteria; can block efflux pumps and biofilms; lets old drugs be repurposed.",
        "Fabrication and batch-to-batch consistency."),
       ("3  Resistance breakers", "Block the resistance mechanism so an old drug works again, e.g. clavulanic acid, sulbactam, tazobactam with β-lactams.",
        "Two-drug regulation; PK of both must match."),
       ("4  Antibody–antibiotic conjugates", "An antibody steers a potent antibiotic to the bacterium. DSTA4637S (Genentech/Roche) and MEDI3902 (AstraZeneca) in early trials.",
        "Biodegradability, immunogenicity, clinical translation."),
       ("5  Rapid diagnostics", "MALDI-TOF needs culture (2–3 days); nucleic-acid tests take 7–10 h but need costly instruments. Goal: ASSURED tests.",
        "Affordable, Sensitive, Specific, User-friendly, Rapid, Equipment-free, Deliverable.")]
for k, (t, b, bar) in enumerate(rd1):
    w = 3.97 if k < 3 else 6.03
    x = 0.55 + k * 4.13 if k < 3 else 0.55 + (k - 3) * 6.2
    y = 1.5 if k < 3 else 4.25
    h = 2.6 if k < 3 else 2.55
    card(s, x, y, w, h, t, [b, f"**Barrier:** {bar}" if k != 4 else f"**ASSURED:** {bar}"], size=14, title_size=16)

# =========================================================== 12. R&D 6-9
s = new_slide(P1, "R&D strategies (6–9): biological alternatives")
rd2 = [("6  Phage therapy", "Strain-specific viruses replicate at the infection site, degrade the biofilm matrix and spare healthy microbiota. About 90 trials worldwide, 41 in the US.",
        "Phage resistance, pharmacokinetics, immune response, batch consistency."),
       ("7  Antimicrobial peptides", "Cationic peptides disrupt bacterial membranes at several targets, slowing resistance. About 10 human AMPs in trials; polymyxin B, colistin and daptomycin limited by toxicity.",
        "Instability and toxicity."),
       ("8  CRISPR-Cas", "RNA-guided cutting of resistance genes. Removes carbapenem-resistance plasmids and limits horizontal gene transfer. Called \"a new dawn\" against AMR.",
        "Vectors to deliver it into bacteria."),
       ("9  Probiotics & microbiota", "A healthy microbiome outcompetes pathogens and supports immunity. AI and machine learning can help predict resistance early.",
        "Needs more clinical trials.")]
for k, (t, b, bar) in enumerate(rd2):
    card(s, 0.55 + (k % 2) * 6.2, 1.5 + (k // 2) * 2.7, 6.03, 2.55, t, [b, f"**Barrier:** {bar}"], size=16, title_size=17)

# =========================================================== 13. Policy
s = new_slide(P1, "Six policy measures: a \"push policy\"", "Science alone cannot fix AMR; policymakers must act in step with WHO")
pol = [("Surveillance & data sharing", "Central databases with real-time sharing; monitor use and resistance in humans, animals and farming."),
       ("Controlled access", "Prescribe only when needed, at the right dose and duration. Enforce rules against over-the-counter sales."),
       ("Infection prevention", "Strict hospital protocols. Vaccination cuts misuse of antibacterials for viral flu."),
       ("Public awareness", "World AMR Awareness Week, 18–24 Nov. 2024 theme: \"Preventing Antimicrobial Resistance Together\". Reach the \"last person of society\"."),
       ("Economic & legal levers", "Subsidies for compliant healthcare and farm sectors; penalties for non-compliance."),
       ("Harmonised frameworks", "UN, WHO, regional and national bodies coordinate; build lab capacity in LMICs.")]
for k, (t, b) in enumerate(pol):
    card(s, 0.55 + (k % 3) * 4.13, 1.75 + (k // 3) * 2.6, 3.97, 2.45, t, b, size=16, title_size=17)

# =========================================================== 14. Paper 1 assessment
s = new_slide(P1, "Paper 1: takeaways and assessment")
card(s, 0.55, 1.5, 6.03, 5.25, "Key takeaways", [
    "BPPL 2024 refines the 2017 list using MCDA and adds rifampicin-resistant TB as critical.",
    "Priority lists worked as a signal: they focused R&D, stewardship and surveillance.",
    "The pipeline still lags Gram-negative resistance; economics is the main brake.",
    "Science and policy must move together; AMR crosses borders."],
    bullet=True, size=16)
card(s, 6.75, 1.5, 6.03, 2.45, "Strengths", [
    "Both lists side by side in one table.",
    "Covers science and policy together.",
    "Indian context: IPPL 2021, India vs China."],
    bullet=True, size=16, fill=PALE)
card(s, 6.75, 4.1, 6.03, 2.65, "Limitations", [
    "Narrative review: no systematic search or quantitative comparison.",
    "Strategies are not ranked by readiness or cost.",
    "Little data on how far BPPL 2017 changed the pipeline."],
    bullet=True, size=16, fill=PALE)

# =========================================================== 15. Why nano
s = new_slide(P2, "Why nano-based drug delivery?")
card(s, 0.55, 1.5, 5.6, 2.45, "Limits of conventional delivery", [
    "*In vivo* instability; poor solubility and absorption",
    "Low bioavailability; no target specificity",
    "Side effects and toxicity"], bullet=True, size=15)
card(s, 0.55, 4.1, 5.6, 2.65, "What nanocarriers offer", [
    "Size 1–1000 nm (often 1–100 nm); large surface area",
    "Tunable surface; cross barriers (BBB, tumour vessels)",
    "Controlled release; **theranostics**: diagnosis and therapy in one particle"], bullet=True, size=15)
image(s, "paper6_fig1_diagnosis_dds.png", 6.45, 1.5, 6.33, 4.95, border=True)
caption(s, 6.45, 6.5, 6.33, "Paper 2, Fig. 1: drug delivery systems for diagnosis of diseases")

# =========================================================== 16. Platforms
s = new_slide(P2, "Nine NDDS platforms at a glance (Tables 1, 3 & 5 of Paper 2)")
table(s, 0.55, 1.45, 12.23, [
    ["Platform", "Size", "Composition", "Clinical status (example)"],
    ["Liposomes", "50–200 nm", "Phospholipid bilayers around an aqueous core", "Several FDA-approved (Doxil, AmBisome)"],
    ["Polymeric NPs", "10–200 nm", "PLGA, PLA, PEGylated polymers", "Clinical trials (BIND-014, CRLX101)"],
    ["Solid lipid NPs", "50–500 nm", "Solid lipids + surfactants", "Some in clinical trials"],
    ["Polymeric micelles", "10–100 nm", "Amphiphilic block copolymers (PEG-PLA)", "Clinical trials (Genexol-PM)"],
    ["Dendrimers", "5–20 nm", "Hyper-branched polymers (PAMAM)", "Preclinical; some clinical candidates"],
    ["Nanoemulsions", "20–200 nm", "Oil/water + surfactants", "Some marketed (Neoral)"],
    ["Nanocapsules", "50–300 nm", "Polymer shell around a drug core", "Preclinical / experimental"],
    ["Gold NPs", "10–150 nm", "Gold core with surface ligands", "Preclinical; early-phase trials"],
    ["Carbon nanotubes", "1–100 nm", "Single- or multi-walled carbon tubes", "Mostly preclinical (oncology)"]],
    col_w=[2.3, 1.55, 4.18, 4.2], size=14, header_size=15, row_h=0.49)
text(s, 0.55, 6.5, 12.2, 0.4, "Liposomes and polymeric nanoparticles are the furthest along in the clinic.", size=14, color=FOREST, bold=True)

# =========================================================== 17. Lipid carriers
s = new_slide(P2, "Lipid carriers: liposomes, SLNs and nanoemulsions")
card(s, 0.55, 1.5, 4.0, 5.25, "Liposomes", [
    "Phospholipid bilayers; carry water- and fat-soluble drugs.",
    "PEGylation (1990s) prolongs circulation.",
    "Fusogenic liposomes fuse with target membranes on a pH, ion or heat cue.",
    "Lipid nanoparticles carry mRNA in COVID-19 vaccines.",
    "**Limit:** leakage, lipid oxidation."], bullet=True, size=14)
card(s, 4.67, 1.5, 4.0, 5.25, "Solid lipid NPs & NLCs", [
    "Solid at body temperature; first made in the early 1990s.",
    "No organic solvents; easy scale-up; more stable than liposomes.",
    "Ciprofloxacin SLNs show strong antibacterial action.",
    "Bromocriptine SLN/NLC raise brain levels for Parkinson's disease.",
    "**Limit:** low loading, aggregation."], bullet=True, size=14)
card(s, 8.79, 1.5, 4.0, 5.25, "Nanoemulsions", [
    "Oil-in-water or water-in-oil droplets, 20–200 nm, stabilised by surfactants.",
    "Dissolve hydrophobic drugs and improve bioavailability.",
    "Marketed example: cyclosporine (Sandimmune, Neoral).",
    "**Limit:** sensitive to heat and pH; poor for hydrophilic drugs."], bullet=True, size=14)

# =========================================================== 18. Polymeric & dendrimers
s = new_slide(P2, "Polymeric carriers, micelles and dendrimers")
card(s, 0.55, 1.5, 6.03, 2.55, "Polymeric nanoparticles", [
    "PLA, PLGA, chitosan, PEG; release by diffusion or matrix breakdown.",
    "PLGA curcumin: about half the oral dose for equal plasma and brain levels in mice.",
    "Docetaxel NPs tested in six human cancer cell lines."], bullet=True, size=14)
card(s, 0.55, 4.2, 6.03, 2.55, "Polymeric micelles", [
    "Self-assembled; hydrophobic core holds poorly soluble drugs (Genexol-PM).",
    "PBA-CS-VE micelles stay longer on the eye; β-casein micelles for oral use.",
    "**Limit:** can fall apart on dilution in blood."], bullet=True, size=14)
card(s, 6.75, 1.5, 3.4, 5.25, "Dendrimers", [
    "Tree-like, 5–20 nm, very uniform size.",
    "PAMAM: amine core + methyl acrylate, then ethylenediamine, gives one generation.",
    "CDs@PAMAM (G4–G6): imaging + gene transfer.",
    "**Limit:** cationic toxicity, cost."], bullet=True, size=14)
image(s, "paper6_fig2_dendrimers.png", 10.3, 1.5, 2.48, 4.9, border=True)
caption(s, 10.2, 6.45, 2.7, "Paper 2, Fig. 2")

# =========================================================== 19. Release
s = new_slide(P2, "Controlled release and stimuli-responsive systems")
table(s, 0.55, 1.5, 6.6, [
    ["Parameter", "Conventional", "Controlled release"],
    ["Blood level", "Fluctuating", "Constant for a period"],
    ["Bioavailability", "Poor", "Better"],
    ["Dosing", "Frequent", "Less frequent"],
    ["Premature metabolism", "Frequent", "Protected"],
    ["Rate-limiting step", "Absorption", "Release from dosage form"],
    ["Release", "Immediate", "Slow, over time"],
    ["Patient compliance", "Poor", "High"]],
    col_w=[2.4, 1.7, 2.5], size=14, header_size=15, row_h=0.55)
text(s, 0.55, 6.05, 6.6, 0.4, "Paper 2, Table 2", size=12, color=SLATE)
card(s, 7.4, 1.5, 5.38, 2.5, "Stimuli-responsive (\"smart\") carriers", [
    "Release the drug on a local signal: pH, temperature, enzymes, redox.",
    "Tumours are more acidic than normal tissue, so pH-triggered carriers spare healthy cells."],
    bullet=True, size=14)
image(s, "paper6_fig3_multifunctional.png", 7.4, 4.15, 5.38, 2.35, border=True)
caption(s, 7.4, 6.52, 5.38, "Paper 2, Fig. 3: future multifunctional nanocarriers")

# =========================================================== 20. Targeting
s = new_slide(P2, "Getting the drug to the tumour: passive vs active targeting")
card(s, 0.55, 1.5, 5.4, 2.5, "Passive targeting (EPR effect)", [
    "Leaky tumour vessels let nanoparticles in.",
    "Poor lymphatic drainage keeps them there."], bullet=True, size=15)
card(s, 0.55, 4.15, 5.4, 2.6, "Active targeting", [
    "Ligands (antibodies, peptides, small molecules) bind receptors over-expressed on target cells.",
    "Examples: HER2+ breast cancer; EGFR/ALK-mutant lung cancer.",
    "**Caveat:** ligands may lack enough affinity."], bullet=True, size=14)
image(s, "paper6_fig4_tumor_targeting.png", 6.2, 1.5, 6.58, 4.9, border=True)
caption(s, 6.2, 6.45, 6.58, "Paper 2, Fig. 4: targeted drug delivery to tumour cells")

# =========================================================== 21. Challenges
s = new_slide(P2, "Why most nanocarriers have not reached the clinic")
for k, (t, b) in enumerate([
    ("Toxicity & biocompatibility", "Particles or breakdown products can build up in liver, spleen and kidneys, causing inflammation, allergy or organ damage, especially with long-term use."),
    ("Scale-up & manufacturing", "Size, shape and loading must stay consistent batch to batch. Small process changes alter safety and effect; scale-up is costly."),
    ("Biological barriers", "BBB, cell membranes and mucus layers. Options: receptor-mediated transcytosis (transferrin, antibodies), membrane-like coatings, cationic particles.")]):
    card(s, 0.55, 1.5 + k * 1.78, 6.2, 1.65, t, b, size=14, title_size=16)
image(s, "paper6_fig5_toxicity_biocompat.png", 7.0, 1.6, 5.78, 3.9, border=True)
caption(s, 7.0, 5.55, 5.78, "Paper 2, Fig. 5: biomaterial toxicity and biocompatibility")
text(s, 7.0, 5.95, 5.78, 0.8, "Paper 2 also notes the lack of standard international regulatory guidelines.",
     size=14, color=FOREST, bold=True)

# =========================================================== 22. Applications
s = new_slide(P2, "Applications: cancer, vaccines and gene delivery")
card(s, 0.55, 1.5, 4.0, 2.55, "Cancer", [
    "Deliver chemotherapy to tumour cells, sparing healthy organs.",
    "Theranostic particles carry imaging agents too; macrophage targeting is under study."],
    bullet=True, size=14)
card(s, 0.55, 4.2, 4.0, 2.55, "Gene delivery", [
    "Nanocarriers protect DNA, mRNA and siRNA and carry them into target cells.",
    "Future: CRISPR editors via liposomes or dendrimers."], bullet=True, size=14)
card(s, 4.75, 1.5, 3.4, 5.25, "Vaccines", [
    "Protein-nanoparticle and virus-like particle (VLP) vaccines mimic the virus surface.",
    "No replication, so no risk of reverting like live vaccines.",
    "Studied against SARS-CoV-2."], bullet=True, size=14)
image(s, "paper6_fig7_vlp_vaccines.png", 8.35, 1.6, 4.43, 4.7, border=True)
caption(s, 8.35, 6.35, 4.43, "Paper 2, Fig. 7: traditional vs VLP vaccines")

# =========================================================== 23. Table 4
s = new_slide(P2, "Infectious diseases: what Table 4 of Paper 2 reports")
table(s, 0.55, 1.45, 7.6, [
    ["Disease", "Reported cure rate", "Nano technologies"],
    ["Bacterial infections", "90–95% (right antibiotic)", "Silver/gold NPs, AMPs"],
    ["Malaria", "90%+ (if early)", "Lipid NPs, micelles"],
    ["Pneumonia", "80–90%", "NPs, nanoshells, AMPs"],
    ["Tuberculosis", "70–90% (drug-resistant)", "Liposomes, SLNs, polymeric NPs"],
    ["Fungal infections", "70–80%", "Polymeric NPs, liposomes"],
    ["Leishmaniasis", "70–80%", "Liposomes, nano-antimonials"],
    ["Chagas disease", "60–80% (early)", "Controlled-release NPs"],
    ["HIV/AIDS", "Moderate (not curable)", "Dendrimers, liposomes"],
    ["Dengue, Zika", "No cure yet", "Nanoemulsions, lipid NPs"]],
    col_w=[2.2, 2.6, 2.8], size=13, header_size=14, row_h=0.47)
rect(s, 8.4, 1.45, 4.38, 5.3, FOREST)
text(s, 8.65, 1.6, 3.9, 0.45, "How to read this table", size=18, color=WHITE, bold=True)
text(s, 8.65, 2.15, 3.9, 4.5, [
    "These are overall treatment outcomes cited from other studies.",
    "They are **not** head-to-head comparisons of nano versus conventional formulations.",
    "So they show where nanocarriers are being tried, not how much they add.",
    "TB and bacterial infections link directly to Part A."],
    size=15, color=WHITE, bullet=True, spacing=10)

# =========================================================== 24. Future + assessment
s = new_slide(P2, "Future directions and assessment of Paper 2")
card(s, 0.55, 1.5, 6.03, 5.25, "Future directions (per the paper)", [
    "Personalised carriers matched to a patient's genetic profile",
    "Gene therapy, including CRISPR delivery",
    "Multi-drug carriers for HIV and cancer: synergy, less resistance",
    "Theranostic platforms; better *in vivo* models",
    "AI/ML to design carriers; standard global regulation"], bullet=True, size=16)
card(s, 6.75, 1.5, 6.03, 2.3, "Strengths", [
    "Wide coverage with useful summary tables (Tables 1, 3, 5, 6).",
    "Names real clinical products for each platform."], bullet=True, size=16, fill=PALE)
card(s, 6.75, 3.95, 6.03, 2.8, "Limitations", [
    "Broad but shallow; few quantitative comparisons.",
    "Some oncology content (CAR-T, checkpoint inhibitors) is not nano-specific.",
    "Table 4 lacks a comparison baseline."], bullet=True, size=16, fill=PALE)

# =========================================================== 25. Linking
s = new_slide("Synthesis", "Linking the two papers: nanotechnology for AMR")
cols = [("Paper 1 needs", ["Drugs that reach bacteria inside biofilms", "Ways to beat efflux pumps",
                            "ASSURED rapid diagnostics", "Safe delivery of AMPs and old antibiotics"]),
        ("Paper 2 offers", ["Liposomes, SLNs, polymeric NPs for antibiotics (e.g. ciprofloxacin SLNs, TB carriers)",
                             "Silver and gold NPs; AMP carriers", "Nanobiosensors and quantum dots"]),
        ("Both still face", ["Batch-to-batch consistency", "Toxicity and long-term safety",
                              "Regulation of new or combined products", "Both call for AI/ML"])]
for k, (t, items) in enumerate(cols):
    x = 0.55 + k * 4.13
    rect(s, x, 1.5, 3.97, 0.6, FOREST if k != 1 else MID)
    text(s, x + 0.2, 1.57, 3.6, 0.45, t, size=18, color=WHITE, bold=True)
    rect(s, x, 2.1, 3.97, 4.0, MINT)
    text(s, x + 0.2, 2.25, 3.6, 3.8, items, size=16, bullet=True, spacing=10)
for k in range(2):
    a = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(4.36 + k * 4.13), Inches(3.8), Inches(0.35), Inches(0.4))
    a.fill.solid(); a.fill.fore_color.rgb = GOLD; a.line.fill.background()
text(s, 0.55, 6.25, 12.23, 0.6, "Nanocarriers are one practical route to make existing antibiotics work again, but they carry their own translation problems.",
     size=15, color=FOREST, bold=True)

# =========================================================== 26. Conclusion
s = new_slide("Conclusion", "Conclusions")
text(s, 0.55, 1.55, 7.3, 4.6, [
    "WHO's BPPL turns AMR into a ranked to-do list; the 2024 edition adds rifampicin-resistant TB and other combinations.",
    "The pipeline is the bottleneck: economics and the Gram-negative gap matter more than any single technology.",
    "Nanocarriers improve solubility, targeting and release; liposomes and polymeric NPs lead in the clinic.",
    "Toxicity, scale-up and regulation limit both nano-medicine and new anti-AMR tools.",
    "Science and policy need to move together."],
    size=17, bullet=True, spacing=12)
rect(s, 8.15, 1.55, 4.63, 3.4, FOREST)
text(s, 8.4, 1.75, 4.15, 2.6,
     "\"If we don't look, we don't see, and if we don't see, we will respond too late.\"",
     size=20, color=WHITE, bold=True)
text(s, 8.4, 4.25, 4.15, 0.5, "— closing line of Paper 1", size=14, color=MINT)
text(s, 8.15, 5.25, 4.63, 0.7, "Thank you", size=32, color=FOREST, bold=True, align=PP_ALIGN.CENTER)
text(s, 8.15, 5.95, 4.63, 0.5, "Questions are welcome", size=17, color=SLATE, align=PP_ALIGN.CENTER)

footers()
prs.save(OUT)
print("saved", OUT, len(SLIDES), "slides")
