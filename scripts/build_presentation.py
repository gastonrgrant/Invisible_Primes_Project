"""Build the Invisible Primes draft PowerPoint deck."""

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

ROOT = Path(__file__).resolve().parents[1]
CHARTS = ROOT / "outputs" / "charts"
OUT = ROOT / "outputs" / "Invisible_Primes_Draft_Slides.pptx"

# 16:9
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

NAVY = RGBColor(0x1D, 0x35, 0x5C)
TEAL = RGBColor(0x2A, 0x9D, 0x8F)
DARK = RGBColor(0x22, 0x22, 0x22)
GRAY = RGBColor(0x55, 0x55, 0x55)
LIGHT = RGBColor(0xF4, 0xF6, 0xF8)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
ACCENT = RGBColor(0xE7, 0x6F, 0x51)


def add_bg(slide, color=LIGHT):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()


def add_bar(slide, color=NAVY, height=Inches(0.15)):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()


def set_run(run, size=18, bold=False, color=DARK, font="Calibri"):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.name = font


def add_title(slide, text, top=Inches(0.35), size=32):
    box = slide.shapes.add_textbox(Inches(0.6), top, Inches(12.1), Inches(0.8))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = text
    set_run(run, size=size, bold=True, color=NAVY)
    return box


def add_bullets(slide, items, left=Inches(0.7), top=Inches(1.3), width=Inches(11.8), height=Inches(5.5), size=18):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.level = item.get("level", 0)
        p.space_after = Pt(8)
        run = p.add_run()
        run.text = item["text"]
        set_run(run, size=size - 2 * item.get("level", 0), bold=item.get("bold", False), color=item.get("color", DARK))
    return box


def add_footer(slide, text):
    box = slide.shapes.add_textbox(Inches(0.6), Inches(7.05), Inches(12), Inches(0.3))
    p = box.text_frame.paragraphs[0]
    run = p.add_run()
    run.text = text
    set_run(run, size=11, color=GRAY)


def add_image(slide, path, left, top, width=None, height=None):
    if width and height:
        slide.shapes.add_picture(str(path), left, top, width=width, height=height)
    elif width:
        slide.shapes.add_picture(str(path), left, top, width=width)
    else:
        slide.shapes.add_picture(str(path), left, top, height=height)


def new_slide():
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    add_bg(slide)
    add_bar(slide)
    return slide


# 1 Title
s = new_slide()
add_bg(s, WHITE)
add_bar(s, TEAL, Inches(0.2))
box = s.shapes.add_textbox(Inches(0.8), Inches(2.2), Inches(11.5), Inches(1.2))
r = box.text_frame.paragraphs[0].add_run()
r.text = "Invisible Primes"
set_run(r, size=48, bold=True, color=NAVY)
box2 = s.shapes.add_textbox(Inches(0.8), Inches(3.4), Inches(11.5), Inches(1.2))
r = box2.text_frame.paragraphs[0].add_run()
r.text = "Finding creditworthy borrowers hidden in subprime grades\n— and checking whether those loans were good investments"
set_run(r, size=22, color=GRAY)
box3 = s.shapes.add_textbox(Inches(0.8), Inches(5.5), Inches(11.5), Inches(0.8))
r = box3.text_frame.paragraphs[0].add_run()
r.text = "Draft presentation  ·  LendingClub loan data  ·  Credit default model + investment evaluation"
set_run(r, size=16, color=GRAY)

# 2 Agenda
s = new_slide()
add_title(s, "Agenda")
add_bullets(s, [
    {"text": "1. Motivation: buying mislabeled / mispriced loans"},
    {"text": "2. Key finance concepts (quick glossary)"},
    {"text": "3. Data, scope, and how we handle missing outcomes"},
    {"text": "4. Modeling approach and bakeoff"},
    {"text": "5. Results: invisible primes (default view)"},
    {"text": "6. Results: investment proof (pricing evaluation)"},
    {"text": "7. Limitations and clarifications"},
    {"text": "8. Next steps for the final presentation"},
])
add_footer(s, "Invisible Primes — draft slides")

# 3 Motivation
s = new_slide()
add_title(s, "Motivation: the bank-buying idea")
add_bullets(s, [
    {"text": "Banks and platforms sell loans priced by how risky the borrower looks on paper."},
    {"text": "A “subprime” label → higher interest rate (the price of risk)."},
    {"text": "If a buyer can tell some borrowers are safer than the label, they get:"},
    {"text": "Lower default risk than the grade implies", "level": 1},
    {"text": "While still earning the high subprime interest rate", "level": 1},
    {"text": "Our question: can machine learning find these invisible primes in LendingClub data?"},
], size=20)
add_footer(s, "Invisible Primes — draft slides")

# 4 Two questions
s = new_slide()
add_title(s, "Two questions — one model")
add_bullets(s, [
    {"text": "Default question: Are some D–G borrowers actually about as safe as A–B / grade B?"},
    {"text": "Investment question: Were those loans good buys using real cash returned?"},
    {"text": "Scope lock (per midterm feedback): we build ONE credit-default model."},
    {"text": "Pricing / investment is evaluation-only — not a second trained pricing model.", "bold": True},
    {"text": "Punchline we want: we flagged low-grade loans as good buys — and cash outcomes agree."},
], size=20)
add_footer(s, "Invisible Primes — draft slides")

# 5 Glossary 1
s = new_slide()
add_title(s, "Finance concepts: grades, default, interest")
add_bullets(s, [
    {"text": "LendingClub grade (A–G): the seller’s risk label. A is safest; G is riskiest."},
    {"text": "Prime on paper: grades A–B. Subprime on paper (here): grades D–G."},
    {"text": "Default / charge-off: borrower stops paying; lender writes the loan off as a loss."},
    {"text": "Interest rate: compensation for risk. Higher grade risk → higher rate."},
    {"text": "Important: FICO barely moves from B→G here; the grade uses much more than FICO."},
], size=19)
add_footer(s, "Invisible Primes — draft slides")

# 6 Grade ladder chart
s = new_slide()
add_title(s, "Concept check: grade tracks default risk")
add_image(s, CHARTS / "grade_default_ladder.png", Inches(1.5), Inches(1.2), width=Inches(10.2))
add_footer(s, "Training period default rates by LendingClub grade")

# 7 Glossary 2
s = new_slide()
add_title(s, "Finance concepts: return, prepayment, LGD")
add_bullets(s, [
    {"text": "Realized return: (cash received ÷ amount lent) − 1. Negative means got back less than lent."},
    {"text": "Prepayment: borrower pays off early → less total interest than the full schedule."},
    {"text": "LGD (loss given default): share of the loan lost when someone defaults."},
    {"text": "Midterm: we assumed ~60% LGD. Now: we measure it from actual recoveries (~62% observed)."},
    {"text": "Cash formula we use:", "bold": True},
    {"text": "money back = principal + interest + late fees + recoveries − collection fees", "level": 1},
    {"text": "realized return = money back / loan amount − 1", "level": 1},
], size=18)
add_footer(s, "Invisible Primes — draft slides")

# 8 Data
s = new_slide()
add_title(s, "Dataset: full LendingClub accepted-loan tape")
add_bullets(s, [
    {"text": "Source: public LendingClub accepted loans (2007–2018Q4), ~2.26M rows, 151 columns."},
    {"text": "Upgrade from midterm: now includes payments, recoveries, and richer status labels."},
    {"text": "Time splits (out-of-time, like a real buyer):"},
    {"text": "Train: 2014–2015  ·  Validation: H1 2016  ·  Test: mid-2016–2018 (resolved only)", "level": 1},
    {"text": "Analysis set: ~1.12M resolved loans after filters."},
], size=19)
add_footer(s, "Invisible Primes — draft slides")

# 9 Missing targets
s = new_slide()
add_title(s, "Missing / unresolved outcomes — what we did")
add_bullets(s, [
    {"text": "Dropped 912,602 unresolved loans (Current, Late, In Grace, missing status)."},
    {"text": "Kept only final outcomes: Fully Paid vs Charged Off / Default."},
    {"text": "Why: cannot supervise or honestly evaluate without a known outcome."},
    {"text": "Clarification: this biases the test set toward early defaults and early payoffs,", "bold": True},
    {"text": "especially for 60-month loans still outstanding. Absolute returns look worse than a live book.", "level": 1},
], size=19)
add_footer(s, "Invisible Primes — draft slides")

# 10 Method
s = new_slide()
add_title(s, "How we find invisible primes")
add_bullets(s, [
    {"text": "Model type: supervised classification — predict chance of default."},
    {"text": "Compared: logistic regression, random forest, histogram gradient boosting."},
    {"text": "Each in borrower-only and buyer (adds grade + interest rate) versions."},
    {"text": "Baselines: (1) LendingClub grade-only rates  (2) logistic on borrower features."},
    {"text": "Winner chosen on validation (within-grade ROC-AUC). Threshold frozen, then tested once."},
    {"text": "Invisible prime filter: grade D–G AND predicted default risk ≤ validation threshold (~13.6%)."},
], size=18)
add_footer(s, "Invisible Primes — draft slides")

# 11 Bakeoff chart
s = new_slide()
add_title(s, "Model bakeoff (validation within-grade ROC-AUC)")
add_image(s, CHARTS / "model_bakeoff.png", Inches(1.3), Inches(1.15), width=Inches(10.5))
add_footer(s, "Winner: hgb_buyer (gradient boosting + LendingClub grade/rate)")

# 12 Bakeoff table notes
s = new_slide()
add_title(s, "Bakeoff takeaway")
add_bullets(s, [
    {"text": "Winner: HistGradientBoosting buyer model (uses borrower details + grade/rate)."},
    {"text": "Validation ROC-AUC ≈ 0.73; within-grade ROC-AUC ≈ 0.62 (grade-only ≈ 0.54)."},
    {"text": "Within-grade skill matters: same letter grade, can we still rank who defaults?"},
    {"text": "If within-grade AUC were ~0.50, there would be nothing to buy cheap."},
    {"text": "Buyer versions beat borrower-only → we use the seller’s grade, we don’t ignore it."},
], size=19)
add_footer(s, "Invisible Primes — draft slides")

# 13 Default results table
s = new_slide()
add_title(s, "Results: invisible primes (default view)")
add_bullets(s, [
    {"text": "Test-set flagged loans: 1,699  |  Threshold frozen on validation (~13.6% predicted risk)"},
    {"text": "Group                          Loans      Default     Avg interest"},
    {"text": "Prime A–B                     151,103        12.5%            9.4%"},
    {"text": "Grade B                        98,424        15.6%           10.6%"},
    {"text": "Invisible primes                1,699        15.6%           19.3%", "bold": True, "color": TEAL},
    {"text": "Other D–G                      82,121        37.5%           21.6%"},
    {"text": "They default like grade B while earning roughly double the interest rate."},
], size=18)
add_footer(s, "Invisible Primes — draft slides")

# 14 Default chart
s = new_slide()
add_title(s, "Invisible primes default like prime / near-prime borrowers")
add_image(s, CHARTS / "default_rates_by_group.png", Inches(1.4), Inches(1.15), width=Inches(10.4))
add_footer(s, "Test period actual default rates")

# 15 Profile
s = new_slide()
add_title(s, "What makes them “invisible”?")
add_bullets(s, [
    {"text": "Similar credit scores to other D–G borrowers — FICO alone does not reveal them."},
    {"text": "Lower debt-to-income (median ~13 vs ~21)."},
    {"text": "Much smaller loans relative to income (median ~4% vs ~25%)."},
    {"text": "Interpretation: the grade overstates risk for borrowers who borrow little relative to income."},
    {"text": "Clarification: this is misgraded among approved near-prime FICO borrowers (≥660),", "bold": True},
    {"text": "not proof that people with truly bad credit scores are secretly safe.", "level": 1},
], size=18)
add_footer(s, "Invisible Primes — draft slides")

# 16 Investment results
s = new_slide()
add_title(s, "Results: investment proof (evaluation only)")
add_bullets(s, [
    {"text": "Uses actual payments, prepayments, and recoveries — no assumed LGD."},
    {"text": "Group                         Realized return"},
    {"text": "Invisible primes                      −1.2%", "bold": True, "color": TEAL},
    {"text": "Prime A–B                             −1.4%"},
    {"text": "Grade B                               −2.4%"},
    {"text": "Other D–G                            −14.0%"},
    {"text": "Relative story: flagged loans ≈ prime on cash, far better than buying D–G blindly."},
], size=19)
add_footer(s, "Invisible Primes — draft slides")

# 17 Returns chart
s = new_slide()
add_title(s, "Realized cash returns by group")
add_image(s, CHARTS / "realized_returns_by_group.png", Inches(1.4), Inches(1.15), width=Inches(10.4))
add_footer(s, "Negative absolutes are expected in this resolved-only sample — compare groups")

# 18 Why negative
s = new_slide()
add_title(s, "Why are realized returns negative?")
add_image(s, CHARTS / "why_returns_negative.png", Inches(0.6), Inches(1.15), width=Inches(6.5))
add_bullets(s, [
    {"text": "Paid loans earn ~+10% on average (many prepaid early)."},
    {"text": "Defaults lose ~−62% on average (observed LGD)."},
    {"text": "~22% defaults are enough to pull group averages below zero."},
    {"text": "Resolved-only test set overweights early defaults & early payoffs."},
    {"text": "So: trust relative gaps more than absolute %. ", "bold": True},
], left=Inches(7.3), top=Inches(1.4), width=Inches(5.5), height=Inches(5), size=16)
add_footer(s, "Invisible Primes — draft slides")

# 19 Limitations
s = new_slide()
add_title(s, "Limitations & clarifications")
add_bullets(s, [
    {"text": "Resolved-only evaluation biases absolute returns downward."},
    {"text": "One economic period (2016–2018); need more vintages / stress periods."},
    {"text": "Invisible-prime group is selective (~1,700 loans) — niche, not a huge market."},
    {"text": "Loan size vs income may drive part of the effect (person vs small loan)."},
    {"text": "No rejected applicants → cannot claim results for true deep-subprime credit."},
    {"text": "Features like state need fairness review before real lending use."},
], size=18)
add_footer(s, "Invisible Primes — draft slides")

# 20 Feedback checklist
s = new_slide()
add_title(s, "Midterm feedback — how we addressed it")
add_bullets(s, [
    {"text": "Pick one scope: default model; investment usefulness via evaluation only."},
    {"text": "Missing targets: explicitly drop unresolved loans and justify."},
    {"text": "Baselines: grade-only + logistic regression stated up front."},
    {"text": "Expanded models: logistic vs random forest vs gradient boosting compared."},
    {"text": "Beyond midterm: full payment/recovery tape + validation-first threshold."},
], size=19)
add_footer(s, "Invisible Primes — draft slides")

# 21 Next steps
s = new_slide()
add_title(s, "Next steps before the final presentation")
add_bullets(s, [
    {"text": "Polish slides / speaker notes; assign sections to group members."},
    {"text": "Stress-test across more issue-year windows if time allows."},
    {"text": "Simple-rule baseline: e.g. “grade D + low DTI + low loan-to-income.”"},
    {"text": "Explainability: why the model flags each borrower (feature contributions)."},
    {"text": "Optional: annualize returns or IRR-style metrics for a cleaner investor story."},
], size=19)
add_footer(s, "Invisible Primes — draft slides")

# 22 Closing
s = new_slide()
add_bg(s, WHITE)
add_bar(s, TEAL, Inches(0.2))
box = s.shapes.add_textbox(Inches(0.8), Inches(2.3), Inches(11.5), Inches(2.5))
tf = box.text_frame
tf.word_wrap = True
r = tf.paragraphs[0].add_run()
r.text = "Bottom line"
set_run(r, size=28, bold=True, color=NAVY)
p = tf.add_paragraph()
p.space_before = Pt(16)
r = p.add_run()
r.text = (
    "LendingClub’s grades misjudge a real (small) set of borrowers. "
    "Our default model finds D–G loans that default like grade B. "
    "Using actual payments and recoveries, those loans look far better investments "
    "than buying subprime grades blindly."
)
set_run(r, size=22, color=DARK)

prs.save(OUT)
print(f"Wrote {OUT}")
