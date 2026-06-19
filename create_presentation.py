"""
Generates Benori_Churn_Prediction_Navneet.pptx — 5-slide assignment presentation.
Run: python3 create_presentation.py
"""

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import os

# ── Colour palette ─────────────────────────────────────────────────────────────
NAVY   = RGBColor(0x1F, 0x38, 0x64)   # header bar
BLUE   = RGBColor(0x2E, 0x75, 0xB6)   # accent / table header
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
DARK   = RGBColor(0x1A, 0x1A, 0x2E)   # body text
LGREY  = RGBColor(0xF2, 0xF2, 0xF2)   # table alt row
GREEN  = RGBColor(0x37, 0x96, 0x37)   # positive highlights
GOLD   = RGBColor(0xFF, 0xC0, 0x00)   # star highlight
MGREY  = RGBColor(0x70, 0x70, 0x70)   # footer text

SLIDE_W = Inches(13.33)
SLIDE_H = Inches(7.5)


# ── Helpers ────────────────────────────────────────────────────────────────────

def new_prs():
    prs = Presentation()
    prs.slide_width  = SLIDE_W
    prs.slide_height = SLIDE_H
    return prs


def blank_slide(prs):
    blank_layout = prs.slide_layouts[6]   # completely blank
    return prs.slides.add_slide(blank_layout)


def add_rect(slide, left, top, width, height, fill_color, border_color=None):
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        left, top, width, height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(0.5)
    else:
        shape.line.fill.background()
    return shape


def add_textbox(slide, text, left, top, width, height,
                font_size=16, bold=False, color=DARK,
                align=PP_ALIGN.LEFT, wrap=True, italic=False):
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf    = txBox.text_frame
    tf.word_wrap = wrap
    p  = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size  = Pt(font_size)
    run.font.bold  = bold
    run.font.italic = italic
    run.font.color.rgb = color
    return txBox


def header_bar(slide, title_text, slide_num, total=5):
    """Dark navy header bar with title and slide counter."""
    add_rect(slide, 0, 0, SLIDE_W, Inches(1.0), NAVY)
    # Title
    add_textbox(slide, title_text,
                Inches(0.3), Inches(0.12), Inches(11.5), Inches(0.75),
                font_size=26, bold=True, color=WHITE)
    # Slide counter
    add_textbox(slide, f"{slide_num} / {total}",
                Inches(12.2), Inches(0.30), Inches(0.9), Inches(0.4),
                font_size=11, color=RGBColor(0xBB, 0xCC, 0xDD),
                align=PP_ALIGN.RIGHT)


def footer_bar(slide, text):
    """Thin navy footer strip."""
    add_rect(slide, 0, Inches(7.1), SLIDE_W, Inches(0.4), NAVY)
    add_textbox(slide, text,
                Inches(0.3), Inches(7.12), Inches(12.5), Inches(0.35),
                font_size=10, color=RGBColor(0xBB, 0xCC, 0xDD))


def add_table(slide, headers, rows,
              left, top, width, height,
              header_bg=BLUE, alt_bg=LGREY,
              font_size=13, highlight_last=False):
    """Add a styled table. highlight_last bolds the last data row."""
    ncols = len(headers)
    nrows = len(rows) + 1   # +1 for header

    tbl = slide.shapes.add_table(nrows, ncols, left, top, width, height).table

    # Column widths (equal split)
    col_w = width // ncols
    for i in range(ncols):
        tbl.columns[i].width = col_w

    def style_cell(cell, text, bg, fg=WHITE, bold=False, align=PP_ALIGN.LEFT, fs=None):
        cell.fill.solid()
        cell.fill.fore_color.rgb = bg
        tf = cell.text_frame
        tf.word_wrap = True
        p  = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        run.font.size  = Pt(fs or font_size)
        run.font.bold  = bold
        run.font.color.rgb = fg

    # Header row
    for ci, h in enumerate(headers):
        style_cell(tbl.cell(0, ci), h, header_bg, WHITE, bold=True,
                   align=PP_ALIGN.CENTER)

    # Data rows
    for ri, row in enumerate(rows):
        is_last = (ri == len(rows) - 1)
        bg = alt_bg if ri % 2 else WHITE
        fg = DARK
        bold = highlight_last and is_last
        if bold:
            bg = RGBColor(0xE2, 0xEF, 0xDA)  # light green for best row
        for ci, val in enumerate(row):
            style_cell(tbl.cell(ri + 1, ci), str(val), bg, fg,
                       bold=bold, align=PP_ALIGN.CENTER if ci > 0 else PP_ALIGN.LEFT)

    return tbl


def embed_image(slide, path, left, top, width, height):
    if os.path.exists(path):
        slide.shapes.add_picture(path, left, top, width, height)
    else:
        add_rect(slide, left, top, width, height, LGREY)
        add_textbox(slide, f"[{os.path.basename(path)}]",
                    left + Inches(0.1), top + height // 2 - Pt(10),
                    width - Inches(0.2), Inches(0.4),
                    font_size=11, color=MGREY, align=PP_ALIGN.CENTER)


def callout_box(slide, text, left, top, width, height):
    """Light-blue callout box for rationale text."""
    add_rect(slide, left, top, width, height,
             RGBColor(0xDE, 0xEB, 0xF7), BLUE)
    add_textbox(slide, text,
                left + Inches(0.15), top + Inches(0.1),
                width - Inches(0.3), height - Inches(0.2),
                font_size=13, italic=True, color=NAVY)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 1 — Approach & Methodology
# ══════════════════════════════════════════════════════════════════════════════

def slide1(prs):
    sl = blank_slide(prs)
    header_bar(sl, "Customer Churn Prediction  —  Approach & Methodology", 1)
    footer_bar(sl, "Navneet Singh  |  Benori Evaluation Assignment  |  June 2026")

    # ── Left column: 5-step pipeline ─────────────────────────────────────────
    steps = [
        ("1", "Data Preparation & EDA",
         "541K+ transactions cleaned; removed missing IDs, cancellations, bad prices"),
        ("2", "Feature Engineering",
         "13 customer-level RFM+ features built from pre-snapshot history"),
        ("3", "Churn Definition & Labeling",
         "90-day inactivity window; 28.1 % churn rate across 3,905 customers"),
        ("4", "Model Development & Tuning",
         "3 models benchmarked; Gradient Boosting tuned via RandomizedSearchCV"),
        ("5", "Evaluation & Business Recommendations",
         "ROC-AUC, Precision/Recall/F1 on held-out test set; 4-tier risk strategy"),
    ]

    y = Inches(1.15)
    for num, title, desc in steps:
        # Numbered circle
        add_rect(sl, Inches(0.3), y, Inches(0.45), Inches(0.45), BLUE)
        add_textbox(sl, num,
                    Inches(0.31), y + Inches(0.03),
                    Inches(0.43), Inches(0.4),
                    font_size=14, bold=True, color=WHITE, align=PP_ALIGN.CENTER)
        # Step title
        add_textbox(sl, title,
                    Inches(0.88), y,
                    Inches(7.2), Inches(0.28),
                    font_size=14, bold=True, color=NAVY)
        # Step description
        add_textbox(sl, desc,
                    Inches(0.88), y + Inches(0.28),
                    Inches(7.2), Inches(0.26),
                    font_size=12, color=DARK)
        y += Inches(0.98)

    # ── Right column: tools & dataset info ───────────────────────────────────
    add_rect(sl, Inches(8.55), Inches(1.15), Inches(4.5), Inches(5.4),
             RGBColor(0xF0, 0xF4, 0xFA), BLUE)

    add_textbox(sl, "Tools & Libraries",
                Inches(8.75), Inches(1.25), Inches(4.1), Inches(0.35),
                font_size=15, bold=True, color=NAVY)

    tools = [
        "Python 3.11",
        "pandas · numpy",
        "scikit-learn (LR, RF, GBM)",
        "RandomizedSearchCV (5-fold CV)",
        "matplotlib · seaborn",
        "python-pptx (this deck)",
    ]
    ty = Inches(1.68)
    for tool in tools:
        add_textbox(sl, f"  ▸  {tool}",
                    Inches(8.75), ty, Inches(4.1), Inches(0.32),
                    font_size=13, color=DARK)
        ty += Inches(0.4)

    # Dataset summary box
    add_rect(sl, Inches(8.55), Inches(4.8), Inches(4.5), Inches(1.65),
             NAVY)
    ds_lines = [
        "Dataset: Online Retail (UCI)",
        "Period:  Dec 2010 – Dec 2011",
        "Rows:    541,909 transactions",
        "Customers: 4,372 unique IDs",
    ]
    dy = Inches(4.88)
    for line in ds_lines:
        add_textbox(sl, line,
                    Inches(8.75), dy, Inches(4.1), Inches(0.3),
                    font_size=12, color=WHITE)
        dy += Inches(0.35)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 2 — Data Preparation & Key EDA Findings
# ══════════════════════════════════════════════════════════════════════════════

def slide2(prs):
    sl = blank_slide(prs)
    header_bar(sl, "Data Preparation & Key EDA Findings", 2)
    footer_bar(sl, "Navneet Singh  |  Benori Evaluation Assignment  |  June 2026")

    # ── Left: data quality table ──────────────────────────────────────────────
    add_textbox(sl, "Data Quality Issues Identified & Resolved",
                Inches(0.3), Inches(1.1), Inches(6.2), Inches(0.35),
                font_size=14, bold=True, color=NAVY)

    q_headers = ["Issue", "Scale", "Treatment"]
    q_rows = [
        ["Missing CustomerID",       "24.9 % of rows", "Dropped — guest checkouts have no churn identity"],
        ["Cancellation invoices ('C')", "~720 invoices", "Separated → used to build return-rate feature"],
        ["UnitPrice ≤ 0",             "0.3 % of rows",  "Removed — corrupted / internal transfer lines"],
        ["Negative Quantity (non-return)", "< 0.1 %",   "Removed — data entry errors"],
    ]
    add_table(sl, q_headers, q_rows,
              Inches(0.3), Inches(1.5), Inches(6.3), Inches(2.4),
              font_size=12)

    # ── Key EDA findings bullets ───────────────────────────────────────────────
    add_textbox(sl, "Key EDA Findings",
                Inches(0.3), Inches(4.05), Inches(6.2), Inches(0.3),
                font_size=14, bold=True, color=NAVY)

    findings = [
        "Revenue spikes Oct–Nov (holiday prep); Jan drop is post-seasonal",
        "United Kingdom = 85 %+ of revenue; Germany, France are top internationals",
        "Median inter-purchase gap: ~35 days  |  P90 gap: ~120 days",
        "Order values are highly right-skewed — top 0.5 % capped (winsorised)",
    ]
    fy = Inches(4.42)
    for f in findings:
        add_textbox(sl, f"  •  {f}",
                    Inches(0.3), fy, Inches(6.2), Inches(0.38),
                    font_size=12, color=DARK)
        fy += Inches(0.4)

    # ── Right: inter-purchase gap chart ───────────────────────────────────────
    add_textbox(sl, "Inter-Purchase Gap Distribution",
                Inches(6.85), Inches(1.1), Inches(6.2), Inches(0.35),
                font_size=14, bold=True, color=NAVY)
    embed_image(sl, "fig_03_inter_purchase_gaps.png",
                Inches(6.85), Inches(1.5), Inches(6.15), Inches(3.8))

    callout_box(sl,
                "P90 gap ≈ 120 days → sets upper bound for churn window.\n"
                "Choosing 90 days (3× median) minimises false labelling of "
                "infrequent-but-loyal buyers.",
                Inches(6.85), Inches(5.4), Inches(6.15), Inches(1.35))


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 3 — Churn Definition & Feature Engineering
# ══════════════════════════════════════════════════════════════════════════════

def slide3(prs):
    sl = blank_slide(prs)
    header_bar(sl, "Churn Definition & Feature Engineering", 3)
    footer_bar(sl, "Navneet Singh  |  Benori Evaluation Assignment  |  June 2026")

    # ── Churn definition table ────────────────────────────────────────────────
    add_textbox(sl, "Churn Label Definition",
                Inches(0.3), Inches(1.1), Inches(12.7), Inches(0.3),
                font_size=14, bold=True, color=NAVY)

    cd_headers = ["Snapshot Date", "Observation Window", "Churn Label", "Churn Rate"]
    cd_rows    = [["30 Sep 2011",
                   "90 days  (Oct 1 – Dec 9, 2011)",
                   "No purchase in window  →  Churned = 1",
                   "28.1 %  (1,096 / 3,905)"]]
    add_table(sl, cd_headers, cd_rows,
              Inches(0.3), Inches(1.48), Inches(12.7), Inches(0.85),
              font_size=13)

    callout_box(sl,
                "Rationale: 90 days ≈ 3× median inter-purchase gap (P90 of the gap "
                "distribution). Shorter windows mislabel slow-but-loyal buyers as "
                "churned. 90 days also maps to one business quarter — practical for "
                "campaign planning cycles.",
                Inches(0.3), Inches(2.4), Inches(12.7), Inches(0.85))

    # ── Feature table ─────────────────────────────────────────────────────────
    add_textbox(sl, "Engineered Features  (13 total — all computed before snapshot to prevent leakage)",
                Inches(0.3), Inches(3.38), Inches(12.7), Inches(0.3),
                font_size=14, bold=True, color=NAVY)

    feat_headers = ["Category", "Features"]
    feat_rows = [
        ["Recency",   "recency_days  —  days since last purchase"],
        ["Frequency", "n_orders,  orders_per_month"],
        ["Monetary",  "total_spend,  avg_order_val,  spend_last_30d / 60d / 90d"],
        ["Tenure",    "tenure_days  —  days from first to last purchase"],
        ["Returns",   "return_rate  —  cancelled orders / total orders"],
        ["Product",   "n_products,  avg_items_per_order"],
        ["Geography", "is_uk  —  binary flag (UK vs international)"],
    ]
    add_table(sl, feat_headers, feat_rows,
              Inches(0.3), Inches(3.75), Inches(12.7), Inches(3.0),
              font_size=13)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 4 — Model Performance
# ══════════════════════════════════════════════════════════════════════════════

def slide4(prs):
    sl = blank_slide(prs)
    header_bar(sl, "Model Development & Performance", 4)
    footer_bar(sl, "Navneet Singh  |  Benori Evaluation Assignment  |  June 2026")

    # ── Left: model comparison table ─────────────────────────────────────────
    add_textbox(sl, "Model Comparison (held-out test set, 20%)",
                Inches(0.3), Inches(1.1), Inches(6.5), Inches(0.3),
                font_size=14, bold=True, color=NAVY)

    m_headers = ["Model", "ROC-AUC", "Precision", "Recall", "F1"]
    m_rows = [
        ["Logistic Regression",          "0.822", "—",     "—",     "0.606"],
        ["Random Forest",                "0.799", "—",     "—",     "0.585"],
        ["Gradient Boosting (baseline)", "0.803", "—",     "—",     "0.495"],
        ["Gradient Boosting Tuned  ★",  "0.815", "0.596", "0.438", "0.505"],
    ]
    add_table(sl, m_headers, m_rows,
              Inches(0.3), Inches(1.5), Inches(6.5), Inches(2.1),
              font_size=12, highlight_last=True)

    # Tuning detail
    callout_box(sl,
                "Tuning: RandomizedSearchCV  ·  40 iterations  ·  5-fold stratified CV  "
                "·  F1 scoring\n"
                "Best params: n_estimators=200, lr=0.03, max_depth=3, subsample=0.6",
                Inches(0.3), Inches(3.72), Inches(6.5), Inches(1.0))

    # Metric rationale
    add_textbox(sl, "Why Recall is the Primary Metric",
                Inches(0.3), Inches(4.85), Inches(6.5), Inches(0.3),
                font_size=13, bold=True, color=NAVY)
    bullets = [
        "False Negative (missed churner) → customer leaves → lose full LTV",
        "False Positive (loyal flagged) → unnecessary voucher → low cost",
        "Cost asymmetry strongly favours Recall; F1 used as secondary guard",
    ]
    by = Inches(5.18)
    for b in bullets:
        add_textbox(sl, f"  •  {b}",
                    Inches(0.3), by, Inches(6.5), Inches(0.35),
                    font_size=12, color=DARK)
        by += Inches(0.38)

    # ── Right: feature importance chart ──────────────────────────────────────
    add_textbox(sl, "Top Churn Drivers (Feature Importance)",
                Inches(7.05), Inches(1.1), Inches(6.0), Inches(0.3),
                font_size=14, bold=True, color=NAVY)
    embed_image(sl, "fig_11_feature_importance.png",
                Inches(7.05), Inches(1.48), Inches(6.0), Inches(5.25))


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 5 — Business Recommendations
# ══════════════════════════════════════════════════════════════════════════════

def slide5(prs):
    sl = blank_slide(prs)
    header_bar(sl, "Business Recommendations & Deployment Strategy", 5)
    footer_bar(sl, "Navneet Singh  |  Benori Evaluation Assignment  |  June 2026")

    # ── Risk tier table ───────────────────────────────────────────────────────
    add_textbox(sl, "Customer Risk Segmentation & Recommended Actions",
                Inches(0.3), Inches(1.1), Inches(12.7), Inches(0.3),
                font_size=14, bold=True, color=NAVY)

    t_headers = ["Risk Tier", "Customers", "Avg Churn Prob", "Recommended Action"]
    t_rows = [
        ["High Risk  (≥ 75%)",      "75   (1.9%)",    "77 %",
         "Win-back: 15–20% personalised voucher, 7-day urgency window; phone VIP accounts"],
        ["Medium Risk  (50–75%)",   "754  (19.3%)",   "62 %",
         "Re-engagement: curated product recs, early access to seasonal sale"],
        ["Low Risk  (25–50%)",      "996  (25.5%)",   "37 %",
         "Loyalty reinforcement: rewards points, thank-you gift, bundle deals"],
        ["Very Low Risk  (< 25%)",  "2,080 (53.3%)",  "10 %",
         "Standard comms — no special intervention needed"],
    ]
    add_table(sl, t_headers, t_rows,
              Inches(0.3), Inches(1.48), Inches(12.7), Inches(2.55),
              font_size=12)

    # ── Bottom left: revenue at risk chart ───────────────────────────────────
    add_textbox(sl, "Revenue at Risk by Tier",
                Inches(0.3), Inches(4.18), Inches(5.8), Inches(0.3),
                font_size=13, bold=True, color=NAVY)
    embed_image(sl, "fig_13_revenue_at_risk.png",
                Inches(0.3), Inches(4.52), Inches(5.8), Inches(2.3))

    # ── Bottom right: deployment bullets ─────────────────────────────────────
    add_textbox(sl, "Deployment Strategy",
                Inches(6.4), Inches(4.18), Inches(6.6), Inches(0.3),
                font_size=13, bold=True, color=NAVY)
    deploy = [
        "Run model monthly; integrate churn scores into CRM for campaign teams",
        "A/B test retention offers — measure incremental uplift vs. control group",
        "Alert: proactive outreach if MoM spend drops > 30%",
        "First-60-day onboarding sequence for one-time buyers (highest churn risk)",
        "Reduce return friction — faster refunds lower dissatisfaction & churn",
        "Track KPIs: churn rate reduction, revenue retained, ROI per risk tier",
    ]
    dy = Inches(4.52)
    for d in deploy:
        add_textbox(sl, f"  ▸  {d}",
                    Inches(6.4), dy, Inches(6.6), Inches(0.37),
                    font_size=12, color=DARK)
        dy += Inches(0.37)


# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    os.chdir(os.path.dirname(os.path.abspath(__file__)))

    prs = new_prs()
    slide1(prs)
    slide2(prs)
    slide3(prs)
    slide4(prs)
    slide5(prs)

    out = "Benori_Churn_Prediction_Navneet.pptx"
    prs.save(out)
    print(f"Saved: {out}  ({os.path.getsize(out):,} bytes)")
