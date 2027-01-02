"""Export the HTML decks to PowerPoint and Word copies."""

from __future__ import annotations

import json
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt, RGBColor as DocRGB
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn as ppt_qn
from pptx.util import Emu, Inches as PInches, Pt as PPt

ROOT = Path(__file__).resolve().parent
ASSET_DIR = ROOT / "export-assets"
DATA = json.loads((ROOT / "forecast-data.json").read_text(encoding="utf-8"))

BG = "F3EFE6"
INK = "1B1814"
MUTED = "6D665C"
LINE = "DDD4C6"
CARD = "FAF7F1"
RUST = "9A3F1D"
GREEN = "1B4D32"
NEDBANK_ROW = "E7EFE9"

SERIF = "Georgia"
SANS = "Calibri"

SLIDE_W = 13.333
SLIDE_H = 7.5


def rgb(value: str) -> RGBColor:
    return RGBColor.from_string(value)


def doc_rgb(value: str) -> DocRGB:
    return DocRGB.from_string(value)


def month_label(period: str) -> str:
    months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    return f"{months[int(period[5:7]) - 1]} {period[:4]}"


def recent(rows, months):
    return rows[-months:]


def save_line_chart(path: Path, history, forecast, accent: str, y_label: str, marker=None) -> None:
    history = list(history)
    forecast = list(forecast or [])
    periods = [row["period"] for row in history] + [row["period"] for row in forecast]
    xs = list(range(len(periods)))
    fig, ax = plt.subplots(figsize=(11.4, 3.15), dpi=160)
    fig.patch.set_facecolor("#" + CARD)
    ax.set_facecolor("#" + CARD)
    ax.plot(xs[: len(history)], [row["value"] for row in history], color="#" + INK, linewidth=2.2)
    if forecast:
        fx = [len(history) - 1] + [len(history) + i for i in range(len(forecast))]
        fy = [history[-1]["value"]] + [row["forecast"] for row in forecast]
        ax.plot(fx, fy, color="#" + accent, linewidth=2.2)
        ax.fill_between(
            [len(history) + i for i in range(len(forecast))],
            [row["low"] for row in forecast],
            [row["high"] for row in forecast],
            color="#" + accent,
            alpha=0.18,
            linewidth=0,
        )
    if marker:
        index = periods.index(marker["period"])
        ax.scatter([index], [marker["value"]], color="#" + INK, s=28, zorder=5)
        ax.annotate(
            marker["label"],
            (index, marker["value"]),
            textcoords="offset points",
            xytext=(-8, 10),
            ha="right",
            color="#" + INK,
            fontsize=8,
        )
    ticks = [0, len(history) // 2, len(periods) - 1]
    ax.set_xticks(ticks)
    ax.set_xticklabels([month_label(periods[i]) for i in ticks], color="#" + MUTED, fontsize=8)
    ax.set_ylabel(y_label, color="#" + MUTED, fontsize=8)
    ax.tick_params(colors="#" + MUTED, labelsize=8)
    ax.grid(axis="y", color="#" + LINE, linewidth=0.8)
    for spine in ax.spines.values():
        spine.set_visible(False)
    fig.tight_layout()
    fig.savefig(path, facecolor=fig.get_facecolor())
    plt.close(fig)


def save_bar_chart(path: Path, scores: dict, winner: str, accent: str) -> None:
    labels = ["Naive", "Seasonal naive", "ARIMA", "SARIMA", "Holt-Winters"]
    keys = ["naive", "seasonal_naive", "arima", "sarima", "holt_winters"]
    values = [scores[key] for key in keys]
    colors = ["#" + accent if key == winner else "#D9CFC0" for key in keys]
    fig, ax = plt.subplots(figsize=(11.4, 3.35), dpi=160)
    fig.patch.set_facecolor("#" + CARD)
    ax.set_facecolor("#" + CARD)
    bars = ax.bar(labels, values, color=colors, width=0.62)
    for bar, value in zip(bars, values):
        ax.text(bar.get_x() + bar.get_width() / 2, value + max(values) * 0.03, f"{value:.2f}", ha="center", color="#" + MUTED, fontsize=8)
    ax.tick_params(colors="#" + MUTED, labelsize=8)
    ax.grid(axis="y", color="#" + LINE, linewidth=0.8)
    for spine in ax.spines.values():
        spine.set_visible(False)
    fig.tight_layout()
    fig.savefig(path, facecolor=fig.get_facecolor())
    plt.close(fig)


def build_charts() -> dict[str, Path]:
    ASSET_DIR.mkdir(exist_ok=True)
    charts = {
        "cpi": ASSET_DIR / "cpi.png",
        "cpi_nedbank": ASSET_DIR / "cpi-nedbank.png",
        "cpi_error": ASSET_DIR / "cpi-error.png",
        "retail_index": ASSET_DIR / "retail-index.png",
        "retail_index_nedbank": ASSET_DIR / "retail-index-nedbank.png",
        "retail_yoy": ASSET_DIR / "retail-yoy.png",
        "retail_yoy_nedbank": ASSET_DIR / "retail-yoy-nedbank.png",
        "retail_error": ASSET_DIR / "retail-error.png",
    }
    marker = {
        "period": DATA["retail_yoy"]["published"]["period"],
        "value": DATA["retail_yoy"]["published"]["value"],
        "label": "Stats SA +2.1%",
    }
    save_line_chart(charts["cpi"], recent(DATA["cpi"]["history"], 24), DATA["cpi"]["forward"], RUST, "Percent")
    save_line_chart(charts["cpi_nedbank"], recent(DATA["cpi"]["history"], 24), DATA["cpi"]["forward"], GREEN, "Percent")
    save_bar_chart(charts["cpi_error"], DATA["cpi"]["scores"], DATA["cpi"]["winner"], RUST)
    save_line_chart(charts["retail_index"], recent(DATA["retail_index"]["history"], 24), DATA["retail_index"]["forward"], RUST, "Index")
    save_line_chart(charts["retail_index_nedbank"], recent(DATA["retail_index"]["history"], 24), DATA["retail_index"]["forward"], GREEN, "Index")
    save_line_chart(charts["retail_yoy"], recent(DATA["retail_yoy"]["history"], 36), DATA["retail_yoy"]["forward"], RUST, "Percent", marker)
    save_line_chart(charts["retail_yoy_nedbank"], recent(DATA["retail_yoy"]["history"], 36), DATA["retail_yoy"]["forward"], GREEN, "Percent", marker)
    save_bar_chart(charts["retail_error"], DATA["retail_index"]["scores"], DATA["retail_index"]["winner"], RUST)
    return charts


def set_run(run, text, font, size, color, bold=False):
    run.text = text
    run.font.name = font
    run.font.size = PPt(size)
    run.font.bold = bold
    run.font.color.rgb = rgb(color)
    rpr = run._r.get_or_add_rPr()
    latin = rpr.find(ppt_qn("a:latin"))
    if latin is None:
        latin = rpr.makeelement(ppt_qn("a:latin"), {})
        rpr.append(latin)
    latin.set("typeface", font)


def add_text(slide, text, x, y, w, h, font=SANS, size=14, color=MUTED, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(PInches(x), PInches(y), PInches(w), PInches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.margin_left = Emu(0)
    tf.margin_right = Emu(0)
    tf.margin_top = Emu(0)
    tf.margin_bottom = Emu(0)
    try:
        tf._txBody.bodyPr.set("anchor", {MSO_ANCHOR.TOP: "t", MSO_ANCHOR.MIDDLE: "ctr", MSO_ANCHOR.BOTTOM: "b"}[anchor])
    except Exception:
        pass
    p = tf.paragraphs[0]
    p.alignment = align
    set_run(p.add_run(), text, font, size, color, bold)
    return box


def add_para(tf, text, font=SANS, size=14, color=MUTED, bold=False, space_before=0, align=PP_ALIGN.LEFT):
    p = tf.paragraphs[0] if not tf.paragraphs[0].text and len(tf.paragraphs) == 1 and not tf.paragraphs[0].runs else tf.add_paragraph()
    if tf.paragraphs[0].runs and p is tf.paragraphs[0] and tf.paragraphs[0].text:
        p = tf.add_paragraph()
    p.alignment = align
    p.space_before = PPt(space_before)
    set_run(p.add_run(), text, font, size, color, bold)
    return p


def add_card(slide, x, y, w, h, fill=CARD):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, PInches(x), PInches(y), PInches(w), PInches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill)
    shape.line.color.rgb = rgb(LINE)
    shape.line.width = Emu(6350)
    return shape


def blank_slide(prs, accent, kicker, number, total):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(BG)
    add_text(slide, kicker, 0.5, 0.22, 9.5, 0.28, SANS, 11, MUTED)
    add_text(slide, f"{number}  /  {total}", 10.4, 0.22, 2.4, 0.28, SANS, 11, MUTED, align=PP_ALIGN.RIGHT)
    return slide


def add_heading(slide, eyebrow, title, accent, title_size=28):
    add_text(slide, eyebrow.upper(), 0.5, 0.58, 12.3, 0.28, SANS, 11, accent)
    add_text(slide, title, 0.5, 0.88, 12.3, 0.95, SERIF, title_size, INK)


def add_note(slide, text, y=6.85):
    add_text(slide, text, 0.5, y, 12.3, min(0.72, 7.38 - y), SANS, 12, MUTED)


def add_metrics(slide, items, x, y, w, h, cols):
    gap = 0.14
    card_w = (w - gap * (cols - 1)) / cols
    rows = (len(items) + cols - 1) // cols
    card_h = (h - gap * (rows - 1)) / rows
    for index, (value, label) in enumerate(items):
        col = index % cols
        row = index // cols
        cx = x + col * (card_w + gap)
        cy = y + row * (card_h + gap)
        add_card(slide, cx, cy, card_w, card_h)
        add_text(slide, value, cx + 0.16, cy + 0.12, card_w - 0.32, 0.42, SERIF, 22, INK)
        add_text(slide, label, cx + 0.16, cy + 0.54, card_w - 0.32, card_h - 0.64, SANS, 12, MUTED)


def add_table(slide, headers, rows, x, y, w, h, highlight=None, highlight_fill=NEDBANK_ROW):
    table_shape = slide.shapes.add_table(len(rows) + 1, len(headers), PInches(x), PInches(y), PInches(w), PInches(h))
    table = table_shape.table
    for col, header in enumerate(headers):
        cell = table.cell(0, col)
        cell.text = ""
        cell.fill.solid()
        cell.fill.fore_color.rgb = rgb(CARD)
        p = cell.text_frame.paragraphs[0]
        set_run(p.add_run(), header, SANS, 11, MUTED)
    for r, row in enumerate(rows, start=1):
        fill = highlight_fill if highlight is not None and r - 1 == highlight else CARD
        for c, value in enumerate(row):
            cell = table.cell(r, c)
            cell.text = ""
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(fill)
            p = cell.text_frame.paragraphs[0]
            set_run(p.add_run(), value, SANS, 12, INK, bold=highlight is not None and r - 1 == highlight)
    return table_shape


def add_pairs(slide, items, y=6.55):
    add_text(slide, "   ·   ".join(items), 0.5, y, 12.3, 0.35, SANS, 13, INK)


class DeckBuilder:
    def __init__(self, kicker, accent, total):
        self.prs = Presentation()
        self.prs.slide_width = PInches(SLIDE_W)
        self.prs.slide_height = PInches(SLIDE_H)
        self.kicker = kicker
        self.accent = accent
        self.total = total
        self.number = 0

    def slide(self):
        self.number += 1
        return blank_slide(self.prs, self.accent, self.kicker, self.number, self.total)

    def save(self, path: Path):
        self.prs.save(path)


def title_slide(deck, eyebrow, title, lede, links):
    slide = deck.slide()
    add_text(slide, eyebrow.upper(), 0.5, 1.5, 12.3, 0.3, SANS, 12, deck.accent)
    add_text(slide, title, 0.5, 1.95, 12.3, 2.1, SERIF, 48, INK)
    add_text(slide, lede, 0.5, 4.25, 10.5, 1.2, SANS, 18, MUTED)
    add_pairs(slide, links, 5.7)


def split_slide(deck, eyebrow, title, left, right, note):
    slide = deck.slide()
    add_heading(slide, eyebrow, title, deck.accent, 28)
    for index, block in enumerate((left, right)):
        x = 0.5 + index * 6.4
        add_card(slide, x, 2.05, 6.15, 3.55)
        add_text(slide, block["label"].upper(), x + 0.24, 2.22, 5.7, 0.28, SANS, 11, deck.accent)
        add_text(slide, block["heading"], x + 0.24, 2.55, 5.7, 0.7, SERIF, 22, INK)
        add_text(slide, block["body"], x + 0.24, 3.35, 5.7, 2.0, SANS, 14, MUTED)
    add_note(slide, note, 5.85)


def metrics_slide(deck, eyebrow, title, items, note, cols=4):
    slide = deck.slide()
    add_heading(slide, eyebrow, title, deck.accent, 28)
    add_metrics(slide, items, 0.5, 2.05, 12.3, 3.5 if len(items) > 4 else 1.7, cols)
    add_note(slide, note, 5.85 if len(items) > 4 else 4.1)


def chart_slide(deck, eyebrow, title, image, figures, note, legend):
    slide = deck.slide()
    add_heading(slide, eyebrow, title, deck.accent, 26)
    slide.shapes.add_picture(str(image), PInches(0.5), PInches(1.9), PInches(12.3), PInches(3.15))
    add_text(slide, legend, 0.5, 5.08, 12.3, 0.28, SANS, 12, MUTED)
    if figures:
        add_metrics(slide, figures, 0.5, 5.4, 12.3, 1.15, 3)
        add_note(slide, note, 6.65)
    else:
        add_note(slide, note, 5.55)


def build_market_ppt(charts):
    deck = DeckBuilder("Banking CX  ·  SA Analytics", RUST, 12)
    title_slide(
        deck,
        "A reading of two live dashboards",
        "Two dashboards,\none picture",
        "Banking CX records what customers say about South African banks. SA Analytics records the economy those customers are living in. Read side by side, they describe the same household from two directions.",
        ["Banking CX", "SA Analytics"],
    )
    split_slide(
        deck,
        "Method",
        "Each dashboard answers a different question",
        {
            "label": "Banking CX",
            "heading": "What did the customer report?",
            "body": "Public Hellopeter and app-store reviews for ten banks, from September 2026. Stars are the customer’s own rating. Themes are what the review mentions. Reviewer names are not stored.",
        },
        {
            "label": "SA Analytics",
            "heading": "What conditions surround that customer?",
            "body": "Latest published figures for prices, interest rates, the rand, growth, jobs, household wealth, income, spending, provinces, and firms.",
        },
        "The dashboards do not prove that the economy caused a review. They show whether the complaints and the household numbers belong in the same conversation.",
    )
    metrics_slide(
        deck,
        "SA Analytics · latest published figures",
        "Money is expensive, growth is thin, jobs are scarce",
        [
            ("5.4%", "Headline CPI, November 2026"),
            ("7.9%", "Producer prices, November 2026"),
            ("10.75%", "Prime lending rate"),
            ("7.25%", "SARB policy rate"),
            ("R17.75", "Rand per US dollar"),
            ("0.4%", "GDP growth, Q3 2026"),
            ("33.7%", "Official unemployment, Q3 2026"),
            ("8.6m", "People unemployed"),
        ],
        "Headline inflation is above 5%. Prime is 10.75%. One in three people in the labour force is unemployed. That is the setting in which a bank fee, a failed payment, or a locked app is felt.",
    )
    slide = deck.slide()
    add_heading(slide, "SA Analytics · income, spending, and affordability", "Households are spending, and carrying debt", RUST, 28)
    add_metrics(
        slide,
        [
            ("R5,261bn", "Disposable income, Q3 2026 annualised"),
            ("R5,346bn", "Household consumption"),
            ("61.3%", "Debt as a share of disposable income"),
            ("8.3%", "Debt-service cost as a share of disposable income"),
        ],
        0.5,
        2.05,
        6.15,
        3.7,
        2,
    )
    add_card(slide, 6.85, 2.05, 5.95, 3.7)
    add_text(slide, "WHERE SPENDING GOES", 7.1, 2.22, 5.5, 0.28, SANS, 11, RUST)
    spending = [
        ("Food and non-alcoholic beverages", "16.9%"),
        ("Transport", "16.5%"),
        ("Housing, water, electricity and fuels", "14.9%"),
        ("Miscellaneous goods and services", "12.1%"),
    ]
    for index, (label, value) in enumerate(spending):
        y = 2.65 + index * 0.42
        add_text(slide, label, 7.1, y, 4.3, 0.32, SANS, 13, MUTED)
        add_text(slide, value, 11.3, y, 1.2, 0.32, SANS, 13, INK, align=PP_ALIGN.RIGHT)
    add_text(slide, "Food, transport, and housing already take a large share of spending. Debt service takes another 8.3% of disposable income.", 7.1, 4.45, 5.45, 1.05, SANS, 13, MUTED)

    slide = deck.slide()
    add_heading(slide, "SA Analytics · employment, Q3 2026", "The national jobs picture is already tight, and provinces differ", RUST, 26)
    add_metrics(
        slide,
        [("16.8m", "Employed"), ("8.6m", "Unemployed"), ("59.9%", "Participation rate"), ("33.7%", "South Africa unemployment")],
        0.5,
        2.05,
        12.3,
        1.45,
        4,
    )
    provinces = [("Western Cape", "19.4%"), ("Limpopo", "30.2%"), ("KwaZulu-Natal", "33.3%"), ("Gauteng", "35.7%"), ("North West", "38.1%"), ("Eastern Cape", "44.3%")]
    for index, (label, value) in enumerate(provinces):
        col = index % 3
        row = index // 3
        x = 0.5 + col * 4.15
        y = 3.7 + row * 0.85
        add_card(slide, x, y, 3.98, 0.72)
        add_text(slide, label, x + 0.18, y + 0.2, 2.4, 0.32, SANS, 14, MUTED)
        add_text(slide, value, x + 2.4, y + 0.2, 1.35, 0.32, SANS, 14, INK, align=PP_ALIGN.RIGHT)
    add_note(slide, "A single national bank score sits on top of very different local labour markets. Western Cape unemployment is 19.4%. Eastern Cape unemployment is 44.3%.", 5.55)

    slide = deck.slide()
    add_heading(slide, "Banking CX · Hellopeter and app stores", "The public review record is harsh", RUST, 28)
    add_metrics(
        slide,
        [("12,627", "Stored reviews"), ("10", "Banks"), ("2.75", "Average stars"), ("55%", "Share rated 1 or 2 stars")],
        0.5,
        2.05,
        12.3,
        1.45,
        4,
    )
    add_note(slide, "This page mixes Hellopeter and app-store reviews published from September 2026. Share of reviews is how those stored reviews split across banks, not a share of customers or deposits.", 3.65)
    themes = [("FNB fees and pricing", "1.2 stars"), ("FNB transactions", "1.2 stars"), ("FNB digital banking", "2.1 stars"), ("GoTyme digital banking", "3.9 stars")]
    for index, (label, value) in enumerate(themes):
        col = index % 2
        row = index // 2
        x = 0.5 + col * 6.4
        y = 4.4 + row * 0.85
        add_card(slide, x, y, 6.15, 0.72)
        add_text(slide, label, x + 0.18, y + 0.2, 4.2, 0.32, SANS, 14, MUTED)
        add_text(slide, value, x + 4.2, y + 0.2, 1.7, 0.32, SANS, 14, INK, align=PP_ALIGN.RIGHT)

    slide = deck.slide()
    add_heading(slide, "The two dashboards together", "The same pressure shows up as a price, a job, and a bank complaint", RUST, 26)
    ties = [
        ("Credit and fees", "Prime is 10.75% and debt service is 8.3% of disposable income. On Banking CX, fees and pricing is one of the themes where average stars fall close to 1."),
        ("Jobs and access", "Unemployment is 33.7%. A failed login, a blocked account, or a slow reversal is harder to absorb when work is already scarce."),
        ("Everyday payments", "Food, transport, and housing dominate spending. Transaction complaints sit on the same daily path: paying, transferring, and keeping the account usable."),
        ("One country, many conditions", "Provincial unemployment runs from 19.4% to 44.3%. Banking CX reports a national review picture. The economy page is the reminder that the customer base is not uniform."),
    ]
    for index, (label, body) in enumerate(ties):
        col = index % 2
        row = index // 2
        x = 0.5 + col * 6.4
        y = 2.1 + row * 2.15
        add_card(slide, x, y, 6.15, 2.0)
        add_text(slide, label.upper(), x + 0.22, y + 0.18, 5.7, 0.28, SANS, 11, RUST)
        add_text(slide, body, x + 0.22, y + 0.55, 5.7, 1.25, SANS, 14, MUTED)

    slide = deck.slide()
    add_heading(slide, "Banking CX · source matters", "Hellopeter and the app stores do not tell the same story", RUST, 26)
    add_card(slide, 0.5, 2.1, 6.15, 3.5)
    add_text(slide, "SOUTH AFRICAN PAGE", 0.74, 2.28, 5.7, 0.28, SANS, 11, RUST)
    add_text(slide, "Hellopeter and app stores", 0.74, 2.62, 5.7, 0.45, SERIF, 22, INK)
    add_metrics(slide, [("12,627", "Reviews"), ("2.75", "Average stars"), ("55%", "1–2 star share")], 0.74, 3.35, 5.7, 1.9, 3)
    add_card(slide, 6.85, 2.1, 6.15, 3.5)
    add_text(slide, "COMPARISON PAGE", 7.09, 2.28, 5.7, 0.28, SANS, 11, RUST)
    add_text(slide, "App-store reviews only", 7.09, 2.62, 5.7, 0.45, SERIF, 22, INK)
    add_metrics(slide, [("5,899", "South Africa reviews"), ("3.96", "Average stars"), ("23%", "1–2 star share")], 7.09, 3.35, 5.7, 1.9, 3)
    add_note(slide, "On the shared app-store window, South Africa averages 3.96 stars against 3.51 for the global reference set. The 2.75 average on the home page is a different slice, pulled down by Hellopeter.", 5.85)

    slide = deck.slide()
    add_heading(slide, "Banking CX · app-store comparison, scale leaders", "On app stores, South African banks sit above most regional sets", RUST, 26)
    add_table(
        slide,
        ["Set", "Reviews", "Average stars", "1–2 star share"],
        [
            ["South Africa", "4,415", "3.91", "24%"],
            ["South America", "1,839", "4.00", "24%"],
            ["United States", "3,012", "3.44", "36%"],
            ["Europe", "1,110", "3.27", "41%"],
            ["Asia", "432", "3.16", "43%"],
            ["Australia", "446", "2.83", "50%"],
        ],
        0.5,
        2.05,
        12.3,
        3.7,
    )
    add_note(slide, "These rows use Google Play and Apple reviews for the South African scale leaders, compared with each region on the shared dates. South America is the only set in this group with a higher average.", 5.95)

    slide = deck.slide()
    add_heading(slide, "Banking CX · deposits and unhappy Hellopeter reviews", "Complaint share does not follow deposit share", RUST, 28)
    add_table(
        slide,
        ["Bank", "Deposit share", "1–2 star share", "Tilt"],
        [
            ["FNB", "26.4%", "36.9%", "+10.5"],
            ["Capitec", "9.9%", "15.0%", "+5.1"],
            ["Standard Bank", "21.5%", "18.3%", "−3.2"],
            ["Nedbank", "19.4%", "13.8%", "−5.6"],
            ["Absa", "22.8%", "16.0%", "−6.8"],
        ],
        0.5,
        2.05,
        12.3,
        3.2,
    )
    add_note(slide, "Deposits are October 2026 SARB BA900 retail deposits. A positive tilt means the bank holds more of the unhappy Hellopeter reviews than of the deposits. FNB and Capitec sit above their deposit share.", 5.5)

    metrics_slide(
        deck,
        "SA Analytics · production, sales, and firms",
        "The business side of the economy is uneven too",
        [
            ("R3,957bn", "Formal business turnover, Q3 2026"),
            ("+2.1%", "Retail trade volume, October, year on year"),
            ("−4.2%", "Manufacturing production, October, year on year"),
            ("189", "Liquidations, November 2026"),
        ],
        "Retail is growing. Manufacturing production is down. Banking CX also stores reviews tagged as business banking, so the firm picture and the customer-review picture can be opened on the same question: who is under strain, and where does that strain get reported?",
    )

    slide = deck.slide()
    add_heading(slide, "What the two dashboards say together", "The customer review is the voice.\nThe economy is the room.", RUST, 28)
    close = [
        "Households face 5.4% inflation, 10.75% prime, and 33.7% unemployment.",
        "Public bank reviews from September 2026 average 2.75 stars, with 55% rated 1 or 2.",
        "App-store scores are milder, and stronger than several regional reference sets.",
        "Fees, transactions, and access complaints sit closest to the household pressure SA Analytics describes.",
    ]
    for index, line in enumerate(close):
        y = 2.55 + index * 0.7
        add_text(slide, f"0{index + 1}", 0.5, y, 0.6, 0.4, SANS, 14, RUST)
        add_text(slide, line, 1.2, y, 11.5, 0.5, SANS, 16, MUTED)
    add_pairs(slide, ["Open Banking CX", "Open SA Analytics", "Open the forecast report"], 5.55)
    add_note(slide, "Sources: Banking CX public reviews; SA Analytics figures from the South African Reserve Bank, Statistics South Africa, and related published series shown on the dashboard.", 6.15)
    deck.save(ROOT / "deck.pptx")


def build_nedbank_ppt(charts):
    deck = DeckBuilder("Banking CX  ·  SA Analytics  ·  Nedbank reading", GREEN, 17)
    title_slide(
        deck,
        "The same picture, from a Nedbank seat",
        "Two dashboards,\none household",
        "Banking CX records what customers say about South African banks. SA Analytics records the economy those customers are living in. This reading keeps that shared picture, and looks at it from Nedbank’s side of the market.",
        ["Banking CX", "SA Analytics"],
    )
    split_slide(
        deck,
        "Method",
        "The market stays in view. Nedbank is the seat.",
        {
            "label": "What stays the same",
            "heading": "The household picture",
            "body": "Prices, rates, jobs, debt, and spending still describe the country. The public review record still describes ten banks. Neither dashboard proves that the economy caused a review.",
        },
        {
            "label": "What changes",
            "heading": "The point of view",
            "body": "A Nedbank audience hears where its own public record sits inside that market: the score, the themes, the source split, and the deposit comparison. The next-quarter slides then ask whether that household room stays tight.",
        },
        "Review figures below are the stored Banking CX slice from 1 September 2026 to 31 December 2026, read on 1 January 2027. Share of reviews is a share of stored reviews, not of customers or deposits.",
    )
    metrics_slide(
        deck,
        "SA Analytics · the room Nedbank customers are in",
        "Money is expensive, growth is thin, jobs are scarce",
        [
            ("5.4%", "Headline CPI, November 2026"),
            ("7.9%", "Producer prices, November 2026"),
            ("10.75%", "Prime lending rate"),
            ("7.25%", "SARB policy rate"),
            ("R17.75", "Rand per US dollar"),
            ("0.4%", "GDP growth, Q3 2026"),
            ("33.7%", "Official unemployment, Q3 2026"),
            ("8.6m", "People unemployed"),
        ],
        "This is the setting for every bank in the review set. A fee, a failed payment, or a long wait on the contact centre is felt inside these numbers, including by Nedbank customers.",
    )
    slide = deck.slide()
    add_heading(slide, "SA Analytics · income, spending, and affordability", "Households are spending, and carrying debt", GREEN, 28)
    add_metrics(
        slide,
        [
            ("R5,261bn", "Disposable income, Q3 2026 annualised"),
            ("R5,346bn", "Household consumption"),
            ("61.3%", "Debt as a share of disposable income"),
            ("8.3%", "Debt-service cost as a share of disposable income"),
        ],
        0.5,
        2.05,
        6.15,
        3.7,
        2,
    )
    add_card(slide, 6.85, 2.05, 5.95, 3.7)
    add_text(slide, "WHERE SPENDING GOES", 7.1, 2.22, 5.5, 0.28, SANS, 11, GREEN)
    spending = [
        ("Food and non-alcoholic beverages", "16.9%"),
        ("Transport", "16.5%"),
        ("Housing, water, electricity and fuels", "14.9%"),
        ("Miscellaneous goods and services", "12.1%"),
    ]
    for index, (label, value) in enumerate(spending):
        y = 2.65 + index * 0.42
        add_text(slide, label, 7.1, y, 4.3, 0.32, SANS, 13, MUTED)
        add_text(slide, value, 11.3, y, 1.2, 0.32, SANS, 13, INK, align=PP_ALIGN.RIGHT)
    add_text(slide, "Food, transport, and housing already take a large share of spending. For a retail bank, that is the daily path of payments, cards, and account access.", 7.1, 4.45, 5.45, 1.05, SANS, 13, MUTED)

    slide = deck.slide()
    add_heading(slide, "SA Analytics · employment, Q3 2026", "A national bank book sits on uneven local labour markets", GREEN, 26)
    add_metrics(
        slide,
        [("16.8m", "Employed"), ("8.6m", "Unemployed"), ("59.9%", "Participation rate"), ("33.7%", "South Africa unemployment")],
        0.5,
        2.05,
        12.3,
        1.45,
        4,
    )
    provinces = [("Western Cape", "19.4%"), ("Limpopo", "30.2%"), ("KwaZulu-Natal", "33.3%"), ("Gauteng", "35.7%"), ("North West", "38.1%"), ("Eastern Cape", "44.3%")]
    for index, (label, value) in enumerate(provinces):
        col = index % 3
        row = index // 3
        x = 0.5 + col * 4.15
        y = 3.7 + row * 0.85
        add_card(slide, x, y, 3.98, 0.72)
        add_text(slide, label, x + 0.18, y + 0.2, 2.4, 0.32, SANS, 14, MUTED)
        add_text(slide, value, x + 2.4, y + 0.2, 1.35, 0.32, SANS, 14, INK, align=PP_ALIGN.RIGHT)
    add_note(slide, "Western Cape unemployment is 19.4%. Eastern Cape unemployment is 44.3%. A single Nedbank score, like a single national bank score, sits on top of those different conditions.", 5.55)

    chart_slide(
        deck,
        "SA Analytics · SARIMA · December 2026 to February 2027",
        "Inflation stays near the rate Nedbank customers already face",
        charts["cpi_nedbank"],
        [("5.3%", "December 2026, range 5.0% to 5.7%"), ("5.3%", "January 2027, range 4.7% to 6.0%"), ("5.6%", "February 2027, range 4.7% to 6.5%")],
        "Latest published CPI is 5.4% in November 2026. The chart shows the last two years of the stored 12-month rate. A fee, a debit order, or a late payment is still felt inside a rate near 5%.",
        "Published rate    SARIMA path    80% range",
    )
    chart_slide(
        deck,
        "SA Analytics · retail trade volume · naive · November 2026 to January 2027",
        "The spending index stays at its latest level",
        charts["retail_index_nedbank"],
        [("108.0", "November 2026, range 106.5 to 109.4"), ("108.0", "December 2026, range 106.3 to 109.6"), ("108.0", "January 2027, range 106.2 to 109.8")],
        "Source: Reserve Bank series MAN5008F, 2019 = 100. Latest index 108.0 in October 2026. The naive forecast holds that latest level.",
        "Stored index    Naive path    80% range",
    )
    chart_slide(
        deck,
        "Same index, converted to a year-on-year rate",
        "Retail growth stays modest. The published +2.1% stays separate",
        charts["retail_yoy_nedbank"],
        [("1.0%", "November 2026, range −0.3% to 2.3%"), ("1.7%", "December 2026, range 0.2% to 3.2%"), ("0.8%", "January 2027, range −0.8% to 2.5%")],
        "October 2026 index year-on-year change: 1.8%. Stats SA, published 9 December 2026: +2.1%. Everyday Nedbank payments still sit on food, transport, and housing.",
        "Index year-on-year    Naive path from the index    80% range    Stats SA +2.1%",
    )
    metrics_slide(
        deck,
        "The next quarter, from a Nedbank seat",
        "The room stays tight. The review still has its own voice.",
        [
            ("5.3%", "SARIMA CPI, December 2026"),
            ("5.4%", "Latest published CPI, November 2026"),
            ("1.0%", "Naive retail index year-on-year, November 2026"),
            ("+2.1%", "Published Stats SA retail sales, October 2026"),
        ],
        "Read beside the Nedbank public record, the next sentence is narrow: inflation is still around 5%, and the retail index is not showing a fresh break from its latest level. Fees, transactions, customer service, and fair treatment remain the themes closest to that household pressure. The forecast does not show that the economy caused a Nedbank review.",
        cols=2,
    )

    slide = deck.slide()
    add_heading(slide, "Banking CX · the ten-bank public record", "Nedbank is reading a harsh market, not a quiet one", GREEN, 26)
    add_metrics(
        slide,
        [("12,627", "Stored reviews"), ("10", "Banks"), ("2.75", "Market average stars"), ("55%", "Market 1–2 star share")],
        0.5,
        1.95,
        12.3,
        1.25,
        4,
    )
    add_table(
        slide,
        ["Bank", "Reviews", "Average stars", "1–2 star share"],
        [
            ["FNB", "2,620", "2.03", "73.7%"],
            ["Nedbank", "1,220", "2.22", "68.5%"],
            ["Standard Bank", "1,798", "2.40", "63.6%"],
            ["Absa", "1,549", "2.51", "61.1%"],
            ["Capitec", "1,823", "2.88", "51.3%"],
        ],
        0.5,
        3.4,
        12.3,
        2.7,
        highlight=1,
    )
    add_note(slide, "These five are the scale leaders used later for deposits. The combined page mixes Hellopeter and app-store reviews. Nedbank’s 2.22 sits below the ten-bank average of 2.75.", 6.25)

    slide = deck.slide()
    add_heading(slide, "Banking CX · Nedbank, Hellopeter and app stores", "The Nedbank public record is polarised", GREEN, 28)
    add_metrics(
        slide,
        [("1,220", "Nedbank reviews, 9.66% of the stored set"), ("2.22", "Average stars"), ("68.5%", "Rated 1 or 2 stars"), ("783", "Reviews rated 1 star")],
        0.5,
        2.05,
        12.3,
        1.45,
        4,
    )
    stars = [("1 star", "783"), ("2 stars", "53"), ("3 stars", "31"), ("4 stars", "33"), ("5 stars", "320")]
    for index, (label, value) in enumerate(stars):
        x = 0.5 + index * 2.5
        add_card(slide, x, 3.75, 2.35, 1.15)
        add_text(slide, label, x + 0.14, 3.9, 2.05, 0.28, SANS, 12, MUTED)
        add_text(slide, value, x + 0.14, 4.22, 2.05, 0.45, SERIF, 22, INK)
    add_note(slide, "Most of the stored Nedbank reviews sit at the two ends: 783 at one star, and 320 at five stars. The middle of the scale is thin.", 5.2)

    slide = deck.slide()
    add_heading(slide, "The two dashboards, on Nedbank themes", "Household pressure and Nedbank complaints meet in service and payments", GREEN, 24)
    ties = [
        ("Fees and debt", "Prime is 10.75% and debt service is 8.3% of disposable income. Nedbank reviews that mention fees average 1.2 stars, across 127 mentions."),
        ("Everyday payments", "Food, transport, and housing dominate spending. Nedbank transaction mentions average 1.4 stars, across 396 mentions."),
        ("Being heard", "Customer service is the largest Nedbank theme: 486 mentions, averaging 1.3 stars. Fair treatment averages 1.1 stars."),
        ("Where the review arrives", "Contact-centre mentions average 1.2 stars. App mentions average 3.3 stars. The channel changes the score."),
    ]
    for index, (label, body) in enumerate(ties):
        col = index % 2
        row = index // 2
        x = 0.5 + col * 6.4
        y = 2.15 + row * 1.9
        add_card(slide, x, y, 6.15, 1.75)
        add_text(slide, label.upper(), x + 0.22, y + 0.16, 5.7, 0.28, SANS, 11, GREEN)
        add_text(slide, body, x + 0.22, y + 0.5, 5.7, 1.05, SANS, 14, MUTED)
    add_note(slide, "The next quarter still looks like this same room: CPI near 5%, and retail volume near its latest level. That does not show that the economy caused a Nedbank review.", 6.1)

    slide = deck.slide()
    add_heading(slide, "Banking CX · Nedbank theme scores", "Digital is the milder Nedbank theme. Service and fairness are not.", GREEN, 24)
    add_table(
        slide,
        ["Theme", "Mentions", "Average stars"],
        [
            ["Customer service", "486", "1.3"],
            ["Transactions", "396", "1.4"],
            ["Digital banking", "358", "2.4"],
            ["Branch experience", "189", "1.4"],
            ["Fees and pricing", "127", "1.2"],
            ["Fair treatment", "73", "1.1"],
            ["Fraud handling", "40", "1.4"],
            ["Account access", "38", "1.1"],
        ],
        0.5,
        2.0,
        12.3,
        4.15,
    )
    add_note(slide, "A review can mention more than one theme. Digital banking is the only Nedbank theme in this set above 2 stars.", 6.3)

    slide = deck.slide()
    add_heading(slide, "Banking CX · source matters for Nedbank", "Hellopeter and the app stores tell Nedbank two stories", GREEN, 26)
    add_card(slide, 0.5, 2.1, 6.15, 3.5)
    add_text(slide, "HELLOPETER", 0.74, 2.28, 5.7, 0.28, SANS, 11, GREEN)
    add_text(slide, "The complaint room", 0.74, 2.62, 5.7, 0.45, SERIF, 22, INK)
    add_metrics(slide, [("701", "Reviews"), ("1.22", "Average stars"), ("94.4%", "1–2 star share")], 0.74, 3.35, 5.7, 1.9, 3)
    add_card(slide, 6.85, 2.1, 6.15, 3.5)
    add_text(slide, "GOOGLE PLAY AND APPLE", 7.09, 2.28, 5.7, 0.28, SANS, 11, GREEN)
    add_text(slide, "The app-store room", 7.09, 2.62, 5.7, 0.45, SERIF, 22, INK)
    add_metrics(slide, [("519", "Reviews"), ("3.58", "Average stars"), ("33.5%", "1–2 star share")], 7.09, 3.35, 5.7, 1.9, 3)
    add_note(slide, "Google Play holds 409 Nedbank reviews at 3.60 stars. Apple holds 110 at 3.51. The 2.22 average on the combined Nedbank slice is pulled down by Hellopeter.", 5.85)

    slide = deck.slide()
    add_heading(slide, "Banking CX · app stores, scale leaders", "On the app stores, Nedbank sits at the lower end of the six", GREEN, 26)
    add_table(
        slide,
        ["Bank", "Reviews", "Average stars", "1–2 star share"],
        [
            ["Discovery Bank", "661", "4.33", "13.9%"],
            ["Capitec", "1,032", "4.04", "20.7%"],
            ["FNB", "717", "4.02", "21.8%"],
            ["Absa", "629", "3.77", "28.0%"],
            ["Standard Bank", "857", "3.65", "31.0%"],
            ["Nedbank", "519", "3.58", "33.5%"],
        ],
        0.5,
        2.05,
        12.3,
        3.6,
        highlight=5,
    )
    add_note(slide, "The six scale leaders together average 3.91 stars on 4,415 app-store reviews. Inside the South African six, Nedbank’s app-store average is the lowest in this slice.", 5.9)

    slide = deck.slide()
    add_heading(slide, "Banking CX · deposits and unhappy Hellopeter reviews", "Nedbank’s unhappy-review share sits below its deposit share", GREEN, 26)
    add_table(
        slide,
        ["Bank", "Deposit share", "1–2 star share", "Tilt"],
        [
            ["FNB", "26.4%", "36.9%", "+10.5"],
            ["Capitec", "9.9%", "15.0%", "+5.1"],
            ["Standard Bank", "21.5%", "18.3%", "−3.2"],
            ["Nedbank", "19.4%", "13.8%", "−5.6"],
            ["Absa", "22.8%", "16.0%", "−6.8"],
        ],
        0.5,
        2.05,
        12.3,
        3.2,
        highlight=3,
    )
    add_note(slide, "Deposits are October 2026 SARB BA900 retail deposits. Nedbank holds 19.4% of these five banks’ deposits and 13.8% of their unhappy Hellopeter reviews, 662 reviews. The tilt is −5.6.", 5.5)

    slide = deck.slide()
    add_heading(slide, "What a Nedbank room can take from the two dashboards", "The customer review is the voice.\nThe economy is the room.", GREEN, 26)
    close = [
        "Nedbank customers are living with 5.4% inflation, 10.75% prime, and 33.7% unemployment.",
        "SARIMA keeps headline CPI near 5.3% to 5.6% through February 2027. The retail index forecast stays near 108.0.",
        "The ten-bank public record averages 2.75 stars. Nedbank’s combined record averages 2.22, with 68.5% rated 1 or 2.",
        "Hellopeter averages 1.22. The app stores average 3.58, the lowest of the six scale leaders in this slice.",
        "Fees, transactions, customer service, and fair treatment sit closest to the household pressure SA Analytics describes.",
        "Against deposits, Nedbank’s unhappy Hellopeter share is below its deposit share. The tilt is −5.6.",
    ]
    for index, line in enumerate(close):
        y = 2.35 + index * 0.58
        add_text(slide, f"0{index + 1}", 0.5, y, 0.6, 0.35, SANS, 13, GREEN)
        add_text(slide, line, 1.2, y, 11.5, 0.45, SANS, 14, MUTED)
    add_pairs(slide, ["Open Banking CX", "Open SA Analytics", "Open the original deck", "Open the forecast report"], 5.95)
    add_note(slide, "Sources: Banking CX public reviews; SA Analytics figures from the South African Reserve Bank, Statistics South Africa, and related published series. Forecast ranges are 80% bands from the rolling test.", 6.45)
    deck.save(ROOT / "deck-nedbank.pptx")


def build_forecast_ppt(charts):
    deck = DeckBuilder("SA Analytics  ·  forecast report", RUST, 9)
    title_slide(
        deck,
        "A companion to the two-dashboard picture",
        "Household pressure,\nthe next quarter",
        "The existing decks record the latest published figures. This report asks whether that room stays tight over the next one to three months.",
        ["Open the current deck", "Open the Nedbank reading"],
    )
    split_slide(
        deck,
        "Method",
        "Each forecast stays tied to the stored series",
        {
            "label": "Headline CPI",
            "heading": "The stored 12-month rate",
            "body": "Latest published figure: 5.4% in November 2026. SARIMA is the model that beat naive and seasonal naive on the 36-month rolling test.",
        },
        {
            "label": "Retail trade",
            "heading": "The stored volume index",
            "body": "Latest index: 108.0 in October 2026. Naive remains the forecast the test supports. The year-on-year path is calculated from that same index.",
        },
        "The published Stats SA retail figure, +2.1% for October 2026, stays separate from the index calculation. A forecast describes where household pressure may go. It does not show that the economy caused a review.",
    )
    chart_slide(
        deck,
        "Headline CPI · SARIMA · December 2026 to February 2027",
        "Inflation stays near the latest published rate",
        charts["cpi"],
        [("5.3%", "December 2026, range 5.0% to 5.7%"), ("5.3%", "January 2027, range 4.7% to 6.0%"), ("5.6%", "February 2027, range 4.7% to 6.5%")],
        "The chart shows the last two years of the stored 12-month rate. The model itself was fitted on history from 2008. Latest published CPI is 5.4% in November 2026.",
        "Published rate    SARIMA path    80% range",
    )
    chart_slide(
        deck,
        "Rolling test · last 36 months · one month ahead",
        "SARIMA is the CPI model that cleared both baselines",
        charts["cpi_error"],
        [],
        "One month ahead, SARIMA’s error is 0.25 percentage points. Naive is 0.29. Seasonal naive is 1.41. SARIMA also has the lowest error two and three months ahead.",
        "Mean absolute error, percentage points. Lower is closer to the later published rate.",
    )
    chart_slide(
        deck,
        "Retail trade volume · naive · November 2026 to January 2027",
        "The index forecast stays at the latest level",
        charts["retail_index"],
        [("108.0", "November 2026, range 106.5 to 109.4"), ("108.0", "December 2026, range 106.3 to 109.6"), ("108.0", "January 2027, range 106.2 to 109.8")],
        "Source: Reserve Bank series MAN5008F, 2019 = 100. Latest index 108.0 in October 2026. The naive forecast holds that latest level.",
        "Stored index    Naive path    80% range",
    )
    chart_slide(
        deck,
        "Same index, converted to a year-on-year rate",
        "The published +2.1% stays a separate figure",
        charts["retail_yoy"],
        [("1.0%", "November 2026, range −0.3% to 2.3%"), ("1.7%", "December 2026, range 0.2% to 3.2%"), ("0.8%", "January 2027, range −0.8% to 2.5%")],
        "October 2026 index year-on-year change: 1.8%. Stats SA, published 9 December 2026: +2.1%. The forecast path is the naive index path divided by the index from a year earlier.",
        "Index year-on-year    Naive path from the index    80% range    Stats SA +2.1%",
    )
    chart_slide(
        deck,
        "Rolling test · last 36 months · one month ahead",
        "On the retail index, naive remains the forecast to beat",
        charts["retail_error"],
        [],
        "One month ahead, naive’s error is 0.94 index points. SARIMA is 1.06, Holt-Winters 1.05, and ARIMA 1.08. After conversion to a year-on-year rate, naive still has the smallest error.",
        "Mean absolute error, index points. Lower is closer to the later published index.",
    )
    metrics_slide(
        deck,
        "How the forecast joins the existing decks",
        "The next quarter still looks like the room the reviews describe",
        [
            ("5.3%", "SARIMA CPI, December 2026"),
            ("5.4%", "Latest published CPI, November 2026"),
            ("1.0%", "Naive retail index year-on-year, November 2026"),
            ("+2.1%", "Published Stats SA retail sales, October 2026"),
        ],
        "Read beside Banking CX, the next sentence is narrow: inflation is still around 5%, and the retail index is not showing a fresh break from its latest level. Fees, transactions, and everyday payments remain the themes closest to that household pressure. The forecast does not show that the economy caused a review.",
        cols=2,
    )
    slide = deck.slide()
    add_heading(slide, "What this report can say", "The room stays tight.\nThe review still has its own voice.", RUST, 28)
    close = [
        "SARIMA puts headline CPI near 5.3% to 5.6% through February 2027, with a range that still includes 5%.",
        "The retail forecast that cleared the test is naive: the index stays near 108.0, and the converted year-on-year path stays near 1% to 2%.",
        "The published Stats SA figure remains +2.1% for October 2026. The index calculation is a different number.",
        "A forecast can say where household pressure is heading. It still does not prove that the economy caused a review.",
    ]
    for index, line in enumerate(close):
        y = 2.55 + index * 0.7
        add_text(slide, f"0{index + 1}", 0.5, y, 0.6, 0.4, SANS, 14, RUST)
        add_text(slide, line, 1.2, y, 11.5, 0.55, SANS, 15, MUTED)
    add_pairs(slide, ["Back to the current deck", "Open the Nedbank reading", "Open SA Analytics"], 5.55)
    add_note(slide, "Sources: SA Analytics warehouse, Reserve Bank series CPI1000F and MAN5008F, and the Statistics South Africa retail trade release for October 2026.", 6.15)
    deck.save(ROOT / "deck-forecast.pptx")


def shade_cell(cell, fill):
    tc = cell._tc
    tcpr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    shd.set(qn("w:val"), "clear")
    tcpr.append(shd)


def set_doc_run(run, font, size, color, bold=False):
    run.font.name = font
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font)
    run.font.size = Pt(size)
    run.font.color.rgb = doc_rgb(color)
    run.bold = bold


def add_doc_heading(doc, text, size=22, color=INK):
    p = doc.add_paragraph()
    run = p.add_run(text)
    set_doc_run(run, SERIF, size, color)
    p.paragraph_format.space_after = Pt(8)
    return p


def add_doc_text(doc, text, size=12, color=MUTED, bold=False, space_after=8):
    p = doc.add_paragraph()
    run = p.add_run(text)
    set_doc_run(run, SANS, size, color, bold)
    p.paragraph_format.space_after = Pt(space_after)
    return p


def add_doc_table(doc, headers, rows, highlight=None):
    table = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    table.style = "Table Grid"
    for col, header in enumerate(headers):
        cell = table.rows[0].cells[col]
        cell.text = ""
        run = cell.paragraphs[0].add_run(header)
        set_doc_run(run, SANS, 11, MUTED, True)
        shade_cell(cell, CARD)
    for r, row in enumerate(rows):
        for c, value in enumerate(row):
            cell = table.rows[r + 1].cells[c]
            cell.text = ""
            run = cell.paragraphs[0].add_run(value)
            set_doc_run(run, SANS, 11, INK, highlight == r)
            shade_cell(cell, NEDBANK_ROW if highlight == r else "FFFFFF")
    doc.add_paragraph()
    return table


def start_doc(title):
    doc = Document()
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = Cm(29.7)
    section.page_height = Cm(21.0)
    section.left_margin = Cm(1.6)
    section.right_margin = Cm(1.6)
    section.top_margin = Cm(1.4)
    section.bottom_margin = Cm(1.4)
    add_doc_heading(doc, title, 28)
    return doc


def add_doc_metrics(doc, items):
    table = doc.add_table(rows=(len(items) + 1) // 2, cols=2)
    for index, (value, label) in enumerate(items):
        cell = table.rows[index // 2].cells[index % 2]
        cell.text = ""
        p = cell.paragraphs[0]
        run = p.add_run(value)
        set_doc_run(run, SERIF, 18, INK)
        p2 = cell.add_paragraph()
        run2 = p2.add_run(label)
        set_doc_run(run2, SANS, 11, MUTED)
        shade_cell(cell, CARD)
    doc.add_paragraph()


def add_doc_image(doc, path):
    doc.add_picture(str(path), width=Inches(9.6))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER


def page_break(doc):
    doc.add_page_break()


def build_market_docx():
    doc = start_doc("Two dashboards, one picture")
    add_doc_text(doc, "A reading of two live dashboards", 12, RUST, True)
    add_doc_text(doc, "Banking CX records what customers say about South African banks. SA Analytics records the economy those customers are living in. Read side by side, they describe the same household from two directions.")
    add_doc_text(doc, "Banking CX: https://bank-cx-sentiments-production.up.railway.app/")
    add_doc_text(doc, "SA Analytics: https://saanalytics-production.up.railway.app/")
    page_break(doc)
    add_doc_heading(doc, "Each dashboard answers a different question")
    add_doc_text(doc, "Banking CX — What did the customer report?", 14, INK, True)
    add_doc_text(doc, "Public Hellopeter and app-store reviews for ten banks, from September 2026. Stars are the customer’s own rating. Themes are what the review mentions. Reviewer names are not stored.")
    add_doc_text(doc, "SA Analytics — What conditions surround that customer?", 14, INK, True)
    add_doc_text(doc, "Latest published figures for prices, interest rates, the rand, growth, jobs, household wealth, income, spending, provinces, and firms.")
    add_doc_text(doc, "The dashboards do not prove that the economy caused a review. They show whether the complaints and the household numbers belong in the same conversation.")
    page_break(doc)
    add_doc_heading(doc, "Money is expensive, growth is thin, jobs are scarce")
    add_doc_metrics(doc, [("5.4%", "Headline CPI, November 2026"), ("7.9%", "Producer prices, November 2026"), ("10.75%", "Prime lending rate"), ("7.25%", "SARB policy rate"), ("R17.75", "Rand per US dollar"), ("0.4%", "GDP growth, Q3 2026"), ("33.7%", "Official unemployment, Q3 2026"), ("8.6m", "People unemployed")])
    add_doc_text(doc, "Headline inflation is above 5%. Prime is 10.75%. One in three people in the labour force is unemployed. That is the setting in which a bank fee, a failed payment, or a locked app is felt.")
    page_break(doc)
    add_doc_heading(doc, "Households are spending, and carrying debt")
    add_doc_metrics(doc, [("R5,261bn", "Disposable income, Q3 2026 annualised"), ("R5,346bn", "Household consumption"), ("61.3%", "Debt as a share of disposable income"), ("8.3%", "Debt-service cost as a share of disposable income")])
    add_doc_table(doc, ["Where spending goes", "Share"], [["Food and non-alcoholic beverages", "16.9%"], ["Transport", "16.5%"], ["Housing, water, electricity and fuels", "14.9%"], ["Miscellaneous goods and services", "12.1%"]])
    add_doc_text(doc, "Food, transport, and housing already take a large share of spending. Debt service takes another 8.3% of disposable income.")
    page_break(doc)
    add_doc_heading(doc, "The national jobs picture is already tight, and provinces differ")
    add_doc_metrics(doc, [("16.8m", "Employed"), ("8.6m", "Unemployed"), ("59.9%", "Participation rate"), ("33.7%", "South Africa unemployment")])
    add_doc_table(doc, ["Province", "Unemployment"], [["Western Cape", "19.4%"], ["Limpopo", "30.2%"], ["KwaZulu-Natal", "33.3%"], ["Gauteng", "35.7%"], ["North West", "38.1%"], ["Eastern Cape", "44.3%"]])
    page_break(doc)
    add_doc_heading(doc, "The public review record is harsh")
    add_doc_metrics(doc, [("12,627", "Stored reviews"), ("10", "Banks"), ("2.75", "Average stars"), ("55%", "Share rated 1 or 2 stars")])
    add_doc_table(doc, ["Theme", "Score"], [["FNB fees and pricing", "1.2 stars"], ["FNB transactions", "1.2 stars"], ["FNB digital banking", "2.1 stars"], ["GoTyme digital banking", "3.9 stars"]])
    page_break(doc)
    add_doc_heading(doc, "The same pressure shows up as a price, a job, and a bank complaint")
    add_doc_text(doc, "Credit and fees. Prime is 10.75% and debt service is 8.3% of disposable income. On Banking CX, fees and pricing is one of the themes where average stars fall close to 1.")
    add_doc_text(doc, "Jobs and access. Unemployment is 33.7%. A failed login, a blocked account, or a slow reversal is harder to absorb when work is already scarce.")
    add_doc_text(doc, "Everyday payments. Food, transport, and housing dominate spending. Transaction complaints sit on the same daily path: paying, transferring, and keeping the account usable.")
    add_doc_text(doc, "One country, many conditions. Provincial unemployment runs from 19.4% to 44.3%. Banking CX reports a national review picture.")
    page_break(doc)
    add_doc_heading(doc, "Hellopeter and the app stores do not tell the same story")
    add_doc_metrics(doc, [("12,627", "Hellopeter and app stores, reviews"), ("2.75", "Combined average stars"), ("5,899", "App-store comparison, South Africa reviews"), ("3.96", "App-store comparison, average stars")])
    add_doc_text(doc, "On the shared app-store window, South Africa averages 3.96 stars against 3.51 for the global reference set. The 2.75 average on the home page is a different slice, pulled down by Hellopeter.")
    page_break(doc)
    add_doc_heading(doc, "On app stores, South African banks sit above most regional sets")
    add_doc_table(doc, ["Set", "Reviews", "Average stars", "1–2 star share"], [["South Africa", "4,415", "3.91", "24%"], ["South America", "1,839", "4.00", "24%"], ["United States", "3,012", "3.44", "36%"], ["Europe", "1,110", "3.27", "41%"], ["Asia", "432", "3.16", "43%"], ["Australia", "446", "2.83", "50%"]])
    page_break(doc)
    add_doc_heading(doc, "Complaint share does not follow deposit share")
    add_doc_table(doc, ["Bank", "Deposit share", "1–2 star share", "Tilt"], [["FNB", "26.4%", "36.9%", "+10.5"], ["Capitec", "9.9%", "15.0%", "+5.1"], ["Standard Bank", "21.5%", "18.3%", "−3.2"], ["Nedbank", "19.4%", "13.8%", "−5.6"], ["Absa", "22.8%", "16.0%", "−6.8"]])
    page_break(doc)
    add_doc_heading(doc, "The business side of the economy is uneven too")
    add_doc_metrics(doc, [("R3,957bn", "Formal business turnover, Q3 2026"), ("+2.1%", "Retail trade volume, October, year on year"), ("−4.2%", "Manufacturing production, October, year on year"), ("189", "Liquidations, November 2026")])
    page_break(doc)
    add_doc_heading(doc, "The customer review is the voice. The economy is the room.")
    add_doc_text(doc, "1. Households face 5.4% inflation, 10.75% prime, and 33.7% unemployment.")
    add_doc_text(doc, "2. Public bank reviews from September 2026 average 2.75 stars, with 55% rated 1 or 2.")
    add_doc_text(doc, "3. App-store scores are milder, and stronger than several regional reference sets.")
    add_doc_text(doc, "4. Fees, transactions, and access complaints sit closest to the household pressure SA Analytics describes.")
    add_doc_text(doc, "Sources: Banking CX public reviews; SA Analytics figures from the South African Reserve Bank, Statistics South Africa, and related published series shown on the dashboard.")
    doc.save(ROOT / "deck.docx")


def build_nedbank_docx(charts):
    doc = start_doc("Two dashboards, a Nedbank reading")
    add_doc_text(doc, "The same picture, from a Nedbank seat", 12, GREEN, True)
    add_doc_text(doc, "Banking CX records what customers say about South African banks. SA Analytics records the economy those customers are living in. This reading keeps that shared picture, and looks at it from Nedbank’s side of the market.")
    page_break(doc)
    add_doc_heading(doc, "The market stays in view. Nedbank is the seat.")
    add_doc_text(doc, "Prices, rates, jobs, debt, and spending still describe the country. The public review record still describes ten banks. Neither dashboard proves that the economy caused a review.")
    add_doc_text(doc, "A Nedbank audience hears where its own public record sits inside that market: the score, the themes, the source split, and the deposit comparison. The next-quarter slides then ask whether that household room stays tight.")
    page_break(doc)
    add_doc_heading(doc, "Money is expensive, growth is thin, jobs are scarce")
    add_doc_metrics(doc, [("5.4%", "Headline CPI, November 2026"), ("7.9%", "Producer prices, November 2026"), ("10.75%", "Prime lending rate"), ("7.25%", "SARB policy rate"), ("R17.75", "Rand per US dollar"), ("0.4%", "GDP growth, Q3 2026"), ("33.7%", "Official unemployment, Q3 2026"), ("8.6m", "People unemployed")])
    page_break(doc)
    add_doc_heading(doc, "Households are spending, and carrying debt")
    add_doc_metrics(doc, [("R5,261bn", "Disposable income, Q3 2026 annualised"), ("R5,346bn", "Household consumption"), ("61.3%", "Debt as a share of disposable income"), ("8.3%", "Debt-service cost as a share of disposable income")])
    add_doc_table(doc, ["Where spending goes", "Share"], [["Food and non-alcoholic beverages", "16.9%"], ["Transport", "16.5%"], ["Housing, water, electricity and fuels", "14.9%"], ["Miscellaneous goods and services", "12.1%"]])
    page_break(doc)
    add_doc_heading(doc, "A national bank book sits on uneven local labour markets")
    add_doc_metrics(doc, [("16.8m", "Employed"), ("8.6m", "Unemployed"), ("59.9%", "Participation rate"), ("33.7%", "South Africa unemployment")])
    add_doc_table(doc, ["Province", "Unemployment"], [["Western Cape", "19.4%"], ["Limpopo", "30.2%"], ["KwaZulu-Natal", "33.3%"], ["Gauteng", "35.7%"], ["North West", "38.1%"], ["Eastern Cape", "44.3%"]])
    page_break(doc)
    add_doc_heading(doc, "Inflation stays near the rate Nedbank customers already face")
    add_doc_image(doc, charts["cpi_nedbank"])
    add_doc_metrics(doc, [("5.3%", "December 2026, range 5.0% to 5.7%"), ("5.3%", "January 2027, range 4.7% to 6.0%"), ("5.6%", "February 2027, range 4.7% to 6.5%"), ("5.4%", "Latest published CPI, November 2026")])
    page_break(doc)
    add_doc_heading(doc, "The spending index stays at its latest level")
    add_doc_image(doc, charts["retail_index_nedbank"])
    add_doc_metrics(doc, [("108.0", "November 2026, range 106.5 to 109.4"), ("108.0", "December 2026, range 106.3 to 109.6"), ("108.0", "January 2027, range 106.2 to 109.8"), ("108.0", "Latest index, October 2026")])
    page_break(doc)
    add_doc_heading(doc, "Retail growth stays modest. The published +2.1% stays separate")
    add_doc_image(doc, charts["retail_yoy_nedbank"])
    add_doc_metrics(doc, [("1.0%", "November 2026, range −0.3% to 2.3%"), ("1.7%", "December 2026, range 0.2% to 3.2%"), ("0.8%", "January 2027, range −0.8% to 2.5%"), ("+2.1%", "Published Stats SA retail sales, October 2026")])
    add_doc_text(doc, "October 2026 index year-on-year change: 1.8%. Stats SA, published 9 December 2026: +2.1%.")
    page_break(doc)
    add_doc_heading(doc, "The room stays tight. The review still has its own voice.")
    add_doc_metrics(doc, [("5.3%", "SARIMA CPI, December 2026"), ("5.4%", "Latest published CPI, November 2026"), ("1.0%", "Naive retail index year-on-year, November 2026"), ("+2.1%", "Published Stats SA retail sales, October 2026")])
    add_doc_text(doc, "The forecast does not show that the economy caused a Nedbank review.")
    page_break(doc)
    add_doc_heading(doc, "Nedbank is reading a harsh market, not a quiet one")
    add_doc_metrics(doc, [("12,627", "Stored reviews"), ("10", "Banks"), ("2.75", "Market average stars"), ("55%", "Market 1–2 star share")])
    add_doc_table(doc, ["Bank", "Reviews", "Average stars", "1–2 star share"], [["FNB", "2,620", "2.03", "73.7%"], ["Nedbank", "1,220", "2.22", "68.5%"], ["Standard Bank", "1,798", "2.40", "63.6%"], ["Absa", "1,549", "2.51", "61.1%"], ["Capitec", "1,823", "2.88", "51.3%"]], highlight=1)
    page_break(doc)
    add_doc_heading(doc, "The Nedbank public record is polarised")
    add_doc_metrics(doc, [("1,220", "Nedbank reviews"), ("2.22", "Average stars"), ("68.5%", "Rated 1 or 2 stars"), ("783", "Reviews rated 1 star")])
    add_doc_table(doc, ["Rating", "Reviews"], [["1 star", "783"], ["2 stars", "53"], ["3 stars", "31"], ["4 stars", "33"], ["5 stars", "320"]])
    page_break(doc)
    add_doc_heading(doc, "Household pressure and Nedbank complaints meet in service and payments")
    add_doc_text(doc, "Fees and debt. Prime is 10.75% and debt service is 8.3% of disposable income. Nedbank reviews that mention fees average 1.2 stars, across 127 mentions.")
    add_doc_text(doc, "Everyday payments. Food, transport, and housing dominate spending. Nedbank transaction mentions average 1.4 stars, across 396 mentions.")
    add_doc_text(doc, "Being heard. Customer service is the largest Nedbank theme: 486 mentions, averaging 1.3 stars. Fair treatment averages 1.1 stars.")
    add_doc_text(doc, "Where the review arrives. Contact-centre mentions average 1.2 stars. App mentions average 3.3 stars.")
    add_doc_text(doc, "The next quarter still looks like this same room: CPI near 5%, and retail volume near its latest level.")
    page_break(doc)
    add_doc_heading(doc, "Digital is the milder Nedbank theme. Service and fairness are not.")
    add_doc_table(doc, ["Theme", "Mentions", "Average stars"], [["Customer service", "486", "1.3"], ["Transactions", "396", "1.4"], ["Digital banking", "358", "2.4"], ["Branch experience", "189", "1.4"], ["Fees and pricing", "127", "1.2"], ["Fair treatment", "73", "1.1"], ["Fraud handling", "40", "1.4"], ["Account access", "38", "1.1"]])
    page_break(doc)
    add_doc_heading(doc, "Hellopeter and the app stores tell Nedbank two stories")
    add_doc_metrics(doc, [("701", "Hellopeter reviews"), ("1.22", "Hellopeter average stars"), ("519", "App-store reviews"), ("3.58", "App-store average stars")])
    page_break(doc)
    add_doc_heading(doc, "On the app stores, Nedbank sits at the lower end of the six")
    add_doc_table(doc, ["Bank", "Reviews", "Average stars", "1–2 star share"], [["Discovery Bank", "661", "4.33", "13.9%"], ["Capitec", "1,032", "4.04", "20.7%"], ["FNB", "717", "4.02", "21.8%"], ["Absa", "629", "3.77", "28.0%"], ["Standard Bank", "857", "3.65", "31.0%"], ["Nedbank", "519", "3.58", "33.5%"]], highlight=5)
    page_break(doc)
    add_doc_heading(doc, "Nedbank’s unhappy-review share sits below its deposit share")
    add_doc_table(doc, ["Bank", "Deposit share", "1–2 star share", "Tilt"], [["FNB", "26.4%", "36.9%", "+10.5"], ["Capitec", "9.9%", "15.0%", "+5.1"], ["Standard Bank", "21.5%", "18.3%", "−3.2"], ["Nedbank", "19.4%", "13.8%", "−5.6"], ["Absa", "22.8%", "16.0%", "−6.8"]], highlight=3)
    page_break(doc)
    add_doc_heading(doc, "The customer review is the voice. The economy is the room.")
    add_doc_text(doc, "1. Nedbank customers are living with 5.4% inflation, 10.75% prime, and 33.7% unemployment.")
    add_doc_text(doc, "2. SARIMA keeps headline CPI near 5.3% to 5.6% through February 2027. The retail index forecast stays near 108.0.")
    add_doc_text(doc, "3. The ten-bank public record averages 2.75 stars. Nedbank’s combined record averages 2.22, with 68.5% rated 1 or 2.")
    add_doc_text(doc, "4. Hellopeter averages 1.22. The app stores average 3.58, the lowest of the six scale leaders in this slice.")
    add_doc_text(doc, "5. Fees, transactions, customer service, and fair treatment sit closest to the household pressure SA Analytics describes.")
    add_doc_text(doc, "6. Against deposits, Nedbank’s unhappy Hellopeter share is below its deposit share. The tilt is −5.6.")
    doc.save(ROOT / "deck-nedbank.docx")


def build_forecast_docx(charts):
    doc = start_doc("Household pressure, the next quarter")
    add_doc_text(doc, "A companion to the two-dashboard picture", 12, RUST, True)
    add_doc_text(doc, "The existing decks record the latest published figures. This report asks whether that room stays tight over the next one to three months.")
    page_break(doc)
    add_doc_heading(doc, "Each forecast stays tied to the stored series")
    add_doc_text(doc, "Headline CPI is the stored 12-month rate. Latest published figure: 5.4% in November 2026. SARIMA is the model that beat naive and seasonal naive on the 36-month rolling test.")
    add_doc_text(doc, "Retail trade is the stored volume index. Latest index: 108.0 in October 2026. Naive remains the forecast the test supports. The year-on-year path is calculated from that same index.")
    add_doc_text(doc, "The published Stats SA retail figure, +2.1% for October 2026, stays separate from the index calculation. A forecast does not show that the economy caused a review.")
    page_break(doc)
    add_doc_heading(doc, "Inflation stays near the latest published rate")
    add_doc_image(doc, charts["cpi"])
    add_doc_metrics(doc, [("5.3%", "December 2026, range 5.0% to 5.7%"), ("5.3%", "January 2027, range 4.7% to 6.0%"), ("5.6%", "February 2027, range 4.7% to 6.5%"), ("5.4%", "Latest published CPI, November 2026")])
    page_break(doc)
    add_doc_heading(doc, "SARIMA is the CPI model that cleared both baselines")
    add_doc_image(doc, charts["cpi_error"])
    add_doc_text(doc, "One month ahead, SARIMA’s error is 0.25 percentage points. Naive is 0.29. Seasonal naive is 1.41.")
    page_break(doc)
    add_doc_heading(doc, "The index forecast stays at the latest level")
    add_doc_image(doc, charts["retail_index"])
    add_doc_metrics(doc, [("108.0", "November 2026, range 106.5 to 109.4"), ("108.0", "December 2026, range 106.3 to 109.6"), ("108.0", "January 2027, range 106.2 to 109.8"), ("108.0", "Latest index, October 2026")])
    page_break(doc)
    add_doc_heading(doc, "The published +2.1% stays a separate figure")
    add_doc_image(doc, charts["retail_yoy"])
    add_doc_metrics(doc, [("1.0%", "November 2026, range −0.3% to 2.3%"), ("1.7%", "December 2026, range 0.2% to 3.2%"), ("0.8%", "January 2027, range −0.8% to 2.5%"), ("1.8%", "October 2026 index year-on-year")])
    page_break(doc)
    add_doc_heading(doc, "On the retail index, naive remains the forecast to beat")
    add_doc_image(doc, charts["retail_error"])
    add_doc_text(doc, "One month ahead, naive’s error is 0.94 index points. SARIMA is 1.06, Holt-Winters 1.05, and ARIMA 1.08.")
    page_break(doc)
    add_doc_heading(doc, "The next quarter still looks like the room the reviews describe")
    add_doc_metrics(doc, [("5.3%", "SARIMA CPI, December 2026"), ("5.4%", "Latest published CPI, November 2026"), ("1.0%", "Naive retail index year-on-year, November 2026"), ("+2.1%", "Published Stats SA retail sales, October 2026")])
    page_break(doc)
    add_doc_heading(doc, "The room stays tight. The review still has its own voice.")
    add_doc_text(doc, "1. SARIMA puts headline CPI near 5.3% to 5.6% through February 2027, with a range that still includes 5%.")
    add_doc_text(doc, "2. The retail forecast that cleared the test is naive: the index stays near 108.0, and the converted year-on-year path stays near 1% to 2%.")
    add_doc_text(doc, "3. The published Stats SA figure remains +2.1% for October 2026. The index calculation is a different number.")
    add_doc_text(doc, "4. A forecast can say where household pressure is heading. It still does not prove that the economy caused a review.")
    doc.save(ROOT / "deck-forecast.docx")


def main():
    charts = build_charts()
    build_market_ppt(charts)
    build_nedbank_ppt(charts)
    build_forecast_ppt(charts)
    build_market_docx()
    build_nedbank_docx(charts)
    build_forecast_docx(charts)
    print("wrote deck.pptx, deck.docx, deck-nedbank.pptx, deck-nedbank.docx, deck-forecast.pptx, deck-forecast.docx")


if __name__ == "__main__":
    main()
