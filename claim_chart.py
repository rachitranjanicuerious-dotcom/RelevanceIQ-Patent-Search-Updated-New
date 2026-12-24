import re
from io import BytesIO
from math import ceil

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

__all__ = ["generate_claim_chart_pptx"]


# ----------------------------------------------------------------------
# Style (taken from the example deck)
# ----------------------------------------------------------------------

FONT = "Arial"

TAN = "C8BEAA"           # header / bar fill
GRID = "D9D9D9"          # table borders
ORANGE = "FF9900"        # highlighted feature / claim text
GREY = "808080"          # claim label, researcher comments
LABEL_GREY = "7F7F7F"    # invention terms
HEADER_GREY = "595959"   # correlation table header text
LINK_BLUE = "1F4E79"     # publication number in the header
SUMMARY_BROWN = "996633"
WARNING_RED = "C0392B"
BLACK = "000000"

NO_STYLE_NO_GRID = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"

SLIDE_W = 12192000       # 13.333 in
SLIDE_H = 6858000        # 7.5 in

FEATURES_PER_CORRELATION_SLIDE = 9
MAX_TERM_CHARS = 90

PRIORITY_DATE_TEXT = " (Earliest Priority Date: To be confirmed)"

# (column widths in inches, claim font size, claim line spacing)
CHART_LAYOUTS = [
    ((3.22, 4.97, 4.09), 10, 1.25),
    ((3.22, 4.97, 4.09), 9, 1.20),
    ((2.50, 6.90, 2.88), 9, 1.15),
    ((2.50, 6.90, 2.88), 8, 1.10),
    ((2.30, 7.40, 2.58), 7, 1.05),
]
MAX_CLAIM_HEIGHT_IN = 4.9


# ----------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------

def _norm(value):
    """Normalise a product-feature label for matching."""
    text = re.sub(r"[^a-z0-9\s-]", " ", str(value or "").lower())
    return re.sub(r"\s+", " ", text).strip()


def _publication_parts(publication_number):
    """
    Split a publication number into the pieces used on the slides.

    Returns dict(compact, label, pretty, url):
      US20260251580A1 -> label "US Patent Application No. 2026/0251580 A1"
      WO2026112197A1  -> label "PCT Publication No. WO 2026/112197 A1"
    """
    original = str(publication_number or "").strip()
    raw = re.sub(r"[\s\-/,.]", "", original.upper())
    match = re.match(r"^([A-Z]{2})(\d+)([A-Z]\d?)?$", raw)

    if not match:
        return {
            "compact": raw or original,
            "label": f"Publication No. {original}",
            "pretty": original,
            "url": (
                f"https://patents.google.com/patent/{raw}/en" if raw else ""
            ),
        }

    authority, digits, kind = match.group(1), match.group(2), match.group(3) or ""
    compact = f"{authority}{digits}{kind}"

    if authority == "US":
        if len(digits) == 11 and digits[:2] in ("19", "20"):
            pretty = f"{digits[:4]}/{digits[4:]} {kind}".strip()
            label = f"US Patent Application No. {pretty}"
        else:
            pretty = f"{int(digits):,} {kind}".strip()
            label = f"US Patent No. {pretty}"

    elif authority == "WO":
        if len(digits) >= 10 and digits[:2] in ("19", "20"):
            pretty = f"{digits[:4]}/{digits[4:]} {kind}".strip()
        else:
            pretty = f"{digits} {kind}".strip()
        label = f"PCT Publication No. WO {pretty}"

    elif authority == "EP":
        pretty = f"{digits} {kind}".strip()
        prefix = "EP Patent Application No." if kind.startswith("A") else "EP Patent No."
        label = f"{prefix} {pretty}"
        
    else:
        pretty = f"{digits} {kind}".strip()
        label = f"{authority} Publication No. {pretty}"

    return {
        "compact": compact,
        "label": label,
        "pretty": pretty,
        "url": f"https://patents.google.com/patent/{compact}/en",
    }


def _claim_label(chart):
    """'Claim 5' or 'Claim 5, dependent on Claim 1'."""
    number = re.findall(r"\d+", str(chart.get("claim_number") or ""))
    if not number:
        return "Claim"
    label = f"Claim {number[0]}"

    claim_type = str(chart.get("claim_type") or "").lower()
    parents = re.findall(r"\d+", str(chart.get("depends_on") or ""))
    if claim_type.startswith("dep") and parents:
        label += ", dependent on Claim " + ", ".join(parents)
    return label


def _short(text, limit=MAX_TERM_CHARS):
    text = re.sub(r"\s+", " ", str(text or "")).strip()
    if len(text) <= limit:
        return text
    return text[:limit].rsplit(" ", 1)[0].rstrip(",;:") + "…"


def _strip_claim_number(full_claim):
    """Remove a leading '1.' / 'Claim 1:' marker. Returns (text, removed_chars)."""
    match = re.match(r"^\s*(?:claim\s+)?\d{1,3}\s*[.):\-]\s*", full_claim, re.I)
    if not match:
        return full_claim, 0
    return full_claim[match.end():], match.end()


def _find_span(text, element):
    """Whitespace-tolerant search for `element` inside `text`."""
    tokens = str(element or "").split()
    if not text or not tokens:
        return None
    pattern = r"\s+".join(re.escape(token) for token in tokens)
    match = re.search(pattern, text, flags=re.IGNORECASE)
    return (match.start(), match.end()) if match else None


def _claim_paragraphs(row):
    """
    Complete claim as paragraphs of (text, highlighted) segments, or None
    when the complete claim text is not available.
    Returns (paragraphs, verified).
    """
    full_claim = str(row.get("full_claim_text") or "")
    element = str(row.get("claim_element") or "")

    if not full_claim.strip():
        return None, False

    text, _ = _strip_claim_number(full_claim)
    span = _find_span(text, element)

    if span:
        segments = [
            (text[:span[0]], False),
            (text[span[0]:span[1]], True),
            (text[span[1]:], False),
        ]
    else:
        segments = [(text, False)]

    paragraphs = [[]]
    for segment_text, highlighted in segments:
        parts = segment_text.split("\n")
        for index, part in enumerate(parts):
            if index > 0:
                paragraphs.append([])
            if part.strip():
                paragraphs[-1].append((part, highlighted))

    paragraphs = [p for p in paragraphs if p]
    return paragraphs, span is not None


def _estimate_height(texts, width_in, size, spacing):
    """Rough height (inches) of paragraphs of text in a column."""
    usable_pt = max((width_in - 0.2) * 72, 36)
    chars_per_line = max(int(usable_pt / (size * 0.52)), 10)
    lines = sum(max(1, ceil(len(t) / chars_per_line)) for t in texts)
    return lines * size * 1.2 * spacing / 72 + 0.15


# ----------------------------------------------------------------------
# python-pptx building blocks
# ----------------------------------------------------------------------

def _add_run(paragraph, text, size, bold=False, italic=False,
             color=BLACK, url=None):
    run = paragraph.add_run()
    run.text = text
    font = run.font
    font.name = FONT
    font.size = Pt(size)
    font.bold = bold
    font.italic = italic
    font.color.rgb = RGBColor.from_string(color)
    if url:
        run.hyperlink.address = url
    return run


def _write_cell(cell, paragraphs):
    """paragraphs: list of dict(runs=[(text, fmt)], align=..., spacing=...)."""
    text_frame = cell.text_frame
    text_frame.word_wrap = True

    for index, spec in enumerate(paragraphs):
        paragraph = (
            text_frame.paragraphs[0] if index == 0 else text_frame.add_paragraph()
        )
        paragraph.alignment = spec.get("align", PP_ALIGN.LEFT)
        if spec.get("spacing"):
            paragraph.line_spacing = spec["spacing"]
        for text, fmt in spec["runs"]:
            _add_run(paragraph, text, **fmt)


def _style_cell(cell, fill=None, anchor="t"):
    """Thin grey borders, optional fill. Border elements must precede fill."""
    tc_pr = cell._tc.get_or_add_tcPr()
    for child in list(tc_pr):
        tc_pr.remove(child)

    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        line = etree.SubElement(tc_pr, qn(tag), w="9525")
        solid = etree.SubElement(line, qn("a:solidFill"))
        etree.SubElement(solid, qn("a:srgbClr"), val=GRID)

    if fill:
        solid = etree.SubElement(tc_pr, qn("a:solidFill"))
        etree.SubElement(solid, qn("a:srgbClr"), val=fill)
    else:
        etree.SubElement(tc_pr, qn("a:noFill"))

    tc_pr.set("anchor", anchor)


def _add_table(slide, left, top, col_widths, n_rows, row_height):
    frame = slide.shapes.add_table(
        n_rows,
        len(col_widths),
        Inches(left),
        Inches(top),
        Inches(sum(col_widths)),
        Inches(row_height * n_rows),
    )
    table = frame.table

    for index, width in enumerate(col_widths):
        table.columns[index].width = Inches(width)
    for row in table.rows:
        row.height = Inches(row_height)

    table.first_row = False
    table.horz_banding = False

    tbl_pr = table._tbl.tblPr
    style = tbl_pr.find(qn("a:tableStyleId"))
    if style is None:
        style = etree.SubElement(tbl_pr, qn("a:tableStyleId"))
    style.text = NO_STYLE_NO_GRID

    return table


def _add_textbox(slide, text, left, top, width, height, size):
    box = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    box.text_frame.word_wrap = True
    _add_run(box.text_frame.paragraphs[0], text, size=size)
    return box


def _chrome(slide, title):
    """Title, rule under the title, and the round 'back' icon."""
    _add_textbox(slide, title, 0.49, 0.66, 12.84, 0.5, size=24)

    rule = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(0.53), Inches(1.17), Inches(12.81), Inches(1.17),
    )
    rule.line.color.rgb = RGBColor(0x40, 0x40, 0x40)
    rule.line.width = Pt(0.75)

    icon = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(12.89), Inches(7.14), Inches(0.3), Inches(0.3)
    )
    icon.fill.background()
    icon.line.color.rgb = RGBColor(0, 0, 0)
    icon.line.width = Pt(1.25)
    icon.shadow.inherit = False
    icon.name = "Back to correlation table"

    frame = icon.text_frame
    frame.margin_left = frame.margin_right = 0
    frame.margin_top = frame.margin_bottom = 0
    frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    paragraph = frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.CENTER
    _add_run(paragraph, "‹", size=14, bold=True)

    return icon


def _header_row(table, publication):
    """Key features | <publication> (Earliest Priority Date...) | Researcher Comments"""
    for column in range(3):
        _style_cell(table.cell(0, column), fill=TAN)

    _write_cell(table.cell(0, 0), [{"runs": [
        ("Key features", dict(size=14, bold=True)),
    ]}])

    runs = [(publication["compact"],
             dict(size=14, color=LINK_BLUE, url=publication["url"] or None)),
            (PRIORITY_DATE_TEXT, dict(size=12))]
    _write_cell(table.cell(0, 1), [{"runs": runs}])

    _write_cell(table.cell(0, 2), [{"align": PP_ALIGN.CENTER, "runs": [
        ("Researcher Comments", dict(size=14, bold=True)),
    ]}])


# ----------------------------------------------------------------------
# Slides
# ----------------------------------------------------------------------

def _correlation_slides(new_slide, chart, publication, features, rows_by_feature):
    pages = [
        features[i:i + FEATURES_PER_CORRELATION_SLIDE]
        for i in range(0, len(features), FEATURES_PER_CORRELATION_SLIDE)
    ] or [[]]

    for page_index, page in enumerate(pages):
        slide = new_slide()

        # RELEVANCY bar
        bar = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0.54), Inches(1.23),
            Inches(10.56), Inches(0.44),
        )
        bar.fill.solid()
        bar.fill.fore_color.rgb = RGBColor.from_string(TAN)
        bar.line.fill.background()
        bar.shadow.inherit = False
        bar.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        _add_run(
            bar.text_frame.paragraphs[0],
            f"RELEVANCY: {chart.get('relevance', '')}", size=20,
        )

        heading = "Correlation Table" + (" (continued)" if page_index else "")
        _add_textbox(slide, heading, 0.46, 1.65, 10.56, 0.5, size=20)

        if not page:
            _add_textbox(
                slide, "No product features are available for this chart.",
                0.53, 2.3, 10.5, 0.5, size=14,
            )
            continue

        table = _add_table(
            slide, 0.53, 2.17, (4.14, 6.39), len(page) + 1, 0.44
        )

        for column in range(2):
            _style_cell(table.cell(0, column), fill=TAN, anchor="ctr")
        _write_cell(table.cell(0, 0), [{"runs": [
            ("Invention Terms", dict(size=12, bold=True, color=HEADER_GREY)),
        ]}])
        _write_cell(table.cell(0, 1), [{"runs": [
            (publication["label"].upper(),
             dict(size=12, bold=True, color=HEADER_GREY)),
        ]}])

        for offset, feature in enumerate(page, start=1):
            row = rows_by_feature.get(_norm(feature))
            term = _short(row.get("claim_element")) if row else "-"

            _style_cell(table.cell(offset, 0), anchor="ctr")
            _style_cell(table.cell(offset, 1), anchor="ctr")
            _write_cell(table.cell(offset, 0), [{"runs": [
                (feature.upper(),
                 dict(size=11, bold=True, color=LABEL_GREY)),
            ]}])
            _write_cell(table.cell(offset, 1), [{"runs": [
                (term, dict(size=12)),
            ]}])


def _choose_layout(claim_texts):
    for widths, size, spacing in CHART_LAYOUTS:
        if _estimate_height(claim_texts, widths[1], size, spacing) <= MAX_CLAIM_HEIGHT_IN:
            return widths, size, spacing
    return CHART_LAYOUTS[-1]


def _feature_slide(new_slide, chart, publication, number, feature, row):
    slide = new_slide()
    claim_label = _claim_label(chart)

    paragraphs, verified = (None, False)
    if row:
        paragraphs, verified = _claim_paragraphs(row)

    # Plain-text copy of the claim, used only to size the table.
    sizing_texts = [claim_label + " “"]
    if paragraphs:
        sizing_texts = [
            claim_label + " “" + "".join(t for t, _ in paragraphs[0])
        ] + ["".join(t for t, _ in p) for p in paragraphs[1:]]
    elif row:
        sizing_texts = [claim_label + " “" + str(row.get("claim_element") or "")]

    widths, claim_size, spacing = _choose_layout(sizing_texts)

    table = _add_table(slide, 0.53, 1.26, widths, 2, 0.41)
    _header_row(table, publication)

    for column in range(3):
        _style_cell(table.cell(1, column))

    # --- column 1: key feature ------------------------------------------
    feature_color = ORANGE if row else BLACK
    _write_cell(table.cell(1, 0), [{"spacing": 1.3, "runs": [
        (f"{number}. ", dict(size=14)),
        (feature, dict(size=14, color=feature_color)),
    ]}])

    # --- column 2: claim text -------------------------------------------
    if not row:
        _write_cell(table.cell(1, 1), [{"runs": [
            ("Not Disclosed", dict(size=12)),
        ]}])
        comment = (
            f"The selected claim ({claim_label}) of the reference does not "
            "recite a limitation corresponding to this product feature."
        )
    else:
        label_run = (f"[{claim_label}] ", dict(size=12, bold=True, color=GREY))
        specs = []

        if paragraphs:
            first = True
            for index, segments in enumerate(paragraphs):
                runs = []
                if index == 0:
                    runs.append(label_run)
                    runs.append(("“", dict(size=claim_size)))
                for text, highlighted in segments:
                    runs.append((
                        text,
                        dict(size=claim_size, bold=highlighted,
                             color=ORANGE if highlighted else BLACK),
                    ))
                if index == len(paragraphs) - 1:
                    runs.append(("”", dict(size=claim_size)))
                specs.append({"spacing": spacing, "runs": runs})
                first = False

            if not verified:
                specs.insert(0, {"spacing": spacing, "runs": [
                    ("⚠ Relevant passage not verified word-for-word: ",
                     dict(size=claim_size, bold=True, color=WARNING_RED)),
                    (str(row.get("claim_element") or ""),
                     dict(size=claim_size, italic=True)),
                ]})
        else:
            specs.append({"spacing": spacing, "runs": [
                label_run,
                (str(row.get("claim_element") or ""),
                 dict(size=claim_size, bold=True, color=ORANGE)),
            ]})
            specs.append({"spacing": spacing, "runs": [
                ("(The complete claim text is not available.)",
                 dict(size=claim_size, italic=True, color=GREY)),
            ]})

        _write_cell(table.cell(1, 1), specs)

        comment = str(row.get("explanation") or "").strip()
        strength = str(row.get("correspondence") or "").strip()
        if strength:
            comment = f"{comment} (Correspondence: {strength}.)".strip()

    # --- column 3: researcher comments ----------------------------------
    _write_cell(table.cell(1, 2), [{"spacing": 1.25, "runs": [
        (comment, dict(size=10, bold=True, italic=True, color=GREY)),
    ]}])


def _summary_text(chart, features, rows_by_feature):
    matched = [f for f in features if rows_by_feature.get(_norm(f))]
    missing = [f for f in features if not rows_by_feature.get(_norm(f))]

    counts = {"Strong": 0, "Partial": 0, "Weak": 0}
    for feature in matched:
        strength = str(rows_by_feature[_norm(feature)].get("correspondence"))
        if strength in counts:
            counts[strength] += 1

    claim_label = _claim_label(chart)
    total = len(features)

    if not total:
        return chart.get("note") or "No claim chart rows are available."

    sentences = [
        f"{claim_label} was compared with {total} product feature(s). "
        f"{len(matched)} feature(s) have a corresponding part in the claim "
        f"({counts['Strong']} strong, {counts['Partial']} partial, "
        f"{counts['Weak']} weak)."
    ]

    if missing:
        listed = "; ".join(_short(f, 60) for f in missing[:6])
        extra = f" and {len(missing) - 6} more" if len(missing) > 6 else ""
        sentences.append(
            f"{len(missing)} feature(s) are not disclosed in the selected "
            f"claim: {listed}{extra}."
        )

    if chart.get("note"):
        sentences.append(str(chart["note"]).strip())

    sentences.append(
        "This is a technical screening comparison, not a finding of "
        "infringement."
    )
    return " ".join(sentences)


def _summary_slide(new_slide, chart, publication, features, rows_by_feature):
    slide = new_slide()

    table = _add_table(slide, 0.53, 1.26, (3.22, 4.97, 4.09), 2, 0.41)
    _header_row(table, publication)

    table.cell(1, 0).merge(table.cell(1, 2))
    for column in range(3):
        _style_cell(table.cell(1, column))

    _write_cell(table.cell(1, 0), [{"spacing": 1.2, "runs": [
        ("Researcher Comments: ", dict(size=11, bold=True)),
        (publication["compact"], dict(size=11, color=SUMMARY_BROWN)),
        (" " + _summary_text(chart, features, rows_by_feature), dict(size=11)),
    ]}])


def _add_chart_slides(prs, blank_layout, chart, number, canonical_features):
    publication = _publication_parts(chart.get("publication_number"))
    title = f"Claim Chart {number:02d} - {publication['label']}"

    rows_by_feature = {}
    for row in chart.get("rows") or []:
        rows_by_feature.setdefault(_norm(row.get("product_feature")), row)

    # All product features, in the order of the product description; any
    # feature label that only appears in the chart rows is added at the end.
    features = list(canonical_features)
    known = {_norm(f) for f in features}
    for row in chart.get("rows") or []:
        label = row.get("product_feature")
        if label and _norm(label) not in known:
            features.append(label)
            known.add(_norm(label))

    slides, icons = [], []

    def new_slide():
        slide = prs.slides.add_slide(blank_layout)
        icons.append(_chrome(slide, title))
        slides.append(slide)
        return slide

    _correlation_slides(new_slide, chart, publication, features, rows_by_feature)

    for index, feature in enumerate(features, start=1):
        _feature_slide(
            new_slide, chart, publication, index, feature,
            rows_by_feature.get(_norm(feature)),
        )

    _summary_slide(new_slide, chart, publication, features, rows_by_feature)

    # The round icon returns to this patent's correlation table.
    for icon in icons:
        icon.click_action.target_slide = slides[0]


# ----------------------------------------------------------------------
# Public function
# ----------------------------------------------------------------------

def generate_claim_chart_pptx(analytics):
    """
    Build the claim chart PowerPoint from analytics["claim_charts"] and
    return it as a BytesIO (call .getvalue() for the bytes).
    """
    charts = analytics.get("claim_charts") or []
    canonical_features = list(analytics.get("canonical_features") or [])

    prs = Presentation()
    prs.slide_width = Emu(SLIDE_W)
    prs.slide_height = Emu(SLIDE_H)
    blank_layout = prs.slide_layouts[6]

    if not charts:
        slide = prs.slides.add_slide(blank_layout)
        _chrome(slide, "RELEVANCEICUE | Claim Chart")
        _add_textbox(
            slide, "No claim charts have been generated.",
            0.53, 1.4, 12.0, 0.5, size=16,
        )
    else:
        for number, chart in enumerate(charts, start=1):
            _add_chart_slides(
                prs, blank_layout, chart, number, canonical_features
            )

    output = BytesIO()
    prs.save(output)
    output.seek(0)
    return output