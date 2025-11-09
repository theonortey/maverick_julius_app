#!/usr/bin/env python3
"""
JULIUS V29 — Smart Insight Narrator

Upgrades:
- Smarter classification (Category / Brand / Share / Distribution)
- Controlled driver logic (provable-only)
- Slide-type aware commentary phrasing
- Enhanced executive summary generation
"""

import json
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from openpyxl.utils.datetime import from_excel
from openai import OpenAI

client = OpenAI()
MODEL_NAME = "gpt-4o-mini"
MAX_WORDS = 30

# ----------------------------
# Helper functions
# ----------------------------

def convert_excel_date(val):
    try:
        return from_excel(float(val)).strftime("%b-%y")
    except Exception:
        return str(val)

def safe_float(val):
    try:
        return float(val)
    except Exception:
        return None

# ----------------------------
# Parse Chart
# ----------------------------

def parse_chart_part(chart_part):
    chart_xml = chart_part._element
    nsmap = chart_xml.nsmap

    # Title
    title_node = chart_xml.find(".//c:title//a:t", namespaces=nsmap)
    chart_title = title_node.text.strip() if title_node is not None else None

    # Categories
    cats = []
    for c in chart_xml.findall(".//c:cat//a:t", namespaces=nsmap):
        if c.text:
            cats.append(convert_excel_date(c.text.strip()))
    if not cats:
        for c in chart_xml.findall(".//c:cat//c:pt//c:v", namespaces=nsmap):
            if c.text:
                cats.append(convert_excel_date(c.text.strip()))

    # Series
    series = []
    for s in chart_xml.findall(".//c:ser//c:tx//a:t", namespaces=nsmap):
        if s.text:
            series.append(s.text.strip())
    if not series:
        for s in chart_xml.findall(".//c:ser//c:tx//c:strRef//c:v", namespaces=nsmap):
            if s.text:
                series.append(s.text.strip())

    # Values
    values = []
    for ser in chart_xml.findall(".//c:ser", namespaces=nsmap):
        vals = []
        for v in ser.findall(".//c:val//c:v", namespaces=nsmap):
            vals.append(safe_float(v.text))
        values.append(vals)

    while len(series) < len(values):
        series.append("Unknown")

    return cats, series, values, chart_title


# ----------------------------
# Compute Facts
# ----------------------------

def compute_facts(categories, brands, values):
    facts = []
    start = categories[0] if categories else None
    end = categories[-1] if categories else None

    for brand, series in zip(brands, values):
        clean = [v for v in series if v is not None]
        if not clean:
            continue
        first, last = clean[0], clean[-1]
        change = last - first
        pct_change = (change / first * 100) if first else 0
        facts.append({
            "brand": brand, "first": first, "last": last,
            "change": change, "pct_change": pct_change
        })

    leader = max(facts, key=lambda x: x["last"], default=None)
    gainer = max(facts, key=lambda x: x["pct_change"], default=None)

    return {"period": f"{start} to {end}", "facts": facts, "leader": leader, "gainer": gainer}


# ----------------------------
# Classify Slide Type
# ----------------------------

def classify_slide_type(chart_titles, series_names):
    joined = " ".join([t.lower() for t in chart_titles if t])
    if any(k in joined for k in ["distribution", "numeric", "availability"]):
        return "distribution"
    if any(k in joined for k in ["weighted"]):
        return "weighted_distribution"
    if any(k in joined for k in ["share", "%", "pts", "ppts"]):
        return "share"
    if "value" in joined and "volume" in joined:
        return "category"
    if "total volume" in joined:
        return "category"
    if "value" in joined:
        return "value"
    if len(series_names) >= 3:
        return "brand_volume"
    return "other"


# ----------------------------
# Inference Logic
# ----------------------------

def infer_driver_from_slide(slide_charts):
    titles = [t.lower() for (_, _, _, t) in slide_charts if t]
    has_val = any("value" in t for t in titles)
    has_vol = any("volume" in t for t in titles)
    has_dist = any("distribution" in t or "numeric" in t for t in titles)

    if has_dist:
        return "distribution gains"
    if has_val and has_vol:
        return "pricing/mix"
    
    # Check brand patterns
    all_facts = []
    for cats, brands, vals, _ in slide_charts:
        s = compute_facts(cats, brands, vals)
        all_facts.extend(s["facts"])
    changes = [f["pct_change"] for f in all_facts]
    if not changes:
        return None
    ups = [c for c in changes if c > 5]
    downs = [c for c in changes if c < -5]
    if ups and downs:
        return "consumer switching"
    elif ups and not downs:
        return "category recovery"
    elif downs and not ups:
        return "category slowdown"
    return None


# ----------------------------
# Commentary Generator
# ----------------------------

def call_llm_for_commentary(slide_index, slide_charts, slide_type, provable_driver, client_brands, prev_commentary):
    charts_info = []
    for cats, brands, vals, title in slide_charts:
        s = compute_facts(cats, brands, vals)
        charts_info.append({
            "metric": title,
            "facts": s["facts"],
            "leader": s["leader"],
            "gainer": s["gainer"]
        })

    client_text = f"Client brands: {', '.join(client_brands)}." if client_brands else "No client brands."
    driver_text = provable_driver if provable_driver else "No provable driver. Do not invent."

    prompt = f"""
You are a senior FMCG consultant. Write one crisp commentary (≤{MAX_WORDS} words) for this slide.

Slide type: {slide_type}
Provable driver: {driver_text}
Client guidance: {client_text}

Facts:
{json.dumps(charts_info, indent=2)}

Previous commentary (for flow): {prev_commentary if prev_commentary else 'None'}

Rules:
- Start with a data-led statement (growth %, share pts, or sales value).
- Mention driver only if provable from this slide.
- End with an implication grounded in numbers.
- Keep it sharp and evidence-based, not verbose.
- Do NOT say “client brand” — refer to brands naturally.
- Ensure continuity with previous slide if context exists, but don’t repeat facts.

Example patterns:
- “Total Volume grew +6.9% to 2,304.5 while Value rose +23.3% — reflecting pricing/mix.”
- “Fanta (+10.9%) and Sprite (+7.9%) trailed Private Label’s +39.2% surge — showing widening value gap.”
- “Fanta gained +3ppts in share, building on earlier volume gains.”
- “Sprite’s numeric distribution fell –16.4%, explaining its share dip.”

Now produce the one-sentence commentary.
"""
    try:
        response = client.chat.completions.create(
            model=MODEL_NAME,
            messages=[{"role": "user", "content": prompt}],
            temperature=0
        )
        return response.choices[0].message.content.strip()
    except Exception as e:
        print("LLM failed:", e)
        return "Data indicates directional movement; deeper verification required."


# ----------------------------
# Executive Summary
# ----------------------------

def generate_exec_summary_entry(chart_title, facts_summary, commentary, slide_type):
    leader = facts_summary.get("leader")
    gainer = facts_summary.get("gainer")
    data = ""
    insight = commentary
    implication = ""

    if leader:
        data = f"{leader['brand']} {leader['pct_change']:+.1f}% ({leader['first']:.1f}→{leader['last']:.1f})"

    if slide_type == "category":
        implication = "Category showing broad growth momentum."
    elif slide_type == "brand_volume":
        implication = "Brand-level growth diverging; monitor competitive dynamics."
    elif slide_type == "share":
        implication = "Share shifts signal competitive rebalancing."
    elif slide_type == "distribution":
        implication = "Distribution changes underpin performance trends."
    else:
        implication = "Performance trend observed; implications depend on next data point."

    return {
        "metric": chart_title or "Unnamed",
        "data": data,
        "insight": insight,
        "implication": implication
    }


# ----------------------------
# PPT Helpers
# ----------------------------

def add_commentary_to_slide(slide, text):
    for shape in list(slide.shapes):
        if shape.has_text_frame and "Consultant Commentary:" in shape.text:
            slide.shapes._spTree.remove(shape._element)

    box = slide.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(9), Inches(1))
    tf = box.text_frame
    p = tf.add_paragraph()
    p.text = f"Consultant Commentary: {text}"
    p.alignment = PP_ALIGN.CENTER
    run = p.runs[0]
    run.font.size = Pt(16)
    run.font.bold = True


def add_exec_summary(prs, entries):
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "Executive Summary"

    rows = len(entries) + 1
    table = slide.shapes.add_table(rows, 4, Inches(0.5), Inches(1.5), Inches(9), Inches(0.3 * rows + 0.5)).table
    headers = ["Metric", "Data", "Insight", "Implication"]
    for j, h in enumerate(headers):
        cell = table.cell(0, j)
        cell.text = h
        cell.text_frame.paragraphs[0].runs[0].font.bold = True

    for i, e in enumerate(entries, start=1):
        table.cell(i, 0).text = e["metric"]
        table.cell(i, 1).text = e["data"]
        table.cell(i, 2).text = e["insight"]
        table.cell(i, 3).text = e["implication"]


# ----------------------------
# Process PPT
# ----------------------------

def process_pptx(pptx_path, output_path, client_brands):
    prs = Presentation(pptx_path)
    prev_commentary = None
    exec_entries = []

    for i, slide in enumerate(prs.slides, start=1):
        slide_charts = []
        for shape in slide.shapes:
            if hasattr(shape, "chart") and shape.chart is not None:
                slide_charts.append(parse_chart_part(shape.chart.part))

        if not slide_charts:
            continue

        titles = [c[3] for c in slide_charts]
        series = [s for c in slide_charts for s in c[1]]
        slide_type = classify_slide_type(titles, series)
        provable_driver = infer_driver_from_slide(slide_charts)

        commentary = call_llm_for_commentary(i, slide_charts, slide_type, provable_driver, client_brands, prev_commentary)
        add_commentary_to_slide(slide, commentary)

        facts_summary = compute_facts(slide_charts[0][0], slide_charts[0][1], slide_charts[0][2])
        entry = generate_exec_summary_entry(", ".join(titles), facts_summary, commentary, slide_type)
        exec_entries.append(entry)

        prev_commentary = commentary

    add_exec_summary(prs, exec_entries)
    prs.save(output_path)
    print(f"✅ V29 saved to: {output_path}")


# ----------------------------
# Run Example
# ----------------------------

if __name__ == "__main__":
    input_pptx = "Drink.pptx"
    output_pptx = "V29_output.pptx"
    client_brands = ["Sprite", "Fanta"]
    process_pptx(input_pptx, output_pptx, client_brands)
