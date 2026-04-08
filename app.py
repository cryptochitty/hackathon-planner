import os
import json
import requests
import anthropic
from flask import Flask, render_template, request, jsonify, send_file
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from datetime import datetime
import io

app = Flask(__name__)

# ── colours ───────────────────────────────────────────────────────────────────
C_HEADER  = "1E293B"
C_SUB     = "334155"
C_ACCENT  = "6366F1"
C_GREEN   = "22C55E"
C_BG      = "F8FAFC"
C_WHITE   = "FFFFFF"

def _fill(h): return PatternFill("solid", fgColor=h)
def _font(bold=False, color=C_WHITE, size=11):
    return Font(bold=bold, color=color, size=size, name="Calibri")
def _border():
    s = Side(style="thin", color="CBD5E1")
    return Border(left=s, right=s, top=s, bottom=s)
def _align(h="left", wrap=False):
    return Alignment(horizontal=h, vertical="center", wrap_text=wrap)

def sh(cell, text, bg=C_HEADER, size=12):
    cell.value = text
    cell.font = _font(bold=True, size=size)
    cell.fill = _fill(bg)
    cell.alignment = _align("center", wrap=True)
    cell.border = _border()

def ssub(cell, text, bg=C_SUB):
    cell.value = text
    cell.font = _font(bold=True, size=10)
    cell.fill = _fill(bg)
    cell.alignment = _align()
    cell.border = _border()

def slabel(cell, text):
    cell.value = text
    cell.font = Font(bold=True, color=C_HEADER, size=10, name="Calibri")
    cell.fill = _fill("E2E8F0")
    cell.alignment = _align()
    cell.border = _border()

def sval(cell, text):
    cell.value = str(text) if text else ""
    cell.font = Font(color="1E293B", size=10, name="Calibri")
    cell.fill = _fill(C_BG)
    cell.alignment = _align(wrap=True)
    cell.border = _border()

# ── prompts ───────────────────────────────────────────────────────────────────
EXTRACT_PROMPT = """
You are a hackathon research assistant. Given raw HTML/text from a hackathon website,
extract and return STRICT JSON (no markdown, no code fences) with exactly this schema:

{{
  "deadlines": ["<date/event>"],
  "themes": ["<track or theme>"],
  "prizes": ["<prize description>"],
  "submission_requirements": ["<requirement>"],
  "judging_criteria": ["<criterion>"],
  "eligibility": "<who can join>",
  "team_size": "<allowed team size>",
  "event_dates": "<event start-end>",
  "location": "<online/city>",
  "organizer": "<organizer name>",
  "short_description": "<1-2 sentence summary>"
}}

If a field is unknown use "N/A" or [].

Hackathon: {name}
URL: {url}

--- PAGE CONTENT ---
{html}
"""

IDEAS_PROMPT = """
You are a hackathon strategy expert. Based on the details, generate 3 winning project ideas.
Return STRICT JSON (no markdown, no code fences):

{{
  "ideas": [
    {{
      "title": "...",
      "problem": "...",
      "solution": "...",
      "wow_factor": "...",
      "tech_stack": ["tech1", "tech2"],
      "tracks": ["relevant track"]
    }}
  ],
  "selected": 0,
  "selected_reason": "why this idea wins"
}}

Hackathon details:
{details}
"""

ASSETS_PROMPT = """
Generate hackathon submission assets. Return STRICT JSON (no markdown, no code fences):

{{
  "readme": "full GitHub README in markdown",
  "video_script": "60-90 second demo video script with timestamps",
  "submission_description": "Devpost submission description 300-500 words",
  "elevator_pitch": "30-second elevator pitch",
  "checklist": ["required submission item 1", "item 2"]
}}

Hackathon: {name}
Selected idea: {idea}
Details: {details}
"""

def clean_json(text):
    text = text.strip()
    if text.startswith("```"):
        parts = text.split("```")
        text = parts[1]
        if text.startswith("json"):
            text = text[4:]
    return json.loads(text.strip())

def call_claude(prompt, api_key):
    client = anthropic.Anthropic(api_key=api_key)
    msg = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=4096,
        messages=[{"role": "user", "content": prompt}]
    )
    return clean_json(msg.content[0].text)

def fetch_page(url):
    try:
        r = requests.get(url, timeout=15,
                         headers={"User-Agent": "Mozilla/5.0 HackathonBot/1.0"})
        r.raise_for_status()
        return r.text[:40000]
    except Exception as e:
        return f"[Could not fetch: {e}]"

# ── Excel builder ─────────────────────────────────────────────────────────────
def build_excel(name, url, details, ideas_data, assets):
    wb = Workbook()
    wb.remove(wb.active)

    # Sheet 1: Overview
    ws = wb.create_sheet("📋 Overview")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 70
    ws.merge_cells("A1:B1")
    sh(ws["A1"], f"🏆 {name}", size=14)
    ws.row_dimensions[1].height = 36
    ws.merge_cells("A2:B2")
    ws["A2"].value = url
    ws["A2"].font = Font(color=C_ACCENT, underline="single", size=10, name="Calibri")
    ws["A2"].fill = _fill("0F172A")
    ws["A2"].alignment = _align("center")
    ws.row_dimensions[2].height = 22

    rows = [
        ("OVERVIEW", None),
        ("Organizer", details.get("organizer")),
        ("Location", details.get("location")),
        ("Event Dates", details.get("event_dates")),
        ("Eligibility", details.get("eligibility")),
        ("Team Size", details.get("team_size")),
        ("Summary", details.get("short_description")),
        ("DEADLINES", None),
        *[("", dl) for dl in details.get("deadlines", [])],
        ("THEMES / TRACKS", None),
        *[("", t) for t in details.get("themes", [])],
        ("PRIZES", None),
        *[("", p) for p in details.get("prizes", [])],
        ("SUBMISSION REQUIREMENTS", None),
        *[("", r) for r in details.get("submission_requirements", [])],
        ("JUDGING CRITERIA", None),
        *[("", c) for c in details.get("judging_criteria", [])],
    ]
    for i, (label, value) in enumerate(rows, start=3):
        ws.row_dimensions[i].height = 20
        if value is None:
            ws.merge_cells(f"A{i}:B{i}")
            ssub(ws[f"A{i}"], f"  {label}")
        elif label == "":
            slabel(ws[f"A{i}"], "  •")
            sval(ws[f"B{i}"], value)
        else:
            slabel(ws[f"A{i}"], f"  {label}")
            sval(ws[f"B{i}"], value)

    # Sheet 2: Ideas
    ws2 = wb.create_sheet("💡 Ideas")
    ws2.sheet_view.showGridLines = False
    for col, w in zip(["A","B","C","D"], [22, 40, 40, 40]):
        ws2.column_dimensions[col].width = w
    ws2.merge_cells("A1:D1")
    sh(ws2["A1"], "💡 Project Ideas & Selection", size=13)
    ws2.row_dimensions[1].height = 32
    for col, h in enumerate(["Field","Idea 1","Idea 2","Idea 3"], 1):
        c = ws2.cell(row=2, column=col, value=h)
        c.font = _font(bold=True, size=10)
        c.fill = _fill(C_ACCENT)
        c.alignment = _align("center")
        c.border = _border()
    ws2.row_dimensions[2].height = 22

    ideas = ideas_data.get("ideas", [{},{},{}])
    selected = ideas_data.get("selected", 0)
    fields = [("Title","title"),("Problem","problem"),("Solution","solution"),
              ("Wow Factor","wow_factor"),("Tech Stack","tech_stack"),("Tracks","tracks")]
    for ri, (label, key) in enumerate(fields, start=3):
        ws2.row_dimensions[ri].height = 60
        slabel(ws2.cell(row=ri, column=1), f"  {label}")
        for ci, idea in enumerate(ideas[:3], start=2):
            val = idea.get(key, "")
            if isinstance(val, list): val = "\n".join(f"• {v}" for v in val)
            c = ws2.cell(row=ri, column=ci, value=val)
            c.font = Font(color="1E293B", size=9, name="Calibri")
            c.fill = _fill("EEF2FF" if (ci-2)==selected else C_BG)
            c.alignment = _align(wrap=True)
            c.border = _border()
    sr = len(fields)+3
    ws2.merge_cells(f"A{sr}:D{sr}")
    ws2[f"A{sr}"].value = f"✅ SELECTED: Idea {selected+1}  —  {ideas_data.get('selected_reason','')}"
    ws2[f"A{sr}"].font = Font(bold=True, color=C_WHITE, size=11, name="Calibri")
    ws2[f"A{sr}"].fill = _fill(C_GREEN)
    ws2[f"A{sr}"].alignment = _align(wrap=True)
    ws2[f"A{sr}"].border = _border()
    ws2.row_dimensions[sr].height = 40

    # Sheet 3: Selected Idea
    ws3 = wb.create_sheet("🎯 Selected Idea")
    ws3.sheet_view.showGridLines = False
    ws3.column_dimensions["A"].width = 22
    ws3.column_dimensions["B"].width = 80
    idea = ideas[selected] if selected < len(ideas) else {}
    ws3.merge_cells("A1:B1")
    sh(ws3["A1"], f"🎯 {idea.get('title','Selected Idea')}", bg=C_ACCENT, size=13)
    ws3.row_dimensions[1].height = 32
    for i, (label, value) in enumerate([
        ("Problem", idea.get("problem","")),
        ("Solution", idea.get("solution","")),
        ("Wow Factor", idea.get("wow_factor","")),
        ("Tech Stack", "\n".join(f"• {t}" for t in idea.get("tech_stack",[]))),
        ("Tracks", "\n".join(f"• {t}" for t in idea.get("tracks",[]))),
        ("Why Selected", ideas_data.get("selected_reason","")),
        ("Elevator Pitch", assets.get("elevator_pitch","")),
    ], start=2):
        ws3.row_dimensions[i].height = 65
        slabel(ws3[f"A{i}"], f"  {label}")
        sval(ws3[f"B{i}"], value)

    # Sheet 4: Assets
    ws4 = wb.create_sheet("📝 Assets")
    ws4.sheet_view.showGridLines = False
    ws4.column_dimensions["A"].width = 22
    ws4.column_dimensions["B"].width = 100
    ws4.merge_cells("A1:B1")
    sh(ws4["A1"], "📝 Submission Assets", size=13)
    ws4.row_dimensions[1].height = 32
    row = 2
    for label, key in [("GitHub README","readme"),
                        ("Demo Video Script","video_script"),
                        ("Submission Description","submission_description")]:
        ws4.merge_cells(f"A{row}:B{row}")
        ssub(ws4[f"A{row}"], f"  {label}")
        ws4.row_dimensions[row].height = 24
        row += 1
        for line in assets.get(key,"").split("\n"):
            slabel(ws4[f"A{row}"], "")
            sval(ws4[f"B{row}"], line)
            ws4.row_dimensions[row].height = 18
            row += 1
        row += 1

    # Sheet 5: Checklist
    ws5 = wb.create_sheet("✅ Checklist")
    ws5.sheet_view.showGridLines = False
    ws5.column_dimensions["A"].width = 6
    ws5.column_dimensions["B"].width = 80
    ws5.merge_cells("A1:B1")
    sh(ws5["A1"], "✅ Submission Checklist", size=13)
    ws5.row_dimensions[1].height = 32
    standard = [
        "Project title and tagline written",
        "Team member profiles linked on Devpost",
        "GitHub repository set to public",
        "Demo video uploaded (YouTube / Loom)",
        "Working live demo URL added",
        "Submission description filled in",
        "Correct tracks / categories selected",
        "All required Devpost fields completed",
        "Submitted before deadline",
    ]
    items = list(dict.fromkeys(assets.get("checklist",[]) + standard))
    for i, item in enumerate(items, start=2):
        ws5[f"A{i}"].value = "⬜"
        ws5[f"A{i}"].font = Font(size=12, name="Calibri")
        ws5[f"A{i}"].alignment = _align("center")
        ws5[f"A{i}"].border = _border()
        ws5[f"A{i}"].fill = _fill(C_BG)
        sval(ws5[f"B{i}"], item)
        ws5.row_dimensions[i].height = 22
    note = len(items)+3
    ws5.merge_cells(f"A{note}:B{note}")
    ws5[f"A{note}"].value = "💡 Tip: Change ⬜ to ✅ in column A as you complete each item."
    ws5[f"A{note}"].font = Font(italic=True, color="64748B", size=9, name="Calibri")
    ws5[f"A{note}"].alignment = _align()

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

# ── routes ────────────────────────────────────────────────────────────────────
@app.route("/")
def index():
    has_server_key = bool(os.environ.get("ANTHROPIC_API_KEY", "").strip())
    return render_template("index.html", has_server_key=has_server_key)

@app.route("/api/generate", methods=["POST"])
def generate():
    data = request.json
    name    = data.get("name", "").strip()
    url     = data.get("url", "").strip()
    api_key = data.get("api_key", "").strip() or os.environ.get("ANTHROPIC_API_KEY", "")

    if not name or not url:
        return jsonify({"error": "Hackathon name and URL are required."}), 400
    if not api_key:
        return jsonify({"error": "Anthropic API key is required."}), 400

    try:
        html    = fetch_page(url)
        details = call_claude(EXTRACT_PROMPT.format(name=name, url=url, html=html), api_key)
        ideas   = call_claude(IDEAS_PROMPT.format(details=json.dumps(details)), api_key)
        sel_idx = ideas.get("selected", 0)
        sel_idea = ideas["ideas"][sel_idx] if ideas.get("ideas") else {}
        assets  = call_claude(ASSETS_PROMPT.format(
            name=name,
            idea=json.dumps(sel_idea),
            details=json.dumps(details)
        ), api_key)
        return jsonify({"details": details, "ideas": ideas, "assets": assets})
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/download", methods=["POST"])
def download():
    data       = request.json
    name       = data.get("name", "Hackathon")
    url        = data.get("url", "")
    details    = data.get("details", {})
    ideas_data = data.get("ideas", {})
    assets     = data.get("assets", {})

    try:
        buf = build_excel(name, url, details, ideas_data, assets)
        safe = "".join(c if c.isalnum() else "_" for c in name)
        ts   = datetime.now().strftime("%Y%m%d_%H%M")
        return send_file(
            buf,
            as_attachment=True,
            download_name=f"{safe}_{ts}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        return jsonify({"error": str(e)}), 500

# ── discover sources ──────────────────────────────────────────────────────────
CATEGORIZE_PROMPT = """
Classify the following hackathon as "AI", "Web3", or "Other" based on its name, description and tags.
- AI: machine learning, LLM, generative AI, computer vision, NLP, data science
- Web3: blockchain, crypto, DeFi, NFT, smart contracts, Ethereum, Solana, DAO
- Other: everything else

Return STRICT JSON (no markdown): {{"category": "AI"}} or {{"category": "Web3"}} or {{"category": "Other"}}

Hackathon: {name}
Description: {description}
Tags: {tags}
"""

import re

def fetch_devpost(pages=4):
    """Fetch hackathons from Devpost public JSON API."""
    items = []
    for page in range(1, pages + 1):
        try:
            url = f"https://devpost.com/api/hackathons?order_by=deadline&page={page}"
            r = requests.get(url, headers={"Accept": "application/json", "User-Agent": "Mozilla/5.0"}, timeout=15)
            r.raise_for_status()
            data = r.json()
            hackathons = data.get("hackathons", [])
            if not hackathons:
                break
            for h in hackathons:
                # strip HTML from prize_amount
                prize_raw = h.get("prize_amount") or ""
                prize = re.sub(r"<[^>]+>", "", str(prize_raw)).strip() or "N/A"
                items.append({
                    "name":        h.get("title", ""),
                    "url":         h.get("url", ""),
                    "deadline":    h.get("submission_period_dates") or h.get("time_left_to_submission") or "N/A",
                    "prize":       prize,
                    "location":    h.get("displayed_location", {}).get("location", "Online"),
                    "description": h.get("tagline", ""),
                    "tags":        [t.get("name", "") for t in h.get("themes", [])],
                    "source":      "Devpost",
                })
        except Exception as e:
            print(f"Devpost page {page} error: {e}")
            break
    return items

def fetch_devpost_ai():
    """Devpost filtered for AI/ML hackathons."""
    items = []
    try:
        url = "https://devpost.com/api/hackathons?order_by=deadline&themes[]=Machine%20Learning%2FAI&page=1"
        r = requests.get(url, headers={"Accept": "application/json", "User-Agent": "Mozilla/5.0"}, timeout=15)
        r.raise_for_status()
        for h in r.json().get("hackathons", []):
            prize_raw = h.get("prize_amount") or ""
            prize = re.sub(r"<[^>]+>", "", str(prize_raw)).strip() or "N/A"
            items.append({
                "name":        h.get("title", ""),
                "url":         h.get("url", ""),
                "deadline":    h.get("submission_period_dates") or "N/A",
                "prize":       prize,
                "location":    h.get("displayed_location", {}).get("location", "Online"),
                "description": h.get("tagline", ""),
                "tags":        [t.get("name", "") for t in h.get("themes", [])],
                "source":      "Devpost",
                "category":    "AI",
            })
    except Exception as e:
        print(f"Devpost AI filter error: {e}")
    return items

def fetch_devpost_web3():
    """Devpost filtered for blockchain/web3 hackathons."""
    items = []
    try:
        url = "https://devpost.com/api/hackathons?order_by=deadline&themes[]=Blockchain&page=1"
        r = requests.get(url, headers={"Accept": "application/json", "User-Agent": "Mozilla/5.0"}, timeout=15)
        r.raise_for_status()
        for h in r.json().get("hackathons", []):
            prize_raw = h.get("prize_amount") or ""
            prize = re.sub(r"<[^>]+>", "", str(prize_raw)).strip() or "N/A"
            items.append({
                "name":        h.get("title", ""),
                "url":         h.get("url", ""),
                "deadline":    h.get("submission_period_dates") or "N/A",
                "prize":       prize,
                "location":    h.get("displayed_location", {}).get("location", "Online"),
                "description": h.get("tagline", ""),
                "tags":        [t.get("name", "") for t in h.get("themes", [])],
                "source":      "Devpost",
                "category":    "Web3",
            })
    except Exception as e:
        print(f"Devpost Web3 filter error: {e}")
    return items

def fetch_ethglobal_html():
    """Scrape ETHGlobal events page."""
    items = []
    try:
        r = requests.get("https://ethglobal.com/events", headers={"User-Agent": "Mozilla/5.0"}, timeout=15)
        r.raise_for_status()
        # Extract event slugs and names from HTML
        names = re.findall(r'<h\d[^>]*>\s*([^<]{5,80})\s*</h\d>', r.text)
        slugs = re.findall(r'href=["\']/(events/[a-z0-9\-]+)["\']', r.text)
        slugs = list(dict.fromkeys(slugs))  # deduplicate
        for slug in slugs[:15]:
            name = slug.replace("events/", "").replace("-", " ").title()
            items.append({
                "name":        f"ETHGlobal {name}",
                "url":         f"https://ethglobal.com/{slug}",
                "deadline":    "N/A",
                "prize":       "N/A",
                "location":    "Online / In-person",
                "description": "ETHGlobal Web3 hackathon",
                "tags":        ["Web3", "Ethereum", "Blockchain"],
                "source":      "ETHGlobal",
                "category":    "Web3",
            })
    except Exception as e:
        print(f"ETHGlobal error: {e}")
    return items

def categorize(hackathon, api_key):
    """Use Claude to classify one hackathon."""
    try:
        result = call_claude(
            CATEGORIZE_PROMPT.format(
                name=hackathon.get("name",""),
                description=hackathon.get("description",""),
                tags=", ".join(hackathon.get("tags",[]))
            ),
            api_key
        )
        return result.get("category", "Other")
    except:
        return "Other"

def discover_hackathons(api_key):
    all_items = []

    # Pre-categorized sources (no Claude call needed)
    all_items.extend(fetch_devpost_ai())    # AI category
    all_items.extend(fetch_devpost_web3())  # Web3 category
    all_items.extend(fetch_ethglobal_html()) # Web3 category

    # General Devpost (needs categorization)
    all_items.extend(fetch_devpost(pages=3))

    # Deduplicate by name
    seen, unique = set(), []
    for h in all_items:
        key = h.get("name", "").lower().strip()
        if key and key not in seen:
            seen.add(key)
            unique.append(h)

    # Categorize with Claude only items without a category
    for h in unique:
        if "category" not in h:
            h["category"] = categorize(h, api_key)

    return unique

def build_discover_excel(hackathons):
    wb = Workbook()
    wb.remove(wb.active)

    ai_hacks    = [h for h in hackathons if h.get("category") == "AI"]
    web3_hacks  = [h for h in hackathons if h.get("category") == "Web3"]
    other_hacks = [h for h in hackathons if h.get("category") == "Other"]

    for label, items, color in [
        ("🤖 AI Hackathons",   ai_hacks,    "6366F1"),
        ("⛓️ Web3 Hackathons", web3_hacks,  "F59E0B"),
        ("📦 Other",           other_hacks, "64748B"),
    ]:
        if not items:
            continue
        ws = wb.create_sheet(label)
        ws.sheet_view.showGridLines = False

        # column widths
        col_widths = [35, 50, 18, 18, 25, 20, 55]
        for i, w in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

        # title
        ws.merge_cells("A1:G1")
        ws["A1"].value = label
        ws["A1"].font = Font(bold=True, color="FFFFFF", size=14, name="Calibri")
        ws["A1"].fill = _fill(color)
        ws["A1"].alignment = _align("center")
        ws["A1"].border = _border()
        ws.row_dimensions[1].height = 34

        # header row
        headers = ["Name", "URL", "Deadline", "Prize", "Tags", "Location", "Description"]
        for ci, h in enumerate(headers, 1):
            c = ws.cell(row=2, column=ci, value=h)
            c.font = Font(bold=True, color="FFFFFF", size=10, name="Calibri")
            c.fill = _fill(C_SUB)
            c.alignment = _align("center")
            c.border = _border()
        ws.row_dimensions[2].height = 22

        # data rows
        for ri, hack in enumerate(items, start=3):
            ws.row_dimensions[ri].height = 48
            row_data = [
                hack.get("name", ""),
                hack.get("url", ""),
                hack.get("deadline", ""),
                hack.get("prize", ""),
                ", ".join(hack.get("tags", [])),
                hack.get("location", ""),
                hack.get("description", ""),
            ]
            bg = C_BG if ri % 2 == 0 else "EEF2FF"
            for ci, val in enumerate(row_data, 1):
                c = ws.cell(row=ri, column=ci, value=val)
                c.font = Font(color="1E293B", size=9, name="Calibri")
                c.fill = _fill(bg)
                c.alignment = _align(wrap=True)
                c.border = _border()

    # Summary sheet
    ws_sum = wb.create_sheet("📊 Summary", 0)
    ws_sum.sheet_view.showGridLines = False
    ws_sum.column_dimensions["A"].width = 28
    ws_sum.column_dimensions["B"].width = 20

    ws_sum.merge_cells("A1:B1")
    ws_sum["A1"].value = "🏆 Hackathon Discovery Summary"
    ws_sum["A1"].font = Font(bold=True, color="FFFFFF", size=14, name="Calibri")
    ws_sum["A1"].fill = _fill(C_HEADER)
    ws_sum["A1"].alignment = _align("center")
    ws_sum["A1"].border = _border()
    ws_sum.row_dimensions[1].height = 34

    summary_rows = [
        ("Total Hackathons Found", len(hackathons)),
        ("🤖 AI Hackathons",       len(ai_hacks)),
        ("⛓️ Web3 Hackathons",     len(web3_hacks)),
        ("📦 Other",               len(other_hacks)),
        ("Generated On",           datetime.now().strftime("%Y-%m-%d %H:%M")),
    ]
    for i, (label, val) in enumerate(summary_rows, start=2):
        slabel(ws_sum[f"A{i}"], f"  {label}")
        sval(ws_sum[f"B{i}"], str(val))
        ws_sum.row_dimensions[i].height = 24

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf

from openpyxl.utils import get_column_letter

@app.route("/api/discover", methods=["POST"])
def discover():
    data    = request.json
    api_key = data.get("api_key", "").strip() or os.environ.get("ANTHROPIC_API_KEY", "")
    if not api_key:
        return jsonify({"error": "Anthropic API key is required."}), 400
    try:
        hackathons = discover_hackathons(api_key)
        return jsonify({
            "hackathons": hackathons,
            "ai":    [h for h in hackathons if h.get("category") == "AI"],
            "web3":  [h for h in hackathons if h.get("category") == "Web3"],
            "other": [h for h in hackathons if h.get("category") == "Other"],
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/discover/download", methods=["POST"])
def discover_download():
    data       = request.json
    hackathons = data.get("hackathons", [])
    try:
        buf = build_discover_excel(hackathons)
        ts  = datetime.now().strftime("%Y%m%d_%H%M")
        return send_file(
            buf,
            as_attachment=True,
            download_name=f"hackathons_{ts}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    except Exception as e:
        return jsonify({"error": str(e)}), 500

if __name__ == "__main__":
    app.run(debug=True, port=5000)
