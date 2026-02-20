import os
import re
from datetime import date

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

from researcher import CompetitorResearch


# ── Helpers ───────────────────────────────────────────────────────────────────

def _slug(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", name.lower()).strip("_")


THREAT_EMOJI  = {"HIGH": "🔴", "MEDIUM": "🟠", "LOW": "🟢"}
THREAT_COLORS = {"HIGH": "C0392B", "MEDIUM": "E67E22", "LOW": "27AE60"}
THREAT_RGB    = {
    "HIGH":   RGBColor(0xC0, 0x39, 0x2B),
    "MEDIUM": RGBColor(0xE6, 0x7E, 0x22),
    "LOW":    RGBColor(0x27, 0xAE, 0x60),
}


def _threat_str(level: str) -> str:
    lvl = level.upper() if level else "MEDIUM"
    return f"{THREAT_EMOJI.get(lvl, '⚪')} {lvl}"


# ── Word doc utility functions ────────────────────────────────────────────────

def _set_cell_bg(cell, hex_color: str):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def _tight(para, space_after: int = 6):
    para.paragraph_format.space_before = Pt(0)
    para.paragraph_format.space_after = Pt(space_after)
    return para


def _kill_table_gap(table):
    tbl = table._tbl
    next_elem = tbl.getnext()
    if next_elem is not None:
        pPr = next_elem.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            next_elem.insert(0, pPr)
        spacing = pPr.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            pPr.append(spacing)
        spacing.set(qn("w:before"), "0")
        spacing.set(qn("w:after"), "0")


def _normalize_all_spacing(doc: Document):
    """
    Nuclear post-processing pass — must be called AFTER the full document is built.
    For every top-level paragraph in the body:
      • Empty paragraphs (incl. page-break paragraphs): zero before/after completely.
      • Non-empty paragraphs: disable Word's auto-spacing override so our
        explicit _tight() values are never silently overridden.
    This fixes: table gap paragraphs, doc.add_page_break() orphans, and any other
    empty paragraphs that inherit spacing from the Normal style.
    """
    body = doc.element.body
    for child in body:
        if child.tag.split("}")[-1] != "p":
            continue
        text = "".join(t.text or "" for t in child.iter(qn("w:t"))).strip()
        pPr = child.find(qn("w:pPr"))
        if pPr is None:
            pPr = OxmlElement("w:pPr")
            child.insert(0, pPr)
        sp = pPr.find(qn("w:spacing"))
        if sp is None:
            sp = OxmlElement("w:spacing")
            pPr.append(sp)
        if not text:
            sp.set(qn("w:before"), "0")
            sp.set(qn("w:after"), "0")
        # Always disable auto-spacing so Word can't override our explicit values
        sp.set(qn("w:beforeAutospacing"), "0")
        sp.set(qn("w:afterAutospacing"), "0")


def _new_doc() -> Document:
    doc = Document()
    normal = doc.styles["Normal"]
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(0)  # zero baseline so inherited paragraphs don't create gaps
    # Disable auto-spacing at the style level so Word never overrides our explicit values
    for style_name in ["Normal", "List Bullet", "List Number"]:
        try:
            style = doc.styles[style_name]
            _pPr = style.element.get_or_add_pPr()
            _sp = _pPr.find(qn("w:spacing"))
            if _sp is None:
                _sp = OxmlElement("w:spacing")
                _pPr.append(_sp)
            _sp.set(qn("w:beforeAutospacing"), "0")
            _sp.set(qn("w:afterAutospacing"), "0")
        except Exception:
            pass
    for level in range(1, 4):
        try:
            hs = doc.styles[f"Heading {level}"]
            hs.paragraph_format.space_before = Pt(8 if level == 1 else 4)
            hs.paragraph_format.space_after = Pt(2)
            hs.paragraph_format.page_break_before = False
            hs.paragraph_format.keep_with_next = False
        except Exception:
            pass
    for section in doc.sections:
        section.top_margin    = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin   = Inches(1.2)
        section.right_margin  = Inches(1.2)
    return doc


def _doc_helpers(doc: Document):
    """Return (h1, h2, body, ttc, two_col_table) closures bound to doc."""

    def h1(text, color=RGBColor(0x1a, 0x1a, 0x2e)):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after  = Pt(4)
        p.paragraph_format.page_break_before = False
        p.paragraph_format.keep_with_next    = False
        r = p.add_run(text)
        r.bold = True
        r.font.size = Pt(14)
        r.font.color.rgb = color
        return p

    def h2(text, color=RGBColor(0x2c, 0x3e, 0x50)):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(5)
        p.paragraph_format.space_after  = Pt(2)
        p.paragraph_format.page_break_before = False
        p.paragraph_format.keep_with_next    = False
        r = p.add_run(text)
        r.bold = True
        r.font.size = Pt(11)
        r.font.color.rgb = color
        return p

    def body(text, space_after=4):
        p = doc.add_paragraph(str(text))
        _tight(p, space_after)
        return p

    def ttc(cell, font_size=9, bold=False, color=None, bg=None):
        if bg:
            _set_cell_bg(cell, bg)
        for para in cell.paragraphs:
            _tight(para, 2)
            for run in para.runs:
                run.font.size = Pt(font_size)
                if bold:
                    run.bold = True
                if color:
                    run.font.color.rgb = color

    def two_col_table(rows_data, label_bg="eaf0fb", label_color=None, font_size=9):
        table = doc.add_table(rows=len(rows_data), cols=2)
        table.style = "Table Grid"
        for i, (label, value) in enumerate(rows_data):
            cells = table.rows[i].cells
            cells[0].text = str(label)
            ttc(cells[0], font_size=font_size, bold=True, color=label_color, bg=label_bg)
            cells[1].text = str(value)
            ttc(cells[1], font_size=font_size)
        _kill_table_gap(table)
        return table

    return h1, h2, body, ttc, two_col_table


# ═══════════════════════════════════════════════════════════════════════════════
#  SINGLE COMPETITOR — Markdown
# ═══════════════════════════════════════════════════════════════════════════════

def format_report(competitor_name: str, analysis: dict, research: CompetitorResearch) -> str:
    today = date.today().isoformat()
    n = analysis.get("narrative", {})
    f = analysis.get("financial", {})
    c = analysis.get("community", {})
    v = analysis.get("vulnerabilities", {})
    e = analysis.get("executive", {})

    threat = (e.get("threat_level") or "medium").upper()
    confidence = (e.get("overall_confidence") or "medium").upper()
    t_emoji = THREAT_EMOJI.get(threat, "⚪")
    c_emoji = {"HIGH": "🟢", "MEDIUM": "🟡", "LOW": "🔴"}.get(confidence, "⚪")

    s = []

    # ── Cover ─────────────────────────────────────────────────────────────────
    s += [
        f"# Competitive Deep-Dive: {competitor_name}",
        f"*Generated: {today}  ·  Confidential*",
        "",
        "---",
        "",
    ]

    # ── 2. Executive Brief ────────────────────────────────────────────────────
    s += [
        "## 2. Executive Brief",
        "",
        f"> {t_emoji} **THREAT LEVEL: {threat}** — {e.get('threat_rationale', '')}",
        "",
    ]
    for bullet in e.get("executive_brief", []):
        s.append(f"- {bullet}")
    s += ["", "---", ""]

    # ── 3. Growth Story ───────────────────────────────────────────────────────
    g = analysis.get("growth_story", {})
    s += ["## 3. Growth Story", ""]
    if g.get("current_scale_summary"):
        s.append(f"> {g['current_scale_summary']}")
        s.append("")
    for bullet in g.get("growth_story", []):
        # Bold the date prefix (anything before " — ")
        if " — " in bullet:
            date_part, rest = bullet.split(" — ", 1)
            s.append(f"- **{date_part}** — {rest}")
        else:
            s.append(f"- {bullet}")
    s.append("")
    drivers = g.get("key_growth_drivers", [])
    if drivers:
        s.append("**Key Growth Drivers:**")
        for d in drivers:
            s.append(f"- {d}")
        s.append("")
    inflections = g.get("inflection_points", [])
    if inflections:
        s += ["**Inflection Points:**", "", "| Event | Date | Impact | Lesson |", "|---|---|---|---|"]
        for ip in inflections:
            ev  = str(ip.get("event", "")).replace("|", "\\|")
            dt  = str(ip.get("approx_date", "")).replace("|", "\\|")
            imp = str(ip.get("impact", "")).replace("|", "\\|")
            les = str(ip.get("lesson", "")).replace("|", "\\|")
            s.append(f"| {ev} | {dt} | {imp} | {les} |")
        s.append("")
    replicable = g.get("replicable_moves", [])
    if replicable:
        s.append("**Replicable Moves:**")
        for rm in replicable:
            s.append(f"- {rm}")
    s += ["", "---", ""]

    # ── 4. Narrative & Positioning ────────────────────────────────────────────
    s += ["## 4. Narrative & Positioning", ""]
    s += [
        "| Field | Value |",
        "|---|---|",
        f"| **Tagline** | {n.get('tagline', 'N/A')} |",
        f"| **Archetype** | {n.get('narrative_archetype', 'N/A')} |",
        f"| **Core Claim** | {n.get('core_claim', 'N/A')} |",
        f"| **Claimed Territory** | {n.get('claimed_territory', 'N/A')} |",
        f"| **Primary Audience** | {n.get('target_audience_primary', 'N/A')} |",
        f"| **Secondary Audience** | {n.get('target_audience_secondary', 'N/A')} |",
        f"| **Tone** | {n.get('tone', 'N/A')} |",
        f"| **Credibility Score** | {n.get('narrative_credibility_score', 'N/A')}/10 |",
        "",
    ]
    hierarchy = n.get("messaging_hierarchy", [])
    if hierarchy:
        s.append("**Messaging Hierarchy:**")
        for i, msg in enumerate(hierarchy, 1):
            s.append(f"{i}. {msg}")
        s.append("")
    gaps = n.get("narrative_gaps", [])
    if gaps:
        s.append("**Narrative Gaps:**")
        for g in gaps:
            s.append(f"- {g}")
    s += ["", "---", ""]

    # ── 5. Financial & Protocol Metrics ───────────────────────────────────────
    s += ["## 5. Financial & Protocol Metrics", ""]
    tvl_str = research.tvl + (f"  ({research.tvl_trend})" if research.tvl_trend else "")
    s += [
        "| Metric | Value |",
        "|---|---|",
        f"| **TVL** | {tvl_str} |",
        f"| **Daily Fees** | {research.daily_fees} |",
        f"| **Daily Revenue** | {research.daily_revenue} |",
        f"| **Market Cap** | {research.market_cap} |",
        f"| **24h Volume** | {research.volume_24h} |",
        f"| **30d Price Change** | {research.price_change_30d} |",
        "",
    ]
    s.append(f"> {f.get('financial_summary', '')}")
    s += ["", f"**TVL Assessment:** {f.get('tvl_assessment', '')}  "]
    s += [f"**Revenue Model:** {f.get('revenue_model', '')}  "]
    s += [f"**Token Health:** {f.get('token_health', '')}  "]
    s += [f"**Growth Trajectory:** {f.get('growth_trajectory', '')}"]
    red_flags = f.get("financial_red_flags", [])
    if red_flags:
        s += ["", "**⚠ Red Flags:**"]
        for fl in red_flags:
            s.append(f"- {fl}")
    s += ["", "---", ""]

    # ── 6. Community Stats ────────────────────────────────────────────────────
    s += ["## 6. Community Stats", ""]
    cats = ", ".join(research.coingecko_categories) if research.coingecko_categories else "N/A"
    s += [
        "| Platform | Count |",
        "|---|---|",
        f"| **Twitter Followers** | {research.twitter_followers} |",
        f"| **Telegram Members** | {research.telegram_members} |",
        f"| **Reddit Subscribers** | {research.reddit_subscribers} |",
        f"| **Token Launch Date** | {research.token_launch_date or 'N/A'} |",
        f"| **Categories** | {cats} |",
        "",
        f"**Assessment:** {c.get('community_size_assessment', '')}  ",
        f"**Health Score:** {c.get('community_health_score', 'N/A')}/10  ",
        f"**Engagement:** {c.get('engagement_quality', '')}  ",
        f"**Sentiment:** {c.get('sentiment', '')}",
        "",
    ]
    growth = c.get("growth_signals", [])
    if growth:
        s.append("**Growth Signals:**")
        for sig in growth:
            s.append(f"- {sig}")
    s += ["", "---", ""]

    # ── 7. Social Footprint ───────────────────────────────────────────────────
    s += ["## 7. Social Footprint", ""]
    s += [
        "| Metric | Value |",
        "|---|---|",
        f"| **Social Volume (24h)** | {research.social_volume} |",
        f"| **Social Sentiment** | {research.social_sentiment} |",
        f"| **Galaxy Score** | {research.galaxy_score} |",
        f"| **Volume Trend** | {c.get('social_volume_trend', 'N/A')} |",
        "",
        "---",
        "",
    ]

    # ── 8. GitHub & Product Activity ──────────────────────────────────────────
    s += ["## 8. GitHub & Product Activity", ""]
    s += [
        "| Metric | Value |",
        "|---|---|",
        f"| **Stars** | {research.github_stars} |",
        f"| **Forks** | {research.github_forks} |",
        f"| **Open Issues** | {research.github_open_issues} |",
        f"| **Last Commit** | {research.github_last_commit} |",
        f"| **Contributors** | {research.github_contributors} |",
        "",
        "---",
        "",
    ]

    # ── 9. Recent Activity ────────────────────────────────────────────────────
    s += ["## 9. Recent Activity — 30 Days", ""]
    s.append("### General News")
    for item in (research.news_general or [])[:10]:
        s.append(f"- {item}")
    s += ["", "### Funding"]
    for item in (research.news_funding or []) or ["*(none found)*"]:
        s.append(f"- {item}")
    s += ["", "### Hiring"]
    for item in (research.news_hiring or []) or ["*(none found)*"]:
        s.append(f"- {item}")
    s += ["", "### KOL / Influencer Mentions"]
    for item in (research.news_kol or []) or ["*(none found)*"]:
        s.append(f"- {item}")
    s += ["", "---", ""]

    # ── 10. KOL & Influencer Relationships ────────────────────────────────────
    s += ["## 10. KOL & Influencer Relationships", ""]
    kols = c.get("kol_relationships", [])
    if kols:
        for kol in kols:
            s.append(f"- {kol}")
    else:
        s.append("*No KOL relationships identified from available data.*")
    s += ["", "---", ""]

    # ── 11. Competitive Vulnerabilities ───────────────────────────────────────
    s += ["## 11. Competitive Vulnerabilities", ""]
    vulns = v.get("biggest_vulnerabilities", [])
    if vulns:
        s += ["| Vulnerability | Evidence | How to Exploit |", "|---|---|---|"]
        for vuln in vulns:
            vul = str(vuln.get("vulnerability", "")).replace("|", "\\|")
            ev  = str(vuln.get("evidence", "")).replace("|", "\\|")
            hw  = str(vuln.get("how_to_exploit", "")).replace("|", "\\|")
            s.append(f"| {vul} | {ev} | {hw} |")
    s.append("")
    narr_weak = v.get("narrative_weaknesses", [])
    if narr_weak:
        s.append("**Narrative Weaknesses:**")
        for w in narr_weak:
            s.append(f"- {w}")
        s.append("")
    fin_risks = v.get("financial_risks", [])
    if fin_risks:
        s.append("**Financial Risks:**")
        for r in fin_risks:
            s.append(f"- {r}")
    s += ["", "---", ""]

    # ── 12. How to Position Against Them ──────────────────────────────────────
    s += ["## 12. How to Position Against Them", ""]
    pos = v.get("how_to_position_against_them", {})
    if isinstance(pos, dict):
        s += ["| Angle | Strategy |", "|---|---|"]
        s.append(f"| **Head-On** | {pos.get('head_on', 'N/A')} |")
        s.append(f"| **Flanking** | {pos.get('flanking', 'N/A')} |")
        s.append(f"| **Reframing** | {pos.get('reframing', 'N/A')} |")
    s.append("")
    counter = v.get("their_likely_counter_moves", [])
    if counter:
        s.append("**Their Likely Counter-Moves:**")
        for cm in counter:
            s.append(f"- {cm}")
    s += ["", "---", ""]

    # ── 13. Verification & Confidence ─────────────────────────────────────────
    s += ["## 13. Verification & Confidence", ""]
    s.append(f"> {c_emoji} **Confidence: {confidence}** — {e.get('confidence_rationale', '')}")
    s.append("")
    checks = e.get("priority_checks", [])
    if checks:
        s.append("### Priority Checks")
        for i, chk in enumerate(checks, 1):
            s.append(f"{i}. **{chk}**")
        s.append("")
    uncertain = e.get("uncertain_claims", [])
    if uncertain:
        s.append("### Uncertain Claims")
        for u in uncertain:
            s.append(f"**{u.get('claim', '')}**  ")
            s.append(f"*Why uncertain:* {u.get('why_uncertain', '')}  ")
            s.append(f"*Verify by:* {u.get('how_to_verify', '')}")
            s.append("")
    gaps = e.get("data_gaps", [])
    if gaps:
        s.append("### Data Gaps")
        for g in gaps:
            s.append(f"- {g}")
    s.append("")

    return "\n".join(s)


# ═══════════════════════════════════════════════════════════════════════════════
#  SINGLE COMPETITOR — Word doc
# ═══════════════════════════════════════════════════════════════════════════════

def _build_single_docx(
    competitor_name: str,
    analysis: dict,
    research: CompetitorResearch,
    reports_dir: str,
    slug: str,
    today: str,
) -> str:
    doc = _new_doc()
    h1, h2, body, ttc, two_col_table = _doc_helpers(doc)

    n = analysis.get("narrative", {})
    f = analysis.get("financial", {})
    c = analysis.get("community", {})
    v = analysis.get("vulnerabilities", {})
    e = analysis.get("executive", {})

    threat     = (e.get("threat_level") or "medium").upper()
    confidence = (e.get("overall_confidence") or "medium").upper()
    t_rgb = THREAT_RGB.get(threat, RGBColor(0xE6, 0x7E, 0x22))
    t_hex = THREAT_COLORS.get(threat, "E67E22")
    c_rgb = {"HIGH": RGBColor(0x27, 0xAE, 0x60), "MEDIUM": RGBColor(0xF3, 0x9C, 0x12),
             "LOW":  RGBColor(0xE7, 0x4C, 0x3C)}.get(confidence, RGBColor(0x88, 0x88, 0x88))

    # ── Cover ─────────────────────────────────────────────────────────────────
    for _ in range(5):
        _tight(doc.add_paragraph(), 0)

    cp = doc.add_paragraph()
    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER; _tight(cp, 4)
    r = cp.add_run("COMPETITIVE DEEP-DIVE"); r.bold = True; r.font.size = Pt(20)
    r.font.color.rgb = RGBColor(0x1a, 0x1a, 0x2e)

    cp2 = doc.add_paragraph()
    cp2.alignment = WD_ALIGN_PARAGRAPH.CENTER; _tight(cp2, 6)
    r2 = cp2.add_run(competitor_name); r2.bold = True; r2.font.size = Pt(32)
    r2.font.color.rgb = RGBColor(0x4a, 0x90, 0xd9)

    cp3 = doc.add_paragraph()
    cp3.alignment = WD_ALIGN_PARAGRAPH.CENTER; _tight(cp3, 6)
    r3 = cp3.add_run(f"THREAT LEVEL: {threat}"); r3.bold = True; r3.font.size = Pt(16)
    r3.font.color.rgb = t_rgb

    cp4 = doc.add_paragraph()
    cp4.alignment = WD_ALIGN_PARAGRAPH.CENTER; _tight(cp4, 0)
    r4 = cp4.add_run(f"Generated: {today}  ·  Confidential"); r4.font.size = Pt(11)
    r4.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

    doc.add_page_break()

    # ── 2. Executive Brief ────────────────────────────────────────────────────
    h1("2. Executive Brief")
    tp = doc.add_paragraph(); _tight(tp, 4)
    tr = tp.add_run(f"Threat Level: {threat}"); tr.bold = True; tr.font.size = Pt(13); tr.font.color.rgb = t_rgb
    rr = tp.add_run(f"  —  {e.get('threat_rationale', '')}"); rr.font.size = Pt(10)
    for bullet in e.get("executive_brief", []):
        p = doc.add_paragraph(style="List Bullet"); _tight(p, 3)
        p.add_run(str(bullet)).font.size = Pt(10)
    doc.add_page_break()

    # ── 3. Growth Story ───────────────────────────────────────────────────────
    g = analysis.get("growth_story", {})
    h1("3. Growth Story")
    if g.get("current_scale_summary"):
        p = doc.add_paragraph(); _tight(p, 6)
        r = p.add_run(g["current_scale_summary"]); r.italic = True; r.font.size = Pt(10)
        r.font.color.rgb = RGBColor(0x2c, 0x3e, 0x50)

    # Timeline bullets — bold the date prefix
    for bullet in g.get("growth_story", []):
        p = doc.add_paragraph(); _tight(p, 3)
        if " — " in bullet:
            date_part, rest = bullet.split(" — ", 1)
            dr = p.add_run(f"{date_part}  —  "); dr.bold = True; dr.font.size = Pt(10)
            dr.font.color.rgb = RGBColor(0x4a, 0x90, 0xd9)
            rr = p.add_run(rest); rr.font.size = Pt(10)
        else:
            rr = p.add_run(f"• {bullet}"); rr.font.size = Pt(10)

    drivers = g.get("key_growth_drivers", [])
    if drivers:
        h2("Key Growth Drivers")
        for d in drivers:
            p = doc.add_paragraph(style="List Bullet"); _tight(p, 2)
            p.add_run(str(d)).font.size = Pt(9)

    inflections = g.get("inflection_points", [])
    if inflections:
        h2("Inflection Points")
        table = doc.add_table(rows=1, cols=4); table.style = "Table Grid"
        hdr = table.rows[0].cells
        for i, col in enumerate(["Event", "Date", "Impact", "Lesson"]):
            hdr[i].text = col
            ttc(hdr[i], font_size=8, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF), bg="2c3e50")
        for ip in inflections:
            rc = table.add_row().cells
            rc[0].text = str(ip.get("event", ""))
            rc[1].text = str(ip.get("approx_date", ""))
            rc[2].text = str(ip.get("impact", ""))
            rc[3].text = str(ip.get("lesson", ""))
            for cell in rc: ttc(cell, font_size=8)

    replicable = g.get("replicable_moves", [])
    if replicable:
        h2("Replicable Moves")
        for rm in replicable:
            p = doc.add_paragraph(style="List Bullet"); _tight(p, 3)
            r = p.add_run(str(rm)); r.font.size = Pt(9)
            r.font.color.rgb = RGBColor(0x27, 0xAE, 0x60)
    doc.add_page_break()

    # ── 4. Narrative & Positioning ────────────────────────────────────────────
    h1("4. Narrative & Positioning")
    narr_rows = [
        ("Tagline", n.get("tagline", "N/A")),
        ("Archetype", n.get("narrative_archetype", "N/A")),
        ("Core Claim", n.get("core_claim", "N/A")),
        ("Claimed Territory", n.get("claimed_territory", "N/A")),
        ("Primary Audience", n.get("target_audience_primary", "N/A")),
        ("Secondary Audience", n.get("target_audience_secondary", "N/A")),
        ("Tone", n.get("tone", "N/A")),
        ("Credibility Score", f"{n.get('narrative_credibility_score', 'N/A')}/10"),
    ]
    two_col_table(narr_rows, label_bg="1a1a2e", label_color=RGBColor(0xFF, 0xFF, 0xFF))
    hierarchy = n.get("messaging_hierarchy", [])
    if hierarchy:
        h2("Messaging Hierarchy")
        for i, msg in enumerate(hierarchy, 1):
            p = doc.add_paragraph(style="List Number"); _tight(p, 2)
            p.add_run(str(msg)).font.size = Pt(9)
    gaps = n.get("narrative_gaps", [])
    if gaps:
        h2("Narrative Gaps")
        for g in gaps:
            p = doc.add_paragraph(style="List Bullet"); _tight(p, 2)
            p.add_run(str(g)).font.size = Pt(9)
    doc.add_page_break()

    # ── 5. Financial ──────────────────────────────────────────────────────────
    h1("5. Financial & Protocol Metrics")
    tvl_str = research.tvl + (f"  ({research.tvl_trend})" if research.tvl_trend else "")
    two_col_table([
        ("TVL", tvl_str), ("Daily Fees", research.daily_fees),
        ("Daily Revenue", research.daily_revenue), ("Market Cap", research.market_cap),
        ("24h Volume", research.volume_24h), ("30d Price Change", research.price_change_30d),
    ], label_bg="2c3e50", label_color=RGBColor(0xFF, 0xFF, 0xFF))
    h2("Assessment")
    for val, label in [
        (f.get("financial_summary", ""), ""),
        (f.get("tvl_assessment", ""), "TVL"),
        (f.get("revenue_model", ""), "Revenue"),
        (f.get("token_health", ""), "Token"),
        (f.get("growth_trajectory", ""), "Trajectory"),
    ]:
        if val:
            body(f"{label + ': ' if label else ''}{val}", space_after=3)
    for fl in f.get("financial_red_flags", []):
        p = doc.add_paragraph(style="List Bullet"); _tight(p, 2)
        r = p.add_run(str(fl)); r.font.size = Pt(9); r.font.color.rgb = THREAT_RGB["HIGH"]

    # ── 6. Community Stats ────────────────────────────────────────────────────
    h1("6. Community Stats")
    cats = ", ".join(research.coingecko_categories) if research.coingecko_categories else "N/A"
    two_col_table([
        ("Twitter Followers", research.twitter_followers),
        ("Telegram Members", research.telegram_members),
        ("Reddit Subscribers", research.reddit_subscribers),
        ("Token Launch Date", research.token_launch_date or "N/A"),
        ("Categories", cats),
    ], label_bg="eaf0fb")
    h2("Assessment")
    for val, label in [
        (str(c.get("community_size_assessment", "")), "Size"),
        (str(c.get("community_health_score", "")), "Health Score"),
        (str(c.get("engagement_quality", "")), "Engagement"),
        (str(c.get("sentiment", "")), "Sentiment"),
    ]:
        if val and val not in ("", "None"):
            body(f"{label}: {val}", space_after=3)
    if c.get("growth_signals"):
        h2("Growth Signals")
        for sig in c["growth_signals"]:
            p = doc.add_paragraph(style="List Bullet"); _tight(p, 2)
            p.add_run(str(sig)).font.size = Pt(9)

    # ── 7. Social Footprint ───────────────────────────────────────────────────
    h1("7. Social Footprint")
    two_col_table([
        ("Social Volume (24h)", research.social_volume),
        ("Social Sentiment", research.social_sentiment),
        ("Galaxy Score", research.galaxy_score),
        ("Volume Trend", c.get("social_volume_trend", "N/A")),
    ], label_bg="d5f5e3")

    # ── 8. GitHub ─────────────────────────────────────────────────────────────
    h1("8. GitHub & Product Activity")
    two_col_table([
        ("Stars", research.github_stars), ("Forks", research.github_forks),
        ("Open Issues", research.github_open_issues),
        ("Last Commit", research.github_last_commit),
        ("Contributors", research.github_contributors),
    ], label_bg="f5f5f5")
    doc.add_page_break()

    # ── 9. Recent Activity ────────────────────────────────────────────────────
    h1("9. Recent Activity — 30 Days")
    for section_label, items in [
        ("General News", (research.news_general or [])[:10]),
        ("Funding", research.news_funding or []),
        ("Hiring", research.news_hiring or []),
        ("KOL / Influencer Mentions", research.news_kol or []),
    ]:
        h2(section_label)
        if items:
            for item in items:
                p = doc.add_paragraph(style="List Bullet"); _tight(p, 2)
                p.add_run(str(item)).font.size = Pt(9)
        else:
            body("(none found)", space_after=3)
    doc.add_page_break()

    # ── 10. KOL Relationships ─────────────────────────────────────────────────
    h1("10. KOL & Influencer Relationships")
    kols = c.get("kol_relationships", [])
    if kols:
        for kol in kols:
            p = doc.add_paragraph(style="List Bullet"); _tight(p, 3)
            p.add_run(str(kol)).font.size = Pt(10)
    else:
        body("No KOL relationships identified from available data.", space_after=4)

    # ── 11. Vulnerabilities ───────────────────────────────────────────────────
    h1("11. Competitive Vulnerabilities")
    vulns = v.get("biggest_vulnerabilities", [])
    narr_weak = v.get("narrative_weaknesses", [])
    fin_risks = v.get("financial_risks", [])
    if vulns:
        cols = ["Vulnerability", "Evidence", "How to Exploit"]
        table = doc.add_table(rows=1, cols=3); table.style = "Table Grid"
        hdr = table.rows[0].cells
        for i, col in enumerate(cols):
            hdr[i].text = col
            ttc(hdr[i], font_size=9, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF), bg="1a1a2e")
        for vuln in vulns:
            rc = table.add_row().cells
            rc[0].text = str(vuln.get("vulnerability", ""))
            rc[1].text = str(vuln.get("evidence", ""))
            rc[2].text = str(vuln.get("how_to_exploit", ""))
            for cell in rc:
                ttc(cell, font_size=9)
    elif not narr_weak and not fin_risks:
        body("Insufficient data — re-run with more context or a website URL.", space_after=4)
    for fl in narr_weak:
        p = doc.add_paragraph(style="List Bullet"); _tight(p, 2)
        p.add_run(str(fl)).font.size = Pt(9)
    for fl in fin_risks:
        p = doc.add_paragraph(style="List Bullet"); _tight(p, 2)
        p.add_run(str(fl)).font.size = Pt(9)

    # ── 12. Positioning ───────────────────────────────────────────────────────
    h1("12. How to Position Against Them")
    pos = v.get("how_to_position_against_them", {})
    if isinstance(pos, dict) and any(pos.get(k) for k in ("head_on", "flanking", "reframing")):
        table = doc.add_table(rows=3, cols=2); table.style = "Table Grid"
        angle_colors = ["C0392B", "E67E22", "27AE60"]
        for i, (label, key) in enumerate([("Head-On", "head_on"), ("Flanking", "flanking"), ("Reframing", "reframing")]):
            cells = table.rows[i].cells
            cells[0].text = label
            ttc(cells[0], font_size=10, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF), bg=angle_colors[i])
            cells[1].text = str(pos.get(key, "N/A"))
            ttc(cells[1], font_size=10)
    else:
        body("Positioning angles not generated — re-run with more context.", space_after=4)
    for cm in v.get("their_likely_counter_moves", []):
        p = doc.add_paragraph(style="List Bullet"); _tight(p, 3)
        p.add_run(str(cm)).font.size = Pt(10)

    # ── 13. Verification ─────────────────────────────────────────────────────
    h1("13. Verification & Confidence")
    cp = doc.add_paragraph(); _tight(cp, 4)
    cr = cp.add_run(f"Overall Confidence: {confidence}")
    cr.bold = True; cr.font.size = Pt(12); cr.font.color.rgb = c_rgb
    body(e.get("confidence_rationale", ""), space_after=8)
    checks = e.get("priority_checks", [])
    if checks:
        h2("Priority Checks — Verify Before Acting")
        for i, chk in enumerate(checks, 1):
            p = doc.add_paragraph(); _tight(p, 4)
            r = p.add_run(f"{i}. {chk}"); r.bold = True; r.font.size = Pt(10)
            r.font.color.rgb = THREAT_RGB["HIGH"]
    for u in e.get("uncertain_claims", []):
        cp = doc.add_paragraph(); _tight(cp, 2)
        cr = cp.add_run(str(u.get("claim", ""))); cr.bold = True; cr.font.size = Pt(9)
        wp = doc.add_paragraph(); wp.paragraph_format.left_indent = Inches(0.2); _tight(wp, 1)
        wr = wp.add_run(f"Why: {u.get('why_uncertain', '')}"); wr.font.size = Pt(9); wr.font.italic = True
        vp = doc.add_paragraph(); vp.paragraph_format.left_indent = Inches(0.2); _tight(vp, 5)
        vr = vp.add_run(f"Verify: {u.get('how_to_verify', '')}"); vr.font.size = Pt(9)
        vr.font.color.rgb = RGBColor(0x4a, 0x90, 0xd9)
    if e.get("data_gaps"):
        h2("Data Gaps")
        for g in e["data_gaps"]:
            p = doc.add_paragraph(style="List Bullet"); _tight(p, 2)
            p.add_run(str(g)).font.size = Pt(9)

    _normalize_all_spacing(doc)
    filepath = os.path.join(reports_dir, f"deepdive_{slug}_{today}.docx")
    doc.save(filepath)
    return filepath


# ═══════════════════════════════════════════════════════════════════════════════
#  LANDSCAPE (MULTI-COMPETITOR) — Markdown
# ═══════════════════════════════════════════════════════════════════════════════

def _competitor_condensed_md(
    name: str, analysis: dict, research: CompetitorResearch
) -> list[str]:
    """Condensed 5-section profile for use inside a landscape report."""
    n = analysis.get("narrative", {})
    f = analysis.get("financial", {})
    c = analysis.get("community", {})
    v = analysis.get("vulnerabilities", {})
    e = analysis.get("executive", {})

    threat     = (e.get("threat_level") or "medium").upper()
    t_emoji    = THREAT_EMOJI.get(threat, "⚪")
    tvl_str    = research.tvl + (f"  ({research.tvl_trend})" if research.tvl_trend else "")
    cats       = ", ".join(research.coingecko_categories) if research.coingecko_categories else "N/A"

    s = []
    s += [f"### {name}  —  {t_emoji} {threat}", ""]

    # TL;DR callout
    brief_bullets = e.get("executive_brief", [])
    if brief_bullets:
        s.append("> **TL;DR**")
        for b in brief_bullets[:3]:
            s.append(f"> - {b}")
    s.append("")

    # Narrative snapshot
    s += [
        "**Narrative**",
        "",
        "| Field | Value |",
        "|---|---|",
        f"| Archetype | {n.get('narrative_archetype', 'N/A')} |",
        f"| Tagline | {n.get('tagline', 'N/A')} |",
        f"| Core Claim | {n.get('core_claim', 'N/A')} |",
        f"| Credibility | {n.get('narrative_credibility_score', 'N/A')}/10 |",
        "",
    ]

    # Key metrics
    s += [
        "**Key Metrics**",
        "",
        "| Metric | Value |",
        "|---|---|",
        f"| TVL | {tvl_str} |",
        f"| Daily Fees | {research.daily_fees} |",
        f"| Market Cap | {research.market_cap} |",
        f"| Twitter | {research.twitter_followers} |",
        f"| Telegram | {research.telegram_members} |",
        f"| Galaxy Score | {research.galaxy_score} |",
        f"| Categories | {cats} |",
        "",
    ]

    # Top vulnerabilities
    vulns = v.get("biggest_vulnerabilities", [])
    if vulns:
        s += ["**Top Vulnerabilities**", "", "| Vulnerability | How to Exploit |", "|---|---|"]
        for vuln in vulns[:3]:
            vl = str(vuln.get("vulnerability", "")).replace("|", "\\|")
            hw = str(vuln.get("how_to_exploit", "")).replace("|", "\\|")
            s.append(f"| {vl} | {hw} |")
        s.append("")

    # Positioning angles
    pos = v.get("how_to_position_against_them", {})
    if isinstance(pos, dict):
        s += ["**How to Position Against Them**", "", "| Angle | Strategy |", "|---|---|"]
        s.append(f"| Head-On | {pos.get('head_on', 'N/A')} |")
        s.append(f"| Flanking | {pos.get('flanking', 'N/A')} |")
        s.append(f"| Reframing | {pos.get('reframing', 'N/A')} |")
        s.append("")

    s += ["---", ""]
    return s


def format_landscape_report(
    your_project: str,
    names: list[str],
    analyses: list[dict],
    research_list: list[CompetitorResearch],
    landscape: dict | None,
) -> str:
    today = date.today().isoformat()
    land = landscape or {}
    s = []

    # ── Cover ─────────────────────────────────────────────────────────────────
    project_label = your_project or "Competitive Landscape"
    s += [
        f"# Competitive Landscape Report",
        f"## {project_label}",
        f"*{len(names)} competitors analysed  ·  Generated: {today}  ·  Confidential*",
        "",
        "---",
        "",
    ]

    # ── Threat Dashboard ──────────────────────────────────────────────────────
    s += ["## Threat Dashboard", ""]

    # Build comparison table header
    header_cols = ["Metric"] + names
    s.append("| " + " | ".join(f"**{h}**" for h in header_cols) + " |")
    s.append("|" + "---|" * len(header_cols))

    def row(label, values):
        return "| " + " | ".join([f"**{label}**"] + [str(v) for v in values]) + " |"

    def get_metric(idx, key, default="N/A"):
        try:
            return analyses[idx].get(key[0], {}).get(key[1], default)
        except Exception:
            return default

    # Threat levels
    threat_vals = []
    for analysis in analyses:
        lvl = (analysis.get("executive", {}).get("threat_level") or "medium").upper()
        threat_vals.append(f"{THREAT_EMOJI.get(lvl, '⚪')} {lvl}")
    s.append(row("Threat Level", threat_vals))

    # Financial metrics
    for label, attr in [
        ("TVL", "tvl"), ("Daily Fees", "daily_fees"), ("Market Cap", "market_cap"),
        ("24h Volume", "volume_24h"), ("30d Price Δ", "price_change_30d"),
    ]:
        s.append(row(label, [getattr(r, attr, "N/A") for r in research_list]))

    # Community
    for label, attr in [
        ("Twitter", "twitter_followers"), ("Telegram", "telegram_members"),
        ("Galaxy Score", "galaxy_score"),
    ]:
        s.append(row(label, [getattr(r, attr, "N/A") for r in research_list]))

    # LLM metrics
    arch_vals = [a.get("narrative", {}).get("narrative_archetype", "N/A") for a in analyses]
    cred_vals = [f"{a.get('narrative', {}).get('narrative_credibility_score', 'N/A')}/10" for a in analyses]
    comm_vals = [f"{a.get('community', {}).get('community_health_score', 'N/A')}/10" for a in analyses]
    s.append(row("Narrative", arch_vals))
    s.append(row("Credibility", cred_vals))
    s.append(row("Community Score", comm_vals))

    s += ["", "---", ""]

    # ── Landscape Summary ─────────────────────────────────────────────────────
    s += ["## Landscape Summary", ""]
    summary = land.get("landscape_summary", "")
    if summary:
        s.append(f"> {summary}")
    s.append("")

    # Threat ranking
    ranking = land.get("threat_ranking", [])
    if ranking:
        s.append("### Threat Priority")
        for i, item in enumerate(ranking, 1):
            lvl = (item.get("threat_level") or "MEDIUM").upper()
            emoji = THREAT_EMOJI.get(lvl, "⚪")
            s.append(f"{i}. {emoji} **{item.get('name', '')}** — {item.get('one_line', '')}")
        s.append("")

    common = land.get("common_vulnerabilities", [])
    if common:
        s.append("### Common Vulnerabilities Across Competitors")
        for cv in common:
            s.append(f"- {cv}")
        s.append("")

    s += ["---", ""]

    # ── Priority Moves ────────────────────────────────────────────────────────
    s += ["## Priority Moves", ""]
    for i, move in enumerate(land.get("priority_moves", []), 1):
        s.append(f"**{i}. {move}**")
        s.append("")

    avoid = land.get("avoid", [])
    if avoid:
        s.append("### Spaces to Avoid")
        for av in avoid:
            s.append(f"- {av}")
    s += ["", "---", ""]

    # ── Individual Profiles ───────────────────────────────────────────────────
    s += ["## Individual Profiles", "", "---", ""]
    for name, analysis, research in zip(names, analyses, research_list):
        s += _competitor_condensed_md(name, analysis, research)

    return "\n".join(s)


# ═══════════════════════════════════════════════════════════════════════════════
#  LANDSCAPE (MULTI-COMPETITOR) — Word doc
# ═══════════════════════════════════════════════════════════════════════════════

def _build_landscape_docx(
    your_project: str,
    names: list[str],
    analyses: list[dict],
    research_list: list[CompetitorResearch],
    landscape: dict | None,
    reports_dir: str,
    slug: str,
    today: str,
) -> str:
    doc = _new_doc()
    h1, h2, body, ttc, two_col_table = _doc_helpers(doc)
    land = landscape or {}
    n_comp = len(names)

    # ── Cover ─────────────────────────────────────────────────────────────────
    for _ in range(5):
        _tight(doc.add_paragraph(), 0)

    cp = doc.add_paragraph(); cp.alignment = WD_ALIGN_PARAGRAPH.CENTER; _tight(cp, 4)
    r = cp.add_run("COMPETITIVE LANDSCAPE REPORT"); r.bold = True; r.font.size = Pt(20)
    r.font.color.rgb = RGBColor(0x1a, 0x1a, 0x2e)

    cp2 = doc.add_paragraph(); cp2.alignment = WD_ALIGN_PARAGRAPH.CENTER; _tight(cp2, 8)
    r2 = cp2.add_run(your_project or "Landscape Analysis"); r2.bold = True; r2.font.size = Pt(28)
    r2.font.color.rgb = RGBColor(0x4a, 0x90, 0xd9)

    cp3 = doc.add_paragraph(); cp3.alignment = WD_ALIGN_PARAGRAPH.CENTER; _tight(cp3, 4)
    r3 = cp3.add_run(f"{n_comp} Competitor{'s' if n_comp != 1 else ''}: {', '.join(names)}")
    r3.font.size = Pt(11); r3.font.color.rgb = RGBColor(0x44, 0x44, 0x44)

    cp4 = doc.add_paragraph(); cp4.alignment = WD_ALIGN_PARAGRAPH.CENTER; _tight(cp4, 0)
    r4 = cp4.add_run(f"Generated: {today}  ·  Confidential")
    r4.font.size = Pt(11); r4.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

    doc.add_page_break()

    # ── Threat Dashboard ──────────────────────────────────────────────────────
    h1("Threat Dashboard")

    # Build comparison table: metrics as rows, competitors as columns
    metric_rows = []

    threat_vals = []
    for analysis in analyses:
        lvl = (analysis.get("executive", {}).get("threat_level") or "medium").upper()
        threat_vals.append(f"{THREAT_EMOJI.get(lvl, '?')} {lvl}")
    metric_rows.append(("Threat Level", threat_vals))

    for label, attr in [
        ("TVL", "tvl"), ("Daily Fees", "daily_fees"), ("Market Cap", "market_cap"),
        ("24h Volume", "volume_24h"), ("30d Price Δ", "price_change_30d"),
        ("Twitter", "twitter_followers"), ("Telegram", "telegram_members"),
        ("Galaxy Score", "galaxy_score"),
    ]:
        metric_rows.append((label, [getattr(r, attr, "N/A") for r in research_list]))

    arch_vals = [a.get("narrative", {}).get("narrative_archetype", "N/A") for a in analyses]
    cred_vals = [f"{a.get('narrative', {}).get('narrative_credibility_score', 'N/A')}/10" for a in analyses]
    comm_vals = [f"{a.get('community', {}).get('community_health_score', 'N/A')}/10" for a in analyses]
    metric_rows.append(("Narrative Archetype", arch_vals))
    metric_rows.append(("Credibility Score", cred_vals))
    metric_rows.append(("Community Score", comm_vals))

    # Create table: 1 metric col + n_comp competitor cols
    table = doc.add_table(rows=1 + len(metric_rows), cols=1 + n_comp)
    table.style = "Table Grid"

    # Header row
    hdr = table.rows[0].cells
    hdr[0].text = "Metric"
    ttc(hdr[0], font_size=8, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF), bg="1a1a2e")
    for ci, name in enumerate(names):
        hdr[ci + 1].text = name
        ttc(hdr[ci + 1], font_size=8, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF), bg="1a1a2e")

    # Data rows
    alt_bg = ["f8f9fa", "ffffff"]
    for ri, (label, vals) in enumerate(metric_rows):
        row_cells = table.rows[ri + 1].cells
        row_cells[0].text = label
        ttc(row_cells[0], font_size=8, bold=True, bg="eaf0fb")
        for ci, val in enumerate(vals):
            row_cells[ci + 1].text = str(val)
            ttc(row_cells[ci + 1], font_size=8, bg=alt_bg[ri % 2])
    _kill_table_gap(table)

    doc.add_page_break()

    # ── Landscape Summary ─────────────────────────────────────────────────────
    h1("Landscape Summary")
    body(land.get("landscape_summary", ""), space_after=8)

    ranking = land.get("threat_ranking", [])
    if ranking:
        h2("Threat Priority")
        for i, item in enumerate(ranking, 1):
            lvl = (item.get("threat_level") or "MEDIUM").upper()
            emoji = THREAT_EMOJI.get(lvl, "⚪")
            t_rgb = THREAT_RGB.get(lvl, RGBColor(0xE6, 0x7E, 0x22))
            p = doc.add_paragraph(); _tight(p, 3)
            rn = p.add_run(f"{i}. {emoji} {item.get('name', '')}  —  ")
            rn.bold = True; rn.font.size = Pt(10); rn.font.color.rgb = t_rgb
            rn2 = p.add_run(item.get("one_line", ""))
            rn2.font.size = Pt(10)

    common = land.get("common_vulnerabilities", [])
    if common:
        h2("Common Vulnerabilities")
        for cv in common:
            p = doc.add_paragraph(style="List Bullet"); _tight(p, 2)
            p.add_run(str(cv)).font.size = Pt(10)

    doc.add_page_break()

    # ── Priority Moves ────────────────────────────────────────────────────────
    h1("Priority Moves")
    for i, move in enumerate(land.get("priority_moves", []), 1):
        p = doc.add_paragraph(); _tight(p, 6)
        r_num = p.add_run(f"{i}.  "); r_num.bold = True; r_num.font.size = Pt(12)
        r_num.font.color.rgb = RGBColor(0x4a, 0x90, 0xd9)
        r_move = p.add_run(str(move)); r_move.bold = True; r_move.font.size = Pt(11)

    avoid = land.get("avoid", [])
    if avoid:
        h2("Spaces to Avoid")
        for av in avoid:
            p = doc.add_paragraph(style="List Bullet"); _tight(p, 2)
            p.add_run(str(av)).font.size = Pt(10)

    doc.add_page_break()

    # ── Individual Profiles ────────────────────────────────────────────────────
    h1("Individual Profiles")

    for comp_idx, (name, analysis, research) in enumerate(zip(names, analyses, research_list)):
        n  = analysis.get("narrative", {})
        f  = analysis.get("financial", {})
        c  = analysis.get("community", {})
        v  = analysis.get("vulnerabilities", {})
        e  = analysis.get("executive", {})

        threat  = (e.get("threat_level") or "medium").upper()
        t_rgb   = THREAT_RGB.get(threat, RGBColor(0xE6, 0x7E, 0x22))
        t_hex   = THREAT_COLORS.get(threat, "E67E22")

        # Profile header
        prof_p = doc.add_paragraph(); _tight(prof_p, 4)
        pn = prof_p.add_run(f"{name}  —  ")
        pn.bold = True; pn.font.size = Pt(14); pn.font.color.rgb = RGBColor(0x1a, 0x1a, 0x2e)
        pt = prof_p.add_run(f"{THREAT_EMOJI.get(threat, '⚪')} {threat}")
        pt.bold = True; pt.font.size = Pt(14); pt.font.color.rgb = t_rgb

        # TL;DR box
        brief = e.get("executive_brief", [])
        if brief:
            for b in brief[:3]:
                p = doc.add_paragraph(style="List Bullet"); _tight(p, 2)
                p.add_run(str(b)).font.size = Pt(9)

        # Narrative snapshot
        h2("Narrative")
        two_col_table([
            ("Archetype", n.get("narrative_archetype", "N/A")),
            ("Tagline", n.get("tagline", "N/A")),
            ("Core Claim", n.get("core_claim", "N/A")),
            ("Credibility", f"{n.get('narrative_credibility_score', 'N/A')}/10"),
        ], label_bg=t_hex, label_color=RGBColor(0xFF, 0xFF, 0xFF))

        # Key metrics
        h2("Key Metrics")
        tvl_str = research.tvl + (f"  ({research.tvl_trend})" if research.tvl_trend else "")
        two_col_table([
            ("TVL", tvl_str), ("Daily Fees", research.daily_fees),
            ("Market Cap", research.market_cap), ("Twitter", research.twitter_followers),
            ("Telegram", research.telegram_members), ("Galaxy Score", research.galaxy_score),
        ], label_bg="eaf0fb")

        # Vulnerabilities
        vulns = v.get("biggest_vulnerabilities", [])
        if vulns:
            h2("Top Vulnerabilities")
            vul_table = doc.add_table(rows=1, cols=2); vul_table.style = "Table Grid"
            vh = vul_table.rows[0].cells
            vh[0].text = "Vulnerability"; vh[1].text = "How to Exploit"
            ttc(vh[0], font_size=8, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF), bg="1a1a2e")
            ttc(vh[1], font_size=8, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF), bg="1a1a2e")
            for vuln in vulns[:3]:
                vrc = vul_table.add_row().cells
                vrc[0].text = str(vuln.get("vulnerability", ""))
                vrc[1].text = str(vuln.get("how_to_exploit", ""))
                for cell in vrc:
                    ttc(cell, font_size=8)
            _kill_table_gap(vul_table)

        # Positioning
        pos = v.get("how_to_position_against_them", {})
        if isinstance(pos, dict):
            h2("How to Position Against Them")
            pos_table = doc.add_table(rows=3, cols=2); pos_table.style = "Table Grid"
            angle_colors = ["C0392B", "E67E22", "27AE60"]
            for i, (label, key) in enumerate([
                ("Head-On", "head_on"), ("Flanking", "flanking"), ("Reframing", "reframing")
            ]):
                rc = pos_table.rows[i].cells
                rc[0].text = label
                ttc(rc[0], font_size=9, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF), bg=angle_colors[i])
                rc[1].text = str(pos.get(key, "N/A"))
                ttc(rc[1], font_size=9)
            _kill_table_gap(pos_table)

        if comp_idx < len(names) - 1:
            doc.add_page_break()

    _normalize_all_spacing(doc)
    filepath = os.path.join(reports_dir, f"landscape_{slug}_{today}.docx")
    doc.save(filepath)
    return filepath


# ═══════════════════════════════════════════════════════════════════════════════
#  Public save functions
# ═══════════════════════════════════════════════════════════════════════════════

def save_report(competitor_name: str, analysis: dict, research: CompetitorResearch) -> tuple[str, str]:
    today = date.today().isoformat()
    slug  = _slug(competitor_name)
    reports_dir = os.path.join(os.path.dirname(__file__), "reports")
    os.makedirs(reports_dir, exist_ok=True)

    md_path = os.path.join(reports_dir, f"deepdive_{slug}_{today}.md")
    with open(md_path, "w", encoding="utf-8") as fh:
        fh.write(format_report(competitor_name, analysis, research))

    docx_path = _build_single_docx(competitor_name, analysis, research, reports_dir, slug, today)
    return md_path, docx_path


def save_landscape_report(
    your_project: str,
    names: list[str],
    analyses: list[dict],
    research_list: list[CompetitorResearch],
    landscape: dict | None,
) -> tuple[str, str]:
    today = date.today().isoformat()
    slug  = _slug(your_project) if your_project else f"landscape_{today}"
    reports_dir = os.path.join(os.path.dirname(__file__), "reports")
    os.makedirs(reports_dir, exist_ok=True)

    md_path = os.path.join(reports_dir, f"landscape_{slug}_{today}.md")
    with open(md_path, "w", encoding="utf-8") as fh:
        fh.write(format_landscape_report(your_project, names, analyses, research_list, landscape))

    docx_path = _build_landscape_docx(
        your_project, names, analyses, research_list, landscape, reports_dir, slug, today
    )
    return md_path, docx_path
