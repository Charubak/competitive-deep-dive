import json
import re

import anthropic

from config import ANTHROPIC_API_KEY
from researcher import CompetitorResearch

client = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)
MODEL = "claude-haiku-4-5-20251001"


def _llm(prompt: str, temperature: float = 0.3, max_tokens: int = 2000) -> str:
    resp = client.messages.create(
        model=MODEL,
        max_tokens=max_tokens,
        temperature=temperature,
        messages=[{"role": "user", "content": prompt}],
    )
    return resp.content[0].text or ""


def _parse_json(raw: str) -> dict:
    raw = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]", "", raw)
    raw = re.sub(r"```(?:json)?\s*", "", raw)
    raw = re.sub(r"```\s*$", "", raw, flags=re.MULTILINE)
    raw = raw.strip()
    match = re.search(r"\{[\s\S]*\}", raw)
    if match:
        raw = match.group(0)
    return json.loads(raw)


def _format_research(r: CompetitorResearch) -> str:
    general_news   = "\n".join(f"  - {n}" for n in r.news_general[:20]) or "  (none)"
    funding_news   = "\n".join(f"  - {n}" for n in r.news_funding)       or "  (none)"
    hiring_news    = "\n".join(f"  - {n}" for n in r.news_hiring)        or "  (none)"
    kol_news       = "\n".join(f"  - {n}" for n in r.news_kol)           or "  (none)"
    milestone_news = "\n".join(f"  - {n}" for n in r.news_milestones)    or "  (none)"
    categories   = ", ".join(r.coingecko_categories) if r.coingecko_categories else "N/A"
    tvl_line = r.tvl + (f"  |  30d trend: {r.tvl_trend}" if r.tvl_trend else "")

    return f"""=== COMPETITOR: {r.name} ===

USER-PROVIDED CONTEXT (most reliable):
{r.user_context or "(none)"}

WEBSITE (homepage):
{r.website_text or "(not available)"}

EXTRA PAGES (/about, /mission, /blog, etc.):
{r.extra_pages or "(none)"}

COINGECKO DESCRIPTION:
{r.coingecko_desc or "(none)"}

CATEGORIES: {categories}
TOKEN LAUNCH DATE: {r.token_launch_date or "N/A"}

FINANCIAL METRICS:
  TVL: {tvl_line}
  Daily Fees: {r.daily_fees}
  Daily Revenue: {r.daily_revenue}
  Market Cap: {r.market_cap}
  24h Volume: {r.volume_24h}
  30d Price Change: {r.price_change_30d}

COMMUNITY / SOCIAL:
  Twitter Followers: {r.twitter_followers}
  Telegram Members: {r.telegram_members}
  Reddit Subscribers: {r.reddit_subscribers}
  LunarCrush Social Volume (24h): {r.social_volume}
  LunarCrush Sentiment: {r.social_sentiment}
  LunarCrush Galaxy Score: {r.galaxy_score}

GITHUB / DEVELOPER:
  Stars: {r.github_stars}
  Forks: {r.github_forks}
  Open Issues: {r.github_open_issues}
  Last Commit: {r.github_last_commit}
  Contributors: {r.github_contributors}

GENERAL NEWS (last 20):
{general_news}

HISTORY / MILESTONE NEWS (launches, partnerships, growth events):
{milestone_news}

FUNDING NEWS:
{funding_news}

HIRING NEWS:
{hiring_news}

KOL / INFLUENCER NEWS:
{kol_news}
"""


# ── 6-call chain ─────────────────────────────────────────────────────────────

def _call_growth_story(research_text: str) -> dict:
    prompt = f"""You are a Web3 competitive intelligence analyst. Your job is to reverse-engineer
how this protocol grew from zero to where it is today.

Use every signal available: token launch date, current TVL/market cap/followers,
news about fundraising, partnerships, milestones, product launches, and community growth.
Where data is missing, infer reasonably and mark inferred points with (est.).
Be specific — name actual events, approximate dates, and real numbers where available.

--- RESEARCH ---
{research_text}
--- END ---

Return EXACTLY this JSON:
{{
  "founded_approx": "year or 'unknown'",
  "current_scale_summary": "one sentence — where they stand today with 2-3 key metrics",
  "growth_story": [
    "YYYY — founding / origin event with context",
    "YYYY — first major product or liquidity milestone",
    "YYYY — inflection point: funding, token launch, partnership, or viral moment",
    "YYYY — next significant shift (growth, pivot, setback, or expansion)",
    "YYYY/present — current state and trajectory"
  ],
  "key_growth_drivers": [
    "specific mechanism or strategy that drove early adoption",
    "what sustained growth past the initial burst",
    "community or ecosystem move that differentiated them"
  ],
  "inflection_points": [
    {{
      "event": "the specific event",
      "approx_date": "YYYY or YYYY-MM",
      "impact": "concrete outcome — TVL jump, follower spike, volume surge, etc.",
      "lesson": "replicable insight from this event"
    }}
  ],
  "what_worked": [
    "growth strategy 1 — specific and verifiable",
    "growth strategy 2"
  ],
  "what_failed_or_pivoted": [
    "failed experiment or forced pivot with context"
  ],
  "replicable_moves": [
    "the single most copyable growth move — specific and actionable",
    "second replicable move"
  ]
}}

growth_story must have 4-6 bullet points in chronological order. Return ONLY the JSON."""
    return _parse_json(_llm(prompt, temperature=0.3, max_tokens=2000))


def _call1_narrative(research_text: str) -> dict:
    prompt = f"""You are a Web3 competitive intelligence analyst specialising in narrative and brand strategy.
Analyse the research below and return ONLY a JSON object.

INSTRUCTION: User-provided context is the most reliable source. Where data is missing, say so explicitly.

--- RESEARCH ---
{research_text}
--- END ---

Return EXACTLY this JSON:
{{
  "tagline": "actual or implied tagline — quote directly if found",
  "narrative_archetype": "Infrastructure | Democratization | Legitimacy | Community | Category Creator | Contrarian",
  "core_claim": "central promise in one sentence",
  "claimed_territory": "mental/emotional space they own in the audience's mind",
  "target_audience_primary": "most specific description — role, motivation, context",
  "target_audience_secondary": "secondary audience they also address",
  "messaging_hierarchy": ["top message", "second message", "third message"],
  "tone": "how they sound",
  "proof_points_used": ["specific claim 1 backed by data", "specific claim 2"],
  "narrative_credibility_score": 7,
  "narrative_gaps": ["thing they conspicuously avoid", "where their story breaks down"]
}}

Return ONLY the JSON."""
    return _parse_json(_llm(prompt, temperature=0.3, max_tokens=2000))


def _call2_financial(research_text: str) -> dict:
    prompt = f"""You are a Web3 protocol analyst specialising in financial and protocol health.
Analyse the research and return ONLY a JSON object.

--- RESEARCH ---
{research_text}
--- END ---

Return EXACTLY this JSON:
{{
  "financial_summary": "2 sentences: what the numbers say about health and stage",
  "tvl_assessment": "is this TVL meaningful for their category and age?",
  "revenue_model": "how they make money — specific fee mechanics if data supports",
  "token_health": "market cap, volume, price trend — what story do the numbers tell",
  "growth_trajectory": "accelerating | stable | declining — and the specific evidence",
  "financial_red_flags": ["specific concern with evidence", "another concern"],
  "financial_strengths": ["specific strength with evidence", "another strength"]
}}

Return ONLY the JSON."""
    return _parse_json(_llm(prompt, temperature=0.3, max_tokens=2000))


def _call3_community(research_text: str) -> dict:
    prompt = f"""You are a Web3 community and social intelligence analyst.
Analyse the research and return ONLY a JSON object.

--- RESEARCH ---
{research_text}
--- END ---

Return EXACTLY this JSON:
{{
  "community_size_assessment": "how size compares to category peers — be specific",
  "community_health_score": 7,
  "engagement_quality": "real, active, or inflated — and why",
  "social_volume_trend": "what LunarCrush data suggests, or note if missing",
  "sentiment": "positive | mixed | negative — with nuance and specific evidence",
  "kol_relationships": ["specific KOL or influencer mention", "another mention"],
  "community_strengths": ["strength with evidence", "another strength"],
  "community_weaknesses": ["weakness with evidence", "another weakness"],
  "growth_signals": ["hiring signal", "partnership signal", "ecosystem signal"]
}}

Return ONLY the JSON."""
    return _parse_json(_llm(prompt, temperature=0.3, max_tokens=2000))


def _call4_vulnerabilities(
    research_text: str, call1: dict, call2: dict, call3: dict, your_project: str = ""
) -> dict:
    prior = json.dumps({"narrative": call1, "financial": call2, "community": call3}, indent=2)
    project_ctx = (
        f"The analyst's project is '{your_project}'. Tailor 'how_to_exploit' and positioning "
        f"angles specifically for {your_project} where possible."
        if your_project
        else "Provide generic positioning angles applicable to any competitor."
    )
    prompt = f"""You are a Web3 competitive strategist finding vulnerabilities and attack angles.
Be specific, ruthless, and honest. Name real weaknesses with real evidence. Do not hedge.

ANALYST CONTEXT: {project_ctx}

--- RESEARCH ---
{research_text}
--- PRIOR ANALYSIS ---
{prior[:3000]}
--- END ---

Return EXACTLY this JSON:
{{
  "biggest_vulnerabilities": [
    {{
      "vulnerability": "the specific weakness",
      "evidence": "what in the research supports this",
      "how_to_exploit": "the specific competitive move or narrative angle"
    }},
    {{
      "vulnerability": "...",
      "evidence": "...",
      "how_to_exploit": "..."
    }},
    {{
      "vulnerability": "...",
      "evidence": "...",
      "how_to_exploit": "..."
    }}
  ],
  "narrative_weaknesses": ["where their story breaks under scrutiny", "another gap"],
  "community_attack_vectors": ["what could turn or fragment their community"],
  "financial_risks": ["TVL flight, token unlock, fee model risk, etc."],
  "how_to_position_against_them": {{
    "head_on": "direct competitive angle — only if you have a clear advantage",
    "flanking": "adjacent angle avoiding their strengths, serving an underserved segment",
    "reframing": "change the category definition so their strengths become irrelevant"
  }},
  "their_likely_counter_moves": ["what they will do if attacked directly", "second move"]
}}

Return ONLY the JSON."""
    return _parse_json(_llm(prompt, temperature=0.4, max_tokens=2500))


def _call5_executive(
    research_text: str, call1: dict, call2: dict, call3: dict, call4: dict
) -> dict:
    prior = json.dumps(
        {"narrative": call1, "financial": call2, "community": call3, "vulnerabilities": call4},
        indent=2,
    )
    prompt = f"""You are a senior Web3 strategist writing the executive brief and verification section.
Be concise, specific, and honest about confidence.

--- RESEARCH (raw) ---
{research_text}
--- PRIOR ANALYSIS ---
{prior[:4000]}
--- END ---

Return EXACTLY this JSON:
{{
  "executive_brief": [
    "most important finding — specific, not generic",
    "key financial/protocol insight",
    "community/social insight",
    "biggest vulnerability or opportunity",
    "recommended first move against them"
  ],
  "threat_level": "high | medium | low",
  "threat_rationale": "1 sentence with specific evidence",
  "overall_confidence": "high | medium | low",
  "confidence_rationale": "1-2 sentences: data-backed vs inferred balance",
  "uncertain_claims": [
    {{
      "claim": "the specific claim that may be wrong",
      "why_uncertain": "why this is inference not data",
      "how_to_verify": "specific action to confirm or correct"
    }}
  ],
  "data_gaps": ["important missing data that would change the analysis"],
  "priority_checks": [
    "top thing to verify before acting",
    "second most important check",
    "third check"
  ]
}}

Return ONLY the JSON."""
    return _parse_json(_llm(prompt, temperature=0.2, max_tokens=2000))


# ── Auto-discovery ────────────────────────────────────────────────────────────

def discover_competitors(name: str, basic_info: dict, space_hint: str = "") -> tuple[list[dict], str]:
    """
    Use LLM to identify top 6 competitors for a given protocol.
    Returns (list of {name, description}, space_description).
    """
    news_block = "\n".join(f"- {n}" for n in basic_info.get("news", [])[:8]) or "(none)"
    website_snippet = (basic_info.get("website_text", "") or "")[:500] or "(not available)"

    prompt = f"""You are a Web3 competitive intelligence researcher.

PROTOCOL: {name}
SPACE HINT: {space_hint or "not provided"}
WEBSITE INFO: {website_snippet}
RECENT NEWS:
{news_block}

Identify the top 6 DIRECT competitors to "{name}" in Web3/crypto.
Direct competitors = same core problem, overlapping users, mentioned as alternatives.

Return ONLY this JSON:
{{
  "space": "the specific Web3 niche {name} operates in — 3 to 6 words",
  "competitors": [
    {{
      "name": "Protocol Name",
      "description": "one sentence: why they compete directly with {name}"
    }}
  ]
}}

List up to 6 competitors ordered by relevance (most direct first).
Only include protocols you are confident exist.
Return ONLY the JSON."""

    try:
        result = _parse_json(_llm(prompt, temperature=0.3, max_tokens=800))
        competitors = result.get("competitors", [])[:6]
        space = result.get("space", "")
        return competitors, space
    except Exception:
        return [], ""


# ── Landscape synthesis (multi-competitor) ────────────────────────────────────

def compare_competitors(your_project: str, names: list[str], analyses: list[dict]) -> dict:
    """Synthesise across multiple competitor analyses. Returns landscape dict."""
    summaries = []
    for name, analysis in zip(names, analyses):
        e = analysis.get("executive", {})
        n = analysis.get("narrative", {})
        vulns = analysis.get("vulnerabilities", {}).get("biggest_vulnerabilities", [])
        top_vuln = vulns[0].get("vulnerability", "N/A") if vulns else "N/A"
        summaries.append(
            f"{name}:\n"
            f"  Threat: {e.get('threat_level', '?').upper()}\n"
            f"  Archetype: {n.get('narrative_archetype', 'N/A')}\n"
            f"  Core claim: {n.get('core_claim', '')}\n"
            f"  Brief: {'; '.join(e.get('executive_brief', [])[:2])}\n"
            f"  Top vulnerability: {top_vuln}"
        )

    project_ctx = f"for '{your_project}'" if your_project else "for the user's project"

    prompt = f"""You are a senior Web3 strategist synthesising competitive intelligence across {len(names)} competitors.

YOUR PROJECT: {your_project or "(not specified)"}
COMPETITORS: {", ".join(names)}

INDIVIDUAL ANALYSES:
{chr(10).join(summaries)}

Return ONLY this JSON:
{{
  "threat_ranking": [
    {{"name": "competitor name", "threat_level": "HIGH | MEDIUM | LOW", "one_line": "why this threat level"}}
  ],
  "landscape_summary": "3 sentences: overall landscape, key patterns, biggest strategic challenge {project_ctx}",
  "common_vulnerabilities": [
    "pattern shared by multiple competitors with evidence",
    "another common weakness"
  ],
  "priority_moves": [
    "single most important thing {project_ctx} should do first — specific",
    "second priority move",
    "third move"
  ],
  "avoid": [
    "narrative territory already owned by 2+ competitors",
    "another crowded / risky space"
  ]
}}

Reference competitor names. Be specific and opinionated. Return ONLY the JSON."""

    try:
        return _parse_json(_llm(prompt, temperature=0.3, max_tokens=1500))
    except Exception as ex:
        return {
            "threat_ranking": [{"name": n, "threat_level": "MEDIUM", "one_line": ""} for n in names],
            "landscape_summary": f"Synthesis failed: {ex}",
            "common_vulnerabilities": [],
            "priority_moves": [],
            "avoid": [],
        }


# ── Main per-competitor analysis ──────────────────────────────────────────────

def analyze(competitor: CompetitorResearch, your_project: str = "") -> dict:
    research_text = _format_research(competitor)

    print("    Step 1/6 — Narrative & messaging...", end="       ", flush=True)
    call1 = _call1_narrative(research_text)
    print("✓")

    print("    Step 2/6 — Growth story & history...", end="       ", flush=True)
    try:
        call_growth = _call_growth_story(research_text)
    except Exception as ex:
        call_growth = {
            "founded_approx": "unknown",
            "current_scale_summary": f"Growth story unavailable: {ex}",
            "growth_story": [],
            "key_growth_drivers": [],
            "inflection_points": [],
            "what_worked": [],
            "what_failed_or_pivoted": [],
            "replicable_moves": [],
        }
    print("✓")

    print("    Step 3/6 — Financial & protocol health...", end="  ", flush=True)
    call2 = _call2_financial(research_text)
    print("✓")

    print("    Step 4/6 — Community & social...", end="          ", flush=True)
    call3 = _call3_community(research_text)
    print("✓")

    print("    Step 5/6 — Vulnerabilities & angles...", end="     ", flush=True)
    call4 = _call4_vulnerabilities(research_text, call1, call2, call3, your_project)
    print("✓")

    print("    Step 6/6 — Executive brief & verify...", end="     ", flush=True)
    try:
        call5 = _call5_executive(research_text, call1, call2, call3, call4)
    except Exception as ex:
        call5 = {
            "executive_brief": [f"Analysis incomplete: {ex}"],
            "threat_level": "medium",
            "threat_rationale": "Could not complete executive summary.",
            "overall_confidence": "low",
            "confidence_rationale": f"Call 6 failed: {ex}",
            "uncertain_claims": [],
            "data_gaps": [],
            "priority_checks": [],
        }
    print("✓")

    return {
        "narrative": call1,
        "growth_story": call_growth,
        "financial": call2,
        "community": call3,
        "vulnerabilities": call4,
        "executive": call5,
    }
