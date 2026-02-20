#!/usr/bin/env python3.12
"""Competitive Deep-Dive Tool — CLI entry point"""

import sys

from analyzer import analyze, discover_competitors, compare_competitors
from reporter import save_report, save_landscape_report, _slug
from researcher import research_competitor, quick_research

BANNER = """
╔═══════════════════════════════════╗
║   Competitive Deep-Dive Tool      ║
╚═══════════════════════════════════╝"""

THREAT_EMOJI = {"HIGH": "🔴", "MEDIUM": "🟠", "LOW": "🟢"}


# ── Input helpers ─────────────────────────────────────────────────────────────

def prompt(label: str, required: bool = False) -> str:
    while True:
        value = input(label).strip()
        if value or not required:
            return value
        print("  (required — please enter a value)")


def _parse_selection(raw: str, discovered: list[dict]) -> list[dict]:
    """Parse '1,3', '1-3', or 'all' into a list of discovered entries."""
    raw = raw.lower().strip()
    if not raw or raw == "all":
        return discovered[:4]
    if "-" in raw:
        try:
            parts = raw.split("-")
            lo, hi = int(parts[0].strip()), int(parts[1].strip())
            return discovered[lo - 1: hi][:4]
        except Exception:
            return discovered[:4]
    try:
        indices = [int(x.strip()) - 1 for x in raw.split(",") if x.strip().isdigit()]
        return [discovered[i] for i in indices if 0 <= i < len(discovered)][:4]
    except Exception:
        return discovered[:4]


# ── Mode 1: direct competitor input ──────────────────────────────────────────

def _mode_direct() -> tuple[list[tuple[str, str, str]], str]:
    your_project = prompt(
        "\nYour project / context name (optional — personalises the positioning angles): "
    )
    print("\nEnter up to 4 competitors. Press Enter with a blank name when done.")
    competitors = []
    for i in range(1, 5):
        name = prompt(f"  Competitor {i}: ")
        if not name:
            break
        website = prompt(f"    Website (optional): ")
        context = prompt(f"    Context hint (optional): ")
        competitors.append((name, website, context))
    return competitors, your_project


# ── Mode 2: auto-discovery ────────────────────────────────────────────────────

def _mode_discover() -> tuple[list[tuple[str, str, str]], str]:
    your_project = prompt("\nYour project name: ", required=True)
    your_website = prompt("Your website (optional): ")
    space_hint   = prompt(
        "What space are you in? (e.g. 'perp DEX', 'lending', 'L2' — optional): "
    )

    print(f"\nResearching {your_project}'s competitive space...")
    basic = quick_research(your_project, your_website, space_hint)

    print("  Identifying competitors...", end=" ", flush=True)
    discovered, space = discover_competitors(your_project, basic, space_hint)

    if not discovered:
        print("⚠  Auto-discovery failed — switching to manual input.")
        print()
        return _mode_direct()

    print("✓")
    space_label = f"  Space: {space}" if space else ""
    if space_label:
        print(space_label)
    print(f"\n  Found {len(discovered)} potential competitor{'s' if len(discovered) != 1 else ''}:\n")

    for i, comp in enumerate(discovered, 1):
        print(f"    [{i}]  {comp['name']:<24}  {comp['description']}")

    print()
    print("  Select up to 4 to analyse.")
    print("  Examples:  all  |  1  |  2,4  |  1-3")
    raw = prompt("  Your selection: ")

    selected = _parse_selection(raw, discovered)

    if not selected:
        print("  No valid selection — using the top 3.")
        selected = discovered[:3]

    print(f"\n  Selected: {', '.join(c['name'] for c in selected)}")
    competitors = [(c["name"], "", "") for c in selected]
    return competitors, your_project


# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    print(BANNER)
    print()
    print("  How do you want to start?")
    print()
    print("  [1]  Direct  — I'll name the competitors myself  (up to 4)")
    print("  [2]  Discover — Enter your project → I'll find competitors automatically")
    print()
    mode = prompt("Choice (1 or 2): ").strip()

    if mode == "2":
        competitors, your_project = _mode_discover()
    else:
        competitors, your_project = _mode_direct()

    if not competitors:
        print("\nNo competitors to analyse. Exiting.")
        sys.exit(0)

    names = [c[0] for c in competitors]

    # ── Research ──────────────────────────────────────────────────────────────
    research_list = []
    for name, website, context in competitors:
        research = research_competitor(name, website, context)
        research_list.append(research)

    # ── Analyse ───────────────────────────────────────────────────────────────
    print("\nRunning analysis...")
    analyses = []

    for i, (research, (name, _, _)) in enumerate(zip(research_list, competitors), 1):
        print(f"\n  [{i}/{len(names)}] {name}")
        try:
            analysis = analyze(research, your_project=your_project)
            analyses.append(analysis)
        except Exception as ex:
            print(f"    ✗ Analysis failed: {ex}", file=sys.stderr)
            analyses.append({})  # placeholder so indices stay aligned

    # ── Landscape synthesis (multi-competitor only) ───────────────────────────
    landscape = None
    if len(analyses) > 1:
        print("\n  Synthesising competitive landscape...", end=" ", flush=True)
        try:
            landscape = compare_competitors(your_project, names, analyses)
            print("✓")
        except Exception as ex:
            print(f"⚠  ({ex})")

    # ── Save ──────────────────────────────────────────────────────────────────
    try:
        if len(competitors) == 1:
            md_path, docx_path = save_report(names[0], analyses[0], research_list[0])
        else:
            md_path, docx_path = save_landscape_report(
                your_project, names, analyses, research_list, landscape
            )

        print(f"\n✓ Markdown : {md_path}")
        print(f"✓ Word doc : {docx_path}")

        # ── Summary print ─────────────────────────────────────────────────────
        print()
        if landscape:
            print("⚡ Threat Ranking:")
            for item in landscape.get("threat_ranking", []):
                lvl   = (item.get("threat_level") or "MEDIUM").upper()
                emoji = THREAT_EMOJI.get(lvl, "⚪")
                print(f"   {emoji}  {item.get('name', ''):<22}  {lvl}")
            moves = landscape.get("priority_moves", [])
            if moves:
                print(f"\n   Top move: {moves[0]}")
                for move in moves[1:]:
                    print(f"             {move}")
        else:
            e = analyses[0].get("executive", {}) if analyses else {}
            threat = (e.get("threat_level") or "").upper()
            checks = e.get("priority_checks", [])
            if threat:
                emoji = THREAT_EMOJI.get(threat, "⚪")
                print(f"⚡ Threat Level: {emoji} {threat}")
            for i, chk in enumerate(checks, 1):
                print(f"   {i}. {chk}")

    except Exception as ex:
        print(f"\n✗ Failed to save report: {ex}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()
