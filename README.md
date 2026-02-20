# Competitive Deep-Dive Tool

CLI tool for Web3 marketers. Input one or more competitors → pulls every available data source → 5-call Claude Haiku analysis chain → full intelligence report as Markdown + Word doc.

## What it does

**Single competitor mode:** 12-section deep-dive report covering narrative positioning, financial health, community/social data, GitHub activity, competitive vulnerabilities, and how to position against them.

**Multi-competitor mode (discover):** Enter your own project name → tool auto-discovers up to 6 competitors using Claude → you select up to 4 → generates a landscape comparison report + individual profiles.

## Data sources

| Source | Data |
|---|---|
| Homepage + 7 sub-pages | Narrative, positioning language |
| Google News RSS (4 query variants) | General news, funding, hiring, KOL mentions |
| DeFiLlama | TVL, 30d trend, daily fees, revenue |
| CoinGecko | Market cap, volume, price change, Twitter/Telegram/Reddit counts, token launch date, categories |
| GitHub API | Stars, forks, open issues, last commit, contributor count |
| LunarCrush | Social volume, sentiment, galaxy score |

All sources fail silently — missing data shows as N/A, never crashes the run.

## Output

**Single competitor:** `reports/deepdive_{name}_{date}.md` + `.docx`
**Multi-competitor:** `reports/landscape_{project}_{date}.md` + `.docx`

The Word doc includes color-coded threat badges (HIGH/MEDIUM/LOW), formatted tables, and competitive positioning angles.

## Setup

```bash
git clone https://github.com/Charubak/competitive-deep-dive
cd competitive-deep-dive
pip install -r requirements.txt
cp .env.example .env
# Add your Anthropic API key to .env
python3.12 main.py
```

## Usage

```
╔════════════════════════════════════╗
║   Competitive Deep-Dive Tool       ║
╚════════════════════════════════════╝

[1] I know my competitors (enter names directly)
[2] Find competitors for my project (auto-discover)

Choose mode [1/2]:
```

**Mode 1 — Direct:** Enter up to 4 competitor names + optional websites.
**Mode 2 — Discover:** Enter your project name → Claude identifies competitors → you select which to analyze.

## Stack

- Python 3.12
- `anthropic` — Claude Haiku (`claude-haiku-4-5-20251001`) for 5-call analysis chain
- `httpx` + `feedparser` — data collection
- `python-docx` + lxml — Word doc generation
- All external APIs are free / no key required except Anthropic
