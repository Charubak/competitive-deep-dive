import re
import urllib.parse
from dataclasses import dataclass, field
from datetime import date, datetime, timezone

import feedparser
import httpx
from bs4 import BeautifulSoup

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    )
}
TIMEOUT = 12
SHORT_TIMEOUT = 6

EXTRA_PATHS = ["/about", "/about-us", "/mission", "/company", "/protocol", "/faq", "/blog", "/docs"]


@dataclass
class CompetitorResearch:
    name: str
    user_context: str = ""
    website_text: str = ""
    extra_pages: str = ""
    news_general: list[str] = field(default_factory=list)
    news_funding: list[str] = field(default_factory=list)
    news_hiring: list[str] = field(default_factory=list)
    news_kol: list[str] = field(default_factory=list)
    news_milestones: list[str] = field(default_factory=list)
    tvl: str = "N/A"
    tvl_trend: str = ""
    daily_fees: str = "N/A"
    daily_revenue: str = "N/A"
    market_cap: str = "N/A"
    volume_24h: str = "N/A"
    price_change_30d: str = "N/A"
    coingecko_desc: str = ""
    coingecko_categories: list[str] = field(default_factory=list)
    token_launch_date: str = ""
    twitter_followers: str = "N/A"
    telegram_members: str = "N/A"
    reddit_subscribers: str = "N/A"
    github_stars: str = "N/A"
    github_forks: str = "N/A"
    github_open_issues: str = "N/A"
    github_last_commit: str = "N/A"
    github_contributors: str = "N/A"
    social_volume: str = "N/A"
    social_sentiment: str = "N/A"
    galaxy_score: str = "N/A"
    twitter_context: str = ""


# ── Formatters ───────────────────────────────────────────────────────────────

def _fmt_usd(n) -> str:
    """Format a USD value with B/M suffix."""
    if n is None:
        return "N/A"
    try:
        n = float(n)
    except (TypeError, ValueError):
        return "N/A"
    if n >= 1_000_000_000:
        return f"${n / 1_000_000_000:.1f}B"
    elif n >= 1_000_000:
        return f"${n / 1_000_000:.1f}M"
    elif n >= 1_000:
        return f"${n / 1_000:.1f}K"
    else:
        return f"${n:.0f}"


def _fmt_count(n) -> str:
    """Format a social follower count (no dollar sign)."""
    if n is None:
        return "N/A"
    try:
        n = int(n)
    except (TypeError, ValueError):
        return "N/A"
    if n >= 1_000_000:
        return f"{n / 1_000_000:.1f}M"
    elif n >= 1_000:
        return f"{n / 1_000:.0f}k"
    else:
        return str(n)


def _days_ago(date_str: str) -> str:
    if not date_str or date_str == "N/A":
        return "N/A"
    try:
        if "T" in date_str:
            dt = datetime.fromisoformat(date_str.replace("Z", "+00:00"))
            today = datetime.now(timezone.utc)
            days = (today - dt).days
        else:
            dt_date = date.fromisoformat(date_str[:10])
            days = (date.today() - dt_date).days
        if days == 0:
            return "today"
        elif days == 1:
            return "1d ago"
        else:
            return f"{days}d ago"
    except Exception:
        return date_str[:10] if len(date_str) >= 10 else date_str


# ── Web scrapers ─────────────────────────────────────────────────────────────

def fetch_website(url: str) -> str:
    if not url:
        return ""
    try:
        resp = httpx.get(url, headers=HEADERS, timeout=TIMEOUT, follow_redirects=True)
        soup = BeautifulSoup(resp.text, "html.parser")
        parts = []
        title = soup.find("title")
        if title:
            parts.append(f"Title: {title.get_text(strip=True)}")
        meta_desc = soup.find("meta", attrs={"name": "description"})
        if meta_desc and meta_desc.get("content"):
            parts.append(f"Description: {meta_desc['content']}")
        for tag in soup.find_all(["h1", "h2"]):
            text = tag.get_text(strip=True)
            if text:
                parts.append(f"Heading: {text}")
        body_text = ""
        for p in soup.find_all("p"):
            text = p.get_text(strip=True)
            if text:
                body_text += text + " "
            if len(body_text) >= 800:
                break
        if body_text:
            parts.append(f"Body: {body_text[:800]}")
        return "\n".join(parts)
    except Exception:
        return ""


def fetch_extra_pages(base_url: str) -> str:
    if not base_url:
        return ""
    base = base_url.rstrip("/")
    results = []
    for path in EXTRA_PATHS:
        try:
            resp = httpx.get(
                base + path, headers=HEADERS,
                timeout=SHORT_TIMEOUT, follow_redirects=True
            )
            if resp.status_code != 200:
                continue
            ct = resp.headers.get("content-type", "")
            if "text/html" not in ct:
                continue
            soup = BeautifulSoup(resp.text, "html.parser")
            parts = []
            for tag in soup.find_all(["h1", "h2", "h3"]):
                text = tag.get_text(strip=True)
                if text and len(text) > 3:
                    parts.append(text)
            char_count = 0
            for p in soup.find_all("p"):
                text = p.get_text(strip=True)
                if text and len(text) > 20:
                    parts.append(text)
                    char_count += len(text)
                    if char_count >= 600:
                        break
            if parts:
                results.append(f"[{path}]\n" + "\n".join(parts[:15]))
        except Exception:
            continue
    return "\n\n".join(results)


def fetch_news(name: str, max_items: int = 20) -> list[str]:
    try:
        query = urllib.parse.quote(f"{name} crypto")
        url = f"https://news.google.com/rss/search?q={query}&hl=en-US&gl=US&ceid=US:en"
        feed = feedparser.parse(url)
        results = []
        for entry in feed.entries[:max_items]:
            title = getattr(entry, "title", "")
            summary = getattr(entry, "summary", "")
            summary = BeautifulSoup(summary, "html.parser").get_text(strip=True)
            summary = summary[:200] if summary else ""
            results.append(f"{title} — {summary}" if summary else title)
        return results
    except Exception:
        return []


def fetch_news_targeted(name: str, query_suffix: str, max_items: int = 5) -> list[str]:
    try:
        query = urllib.parse.quote(f'"{name}" {query_suffix}')
        url = f"https://news.google.com/rss/search?q={query}&hl=en-US&gl=US&ceid=US:en"
        feed = feedparser.parse(url)
        results = []
        for entry in feed.entries[:max_items]:
            title = getattr(entry, "title", "")
            summary = getattr(entry, "summary", "")
            summary = BeautifulSoup(summary, "html.parser").get_text(strip=True)
            summary = summary[:200] if summary else ""
            results.append(f"{title} — {summary}" if summary else title)
        return results
    except Exception:
        return []


# ── API fetchers ─────────────────────────────────────────────────────────────

def fetch_all_metrics(name: str) -> dict:
    """Fetch TVL, fees, CoinGecko market/social data. Returns a dict of all metrics."""
    result = {
        "tvl": "N/A", "tvl_trend": "",
        "daily_fees": "N/A", "daily_revenue": "N/A",
        "market_cap": "N/A", "volume_24h": "N/A", "price_change_30d": "N/A",
        "coingecko_desc": "", "coingecko_categories": [], "token_launch_date": "",
        "twitter_followers": "N/A", "telegram_members": "N/A", "reddit_subscribers": "N/A",
        "coin_symbol": "",
    }
    name_lower = name.lower()

    # ── DeFiLlama TVL ─────────────────────────────────────────────────────────
    try:
        resp = httpx.get("https://api.llama.fi/protocols", timeout=TIMEOUT)
        protocols = resp.json()
        best = None
        for p in protocols:
            pname = p.get("name", "").lower()
            slug = p.get("slug", "").lower()
            if pname == name_lower or slug == name_lower:
                best = p
                break
            if name_lower in pname or name_lower in slug:
                if best is None:
                    best = p
        if best:
            raw_tvl = best.get("tvl", 0) or 0
            if raw_tvl > 0:
                result["tvl"] = _fmt_usd(raw_tvl)

            slug = best.get("slug", "")
            if slug:
                try:
                    hist = httpx.get(
                        f"https://api.llama.fi/protocol/{slug}", timeout=TIMEOUT
                    )
                    hist_data = hist.json()
                    tvl_series = hist_data.get("tvl", [])
                    if len(tvl_series) >= 30:
                        cur = tvl_series[-1].get("totalLiquidityUSD", 0) or 0
                        past = tvl_series[-30].get("totalLiquidityUSD", 0) or 0
                        if past > 0 and cur > 0:
                            pct = ((cur - past) / past) * 100
                            sign = "+" if pct >= 0 else ""
                            result["tvl_trend"] = f"{sign}{pct:.1f}% (30d)"
                except Exception:
                    pass
    except Exception:
        pass

    # ── DeFiLlama Fees ────────────────────────────────────────────────────────
    try:
        fees_resp = httpx.get("https://api.llama.fi/overview/fees", timeout=15)
        fees_data = fees_resp.json()
        protocols_list = fees_data.get("protocols", fees_data) if isinstance(fees_data, dict) else fees_data
        if isinstance(protocols_list, list):
            best_fees = None
            for p in protocols_list:
                pname = p.get("name", "").lower()
                slug = p.get("slug", "").lower()
                if pname == name_lower or slug == name_lower:
                    best_fees = p
                    break
                if name_lower in pname or name_lower in slug:
                    if best_fees is None:
                        best_fees = p
            if best_fees:
                # Try various field names DeFiLlama uses
                for fees_key in ["dailyFees", "total24h", "daily_fees"]:
                    v = best_fees.get(fees_key)
                    if v is not None:
                        result["daily_fees"] = _fmt_usd(v)
                        break
                for rev_key in ["dailyRevenue", "revenue24h", "daily_revenue"]:
                    v = best_fees.get(rev_key)
                    if v is not None:
                        result["daily_revenue"] = _fmt_usd(v)
                        break
    except Exception:
        pass

    # ── CoinGecko ─────────────────────────────────────────────────────────────
    try:
        query = urllib.parse.quote(name)
        search_resp = httpx.get(
            f"https://api.coingecko.com/api/v3/search?query={query}",
            timeout=TIMEOUT,
        )
        coins = search_resp.json().get("coins", [])
        if coins:
            coin_id = coins[0].get("id", "")
            symbol = coins[0].get("symbol", "")
            result["coin_symbol"] = symbol.upper()
            if coin_id:
                detail_resp = httpx.get(
                    f"https://api.coingecko.com/api/v3/coins/{coin_id}",
                    params={
                        "localization": "false",
                        "tickers": "false",
                        "market_data": "true",
                        "community_data": "true",
                        "developer_data": "false",
                    },
                    timeout=TIMEOUT,
                )
                coin = detail_resp.json()

                # Description
                desc = coin.get("description", {}).get("en", "") or ""
                desc = BeautifulSoup(desc, "html.parser").get_text(strip=True)
                result["coingecko_desc"] = desc[:400]

                # Categories
                result["coingecko_categories"] = coin.get("categories", [])[:6]

                # Token launch date
                result["token_launch_date"] = coin.get("genesis_date", "") or ""

                # Market data
                md = coin.get("market_data", {})
                result["market_cap"] = _fmt_usd(md.get("market_cap", {}).get("usd"))
                result["volume_24h"] = _fmt_usd(md.get("total_volume", {}).get("usd"))
                pct30 = md.get("price_change_percentage_30d")
                if pct30 is not None:
                    sign = "+" if pct30 >= 0 else ""
                    result["price_change_30d"] = f"{sign}{pct30:.1f}%"

                # Community data
                cd = coin.get("community_data", {})
                tw = cd.get("twitter_followers")
                tg = cd.get("telegram_channel_user_count")
                rd = cd.get("reddit_subscribers")
                if tw is not None:
                    result["twitter_followers"] = _fmt_count(tw)
                if tg is not None:
                    result["telegram_members"] = _fmt_count(tg)
                if rd is not None:
                    result["reddit_subscribers"] = _fmt_count(rd)
    except Exception:
        pass

    return result


def fetch_github(name: str) -> tuple[str, str, str, str, str]:
    """Returns (stars, forks, open_issues, last_commit_days_ago, contributors)."""
    try:
        resp = httpx.get(
            "https://api.github.com/search/repositories",
            params={"q": f"{name} in:name", "sort": "stars", "per_page": 5},
            headers={"Accept": "application/vnd.github+json"},
            timeout=TIMEOUT,
        )
        if resp.status_code != 200:
            return "N/A", "N/A", "N/A", "N/A", "N/A"
        items = resp.json().get("items", [])
        if not items:
            return "N/A", "N/A", "N/A", "N/A", "N/A"

        name_lower = name.lower()
        best = None
        for item in items:
            iname = item.get("name", "").lower()
            full = item.get("full_name", "").lower()
            if name_lower == iname or name_lower in iname:
                best = item
                break
        if not best:
            best = items[0]

        stars = str(best.get("stargazers_count", "N/A"))
        forks = str(best.get("forks_count", "N/A"))
        issues = str(best.get("open_issues_count", "N/A"))
        pushed = _days_ago(best.get("pushed_at", ""))

        # Contributors — try to get count from Link header
        contributors = "N/A"
        try:
            contrib_url = best.get("contributors_url", "")
            if contrib_url:
                cr = httpx.get(
                    contrib_url,
                    params={"per_page": 1, "anon": "false"},
                    headers={"Accept": "application/vnd.github+json"},
                    timeout=SHORT_TIMEOUT,
                )
                link_header = cr.headers.get("link", "")
                if 'rel="last"' in link_header:
                    m = re.search(r'page=(\d+)>; rel="last"', link_header)
                    if m:
                        contributors = m.group(1)
                elif cr.status_code == 200:
                    body = cr.json()
                    if isinstance(body, list) and body:
                        contributors = "1"
        except Exception:
            pass

        return stars, forks, issues, pushed, contributors
    except Exception:
        return "N/A", "N/A", "N/A", "N/A", "N/A"


def fetch_lunarcrush(symbol: str) -> tuple[str, str, str]:
    """Returns (social_volume, social_sentiment, galaxy_score). Silent-fail."""
    if not symbol:
        return "N/A", "N/A", "N/A"
    try:
        resp = httpx.get(
            f"https://lunarcrush.com/api4/public/coins/{symbol}/v1",
            headers=HEADERS,
            timeout=TIMEOUT,
        )
        if resp.status_code != 200:
            return "N/A", "N/A", "N/A"
        data = resp.json().get("data", {})
        social_volume = data.get("social_volume_24h", "N/A")
        sentiment = data.get("sentiment", "N/A")
        galaxy = data.get("galaxy_score", "N/A")
        if social_volume != "N/A":
            social_volume = _fmt_count(int(social_volume)) if str(social_volume).isdigit() else str(social_volume)
        if sentiment != "N/A":
            sentiment = f"{float(sentiment):.1f}" if isinstance(sentiment, (int, float)) else str(sentiment)
        if galaxy != "N/A":
            galaxy = str(int(galaxy)) if isinstance(galaxy, (int, float)) else str(galaxy)
        return str(social_volume), str(sentiment), str(galaxy)
    except Exception:
        return "N/A", "N/A", "N/A"


# ── Main research function ────────────────────────────────────────────────────

def quick_research(name: str, website: str = "", space_hint: str = "") -> dict:
    """Light research pass for auto-discovery (no LLM). Returns basic info dict."""
    website_text = fetch_website(website) if website else ""
    news = fetch_news(name, max_items=10)
    return {
        "name": name,
        "website_text": website_text,
        "news": news,
        "space_hint": space_hint,
    }


def research_competitor(name: str, website_url: str = "", user_context: str = "") -> CompetitorResearch:
    result = CompetitorResearch(name=name, user_context=user_context)

    print(f"\nResearching {name}...")

    # Homepage
    result.website_text = fetch_website(website_url)
    homepage_status = "✓" if result.website_text else ("⚠ (skipped)" if not website_url else "⚠")
    print(f"  homepage {homepage_status}", end="  ", flush=True)

    # Extra pages
    result.extra_pages = fetch_extra_pages(website_url)
    extra_count = result.extra_pages.count("[/")
    print(f"extra pages ({extra_count}) {'✓' if extra_count else '⚠'}", end="  ", flush=True)

    # General news
    result.news_general = fetch_news(name, max_items=20)
    print(f"news ({len(result.news_general)}) {'✓' if result.news_general else '⚠'}")

    # DeFiLlama + CoinGecko (all metrics)
    metrics = fetch_all_metrics(name)
    result.tvl = metrics["tvl"]
    result.tvl_trend = metrics["tvl_trend"]
    result.daily_fees = metrics["daily_fees"]
    result.daily_revenue = metrics["daily_revenue"]
    result.market_cap = metrics["market_cap"]
    result.volume_24h = metrics["volume_24h"]
    result.price_change_30d = metrics["price_change_30d"]
    result.coingecko_desc = metrics["coingecko_desc"]
    result.coingecko_categories = metrics["coingecko_categories"]
    result.token_launch_date = metrics["token_launch_date"]
    result.twitter_followers = metrics["twitter_followers"]
    result.telegram_members = metrics["telegram_members"]
    result.reddit_subscribers = metrics["reddit_subscribers"]
    coin_symbol = metrics["coin_symbol"]

    tvl_str = result.tvl
    if result.tvl_trend:
        tvl_str += f" {result.tvl_trend}"
    print(f"  TVL: {tvl_str} {'✓' if result.tvl != 'N/A' else '⚠'}", end="  ", flush=True)
    print(f"fees: {result.daily_fees}/day {'✓' if result.daily_fees != 'N/A' else '⚠'}")

    print(
        f"  CoinGecko: market cap {result.market_cap} {'✓' if result.market_cap != 'N/A' else '⚠'}",
        end="  ", flush=True
    )
    print(
        f"twitter {result.twitter_followers} {'✓' if result.twitter_followers != 'N/A' else '⚠'}",
        end="  ", flush=True
    )
    print(f"telegram {result.telegram_members} {'✓' if result.telegram_members != 'N/A' else '⚠'}")

    # GitHub
    (result.github_stars, result.github_forks,
     result.github_open_issues, result.github_last_commit,
     result.github_contributors) = fetch_github(name)
    print(
        f"  GitHub: {result.github_stars} stars  last commit {result.github_last_commit} "
        f"{'✓' if result.github_stars != 'N/A' else '⚠'}",
        end="  ", flush=True
    )

    # LunarCrush
    result.social_volume, result.social_sentiment, result.galaxy_score = fetch_lunarcrush(coin_symbol)
    print(f"LunarCrush: galaxy score {result.galaxy_score} {'✓' if result.galaxy_score != 'N/A' else '⚠'}")

    # Targeted news (funding, hiring, KOL, milestones/history)
    result.news_funding = fetch_news_targeted(name, "crypto raised funding investors")
    result.news_hiring = fetch_news_targeted(name, "crypto hiring jobs")
    result.news_kol = fetch_news_targeted(name, "crypto influencer partnership")
    result.news_milestones = fetch_news_targeted(name, "crypto launch history milestone growth", max_items=12)
    print(f"  history news ({len(result.news_milestones)}) {'✓' if result.news_milestones else '⚠'}")

    return result
