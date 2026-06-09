"""
Discovers new outreach targets beyond the Excel list.
Uses DuckDuckGo search to find newsletters, blogs, YouTube channels,
and podcasts with US-focused tech/engineering audiences.
"""

import re
import time
import logging
import csv
from pathlib import Path
from urllib.parse import urlparse

import requests
from bs4 import BeautifulSoup
from ddgs import DDGS

log = logging.getLogger(__name__)

# ── SEARCH QUERIES ────────────────────────────────────────────────────────────
# All targeting US-focused practitioners: SWEs, data scientists, ML/AI engineers, PMs

DISCOVERY_QUERIES = [
    # Newsletter discovery
    "software engineer newsletter weekly subscribe US",
    "machine learning newsletter engineers subscribe 2024",
    "AI engineering newsletter practitioners weekly",
    "data science newsletter professionals subscribe",
    "FAANG interview prep newsletter software engineers",
    "tech career growth newsletter developers US",
    "system design newsletter software engineers",
    "python data science newsletter weekly digest",
    "MLOps AI engineer newsletter subscribe",
    "product manager tech newsletter weekly US",
    "coding interview newsletter engineers subscribe",
    "developer productivity newsletter engineers 2024",
    "deep learning AI research newsletter engineers",
    "backend engineering newsletter weekly subscribe",
    "staff engineer principal engineer newsletter",

    # Blog / site discovery
    "software engineering career blog FAANG advice",
    "machine learning blog tutorials engineers 2024",
    "data science blog professionals tutorials US",
    "AI engineering blog LLM practitioners",
    "tech interview preparation blog engineers",
    "python machine learning blog weekly",
    "MLOps platform engineering blog",
    "data engineer blog tutorials professionals",

    # YouTube channel discovery
    "youtube channel software engineer career FAANG advice",
    "youtube channel machine learning tutorial engineers",
    "youtube channel data science career advice US",
    "youtube channel AI engineering LLM tutorial",
    "youtube channel coding interview preparation FAANG",
    "youtube channel python data science beginners",
    "youtube channel tech career growth engineers",

    # Podcast discovery
    "podcast software engineers career FAANG US",
    "podcast machine learning AI practitioners",
    "podcast data science professionals US episodes",
    "podcast tech career growth engineers interviews",
]

# ── HELPERS ───────────────────────────────────────────────────────────────────

_EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}")
_SKIP_EMAIL_PREFIXES = ["noreply", "no-reply", "support@", "admin@", "info@",
                        "privacy@", "legal@", "press@", "news@", "jobs@", "careers@"]


def _clean_domain(url: str) -> str | None:
    try:
        parsed = urlparse(url if url.startswith("http") else "https://" + url)
        host = parsed.netloc or parsed.path.split("/")[0]
        host = re.sub(r"^www\.", "", host).lower().strip()
        return host if "." in host else None
    except Exception:
        return None


def _is_youtube(url: str) -> bool:
    return "youtube.com" in url or "youtu.be" in url


def _classify_type(url: str, title: str, snippet: str) -> str:
    combined = (url + title + snippet).lower()
    if "youtube.com" in url or "youtu.be" in url:
        return "YouTube"
    if any(w in combined for w in ["podcast", "episode", "listen", "spotify", "apple podcast"]):
        return "Podcast"
    if any(w in combined for w in ["newsletter", "subscribe", "weekly digest", "substack", "beehiiv"]):
        return "Newsletter"
    return "Blog"


def _extract_name(url: str, title: str) -> str:
    """Best-effort name from title or domain."""
    # Strip common suffixes from title
    name = re.sub(r"\s*[|\-–—]\s*.+$", "", title).strip()
    if len(name) > 5:
        return name
    domain = _clean_domain(url) or ""
    return domain.split(".")[0].title()


def _load_contacted_domains(log_path: str) -> set[str]:
    """Return set of domains already in outreach log (sent or attempted)."""
    domains = set()
    if not Path(log_path).exists():
        return domains
    with open(log_path, newline="", encoding="utf-8", errors="ignore") as f:
        for row in csv.DictReader(f):
            email = row.get("email", "")
            if "@" in email:
                domain = email.split("@")[-1].lower()
                domains.add(domain)
    return domains


# ── EMAIL FINDING ─────────────────────────────────────────────────────────────

def _scrape_email_from_site(url: str) -> str | None:
    headers = {"User-Agent": "Mozilla/5.0 (compatible; outreach-bot/1.0)"}
    base = url.rstrip("/")
    candidates = [base, base + "/contact", base + "/about",
                  base + "/advertise", base + "/sponsor", base + "/work-with-us"]
    for candidate in candidates:
        try:
            resp = requests.get(candidate, headers=headers, timeout=8)
            if resp.status_code != 200:
                continue
            soup = BeautifulSoup(resp.text, "html.parser")
            # mailto links first
            for a in soup.find_all("a", href=True):
                href = a["href"]
                if href.startswith("mailto:"):
                    email = href.replace("mailto:", "").split("?")[0].strip()
                    if email and "@" in email and not any(s in email.lower() for s in _SKIP_EMAIL_PREFIXES):
                        return email
            # regex scan
            for m in _EMAIL_RE.findall(soup.get_text()):
                if not any(s in m.lower() for s in _SKIP_EMAIL_PREFIXES):
                    return m
        except Exception:
            pass
    return None


def _find_contact_via_search(name: str, url: str) -> str | None:
    """DuckDuckGo search to find contact/business email for a target."""
    queries = [
        f'"{name}" contact email',
        f'"{name}" business email partnership',
        f'{name} sponsorship contact',
    ]
    if _is_youtube(url):
        queries = [
            f'"{name}" youtube contact email',
            f'"{name}" youtube sponsorship email',
            f'{name} youtube channel business inquiries email',
        ]

    headers = {"User-Agent": "Mozilla/5.0 (compatible; outreach-bot/1.0)"}
    with DDGS() as ddgs:
        for query in queries:
            try:
                results = list(ddgs.text(query, max_results=5, region="us-en"))
                time.sleep(1)
                for r in results:
                    body = r.get("body", "") + r.get("title", "")
                    matches = _EMAIL_RE.findall(body)
                    for m in matches:
                        if not any(s in m.lower() for s in _SKIP_EMAIL_PREFIXES):
                            return m
                    # Also try scraping the result URL
                    link = r.get("href", "")
                    if link and not _is_youtube(link):
                        email = _scrape_email_from_site(link)
                        if email:
                            return email
            except Exception as e:
                log.debug(f"DDG search failed for '{query}': {e}")
    return None


def find_email_for_target(name: str, url: str) -> str | None:
    """Try site scraping first, then DuckDuckGo contact search."""
    if not _is_youtube(url):
        email = _scrape_email_from_site(url)
        if email:
            return email
    return _find_contact_via_search(name, url)


# ── DISCOVERY ─────────────────────────────────────────────────────────────────

def discover_targets(
    log_path: str = "outreach_log.csv",
    max_results_per_query: int = 8,
    target_count: int = 300,
) -> list[dict]:
    """
    Search DuckDuckGo for new targets not already in the outreach log.
    Returns list of dicts with keys: Name, Type, Website / Channel, Audience / Niche
    """
    contacted_domains = _load_contacted_domains(log_path)
    seen_domains: set[str] = set(contacted_domains)
    targets = []

    log.info(f"[discover] Already contacted {len(contacted_domains)} domains — will skip these")

    with DDGS() as ddgs:
        for query in DISCOVERY_QUERIES:
            if len(targets) >= target_count:
                break
            try:
                log.info(f"[discover] Searching: {query}")
                results = list(ddgs.text(query, max_results=max_results_per_query, region="us-en"))
                time.sleep(1.5)  # be polite to DDG

                for r in results:
                    url   = r.get("href", "")
                    title = r.get("title", "")
                    snip  = r.get("body", "")

                    if not url:
                        continue

                    domain = _clean_domain(url)
                    if not domain or domain in seen_domains:
                        continue

                    # Skip IK itself and major platforms we can't email
                    skip_domains = ["interviewkickstart.com", "google.com", "reddit.com",
                                    "linkedin.com", "twitter.com", "facebook.com",
                                    "medium.com", "github.com", "stackoverflow.com",
                                    "wikipedia.org", "quora.com", "amazon.com"]
                    if any(sd in domain for sd in skip_domains):
                        continue

                    t_type = _classify_type(url, title, snip)
                    name   = _extract_name(url, title)
                    niche  = _infer_niche(query)

                    seen_domains.add(domain)
                    targets.append({
                        "Name": name,
                        "Type": t_type,
                        "Website / Channel": url,
                        "Audience / Niche": niche,
                        "Primary Category": "Technology",
                        "IK Fit": "High",
                        "Priority Tier": "B",
                    })
                    log.info(f"[discover] Found: {name} ({t_type}) — {url}")

            except Exception as e:
                log.warning(f"[discover] Query failed '{query}': {e}")
                time.sleep(3)

    log.info(f"[discover] Total new targets found: {len(targets)}")
    return targets


def _infer_niche(query: str) -> str:
    """Derive a niche label from the search query used to find this target."""
    q = query.lower()
    if "machine learning" in q or "ml" in q:
        return "machine learning, AI"
    if "data science" in q or "data engineer" in q:
        return "data science, analytics"
    if "faang" in q or "interview" in q or "coding" in q:
        return "tech interviews, career growth"
    if "python" in q:
        return "Python, data science"
    if "product manager" in q or "pm" in q:
        return "product management, tech"
    if "system design" in q:
        return "system design, software engineering"
    if "mlops" in q or "platform" in q:
        return "MLOps, platform engineering"
    if "backend" in q or "staff" in q or "principal" in q:
        return "backend engineering, senior engineers"
    if "ai engineering" in q or "llm" in q:
        return "AI engineering, LLMs"
    return "software engineering, tech careers"
