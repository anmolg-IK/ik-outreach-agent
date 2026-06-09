"""
IK Affiliate Outreach Agent
============================
Pipeline: Target list → Find email → Generate message → Send via Gmail

Setup (one time):
  pip install pandas openpyxl anthropic requests beautifulsoup4

API keys needed:
  1. ANTHROPIC_API_KEY  — https://console.anthropic.com
  2. HUNTER_API_KEY     — https://hunter.io (free: 25/mo, paid: 500+/mo)
  3. Gmail App Password — https://myaccount.google.com/apppasswords
                          (Enable 2FA first, then generate App Password)

Usage:
  # Dry run — generate emails but don't send
  python ik_outreach_agent.py --dry-run

  # Live run — send emails (asks confirmation per batch)
  python ik_outreach_agent.py

  # Only Priority A, High fit targets
  python ik_outreach_agent.py --priority A --fit High

  # Limit to first 10 targets for testing
  python ik_outreach_agent.py --limit 10 --dry-run

  # Resume from where you left off (skips already-sent)
  python ik_outreach_agent.py --resume
"""

import os
import re
import csv
import time
import smtplib
import logging
import argparse
import textwrap
from datetime import datetime
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from pathlib import Path

import pandas as pd
import requests
from bs4 import BeautifulSoup
import anthropic
from discoverer import discover_targets, find_email_for_target

# ── CONFIG ────────────────────────────────────────────────────────────────────

ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY", "")
HUNTER_API_KEY    = os.environ.get("HUNTER_API_KEY",    "")

GMAIL_SENDER      = os.environ.get("GMAIL_SENDER",   "anmol.gulwani@interviewkickstart.com")
GMAIL_APP_PASS    = os.environ.get("GMAIL_APP_PASS",  "")
SENDER_NAME       = "Anmol Gulwani"

EXCEL_PATH        = os.environ.get("EXCEL_PATH", "affiliate_targets.xlsx")
LOG_PATH          = "outreach_log.csv"
DELAY_BETWEEN     = 3   # seconds between sends (be a good citizen)

IK_ABOUT = """
Interview Kickstart (interviewkickstart.com):
- Founded 2014 — 10+ year track record
- 25,000+ alumni placed at FAANG, unicorns, and top US tech companies
- Featured in TIME Magazine, GSV, Forbes
- Courses for SWEs, AI engineers, PMs, data scientists, ML engineers
- Taught by active FAANG engineers and practitioners
- US-focused, working professional audience
- Affiliate program: 20% commission per enrollment, 30-day cookie,
  monthly payouts (bank transfer or PayPal), no cap, no minimum threshold.
  At IK's price range a single referral earns $100-$2,000+.
"""

# ── LOGGING ───────────────────────────────────────────────────────────────────

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)s  %(message)s",
    handlers=[
        logging.FileHandler("outreach_agent.log"),
        logging.StreamHandler(),
    ]
)
log = logging.getLogger(__name__)

# ── LOAD TARGETS ──────────────────────────────────────────────────────────────

def load_targets(path, priority_filter=None, fit_filter=None, limit=None):
    df = pd.read_excel(path, sheet_name="Master List")
    df = df.fillna("")

    if priority_filter:
        df = df[df["Priority Tier"] == priority_filter]
    if fit_filter:
        df = df[df["IK Fit"] == fit_filter]

    # Skip rows with no website/channel
    df = df[df["Website / Channel"].str.strip() != ""]

    if limit:
        df = df.head(limit)

    log.info(f"Loaded {len(df)} targets after filters")
    return df.to_dict("records")

# ── EMAIL FINDING ─────────────────────────────────────────────────────────────

def extract_domain(url):
    """Pull clean domain from any URL."""
    url = url.strip().lower()
    url = re.sub(r"^https?://", "", url)
    url = re.sub(r"^www\.", "", url)
    url = url.split("/")[0]
    # For YouTube channels, return empty (Hunter won't help)
    if "youtube.com" in url or "youtu.be" in url:
        return None
    return url


def find_email_hunter(domain):
    """Use Hunter.io domain search to find the most common email."""
    if not domain:
        return None
    try:
        resp = requests.get(
            "https://api.hunter.io/v2/domain-search",
            params={"domain": domain, "api_key": HUNTER_API_KEY},
            timeout=10
        )
        data = resp.json()
        emails = data.get("data", {}).get("emails", [])
        if emails:
            # Prefer editor@, contact@, partnerships@, hello@ over generic
            preferred = ["partner", "sponsor", "advertis", "editor", "hello", "contact"]
            for pref in preferred:
                for e in emails:
                    if pref in e.get("value", "").lower():
                        return e["value"]
            # Fallback to highest confidence
            emails.sort(key=lambda x: x.get("confidence", 0), reverse=True)
            return emails[0]["value"]
    except Exception as e:
        log.warning(f"Hunter lookup failed for {domain}: {e}")
    return None


def scrape_email_from_site(url):
    """Fallback: scrape the website for contact/advertise page emails."""
    if not url:
        return None
    headers = {"User-Agent": "Mozilla/5.0 (compatible; outreach-bot/1.0)"}
    candidates = [url, url.rstrip("/") + "/contact", url.rstrip("/") + "/advertise", url.rstrip("/") + "/about"]
    email_re = re.compile(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}")

    for candidate in candidates:
        try:
            resp = requests.get(candidate, headers=headers, timeout=8)
            if resp.status_code != 200:
                continue
            soup = BeautifulSoup(resp.text, "html.parser")
            # Check mailto links first
            for a in soup.find_all("a", href=True):
                href = a["href"]
                if href.startswith("mailto:"):
                    email = href.replace("mailto:", "").split("?")[0].strip()
                    if email and "@" in email:
                        return email
            # Then regex scan visible text
            text = soup.get_text()
            matches = email_re.findall(text)
            # Filter out noreply, support@ and common spam emails
            skip = ["noreply", "no-reply", "support@", "info@", "admin@"]
            for m in matches:
                if not any(s in m.lower() for s in skip):
                    return m
        except Exception as e:
            log.debug(f"Scrape failed for {candidate}: {e}")
    return None


def find_contact_email(row):
    """Master function — try Hunter first, fall back to scraping."""
    website = row.get("Website / Channel", "").strip()
    target_type = row.get("Type", "")

    # YouTube channels: can't email directly, return None
    if "youtube.com" in website.lower():
        log.info(f"  [{row['Name']}] YouTube channel — skipping email lookup")
        return None

    domain = extract_domain(website)
    log.info(f"  [{row['Name']}] Looking up email for domain: {domain}")

    # Try Hunter.io
    if HUNTER_API_KEY and HUNTER_API_KEY != "YOUR_HUNTER_API_KEY":
        email = find_email_hunter(domain)
        if email:
            log.info(f"  [{row['Name']}] Hunter found: {email}")
            return email

    # Fallback: scrape
    email = scrape_email_from_site(website)
    if email:
        log.info(f"  [{row['Name']}] Scraped: {email}")
    else:
        log.warning(f"  [{row['Name']}] No email found")
    return email

# ── EMAIL GENERATION ──────────────────────────────────────────────────────────

def _generate_outreach_template(name, t_type, niche):
    """Template-based fallback when no Claude API key is available."""
    t_type_lower = t_type.lower()

    # Subject variants by content type
    if "youtube" in t_type_lower:
        subject = "Collaboration opportunity"
        medium  = "your channel"
        verb    = "your viewers"
    elif "newsletter" in t_type_lower:
        subject = "Collaboration opportunity"
        medium  = "your newsletter"
        verb    = "your subscribers"
    elif "blog" in t_type_lower or "website" in t_type_lower:
        subject = "Collaboration opportunity"
        medium  = "your site"
        verb    = "your readers"
    elif "podcast" in t_type_lower:
        subject = "Collaboration opportunity"
        medium  = "your podcast"
        verb    = "your listeners"
    else:
        subject = "Collaboration opportunity"
        medium  = "your platform"
        verb    = "your audience"

    body = f"""Hi,

I came across {medium} and thought there could be a good fit here.

I work on partnerships at Interview Kickstart — we've helped 25,000+ engineers land roles at FAANG and top tech companies over the past decade. We offer courses for SWEs, data scientists, ML engineers, and PMs, all taught by active FAANG practitioners.

Given that {verb} are into {niche}, I think our courses would genuinely resonate.

We run an affiliate program:
- 20% commission per enrollment
- A single referral typically earns $100–$2,000+ depending on the course
- 30-day cookie, monthly payouts, no minimums

If this sounds like it could be a good fit, just reply to this email and we can take it from there.

Best,
{SENDER_NAME}
Interview Kickstart"""

    return subject, body


def generate_outreach(row):
    """Generate outreach email — Claude API if key available, templates otherwise."""
    name       = row.get("Name", "")
    t_type     = row.get("Type", "Newsletter")
    category   = row.get("Primary Category", "")
    niche      = row.get("Audience / Niche", "")
    website    = row.get("Website / Channel", "")

    # Use Claude API if key is configured
    if ANTHROPIC_API_KEY:
        prompt = f"""Write a short, personalized outreach email to {name} — a {t_type} in the {category} space (audience: {niche}).

The goal: invite them to join Interview Kickstart's affiliate partner program.

About Interview Kickstart:{IK_ABOUT}

Instructions:
- Subject line: always exactly "Collaboration opportunity"
- Greeting: just "Hi," — do not address by name
- Body: max 150 words
- Warm but natural — should not sound AI-generated
- Reference their niche ({niche}) naturally, not in a forced "we noticed you cover X" way
- Mention the 20% commission and $100–$2,000 per referral
- No affiliate page link — CTA is simply "reply to this email if this feels like a good fit"
- Sign off as: {SENDER_NAME}, Interview Kickstart

Format your response EXACTLY as:
SUBJECT: <subject line>
BODY:
<email body>"""

        try:
            client = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)
            message = client.messages.create(
                model="claude-sonnet-4-6",
                max_tokens=600,
                messages=[{"role": "user", "content": prompt}]
            )
            text = message.content[0].text.strip()
            subject_match = re.search(r"SUBJECT:\s*(.+)", text)
            body_match    = re.search(r"BODY:\s*(.+)", text, re.DOTALL)
            subject = subject_match.group(1).strip() if subject_match else f"Partnership opportunity — {name}"
            body    = body_match.group(1).strip()    if body_match    else text
            log.info(f"  [{name}] Email generated via Claude API")
            return subject, body
        except Exception as e:
            log.warning(f"  [{name}] Claude API failed ({e}), falling back to template")

    # Template fallback — no API key needed
    log.info(f"  [{name}] Email generated via template")
    return _generate_outreach_template(name, t_type, niche)

# ── EMAIL SENDING ─────────────────────────────────────────────────────────────

def send_email(to_email, subject, body, dry_run=False):
    """Send email via Gmail SMTP."""
    if dry_run:
        log.info(f"  [DRY RUN] Would send to {to_email}")
        log.info(f"  Subject: {subject}")
        log.info(f"  Body preview: {body[:120]}...")
        return True

    try:
        msg = MIMEMultipart("alternative")
        msg["From"]    = f"{SENDER_NAME} <{GMAIL_SENDER}>"
        msg["To"]      = to_email
        msg["Subject"] = subject

        msg.attach(MIMEText(body, "plain"))

        with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
            server.login(GMAIL_SENDER, GMAIL_APP_PASS)
            server.sendmail(GMAIL_SENDER, to_email, msg.as_string())

        log.info(f"  Sent to {to_email}")
        return True
    except Exception as e:
        log.error(f"  Send failed to {to_email}: {e}")
        return False

# ── LOGGING ───────────────────────────────────────────────────────────────────

def load_sent_log(path):
    """Load previously sent targets to allow resume."""
    sent = set()
    if Path(path).exists():
        with open(path, newline="") as f:
            for row in csv.DictReader(f):
                if row.get("status") == "sent":
                    sent.add(row["name"])
    return sent


def append_log(path, row_data):
    """Append a result row to the CSV log."""
    file_exists = Path(path).exists()
    with open(path, "a", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=["timestamp","name","type","email","subject","status","notes"])
        if not file_exists:
            writer.writeheader()
        writer.writerow(row_data)

# ── MAIN PIPELINE ─────────────────────────────────────────────────────────────

def run(args):
    log.info("=" * 60)
    log.info(f"IK Affiliate Outreach Agent — {'DRY RUN' if args.dry_run else 'LIVE'}")
    log.info("=" * 60)

    targets = load_targets(
        EXCEL_PATH,
        priority_filter=args.priority or None,
        fit_filter=args.fit or None,
        limit=args.limit or None,
    )

    sent_already = load_sent_log(LOG_PATH) if args.resume else set()
    if sent_already:
        log.info(f"Resuming — skipping {len(sent_already)} already-sent targets")

    total = len(targets)
    attempted = skipped = succeeded = failed = no_email = 0

    for i, row in enumerate(targets, 1):
        name = row.get("Name", f"target_{i}")
        log.info(f"\n[{i}/{total}] {name}")

        # Skip if already sent
        if name in sent_already:
            log.info(f"  Skipping — already sent")
            skipped += 1
            continue

        # 1. Find email
        email = find_contact_email(row)
        if not email:
            log.warning(f"  No email found — skipping")
            no_email += 1
            append_log(LOG_PATH, {
                "timestamp": datetime.now().isoformat(),
                "name": name, "type": row.get("Type",""),
                "email": "", "subject": "", "status": "no_email", "notes": "Could not find email"
            })
            continue

        # 2. Generate email
        log.info(f"  Generating email...")
        subject, body = generate_outreach(row)
        if not subject or not body:
            log.error(f"  Generation failed — skipping")
            failed += 1
            continue

        log.info(f"  Subject: {subject}")

        # 3. Send
        attempted += 1
        ok = send_email(email, subject, body, dry_run=args.dry_run)

        status = "sent" if (ok and not args.dry_run) else ("dry_run" if args.dry_run else "failed")
        append_log(LOG_PATH, {
            "timestamp": datetime.now().isoformat(),
            "name": name, "type": row.get("Type",""),
            "email": email, "subject": subject,
            "status": status, "notes": ""
        })

        if ok:
            succeeded += 1
        else:
            failed += 1

        # Rate limiting
        if not args.dry_run and i < total:
            time.sleep(DELAY_BETWEEN)

    # Summary
    log.info("\n" + "=" * 60)
    log.info("RUN COMPLETE")
    log.info(f"  Total targets : {total}")
    log.info(f"  Skipped       : {skipped} (already sent)")
    log.info(f"  No email      : {no_email}")
    log.info(f"  Attempted     : {attempted}")
    log.info(f"  Succeeded     : {succeeded}")
    log.info(f"  Failed        : {failed}")
    log.info(f"  Log saved to  : {LOG_PATH}")
    log.info("=" * 60)


# ── DISCOVER + SEND PIPELINE ──────────────────────────────────────────────────

def run_discover(args):
    """Discover new targets via DuckDuckGo, find emails, generate and send."""
    log.info("=" * 60)
    log.info(f"IK Outreach — DISCOVER MODE ({'DRY RUN' if args.dry_run else 'LIVE'})")
    log.info("=" * 60)

    target_total   = args.target or 250
    already_sent   = load_sent_log(LOG_PATH)
    contacted_count = sum(1 for _ in open(LOG_PATH)) - 1 if Path(LOG_PATH).exists() else 0
    need           = max(0, target_total - contacted_count)

    log.info(f"Already contacted: {contacted_count}  |  Need {need} more to reach {target_total}")

    if need <= 0:
        log.info("Target already reached — nothing to do.")
        return

    # Discover new targets (fetch generously, many won't have emails)
    targets = discover_targets(log_path=LOG_PATH, target_count=need * 4)

    attempted = succeeded = failed = no_email = 0

    for i, row in enumerate(targets, 1):
        if succeeded >= need:
            break

        name    = row.get("Name", f"target_{i}")
        url     = row.get("Website / Channel", "")
        t_type  = row.get("Type", "")

        if name in already_sent:
            continue

        log.info(f"\n[{i}/{len(targets)}] {name} ({t_type})")

        # Find email
        log.info(f"  Finding email for {url}")
        email = find_email_for_target(name, url)
        if not email:
            log.warning(f"  No email found — skipping")
            no_email += 1
            append_log(LOG_PATH, {
                "timestamp": datetime.now().isoformat(),
                "name": name, "type": t_type,
                "email": "", "subject": "", "status": "no_email", "notes": "discover: no email"
            })
            continue

        log.info(f"  Email: {email}")

        # Generate
        subject, body = generate_outreach(row)
        if not subject or not body:
            failed += 1
            continue

        log.info(f"  Subject: {subject}")

        # Send
        attempted += 1
        ok = send_email(email, subject, body, dry_run=args.dry_run)
        status = "sent" if (ok and not args.dry_run) else ("dry_run" if args.dry_run else "failed")
        append_log(LOG_PATH, {
            "timestamp": datetime.now().isoformat(),
            "name": name, "type": t_type,
            "email": email, "subject": subject,
            "status": status, "notes": "discover"
        })

        if ok:
            succeeded += 1
            already_sent.add(name)
        else:
            failed += 1

        if not args.dry_run:
            time.sleep(DELAY_BETWEEN)

    log.info("\n" + "=" * 60)
    log.info("DISCOVER RUN COMPLETE")
    log.info(f"  New targets found : {len(targets)}")
    log.info(f"  No email          : {no_email}")
    log.info(f"  Attempted         : {attempted}")
    log.info(f"  Succeeded         : {succeeded}")
    log.info(f"  Failed            : {failed}")
    log.info(f"  Total sent so far : {contacted_count + succeeded}")
    log.info("=" * 60)


# ── CLI ───────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="IK Affiliate Outreach Agent")
    parser.add_argument("--dry-run",  action="store_true", help="Generate emails but don't send")
    parser.add_argument("--discover", action="store_true", help="Discover new targets via search and send")
    parser.add_argument("--target",   type=int, default=250, help="Total outreach target count (discover mode, default 250)")
    parser.add_argument("--priority", choices=["A","B","C"], help="Filter by priority tier")
    parser.add_argument("--fit",      choices=["High","Medium","Low"], help="Filter by IK fit")
    parser.add_argument("--limit",    type=int, help="Max number of targets to process")
    parser.add_argument("--resume",   action="store_true", help="Skip already-sent targets from log")
    args = parser.parse_args()

    if args.discover:
        run_discover(args)
    else:
        run(args)
