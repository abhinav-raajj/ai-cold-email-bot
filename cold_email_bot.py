#!/usr/bin/env python3
"""
╔══════════════════════════════════════════════════════════════╗
║           COLD EMAIL BOT — PM INTERNSHIP OUTREACH           ║
║                                                              ║
║  Reads your startup database, researches each company,       ║
║  writes personalized emails, attaches your CV, and sends     ║
║  them via Gmail — all automatically.                         ║
╚══════════════════════════════════════════════════════════════╝

Usage:
    python cold_email_bot.py                    # Dry run (preview emails, no sending)
    python cold_email_bot.py --send             # Actually send emails
    python cold_email_bot.py --send --row 3     # Send only to row 3
    python cold_email_bot.py --preview          # Preview all emails in console
"""

import json
import csv
import os
import sys
import time
import random
import smtplib
import logging
import re
import argparse
from datetime import datetime
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from pathlib import Path

# Fix Windows console encoding for Unicode characters
if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        sys.stderr.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass

# Optional imports
try:
    import pandas as pd
    HAS_PANDAS = True
except ImportError:
    HAS_PANDAS = False

try:
    import requests
    from bs4 import BeautifulSoup
    HAS_WEB = True
except ImportError:
    HAS_WEB = False

HAS_GEMINI = False
GEMINI_NEW = False
try:
    from google import genai as genai_client
    HAS_GEMINI = True
    GEMINI_NEW = True
except ImportError:
    try:
        import google.generativeai as genai_client
        HAS_GEMINI = True
        GEMINI_NEW = False
    except ImportError:
        pass


# ──────────────────────────────────────────────
#  CONFIGURATION LOADER
# ──────────────────────────────────────────────

SCRIPT_DIR = Path(__file__).parent
CONFIG_PATH = SCRIPT_DIR / "config.json"

def load_config():
    """Load configuration from config.json"""
    if not CONFIG_PATH.exists():
        print("❌ config.json not found! Please create it first.")
        print(f"   Expected at: {CONFIG_PATH}")
        sys.exit(1)

    with open(CONFIG_PATH, "r", encoding="utf-8") as f:
        config = json.load(f)

    # Validate essential fields
    profile = config.get("your_profile", {})
    if profile.get("name") == "YOUR NAME":
        print("❌ Please fill in your details in config.json first!")
        print("   Open config.json and replace all 'YOUR ...' placeholders.")
        sys.exit(1)

    return config


# ──────────────────────────────────────────────
#  DATABASE READER
# ──────────────────────────────────────────────

def read_database(filepath):
    """Read company database from CSV, Excel, or TXT"""
    filepath = Path(filepath)
    if not filepath.is_absolute():
        filepath = SCRIPT_DIR / filepath

    if not filepath.exists():
        print(f"❌ Database file not found: {filepath}")
        sys.exit(1)

    ext = filepath.suffix.lower()
    print(f"📂 Reading database: {filepath.name}")

    if ext in ('.xlsx', '.xls') and HAS_PANDAS:
        df = pd.read_excel(filepath)
    elif ext == '.csv':
        if HAS_PANDAS:
            df = pd.read_csv(filepath)
        else:
            # Fallback CSV reader without pandas
            with open(filepath, "r", encoding="utf-8") as f:
                reader = csv.DictReader(f)
                rows = list(reader)
            return rows
    elif ext == '.txt':
        # Try tab-separated or comma-separated
        if HAS_PANDAS:
            try:
                df = pd.read_csv(filepath, sep='\t')
            except Exception:
                df = pd.read_csv(filepath)
        else:
            with open(filepath, "r", encoding="utf-8") as f:
                reader = csv.DictReader(f)
                rows = list(reader)
            return rows
    else:
        print(f"❌ Unsupported file format: {ext}")
        print("   Supported: .csv, .xlsx, .xls, .txt")
        sys.exit(1)

    # Clean column names
    df.columns = df.columns.str.strip().str.lower().str.replace(' ', '_')
    records = df.fillna('').to_dict('records')
    print(f"   ✅ Found {len(records)} companies\n")
    return records


# ──────────────────────────────────────────────
#  COMPANY RESEARCH (Web Scraping)
# ──────────────────────────────────────────────

def research_company(company_name, website_url):
    """Scrape company website to understand what they do"""
    if not HAS_WEB or not website_url:
        return ""

    try:
        # Clean URL
        url = website_url.strip()
        if not url.startswith("http"):
            url = "https://" + url

        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
        }
        resp = requests.get(url, headers=headers, timeout=8, allow_redirects=True)
        resp.raise_for_status()

        soup = BeautifulSoup(resp.text, "html.parser")

        # Remove script/style elements
        for tag in soup(["script", "style", "nav", "footer", "header"]):
            tag.decompose()

        # Get meta description
        meta_desc = ""
        meta_tag = soup.find("meta", attrs={"name": "description"})
        if meta_tag and meta_tag.get("content"):
            meta_desc = meta_tag["content"].strip()

        # Get title
        title = soup.title.string.strip() if soup.title and soup.title.string else ""

        # Get main text (first 500 chars)
        body_text = soup.get_text(separator=" ", strip=True)
        # Clean up whitespace
        body_text = re.sub(r'\s+', ' ', body_text)[:500]

        result = f"Title: {title}\nDescription: {meta_desc}\nContent: {body_text}"
        return result

    except Exception:
        return ""


# ──────────────────────────────────────────────
#  EMAIL GENERATION — TEMPLATE ENGINE
# ──────────────────────────────────────────────

TEMPLATES = [
    # Template 1: Product-Focused
    {
        "subject": "Quick question about {company_name}'s product roadmap",
        "body": """Hi {contact_first_name},

{personalized_opener}

I'm {your_name}, a {year} {major} student at {university}. I'm deeply interested in product management and have been following {company_name}'s journey in the {sector} space.

{value_prop}

I'm looking for a PM internship starting {available_from} ({duration}) and would love to contribute to {company_name}'s product team. I've attached my resume for reference.

Would you be open to a 10-minute chat this week?

Best,
{your_name}
{linkedin}"""
    },
    # Template 2: Funding Congratulations
    {
        "subject": "Congrats on the raise — {company_name}",
        "body": """Hi {contact_first_name},

Congrats to {company_name} on {funding} — the {sector} space is heating up and your team is clearly building something meaningful.

I'm {your_name}, a {year} {major} student at {university} with a focus on product strategy. {experience_line}

As you scale the team post-raise, I'd love to contribute as a PM intern (starting {available_from}, {duration}). I bring {skills_short} and a genuine passion for building products users love.

Resume attached for your reference. Would love a quick chat if you have 10 minutes.

Best,
{your_name}
{linkedin}"""
    },
    # Template 3: Value-First
    {
        "subject": "Idea for {company_name}'s growth — from a PM student",
        "body": """Hi {contact_first_name},

{personalized_opener}

I'm {your_name} from {university} ({year}, {major}). I've spent time studying {company_name}'s product and believe there's an interesting opportunity in {sector_specific_angle}.

{experience_line}

I'm seeking a PM internship starting {available_from} ({duration}) — I'd bring {skills_short} and a data-driven approach to product decisions. Resume attached.

Would a brief 10-minute call work for you this week?

Best,
{your_name}
{linkedin}"""
    },
    # Template 4: Direct & Concise
    {
        "subject": "PM Intern — {company_name} | {your_name}",
        "body": """Hi {contact_first_name},

I'll keep this short: I'm a {year} {major} student at {university} who wants to build products at a high-growth startup. {company_name}'s work in {sector} is exactly the kind of challenge I'm looking for.

What I bring:
- {experience_bullet_1}
- {experience_bullet_2}

Available from {available_from} for {duration}. Resume attached.

10 minutes for a quick chat?

{your_name}
{linkedin}"""
    },
]


def pick_sector_angle(sector):
    """Generate a sector-specific talking point"""
    angles = {
        "fintech": "user trust and onboarding optimization for financial products",
        "ai": "making AI tools intuitive and accessible for non-technical users",
        "saas": "reducing churn through better user activation flows",
        "healthtech": "simplifying complex health data into actionable user experiences",
        "edtech": "improving learning engagement through personalized content delivery",
        "d2c": "optimizing the purchase funnel and repeat customer experience",
        "commerce": "streamlining discovery-to-checkout user journeys",
        "mobility": "enhancing real-time user experience for on-demand services",
        "payments": "reducing friction in payment flows to boost conversion",
        "wealth": "making wealth management accessible through intuitive product design",
        "voice ai": "designing natural conversational interfaces for enterprise use cases",
        "proptech": "digitizing and simplifying property discovery and transactions",
    }
    sector_lower = sector.lower() if sector else ""
    for key, angle in angles.items():
        if key in sector_lower:
            return angle
    return "building user-centric products that drive measurable growth"


def generate_personalized_opener(company_name, sector, funding, company_info):
    """Generate a personalized opening line based on research"""
    openers = []

    if funding and any(word in funding.lower() for word in ["series", "raised", "$", "cr", "million"]):
        openers.append(f"I've been following {company_name}'s growth — congrats on {funding}. The momentum is impressive.")

    if company_info:
        # Try to extract what the company does from scraped data
        desc = company_info.split("Description:")[-1].split("Content:")[0].strip() if "Description:" in company_info else ""
        if desc and len(desc) > 20:
            openers.append(f"I came across {company_name} and was impressed by your work — {desc[:100]}.")

    if not openers:
        openers.append(f"I've been researching companies in the {sector} space, and {company_name}'s approach really stands out.")

    return random.choice(openers)


def generate_email_template(row, config, company_info=""):
    """Generate a personalized email using templates"""
    profile = config["your_profile"]

    contact_name = str(row.get("contact_name", "")).strip()
    contact_first = contact_name.split()[0] if contact_name else "there"
    company_name = str(row.get("company_name", "")).strip()
    sector = str(row.get("sector", "")).strip()
    funding = str(row.get("funding", "")).strip()
    contact_email = str(row.get("contact_email", "")).strip()

    # Pick a template (rotate based on hash of company name for consistency)
    template_idx = hash(company_name) % len(TEMPLATES)
    template = TEMPLATES[template_idx]

    # Build substitution values
    skills_list = profile.get("skills", [])
    skills_short = ", ".join(skills_list[:3]) if skills_list else "product strategy and data analysis"

    experience_bullets = profile.get("experience_bullets", [])
    exp_line = experience_bullets[0] if experience_bullets else "I have hands-on experience with user research and product strategy"

    replacements = {
        "company_name": company_name,
        "contact_first_name": contact_first,
        "your_name": profile["name"],
        "university": profile["university"],
        "year": profile["year"],
        "major": profile["major"],
        "skills_short": skills_short,
        "available_from": profile.get("available_from", "January 2027"),
        "duration": profile.get("duration", "6 months"),
        "linkedin": profile.get("linkedin", ""),
        "portfolio": profile.get("portfolio", ""),
        "sector": sector or "technology",
        "funding": funding,
        "experience_line": exp_line,
        "experience_bullet_1": experience_bullets[0] if len(experience_bullets) > 0 else "Strong product sense with experience in user research and wireframing",
        "experience_bullet_2": experience_bullets[1] if len(experience_bullets) > 1 else "Data-driven approach: proficient in SQL, analytics, and A/B testing",
        "personalized_opener": generate_personalized_opener(company_name, sector, funding, company_info),
        "sector_specific_angle": pick_sector_angle(sector),
        "value_prop": f"I bring {skills_short} — and I'm specifically excited about {pick_sector_angle(sector)}.",
    }

    subject = template["subject"]
    body = template["body"]

    for key, val in replacements.items():
        subject = subject.replace("{" + key + "}", str(val))
        body = body.replace("{" + key + "}", str(val))

    return subject, body


# ──────────────────────────────────────────────
#  EMAIL GENERATION — AI MODE (Gemini)
# ──────────────────────────────────────────────

def generate_email_ai(row, config, company_info=""):
    """Generate a truly unique email using Google Gemini AI"""
    if not HAS_GEMINI:
        print("   ⚠️  Gemini not installed. Falling back to templates.")
        return generate_email_template(row, config, company_info)

    api_key = config["settings"].get("gemini_api_key", "")
    if not api_key:
        print("   ⚠️  No Gemini API key. Falling back to templates.")
        return generate_email_template(row, config, company_info)

    genai_client.configure(api_key=api_key)
    model = genai_client.GenerativeModel("gemini-3.6-flash")

    profile = config["your_profile"]
    company_name = str(row.get("company_name", "")).strip()
    contact_name = str(row.get("contact_name", "")).strip()
    contact_first = contact_name.split()[0] if contact_name else "there"
    sector = str(row.get("sector", "")).strip()
    funding = str(row.get("funding", "")).strip()

    prompt = f"""You are an expert cold email writer. Write a SHORT, highly convincing cold email for a PM internship.

RULES (CRITICAL — follow every single one or the email will go to spam):
- MAXIMUM 100 words in the body. Be brutally concise.
- NO generic phrases ("I am writing to express interest", "I am passionate").
- Start with a specific, customized hook about the COMPANY (their product, sector, or recent funding).
- Explicitly state how my background ALIGNS with their specific company/product challenges.
- Explicitly state what I BRING TO THE TABLE (reference my key experience below, especially FinStocks AI or PrepPilot).
- Be conversational, confident, and human — like an experienced PM messaging a founder.
- End with ONE clear, low-friction ask: "Would you be open to a 10-minute chat next week?"
- Do NOT use bullet points, bolding, or weird formatting. Make it flow naturally as plain text.

COMPANY INFO:
- Company: {company_name}
- Contact: {contact_first} ({row.get('contact_title', 'Founder')})
- Sector: {sector}
- Funding: {funding}
- What they do: {company_info[:300] if company_info else 'Not available — tailor to their sector naturally'}

ABOUT ME (the sender):
- Name: {profile['name']}
- University: {profile['university']} ({profile['year']}, {profile['major']})
- Skills: {', '.join(profile.get('skills', []))}
- Key experience 1: {profile.get('experience_bullets', ['Product strategy'])[0]}
- Key experience 2: {profile.get('experience_bullets', ['User research'])[-1]}
- Looking for: PM internship starting {profile.get('available_from', 'January 2027')} for {profile.get('duration', '6 months')}

OUTPUT FORMAT (return EXACTLY this, nothing else):
SUBJECT: [Catchy, personalized subject line under 7 words]
BODY:
[Email body here]

Best,
{profile['name']}
{profile.get('linkedin', '')}
"""

    try:
        response = model.generate_content(prompt)
        text = response.text.strip()

        # Parse subject and body
        if "SUBJECT:" in text and "BODY:" in text:
            subject = text.split("SUBJECT:")[1].split("BODY:")[0].strip()
            body = text.split("BODY:")[1].strip()
        else:
            # Fallback parsing
            lines = text.split('\n', 1)
            subject = lines[0].replace("Subject:", "").replace("SUBJECT:", "").strip()
            body = lines[1].strip() if len(lines) > 1 else text

        # Clean up
        subject = subject.strip('"').strip("'")
        return subject, body

    except Exception as e:
        print(f"   ⚠️  Gemini error: {e}. Falling back to templates.")
        return generate_email_template(row, config, company_info)


# ──────────────────────────────────────────────
#  GMAIL SENDER
# ──────────────────────────────────────────────

def send_email(sender_email, app_password, sender_name, to_email, subject, body, cv_path=None):
    """Send email via Gmail SMTP with optional CV attachment"""
    msg = MIMEMultipart()
    msg["From"] = f"{sender_name} <{sender_email}>"
    msg["To"] = to_email
    msg["Subject"] = subject
    # Anti-spam headers
    msg["X-Mailer"] = "Custom"
    msg["Reply-To"] = sender_email

    # Attach body as plain text (plain text has better deliverability than HTML)
    msg.attach(MIMEText(body, "plain", "utf-8"))

    # Attach CV if provided
    if cv_path:
        cv_file = Path(cv_path)
        if not cv_file.is_absolute():
            cv_file = SCRIPT_DIR / cv_file
        if cv_file.exists():
            with open(cv_file, "rb") as f:
                part = MIMEBase("application", "octet-stream")
                part.set_payload(f.read())
                encoders.encode_base64(part)
                # Use a clean filename
                clean_name = f"{sender_name.replace(' ', '_')}_Resume.pdf"
                part.add_header("Content-Disposition", f"attachment; filename={clean_name}")
                msg.attach(part)
        else:
            print(f"   ⚠️  CV file not found: {cv_file}")

    # Send via Gmail SMTP
    with smtplib.SMTP_SSL("smtp.gmail.com", 465) as server:
        server.login(sender_email, app_password)
        server.send_message(msg)

    return True


# ──────────────────────────────────────────────
#  TRACKING & LOGGING
# ──────────────────────────────────────────────

def load_sent_tracker(filepath):
    """Load list of already-sent emails to avoid duplicates"""
    fp = SCRIPT_DIR / filepath
    if fp.exists():
        with open(fp, "r") as f:
            return json.load(f)
    return {}

def save_sent_tracker(filepath, tracker):
    """Save sent email tracker"""
    fp = SCRIPT_DIR / filepath
    with open(fp, "w") as f:
        json.dump(tracker, f, indent=2)

def log_email(log_file, row, subject, status, error=""):
    """Log email attempt to CSV"""
    fp = SCRIPT_DIR / log_file
    file_exists = fp.exists()
    with open(fp, "a", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        if not file_exists:
            writer.writerow(["timestamp", "company", "contact", "email", "subject", "status", "error"])
        writer.writerow([
            datetime.now().isoformat(),
            row.get("company_name", ""),
            row.get("contact_name", ""),
            row.get("contact_email", ""),
            subject,
            status,
            error
        ])


# ──────────────────────────────────────────────
#  MAIN BOT
# ──────────────────────────────────────────────

def run_bot(args):
    """Main bot execution"""
    print()
    print("╔══════════════════════════════════════════════════╗")
    print("║     📧 COLD EMAIL BOT — PM Internship Outreach    ║")
    print("╚══════════════════════════════════════════════════╝")
    print()

    # Load config
    config = load_config()
    profile = config["your_profile"]
    gmail = config["gmail"]
    settings = config["settings"]

    # Determine mode
    is_dry_run = not args.send
    if is_dry_run:
        print("🔍 MODE: DRY RUN (preview only — no emails will be sent)")
        print("   Use --send flag to actually send emails\n")
    else:
        print("📤 MODE: LIVE — Emails WILL be sent!\n")

    # Load database
    db_path = args.database or settings.get("database_path", "sample_database.csv")
    companies = read_database(db_path)

    if not companies:
        print("❌ No companies found in database!")
        return

    # Filter to specific row if requested
    if args.row is not None:
        if 0 <= args.row < len(companies):
            companies = [companies[args.row]]
            print(f"   📌 Processing only row {args.row}\n")
        else:
            print(f"❌ Row {args.row} out of range (0 to {len(companies)-1})")
            return

    # Load sent tracker
    sent_tracker = load_sent_tracker(settings.get("sent_tracker", "sent_emails.json"))

    # CV path
    cv_path = settings.get("cv_path", "")
    if cv_path:
        cv_full = SCRIPT_DIR / cv_path if not Path(cv_path).is_absolute() else Path(cv_path)
        if not cv_full.exists():
            print(f"⚠️  CV file not found: {cv_full}")
            print("   Emails will be sent WITHOUT CV attachment.\n")
            cv_path = ""

    use_ai = settings.get("use_ai_personalization", False) and settings.get("gemini_api_key", "")

    # Process each company
    total = len(companies)
    sent_count = 0
    skipped = 0
    failed = 0

    for i, row in enumerate(companies):
        # Normalize keys to lowercase
        row = {k.lower().strip().replace(' ', '_'): v for k, v in row.items()}

        company = str(row.get("company_name", "")).strip()
        contact = str(row.get("contact_name", "")).strip()
        email = str(row.get("contact_email", "")).strip()

        print(f"{'─'*55}")
        print(f"  [{i+1}/{total}] {company}")
        print(f"  📧 To: {contact} <{email}>")

        # Skip if no email
        if not email or "@" not in email:
            print(f"  ⏭️  SKIPPED — No valid email address")
            skipped += 1
            continue

        # Skip if already sent
        if email in sent_tracker:
            print(f"  ⏭️  SKIPPED — Already sent on {sent_tracker[email]}")
            skipped += 1
            continue

        # Research company (quick web scrape)
        print(f"  🔍 Researching {company}...")
        website = str(row.get("website", "")).strip()
        company_info = research_company(company, website)

        # Generate email
        if use_ai:
            print(f"  🤖 Generating AI-personalized email...")
            subject, body = generate_email_ai(row, config, company_info)
        else:
            print(f"  ✍️  Generating personalized email...")
            subject, body = generate_email_template(row, config, company_info)

        # Display preview
        print(f"\n  ┌─ Subject: {subject}")
        preview_lines = body.split('\n')
        for line in preview_lines[:8]:
            print(f"  │ {line}")
        if len(preview_lines) > 8:
            print(f"  │ ... ({len(preview_lines) - 8} more lines)")
        if cv_path:
            print(f"  │ 📎 CV attached: {Path(cv_path).name}")
        print(f"  └─────────────────────────────")

        if is_dry_run:
            print(f"  ✅ PREVIEW ONLY (dry run)")
            log_email(settings["log_file"], row, subject, "preview")
        else:
            # Actually send
            try:
                print(f"  📤 Sending...")
                send_email(
                    sender_email=gmail["sender_email"],
                    app_password=gmail["app_password"],
                    sender_name=gmail.get("sender_display_name", profile["name"]),
                    to_email=email,
                    subject=subject,
                    body=body,
                    cv_path=cv_path if cv_path else None
                )
                print(f"  ✅ SENT successfully!")
                sent_count += 1

                # Track sent email
                sent_tracker[email] = datetime.now().isoformat()
                save_sent_tracker(settings.get("sent_tracker", "sent_emails.json"), sent_tracker)
                log_email(settings["log_file"], row, subject, "sent")

                # Random delay between emails (anti-spam)
                if i < total - 1:
                    delay = random.randint(
                        settings.get("delay_min_seconds", 45),
                        settings.get("delay_max_seconds", 120)
                    )
                    print(f"  ⏱️  Waiting {delay}s before next email (anti-spam)...")
                    time.sleep(delay)

            except smtplib.SMTPAuthenticationError:
                print(f"  ❌ FAILED — Gmail authentication error!")
                print(f"     Check your email and app password in config.json")
                log_email(settings["log_file"], row, subject, "failed", "auth_error")
                failed += 1
                break  # Stop on auth errors
            except Exception as e:
                print(f"  ❌ FAILED — {str(e)}")
                log_email(settings["log_file"], row, subject, "failed", str(e))
                failed += 1

        print()

    # Summary
    print(f"{'═'*55}")
    print(f"  📊 SUMMARY")
    print(f"  {'─'*40}")
    print(f"  Total companies:  {total}")
    if is_dry_run:
        print(f"  Previewed:        {total - skipped}")
    else:
        print(f"  Sent:             {sent_count}")
        print(f"  Failed:           {failed}")
    print(f"  Skipped:          {skipped}")
    print(f"  Log file:         {settings['log_file']}")
    print(f"{'═'*55}")

    if is_dry_run:
        print("\n💡 Happy with the previews? Run with --send to send for real:")
        print(f"   python cold_email_bot.py --send\n")


# ──────────────────────────────────────────────
#  CLI ENTRY POINT
# ──────────────────────────────────────────────

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Cold Email Bot — Automated PM Internship Outreach",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  python cold_email_bot.py                          Preview all emails (dry run)
  python cold_email_bot.py --send                   Send all emails
  python cold_email_bot.py --send --row 0           Send only to first company
  python cold_email_bot.py --database my_list.xlsx  Use a different database file
        """
    )
    parser.add_argument("--send", action="store_true", help="Actually send emails (default is dry run)")
    parser.add_argument("--row", type=int, default=None, help="Process only a specific row number (0-indexed)")
    parser.add_argument("--database", type=str, default=None, help="Path to database file (CSV/XLSX/TXT)")
    parser.add_argument("--preview", action="store_true", help="Preview all emails without sending")

    args = parser.parse_args()
    run_bot(args)
