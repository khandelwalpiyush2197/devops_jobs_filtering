"""
naukri_ai_agent_priority_v11_appendfix.py
===================

This module contains a high‑level example of how to build an autonomous job
application bot for Naukri.com.  The goal of the script is to search for
DevOps‑related roles posted within the last 24 hours and automatically
apply on your behalf.  It uses Playwright for browser automation and
includes placeholder hooks where you can inject your own large language
model (LLM) to generate answers to application questions.  The script
keeps a record of jobs it has already applied to and gracefully skips
duplicates to respect Naukri’s daily quota.【982329514486620†L44-L60】【408025466337708†L547-L569】

**WARNING:** Automating form submissions on job portals can violate their
terms of service.  Use this script responsibly, obey daily application
limits, and respect the website’s robots.txt.  Running too many
automated interactions may result in your account being blocked.  This
example is provided for educational purposes only.

Usage:

    pip install playwright pandas openpyxl pypdf
    playwright install
    python naukri_ai_agent.py

Before running, you should set up a JSON configuration file named
`config.json` in the same directory with your personal details, job search
keywords and credentials.  See the `load_config` function below for the
expected format.
"""

import asyncio
import json
import os
import re
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from difflib import SequenceMatcher

from playwright.async_api import async_playwright, Page, Browser

import pandas as pd

# Regular expression to extract email addresses from job descriptions
EMAIL_PATTERN = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")


PASSWORD_PATTERN = re.compile(
    r"(?i)\b(?:password|passcode|pwd|login password|secret)\b\s*[:=\-]\s*([^\s,;|<>\"]{3,80})"
)


def append_dataframe_to_excel(report_path: Path, new_df: pd.DataFrame, dedupe_cols: Optional[List[str]] = None, label: str = "report") -> None:
    """Append rows into an existing Excel report, with a safe fallback if the file is locked."""
    report_path.parent.mkdir(parents=True, exist_ok=True)

    if new_df is None or new_df.empty:
        print(f"    No new rows to save for {label}.")
        return

    final_df = new_df.copy()

    if report_path.exists():
        try:
            existing_df = pd.read_excel(report_path)
            final_df = pd.concat([existing_df, new_df], ignore_index=True)
            if dedupe_cols:
                valid_cols = [c for c in dedupe_cols if c in final_df.columns]
                if valid_cols:
                    final_df = final_df.drop_duplicates(subset=valid_cols, keep="last")
            print(f"    Existing {label} found. Appending {len(new_df)} row(s).")
        except Exception as e:
            print(f"    Could not read existing {label} ({type(e).__name__}: {e}). Writing only new rows.")
            final_df = new_df.copy()

    try:
        final_df.to_excel(report_path, index=False)
        print(f"    Saved/appended {label}: {report_path}")
    except PermissionError:
        fallback = report_path.with_name(f"{report_path.stem}_append_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
        final_df.to_excel(fallback, index=False)
        print(f"    Excel file seems open/locked. Saved fallback {label}: {fallback}")
    except Exception as e:
        fallback = report_path.with_suffix(".csv")
        if fallback.exists():
            try:
                existing_csv = pd.read_csv(fallback)
                final_csv = pd.concat([existing_csv, new_df], ignore_index=True)
                if dedupe_cols:
                    valid_cols = [c for c in dedupe_cols if c in final_csv.columns]
                    if valid_cols:
                        final_csv = final_csv.drop_duplicates(subset=valid_cols, keep="last")
            except Exception:
                final_csv = new_df.copy()
        else:
            final_csv = final_df.copy()
        final_csv.to_csv(fallback, index=False)
        print(f"    Could not write XLSX ({type(e).__name__}: {e}). Saved/appended CSV instead: {fallback}")


def extract_jd_contact_credentials(job_summary: Dict, job_description: str, credentials_report: Path) -> int:
    """Extract emails/password-like tokens from JD and save separately, but do not stop Naukri apply."""
    desc = job_description or ""
    emails = sorted(set(EMAIL_PATTERN.findall(desc)))
    passwords = sorted(set(PASSWORD_PATTERN.findall(desc)))

    if not emails and not passwords:
        return 0

    row = {
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "title": job_summary.get("title", ""),
        "company": job_summary.get("company", ""),
        "location": job_summary.get("location", ""),
        "experience": job_summary.get("experience", ""),
        "posted": job_summary.get("posted", ""),
        "keyword": job_summary.get("keyword", ""),
        "naukri_url": job_summary.get("url", ""),
        "emails_found": ", ".join(emails),
        "passwords_found": ", ".join(passwords),
    }

    append_dataframe_to_excel(
        credentials_report,
        pd.DataFrame([row]),
        dedupe_cols=["naukri_url", "emails_found", "passwords_found"],
        label="JD email/password report",
    )
    return len(emails) + len(passwords)



def get_project_root() -> Path:
    """Detect project root.

    Expected:
      <project_root>/
        Apply script/ or Apply scripts/
          this_script.py
        config/
          naukri_config.json
        Outputs/
    """
    script_dir = Path(__file__).resolve().parent
    folder_name = script_dir.name.lower().replace("_", " ").replace("-", " ").strip()

    if folder_name in ["apply script", "apply scripts"]:
        return script_dir.parent

    if (script_dir / "config").exists():
        return script_dir

    cwd = Path.cwd().resolve()
    if (cwd / "config").exists():
        return cwd

    return script_dir


PROJECT_ROOT = get_project_root()
CONFIG_FILE = PROJECT_ROOT / "config" / "naukri_config.json"
DEFAULT_OUTPUT_DIR = PROJECT_ROOT / "Outputs"


def load_config(config_path: Optional[str] = None) -> Dict:
    """Load Naukri config from project_root/config/naukri_config.json.

    Works when script is inside 'Apply script' or 'Apply scripts' folder.
    Override with CONFIG_FILE environment variable if needed.
    """
    env_config = os.getenv("CONFIG_FILE")
    raw_path = Path(env_config or config_path or CONFIG_FILE)

    if not raw_path.is_absolute():
        raw_path = PROJECT_ROOT / raw_path

    raw_path = raw_path.resolve()

    if not raw_path.exists():
        raise FileNotFoundError(
            f"Naukri config file not found: {raw_path}\n"
            f"Script folder: {Path(__file__).resolve().parent}\n"
            f"Project root detected: {PROJECT_ROOT}\n"
            "Expected file: <project_root>\\config\\naukri_config.json"
        )

    print(f"Using Naukri config file: {raw_path}")

    with raw_path.open("r", encoding="utf-8") as f:
        return json.load(f)


def resolve_report_dir(path_value) -> Path:
    """Resolve report/output folder relative to project root."""
    p = Path(path_value)
    if not p.is_absolute():
        p = PROJECT_ROOT / p
    p.mkdir(parents=True, exist_ok=True)
    return p

async def login(page: Page, config: Dict):
    """Auto-login to Naukri using username/password from config.json, with manual OTP/CAPTCHA fallback."""
    username = str(config.get("username", "") or "").strip()
    password = str(config.get("password", "") or "").strip()

    login_urls = [
        "https://www.naukri.com/nlogin/login",
        "https://login.naukri.com/nLogin/Login.php",
    ]

    opened = False
    for login_url in login_urls:
        try:
            print(f"Opening Naukri login page: {login_url}")
            await page.goto(login_url, wait_until="domcontentloaded", timeout=60000)
            await page.wait_for_timeout(int(config.get("login_page_wait_ms", 2500)))
            opened = True
            break
        except Exception as e:
            print(f"Login URL failed: {login_url} | {type(e).__name__}: {e}")

    if not opened:
        input("Could not open login page. Open/login manually in browser, then press Enter...")
        return

    if not username or not password:
        print("Naukri username/password missing in config.json.")
        input("Login manually in browser, then press Enter here...")
        return

    async def fill_first_visible(selectors: List[str], value: str, label: str) -> bool:
        for selector in selectors:
            try:
                loc = page.locator(selector)
                count = await loc.count()
                for i in range(min(count, 8)):
                    item = loc.nth(i)
                    if await item.is_visible():
                        await item.click(timeout=5000)
                        await item.fill(value, timeout=7000)
                        print(f"Filled {label} using selector: {selector}")
                        return True
            except Exception:
                continue
        return False

    email_selectors = [
        "input[placeholder*='Email']",
        "input[placeholder*='email']",
        "input[placeholder*='Username']",
        "input[placeholder*='username']",
        "input[placeholder*='Mobile']",
        "input[placeholder*='mobile']",
        "input[type='email']",
        "input[name*='email' i]",
        "input[name*='username' i]",
        "input[id*='username' i]",
        "input[id*='email' i]",
        "input[type='text']",
    ]

    password_selectors = [
        "input[type='password']",
        "input[placeholder*='Password']",
        "input[placeholder*='password']",
        "input[name*='password' i]",
        "input[id*='password' i]",
    ]

    email_filled = await fill_first_visible(email_selectors, username, "email/username")
    password_filled = await fill_first_visible(password_selectors, password, "password")

    if not email_filled or not password_filled:
        print("Auto-login could not find email/password fields.")
        try:
            await page.screenshot(path=f"login_fields_not_found_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png", full_page=True)
        except Exception:
            pass
        input("Login manually in browser, then press Enter here...")
        return

    login_button_selectors = [
        "button[type='submit']",
        "button:has-text('Login')",
        "button:has-text('Log in')",
        "button:has-text('Sign in')",
        "input[type='submit']",
        "div[role='button']:has-text('Login')",
        "a:has-text('Login')",
    ]

    clicked = False
    for selector in login_button_selectors:
        try:
            loc = page.locator(selector)
            count = await loc.count()
            for i in range(min(count, 8)):
                item = loc.nth(i)
                if await item.is_visible():
                    await item.click(timeout=7000)
                    print(f"Clicked login using selector: {selector}")
                    clicked = True
                    break
            if clicked:
                break
        except Exception:
            continue

    if not clicked:
        print("Login button not found. Pressing Enter as fallback.")
        try:
            await page.keyboard.press("Enter")
            clicked = True
        except Exception:
            pass

    await page.wait_for_timeout(int(config.get("after_login_wait_ms", 6000)))

    try:
        body = (await page.locator("body").inner_text(timeout=5000)).lower()
        current_url = page.url.lower()
        still_login = (
            ("password" in body and ("login" in body or "sign in" in body))
            and ("nlogin" in current_url or "login" in current_url)
        )
        if still_login:
            print("Login may still need OTP/CAPTCHA/manual verification.")
            input("Complete it manually in browser, then press Enter here...")
        else:
            print("Login step completed or session already active.")
    except Exception:
        input("If login is complete, press Enter to continue...")


async def search_jobs(page: Page, config: Dict, job_age: int = 1) -> List[Dict]:
    """Search Naukri and return job summaries.

    Updated selector logic:
    Naukri changes its card CSS frequently. The earlier script only looked for
    article.jobTuple, which now often returns 0. This version checks multiple
    possible card selectors and also saves debug HTML/screenshots.
    """
    job_summaries: List[Dict] = []

    card_selectors = [
        "article.jobTuple",
        "div.jobTuple",
        "div.cust-job-tuple",
        "div.srp-jobtuple-wrapper",
        "article[class*='job']",
        "div[class*='jobTuple']",
        "div[class*='jobtuple']",
        "div[class*='srp-jobtuple']",
        "div[class*='cust-job']",
    ]

    title_selectors = [
        "a.title",
        "a.title ",
        "a[class*='title']",
        "a[href*='job-listings']",
    ]
    company_selectors = ["a.comp-name", "a[class*='comp']", "span[class*='comp']"]
    location_selectors = ["li.loc", "span.loc", "span[class*='loc']", "li[class*='loc']"]
    exp_selectors = ["li.exp", "span.exp", "span[class*='exp']", "li[class*='exp']"]
    posted_selectors = ["span.posted-date", "span[class*='posted']", "span[class*='job-post-day']"]

    async def first_text(root, selectors):
        for sel in selectors:
            try:
                el = await root.query_selector(sel)
                if el:
                    txt = (await el.inner_text()).strip()
                    if txt:
                        return txt
            except Exception:
                pass
        return ""

    async def first_attr(root, selectors, attr):
        for sel in selectors:
            try:
                el = await root.query_selector(sel)
                if el:
                    val = await el.get_attribute(attr)
                    if val:
                        return val
            except Exception:
                pass
        return None

    async def extract_naukri_match_flags(card) -> Dict:
        """Best-effort extraction of Naukri's green match indicators.

        Naukri often shows four candidate-fit signals on job cards:
        Skills, Experience, Location, and Early Applicant. When all four are
        green, this script treats the job as a strong must-apply candidate.

        Because Naukri's DOM/classes change frequently, this function uses
        several safe heuristics: visible text, class names, inline styles,
        computed green colors, and nearby parent elements.
        """
        empty = {
            "green_flags": [],
            "green_count": 0,
            "all_green": False,
            "raw_signal_text": "",
        }
        try:
            signals = await card.evaluate(
                """
                (root) => {
                  const groups = {
                    skills: ['skill', 'skills'],
                    experience: ['experience', 'exp'],
                    location: ['location', 'loc'],
                    early_applicant: ['early applicant', 'early']
                  };

                  const elements = Array.from(root.querySelectorAll('*'));
                  const cardText = (root.innerText || '').toLowerCase();

                  function styleText(el) {
                    const s = window.getComputedStyle(el);
                    return [
                      el.className || '',
                      el.getAttribute('aria-label') || '',
                      el.getAttribute('title') || '',
                      el.getAttribute('style') || '',
                      s.color || '',
                      s.backgroundColor || '',
                      s.borderColor || ''
                    ].join(' ').toLowerCase();
                  }

                  function looksGreen(el) {
                    let cur = el;
                    for (let i = 0; i < 4 && cur; i++) {
                      const st = styleText(cur);
                      if (st.includes('green') || st.includes('success') || st.includes('matched') || st.includes('match') || st.includes('fit')) return true;
                      if (/rgb\(\s*(0|1|2|3|4|5|6|7|8|9|[1-9][0-9])\s*,\s*(100|1[1-9][0-9]|2[0-5][0-9])\s*,\s*(0|1|2|3|4|5|6|7|8|9|[1-9][0-9])\s*\)/.test(st)) return true;
                      cur = cur.parentElement;
                    }
                    return false;
                  }

                  function labelIsGreen(aliases) {
                    for (const el of elements) {
                      const txt = (el.innerText || '').toLowerCase();
                      const meta = styleText(el);
                      if (aliases.some(a => txt.includes(a) || meta.includes(a))) {
                        if (looksGreen(el)) return true;
                      }
                    }
                    return false;
                  }

                  const green = [];
                  for (const [name, aliases] of Object.entries(groups)) {
                    if (labelIsGreen(aliases)) green.push(name);
                  }

                  // Text fallback for layouts that render clear match labels without visible CSS context.
                  const fallbackPatterns = {
                    skills: ['skills match', 'skill match', 'skills matched'],
                    experience: ['experience match', 'experience matched', 'exp match'],
                    location: ['location match', 'location matched', 'loc match'],
                    early_applicant: ['early applicant']
                  };
                  for (const [name, patterns] of Object.entries(fallbackPatterns)) {
                    if (!green.includes(name) && patterns.some(p => cardText.includes(p))) {
                      green.push(name);
                    }
                  }

                  return {
                    green_flags: Array.from(new Set(green)),
                    green_count: Array.from(new Set(green)).length,
                    all_green: Array.from(new Set(green)).length >= 4,
                    raw_signal_text: cardText.slice(0, 1000)
                  };
                }
                """
            )
            return signals or empty
        except Exception:
            return empty

    keywords = config.get("search_keywords", [])
    default_pages = int(config.get("default_pages_per_keyword", 1))
    deep_pages = int(config.get("deep_search_pages", 3))
    deep_keywords = [k.lower().strip() for k in config.get("deep_search_keywords", [])]

    # Adaptive search increases page depth when the agent must find at least
    # 35 relevant applications. This creates a larger candidate pool without
    # applying to irrelevant jobs.
    adaptive_enabled = bool(config.get("adaptive_search_enabled", True))
    minimum_daily_applications = int(config.get("minimum_daily_applications", 35))
    adaptive_deep_pages = int(config.get("adaptive_deep_pages", 5))
    adaptive_default_pages = int(config.get("adaptive_default_pages", 2))

    def pages_for_keyword(keyword: str) -> int:
        kw_lower = keyword.lower().strip()
        if kw_lower in deep_keywords:
            pages = deep_pages
            if adaptive_enabled and minimum_daily_applications >= 35:
                pages = max(pages, adaptive_deep_pages)
            return pages
        pages = default_pages
        if adaptive_enabled and minimum_daily_applications >= 35:
            pages = max(pages, adaptive_default_pages)
        return pages

    def build_search_url(keyword: str, page_no: int) -> str:
        """Build a Naukri search URL.

        Important: do not add sortBy=date. If sortBy is omitted, Naukri keeps
        its default Recommended/Relevance sort while still applying jobAge=1.
        Page 1 uses /<keyword>-jobs, later pages use /<keyword>-jobs-2, etc.
        """
        query = keyword.replace(" ", "%20")
        if page_no <= 1:
            return f"https://www.naukri.com/{query}-jobs?k={query}&jobAge={job_age}"
        return f"https://www.naukri.com/{query}-jobs-{page_no}?k={query}&jobAge={job_age}"

    for kw in keywords:
        max_pages = pages_for_keyword(kw)
        print(f"Searching for jobs with keyword: {kw}")
        print(f"  Sort mode: Recommended/Relevance (sortBy not passed)")
        print(f"  Job age filter: last {job_age} day(s)")
        print(f"  Pages to scan for this keyword: {max_pages}")

        for page_no in range(1, max_pages + 1):
            search_url = build_search_url(kw, page_no)
            print(f"  Opening page {page_no}/{max_pages}: {search_url}")
            await page.goto(search_url, wait_until="domcontentloaded", timeout=60000)
            await page.wait_for_timeout(int(config.get("search_page_wait_ms", 1800)))

            print(f"  Page title: {await page.title()}")
            print(f"  Current URL: {page.url}")

            # Debug files are expensive. Keep disabled by default for speed.
            if bool(config.get("debug_mode", False)):
                safe_kw = re.sub(r"[^A-Za-z0-9_-]+", "_", kw)
                await page.screenshot(path=f"debug_{safe_kw}_page_{page_no}.png", full_page=True)
                Path(f"debug_{safe_kw}_page_{page_no}.html").write_text(await page.content(), encoding="utf-8")

            scroll_rounds = int(config.get("search_scroll_rounds", 3))
            scroll_wait_ms = int(config.get("search_scroll_wait_ms", 600))
            for _ in range(scroll_rounds):
                await page.mouse.wheel(0, 2500)
                await page.wait_for_timeout(scroll_wait_ms)

            cards = []
            used_selector = None
            for sel in card_selectors:
                found = await page.query_selector_all(sel)
                if found:
                    cards = found
                    used_selector = sel
                    break

            print(f"  Found {len(cards)} job cards using selector: {used_selector}")

            # Fallback: collect title links directly if card wrapper selector is still not found.
            if not cards:
                links = await page.query_selector_all("a[href*='job-listings']")
                print(f"  Fallback title links found: {len(links)}")
                for link in links:
                    title = (await link.inner_text()).strip()
                    job_url = await link.get_attribute("href")
                    if job_url and job_url.startswith("/"):
                        job_url = "https://www.naukri.com" + job_url
                    if title and job_url:
                        job_summaries.append({
                            "keyword": kw,
                            "search_page": page_no,
                            "title": title,
                            "company": "",
                            "location": "",
                            "experience": "",
                            "posted": "",
                            "url": job_url,
                        })
                # If a deeper page has no jobs, stop scanning further pages for this keyword.
                if page_no > 1 and not links:
                    print(f"  No results found on page {page_no}; stopping this keyword.")
                    break
                continue

            for card in cards:
                title = await first_text(card, title_selectors)
                company = await first_text(card, company_selectors)
                location = await first_text(card, location_selectors)
                exp = await first_text(card, exp_selectors)
                posted = await first_text(card, posted_selectors)
                job_url = await first_attr(card, title_selectors, "href")
                if job_url and job_url.startswith("/"):
                    job_url = "https://www.naukri.com" + job_url
                if not title and not job_url:
                    continue
                match_signals = await extract_naukri_match_flags(card)
                job_summaries.append({
                    "keyword": kw,
                    "search_page": page_no,
                    "title": title,
                    "company": company,
                    "location": location,
                    "experience": exp,
                    "posted": posted,
                    "url": job_url,
                    "naukri_green_flags": ", ".join(match_signals.get("green_flags", [])),
                    "naukri_green_count": int(match_signals.get("green_count", 0) or 0),
                    "naukri_all_green": bool(match_signals.get("all_green", False)),
                    "naukri_signal_text": match_signals.get("raw_signal_text", ""),
                })
    return job_summaries


def save_external_apply_job(job_summary: Dict, reason: str, external_report: Path, external_url: Optional[str] = None):
    """Append ONLY external/company-site apply jobs into external_apply_jobs.xlsx.

    This report should not contain normal Naukri manual/question jobs.
    We save the original Naukri URL as the main URL so you can open/apply later yourself.
    """
    row = {
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "title": job_summary.get("title", ""),
        "company": job_summary.get("company", ""),
        "location": job_summary.get("location", ""),
        "experience": job_summary.get("experience", ""),
        "posted": job_summary.get("posted", ""),
        "keyword": job_summary.get("keyword", ""),
        "naukri_url": job_summary.get("url", ""),
        "external_reference_url": external_url or job_summary.get("url", ""),
        "reason": reason,
        "category": "external_apply",
    }

    append_dataframe_to_excel(
        external_report,
        pd.DataFrame([row]),
        dedupe_cols=["naukri_url"],
        label="external apply report",
    )


def save_naukri_manual_job(job_summary: Dict, reason: str, manual_report: Path):
    """Append Naukri jobs needing manual action into a separate file.

    This keeps external_apply_jobs.xlsx clean and external-only.
    """
    row = {
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "title": job_summary.get("title", ""),
        "company": job_summary.get("company", ""),
        "location": job_summary.get("location", ""),
        "experience": job_summary.get("experience", ""),
        "posted": job_summary.get("posted", ""),
        "keyword": job_summary.get("keyword", ""),
        "naukri_url": job_summary.get("url", ""),
        "reason": reason,
        "category": "naukri_manual",
    }

    append_dataframe_to_excel(
        manual_report,
        pd.DataFrame([row]),
        dedupe_cols=["naukri_url", "reason"],
        label="Naukri manual jobs report",
    )


async def is_external_url(url: str) -> bool:
    """Return True if the given URL is outside Naukri."""
    if not url:
        return False
    lower = url.lower()
    return lower.startswith("http") and "naukri.com" not in lower


async def get_apply_button_context(apply_btn) -> Dict[str, str]:
    """Read button/link text and nearby DOM text before clicking Apply.

    This is important for Naukri jobs that show an "Apply on company site"
    type button. Clicking those can still be counted by Naukri as one apply
    attempt, so we detect them before clicking and save the Naukri job URL
    for manual review.
    """
    context = {
        "text": "",
        "aria_label": "",
        "title": "",
        "href": "",
        "nearby_text": "",
        "outer_html": "",
    }
    try:
        context["text"] = (await apply_btn.inner_text()) or ""
    except Exception:
        pass
    try:
        context["aria_label"] = (await apply_btn.get_attribute("aria-label")) or ""
    except Exception:
        pass
    try:
        context["title"] = (await apply_btn.get_attribute("title")) or ""
    except Exception:
        pass
    try:
        context["href"] = (await apply_btn.get_attribute("href")) or ""
    except Exception:
        pass
    try:
        context["nearby_text"] = await apply_btn.evaluate(
            """(el) => {
                const parent = el.closest('section, div, article, main') || el.parentElement;
                return parent ? parent.innerText.slice(0, 1200) : '';
            }"""
        ) or ""
    except Exception:
        pass
    try:
        context["outer_html"] = await apply_btn.evaluate("(el) => el.outerHTML.slice(0, 1200)") or ""
    except Exception:
        pass
    return context


def looks_like_external_apply(context: Dict[str, str]) -> bool:
    """Return True when the apply control clearly says it is external/company-site.

    This is deliberately conservative. It only blocks auto-click when Naukri UI
    text strongly suggests that clicking will leave Naukri.
    """
    combined = " ".join(str(v) for v in context.values()).lower()
    combined = re.sub(r"\s+", " ", combined)

    external_phrases = [
        "apply on company site",
        "apply on company website",
        "apply on company career",
        "apply on employer site",
        "apply on employer website",
        "company site",
        "company website",
        "employer website",
        "employer site",
        "company career site",
        "career website",
        "redirecting to company",
        "redirect to company",
        "external apply",
        "external application",
        "third party",
        "workday",
        "greenhouse",
        "lever.co",
        "successfactors",
        "myworkdayjobs",
        "taleo",
        "icims",
        "smartrecruiters",
    ]
    return any(phrase in combined for phrase in external_phrases)



def get_naukri_credentials(config: Dict) -> Tuple[str, str]:
    """Read Naukri credentials from config.json using flexible key names.

    Supported examples:
      "username"
      "password"
      "Email ID / Username"
      "Password"
      "naukri_username"
      "naukri_password"
      "login": {"username": "...", "password": "..."}
    """

    def normalize_key(key: str) -> str:
        return re.sub(r"[^a-z0-9]+", "", str(key).lower())

    # Create case/space/symbol-insensitive lookup.
    flat_lookup = {normalize_key(k): v for k, v in config.items()}

    login_cfg = config.get("login", {}) if isinstance(config.get("login", {}), dict) else {}
    login_lookup = {normalize_key(k): v for k, v in login_cfg.items()}

    profile_cfg = config.get("profile", {}) if isinstance(config.get("profile", {}), dict) else {}
    profile_lookup_local = {normalize_key(k): v for k, v in profile_cfg.items()}

    username = (
        config.get("username")
        or config.get("Username")
        or config.get("Email ID / Username")
        or config.get("Email ID")
        or config.get("email_id")
        or config.get("naukri_username")
        or config.get("naukri_email")
        or config.get("email")
        or flat_lookup.get("emailidusername")
        or flat_lookup.get("emailid")
        or flat_lookup.get("username")
        or flat_lookup.get("naukriusername")
        or flat_lookup.get("naukriemail")
        or flat_lookup.get("email")
        or login_cfg.get("username")
        or login_cfg.get("email")
        or login_lookup.get("username")
        or login_lookup.get("email")
        or profile_cfg.get("Email")
        or profile_cfg.get("email")
        or profile_lookup_local.get("email")
        or ""
    )

    password = (
        config.get("password")
        or config.get("Password")
        or config.get("Naukri Password")
        or config.get("naukri_password")
        or flat_lookup.get("password")
        or flat_lookup.get("naukripassword")
        or login_cfg.get("password")
        or login_cfg.get("Password")
        or login_lookup.get("password")
        or ""
    )

    return str(username).strip(), str(password).strip()



def read_resume_text(resume_path: Optional[str], config: Dict) -> str:
    """Read resume text for scoring.

    For PDF resumes, install pypdf:
        pip install pypdf

    If the PDF reader is not available, the script falls back to profile values
    from config.json, so scoring still works.
    """
    profile_text = " ".join(str(v) for v in config.get("profile", {}).values())
    if not resume_path or not os.path.exists(resume_path):
        print("Resume file not found for scoring. Falling back to config profile text.")
        return profile_text

    suffix = Path(resume_path).suffix.lower()
    try:
        if suffix == ".pdf":
            from pypdf import PdfReader  # type: ignore
            reader = PdfReader(resume_path)
            text = "\n".join((page.extract_text() or "") for page in reader.pages)
            return (text + "\n" + profile_text).strip()
        elif suffix in [".txt", ".md"]:
            return Path(resume_path).read_text(encoding="utf-8", errors="ignore") + "\n" + profile_text
        else:
            print("Resume format is not PDF/TXT. Falling back to config profile text.")
            return profile_text
    except Exception as e:
        print(f"Could not read resume for scoring ({type(e).__name__}: {e}). Falling back to config profile text.")
        return profile_text


def default_priority_skills() -> List[str]:
    """Default DevOps/cloud skills used for scoring jobs against your profile."""
    return [
        "devops", "sre", "site reliability", "platform engineering", "cloud engineer",
        "aws", "azure", "gcp", "terraform", "terragrunt", "cloudformation", "bicep",
        "kubernetes", "eks", "aks", "docker", "helm", "openshift",
        "jenkins", "gitlab", "github actions", "azure devops", "ci/cd", "cicd",
        "ansible", "python", "powershell", "bash", "linux",
        "prometheus", "grafana", "loki", "elk", "datadog", "cloudwatch",
        "iam", "vpc", "rds", "lambda", "s3", "ecr", "ecs", "security", "cost optimization"
    ]


def parse_user_experience_years(config_or_profile: Dict) -> float:
    """Extract user total experience as a float, defaulting to 5.1.

    Preferred config key:
        "total_experience_years": 5.1

    Fallback: profile values such as "5.1 years" or "5 years".
    """
    if "total_experience_years" in config_or_profile:
        try:
            return float(config_or_profile.get("total_experience_years"))
        except Exception:
            pass

    profile = config_or_profile.get("profile", config_or_profile)
    raw = " ".join(str(v) for k, v in profile.items() if "experience" in k.lower() or "exp" in k.lower())
    match = re.search(r"\d+(?:\.\d+)?", raw)
    return float(match.group(0)) if match else 5.1


def parse_job_experience_range(job_exp: str) -> Optional[Tuple[float, float]]:
    """Parse Naukri experience labels like '3-8 Yrs', '5 to 10 years', '5+ Yrs'."""
    text = (job_exp or "").lower().replace("yrs", "years").replace("yr", "years")
    if any(term in text for term in ["fresher", "freshers", "intern", "trainee"]):
        return (0.0, 1.0)
    nums = [float(n) for n in re.findall(r"\d+(?:\.\d+)?", text)]
    if not nums:
        return None
    if len(nums) == 1:
        # '5+ years' or '5 years' normally means minimum 5.
        if "+" in text or "plus" in text:
            return (nums[0], nums[0] + 5.0)
        return (max(0.0, nums[0] - 1.0), nums[0] + 2.0)
    return (min(nums[0], nums[1]), max(nums[0], nums[1]))


def experience_fit_score(job_exp: str, user_years: float) -> int:
    """Score whether the job experience range fits the user's total experience.

    For 5.1 years:
      - 3-7, 4-8, 5-10 => high
      - 2-5 or 6-9 => acceptable/borderline
      - 0-2 or 8-12 => low/negative
    """
    rng = parse_job_experience_range(job_exp)
    if not rng:
        return 4
    min_y, max_y = rng

    if min_y <= user_years <= max_y:
        return 25
    if user_years < min_y:
        gap = min_y - user_years
        if gap <= 0.5:
            return 12
        if gap <= 1.0:
            return 5
        return -25
    if user_years > max_y:
        gap = user_years - max_y
        if gap <= 0.5:
            return 12
        if gap <= 1.5:
            return 4
        return -22
    return -10


def is_experience_reasonable(job_exp: str, user_years: float) -> bool:
    """Hard gate to avoid wasting daily applies on poor experience matches."""
    rng = parse_job_experience_range(job_exp)
    if not rng:
        return True
    min_y, max_y = rng
    return (min_y <= user_years + 1.0) and (max_y >= user_years - 1.0)


def normalize_title_for_match(title: str) -> str:
    """Normalize job title for stable must-apply title matching."""
    title = (title or "").lower()
    title = re.sub(r"[^a-z0-9]+", " ", title)
    return re.sub(r"\s+", " ", title).strip()


def is_must_apply_job(job_summary: Dict, config: Dict) -> Tuple[bool, str]:
    """Identify high-priority jobs that should not be missed.

    Use case: if the job heading matches DevOps Engineer / Senior DevOps Engineer
    and the experience range fits the user's experience, mark it as must apply.

    This is still safe with the existing external-apply protection: external/company-site
    jobs are saved to Excel without clicking Apply.
    """
    if not bool(config.get("must_apply_heading_enabled", True)):
        return False, "must apply heading rule disabled"

    title = normalize_title_for_match(job_summary.get("title", ""))
    job_exp = job_summary.get("experience", "")
    user_years = parse_user_experience_years(config)

    must_titles = config.get("must_apply_titles") or [
        "devops engineer",
        "senior devops engineer",
        "sr devops engineer",
        "devops sre",
        "devops cloud engineer",
    ]

    matched_title = None
    for required_title in must_titles:
        required_title_norm = normalize_title_for_match(required_title)
        # Match full phrase inside title. This catches examples like
        # "Senior DevOps Engineer - AWS/Terraform".
        if required_title_norm and required_title_norm in title:
            matched_title = required_title
            break

    if not matched_title:
        return False, "title not in must-apply title list"

    rng = parse_job_experience_range(job_exp)
    if not rng:
        # If title is a direct match but Naukri did not provide experience, keep it as must apply.
        return True, f"must apply title match: {matched_title}; experience not found"

    min_y, max_y = rng
    tolerance = float(config.get("must_apply_experience_tolerance_years", 0.3))

    # For 5.1 years, treat 3-5, 4-8, 5-10, 5+ as valid enough.
    exp_fits = (min_y <= user_years + tolerance) and (max_y >= user_years - tolerance)

    if exp_fits:
        return True, f"must apply title match: {matched_title}; exp {job_exp} fits user exp {user_years}"

    return False, f"title matched {matched_title}, but exp {job_exp} does not fit user exp {user_years}"


def posted_freshness_score(posted: str) -> int:
    """Score jobs by freshness. Higher = newer."""
    p = (posted or "").lower()
    if any(x in p for x in ["just", "few", "hour", "today"]):
        return 15
    if "1 day" in p or "day ago" in p:
        return 10
    if "2 day" in p:
        return 4
    return 6  # jobAge=1 already filters to recent jobs; keep neutral score




def location_score(location: str, preferred_location: str, location_priority: Optional[List[str]] = None) -> Tuple[int, str]:
    """Soft-score preferred locations without making them mandatory.

    This is intentionally a bonus only. A very strong matching job should still
    rank well even if it is outside the preferred cities. The bonus simply helps
    break ties between similar high-score jobs.
    """
    loc = (location or "").lower()
    pref = (preferred_location or "any").lower()
    priority = [str(x).strip().lower() for x in (location_priority or []) if str(x).strip()]

    score = 0
    reasons = []

    # Remote/hybrid stays useful, but should not dominate skill/experience match.
    if "remote" in loc:
        score += 8
        reasons.append("remote")
    elif "hybrid" in loc:
        score += 6
        reasons.append("hybrid")

    # User's explicit Preferred Location from profile.
    if pref not in ["any", "pan india", "all", ""]:
        preferred_parts = [x.strip().lower() for x in re.split(r"[,/|]", pref) if x.strip()]
        if any(part in loc for part in preferred_parts):
            score += 6
            reasons.append("preferred location")

    # Soft priority list: Noida, Delhi, Gurgaon, Pune etc.
    # Earlier entries get slightly higher bonus.
    for idx, city in enumerate(priority):
        aliases = {
            "gurgaon": ["gurgaon", "gurugram"],
            "delhi": ["delhi", "delhi ncr", "ncr"],
            "noida": ["noida", "greater noida"],
            "pune": ["pune"],
        }.get(city, [city])
        if any(alias in loc for alias in aliases):
            bonus = max(3, 10 - idx * 2)  # first city 10, second 8, third 6, fourth 4
            score += bonus
            reasons.append(f"priority location: {city}")
            break

    # If user is open to Any and no city matches, keep neutral instead of penalty.
    if pref in ["any", "pan india", "all", ""] and not reasons:
        score += 2
        reasons.append("location neutral")

    return min(score, 14), ", ".join(reasons) or "no location bonus"


def score_job(job_summary: Dict, job_description: str, resume_text: str, config: Dict) -> Dict:
    """Return a score dict for a job.

    Score logic:
      - Skill match between resume/config priority skills and title/JD
      - Title match for DevOps/SRE/Cloud/Platform roles
      - Freshness from posted label
      - Experience fit against user's years
      - Location preference
      - Negative penalty for fresher/intern/support-only/non-DevOps jobs
    """
    profile = config.get("profile", {})
    user_years = parse_user_experience_years(config)
    preferred_location = profile.get("Preferred Location", "Any")
    location_priority = config.get("location_priority", ["noida", "delhi", "gurgaon", "pune"])
    must_apply, must_apply_reason = is_must_apply_job(job_summary, config)

    # New v10 rule: if Naukri itself shows all four green fit signals
    # (skills, experience, location, early applicant), treat it as must apply.
    naukri_green_count = int(job_summary.get("naukri_green_count", 0) or 0)
    naukri_all_green = bool(job_summary.get("naukri_all_green", False)) or naukri_green_count >= 4
    if bool(config.get("naukri_green_must_apply_enabled", True)) and naukri_all_green:
        must_apply = True
        must_apply_reason = (
            "Naukri all-green match: skills + experience + location + early applicant"
        )

    text = " ".join([
        job_summary.get("title", ""),
        job_summary.get("company", ""),
        job_summary.get("location", ""),
        job_summary.get("experience", ""),
        job_summary.get("keyword", ""),
        job_description or "",
    ]).lower()
    title = (job_summary.get("title", "") or "").lower()

    configured_skills = config.get("priority_skills") or default_priority_skills()
    matched_skills = []
    for skill in configured_skills:
        if skill.lower() in text:
            matched_skills.append(skill)

    # Extra weight when the same skills appear in your resume/profile.
    resume_lower = (resume_text or "").lower()
    resume_backed_matches = [s for s in matched_skills if s.lower() in resume_lower]

    score = 0
    score += min(len(matched_skills) * 3, 45)
    score += min(len(resume_backed_matches) * 2, 25)

    title_good_terms = ["devops", "sre", "site reliability", "platform", "cloud", "infrastructure", "iac"]
    if any(term in title for term in title_good_terms):
        score += 22

    senior_terms = ["senior", "sr", "lead", "principal"]
    if any(term in title for term in senior_terms):
        score += 8

    score += posted_freshness_score(job_summary.get("posted", ""))
    exp_score = experience_fit_score(job_summary.get("experience", ""), user_years)
    score += exp_score
    if not is_experience_reasonable(job_summary.get("experience", ""), user_years):
        score -= 35
    loc_score, loc_reason = location_score(job_summary.get("location", ""), str(preferred_location), location_priority)
    score += loc_score

    negative_terms = [
        "fresher", "intern", "trainee", "desktop support", "helpdesk", "service desk",
        "technical support", "sales", "marketing", "recruiter", "hr", "faculty", "trainer",
        "customer support", "bpo", "business development", "salesforce developer",
        "java developer", "frontend developer", "front end developer", "full stack developer",
        "android developer", "ios developer", "php developer", "qa tester", "manual tester"
    ]
    penalties = [term for term in negative_terms if term in text]
    score -= len(penalties) * 20

    relevant_title_terms = [
        "devops", "sre", "site reliability", "cloud engineer", "cloud infrastructure",
        "platform", "infrastructure", "iac", "terraform", "kubernetes", "aws", "azure"
    ]
    hard_reject = False
    hard_reject_reason = ""
    if not any(term in title for term in relevant_title_terms) and not naukri_all_green:
        # If the heading itself is not DevOps/Cloud/SRE/Platform aligned, do not let
        # generic JD keywords accidentally push it into auto-apply.
        hard_reject = True
        hard_reject_reason = "title is not DevOps/Cloud/SRE/Platform aligned"
        score = min(score, int(config.get("hard_reject_score_cap", 30)))

    # Must-apply jobs should not be lost due to missing skills in JD text or low parser score.
    # We boost them to the top, but still keep normal external/company-site safety checks later.
    if must_apply:
        score = max(score, int(config.get("must_apply_score", 100)))

    # Keep score in a clean 0-100 range.
    score = max(0, min(100, score))

    reason = []
    if matched_skills:
        reason.append("skills: " + ", ".join(matched_skills[:8]))
    if any(term in title for term in title_good_terms):
        reason.append("title aligned")
    reason.append(f"user exp: {user_years} years")
    reason.append(f"experience fit score: {exp_score}")
    reason.append(f"freshness score: {posted_freshness_score(job_summary.get('posted', ''))}")
    reason.append(f"location bonus: {loc_score} ({loc_reason})")
    if penalties:
        reason.append("penalty: " + ", ".join(penalties))
    if naukri_all_green:
        reason.append("Naukri 4/4 green signals")
    elif naukri_green_count:
        reason.append(f"Naukri green signals: {naukri_green_count}/4")
    if hard_reject:
        reason.append("hard reject: " + hard_reject_reason)
    if must_apply:
        reason.insert(0, "MUST APPLY: " + must_apply_reason)

    return {
        "score": score,
        "must_apply": must_apply,
        "must_apply_reason": must_apply_reason,
        "naukri_green_flags": job_summary.get("naukri_green_flags", ""),
        "naukri_green_count": naukri_green_count,
        "naukri_all_green": naukri_all_green,
        "matched_skills": ", ".join(matched_skills[:12]),
        "score_reason": " | ".join(reason),
        "experience_reasonable": is_experience_reasonable(job_summary.get("experience", ""), user_years),
        "hard_reject": hard_reject,
        "hard_reject_reason": hard_reject_reason,
        "location_score": loc_score,
        "location_reason": loc_reason,
    }


def save_priority_report(ranked_jobs: List[Dict], report_path: Path):
    """Append ranked jobs into Excel for review."""
    run_timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    run_id = datetime.now().strftime("%Y%m%d_%H%M%S")

    rows = []
    for idx, job in enumerate(ranked_jobs, start=1):
        rows.append({
            "run_timestamp": run_timestamp,
            "run_id": run_id,
            "rank_in_run": idx,
            "score": job.get("score", 0),
            "must_apply": job.get("must_apply", False),
            "must_apply_reason": job.get("must_apply_reason", ""),
            "naukri_green_count": job.get("naukri_green_count", ""),
            "naukri_green_flags": job.get("naukri_green_flags", ""),
            "naukri_all_green": job.get("naukri_all_green", ""),
            "hard_reject": job.get("hard_reject", ""),
            "hard_reject_reason": job.get("hard_reject_reason", ""),
            "title": job.get("title", ""),
            "company": job.get("company", ""),
            "location": job.get("location", ""),
            "experience": job.get("experience", ""),
            "posted": job.get("posted", ""),
            "keyword": job.get("keyword", ""),
            "matched_skills": job.get("matched_skills", ""),
            "score_reason": job.get("score_reason", ""),
            "experience_reasonable": job.get("experience_reasonable", ""),
            "location_score": job.get("location_score", ""),
            "location_reason": job.get("location_reason", ""),
            "url": job.get("url", ""),
        })

    dedupe = ["url", "run_id"] if os.getenv("DEDUPE_PRIORITY_REPORT", "false").lower() != "true" else ["url"]
    append_dataframe_to_excel(
        report_path,
        pd.DataFrame(rows),
        dedupe_cols=dedupe,
        label="priority ranking report",
    )


def is_relevant_job(job_summary: Dict, resume_keywords: List[str]) -> bool:
    """Quick heuristic to determine if a job is relevant.

    You can replace this logic with a call to an LLM that compares the
    full job description against your resume.  For a simple filter, we
    check if any of the required resume keywords appear in the job title
    or experience fields.
    """
    title = job_summary.get("title", "").lower()
    exp = job_summary.get("experience", "").lower()
    for kw in resume_keywords:
        if kw.lower() in title or kw.lower() in exp:
            return True
    return False


async def extract_job_description(page: Page) -> str:
    """Extract the full job description from the currently open job page.

    Naukri pages change their HTML often. Do NOT wait for a generic iframe,
    because Naukri/ads add hidden tracking iframes that are not job descriptions.
    This function waits briefly for real JD containers, then falls back to body text
    so one bad page does not crash the full run.
    """
    selectors = [
        "section.jd-container",
        "div.jd-container",
        "div.styles_jd-container__",
        "div[class*='jd-container']",
        "div[class*='job-desc']",
        "div[class*='description']",
        "div[class*='descrip']",
        "section[class*='description']",
        "main",
    ]

    # Wait only for real page content, not hidden ad iframes.
    try:
        await page.wait_for_selector(", ".join(selectors), timeout=10000, state="attached")
    except Exception:
        print("    Warning: job description container not found quickly; using page body fallback.")

    for sel in selectors:
        try:
            el = await page.query_selector(sel)
            if el:
                text = (await el.inner_text()).strip()
                if len(text) > 80:
                    return text
        except Exception:
            continue

    # Final fallback: full body text.
    try:
        body = await page.locator("body").inner_text(timeout=5000)
        return body.strip()
    except Exception:
        return ""


def normalize_question_text(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").strip())


def profile_lookup(config: Dict, possible_keys: List[str], default: str = "") -> str:
    profile = config.get("profile", {})
    lower_map = {str(k).lower(): str(v) for k, v in profile.items()}
    for key in possible_keys:
        key_l = key.lower()
        for existing_key, value in lower_map.items():
            if key_l in existing_key:
                return value
    return default


def skill_experience_answer(skill: str, config: Dict) -> str:
    profile = config.get("profile", {})
    skill_l = skill.lower()
    for key, value in profile.items():
        k = str(key).lower()
        if "experience" in k and skill_l in k:
            return str(value)
    years = parse_user_experience_years(config)
    default_skill_years = {
        "aws": "5 years", "azure": "5 years", "gcp": "1 year",
        "terraform": "5 years", "kubernetes": "4 years", "docker": "4 years",
        "ansible": "4 years", "jenkins": "4 years", "gitlab": "4 years",
        "python": "5 years", "powershell": "5 years", "linux": "5 years",
        "prometheus": "4 years", "grafana": "4 years", "devops": f"{years} years",
        "cloud": f"{years} years", "ci/cd": "5 years", "cicd": "5 years"
    }
    return default_skill_years.get(skill_l, f"{years} years")



def _norm_for_match(value: str) -> str:
    return re.sub(r"[^a-z0-9+.#/ ]+", " ", str(value or "").lower()).strip()


def _token_set(value: str) -> set:
    stop = {"what", "is", "are", "your", "you", "have", "having", "the", "in", "of", "for", "with", "and", "or", "please", "enter", "mention", "select", "do", "does", "how", "many", "years", "year", "experience", "exp"}
    return {t for t in re.split(r"\s+", _norm_for_match(value)) if t and t not in stop}


def _similarity(a: str, b: str) -> float:
    a_n, b_n = _norm_for_match(a), _norm_for_match(b)
    if not a_n or not b_n:
        return 0.0
    ta, tb = _token_set(a_n), _token_set(b_n)
    token_score = (len(ta & tb) / max(1, len(ta | tb))) if (ta or tb) else 0.0
    seq_score = SequenceMatcher(None, a_n, b_n).ratio()
    return max(token_score, seq_score * 0.75)


def _profile_best_answer(question: str, config: Dict, min_score: float = 0.42) -> Optional[str]:
    """Fuzzy match a Naukri question against config['profile'] keys.

    This makes the agent tolerant when Naukri words are here and there, e.g.
    "Current annual compensation", "present CTC", "NP", "joining time", etc.
    """
    profile = config.get("profile", {}) or {}
    q = _norm_for_match(question)
    best_key, best_val, best_score = None, None, 0.0

    aliases = {
        "notice period": ["notice period", "np", "joining time", "available to join", "when can you join", "days to join"],
        "current salary": ["current ctc", "current salary", "present ctc", "present salary", "current compensation", "current annual compensation"],
        "expected salary": ["expected ctc", "expected salary", "salary expectation", "expected compensation", "expected annual compensation"],
        "current location": ["current location", "present location", "where are you located", "city"],
        "preferred location": ["preferred location", "work location", "preferred city"],
        "phone": ["phone", "mobile", "contact number"],
        "email": ["email", "mail id", "email id"],
        "full name": ["full name", "candidate name", "name"],
        "linkedin profile": ["linkedin", "linkedin profile", "profile link"],
    }

    for profile_key, profile_val in profile.items():
        candidates = [profile_key]
        lk = profile_key.lower()
        for canonical, words in aliases.items():
            if canonical in lk:
                candidates.extend(words)
        for c in candidates:
            score = _similarity(q, c)
            if score > best_score:
                best_key, best_val, best_score = profile_key, profile_val, score

    if best_score >= min_score and best_val not in [None, ""]:
        return str(best_val)
    return None


def _yes_no_answer(question: str, config: Dict) -> Optional[str]:
    q = _norm_for_match(question)
    positive_patterns = [
        "willing to relocate", "open to relocate", "relocate", "hybrid", "work from office",
        "comfortable with night shift", "rotational shift", "background verification", "can join",
        "serving notice", "official notice", "authorized to work", "work in india"
    ]
    negative_patterns = ["immediate joiner", "join immediately"]
    if any(p in q for p in negative_patterns):
        return "No"
    if any(p in q for p in positive_patterns):
        return "Yes"
    return None


def generate_answer_for_question(question_text: str, config: Dict, resume_text: str = "", job_description: str = "") -> str:
    """Smarter local answer generator using fuzzy matching + config + resume.

    It intentionally avoids sending personal data to any external AI API. It handles
    messy wording, abbreviations, and reordered words on Naukri forms.
    """
    q_original = normalize_question_text(question_text)
    q = _norm_for_match(q_original)
    profile = config.get("profile", {}) or {}
    total_exp = parse_user_experience_years(config)

    # 1) First try direct/fuzzy config match. This catches many wording variations.
    fuzzy = _profile_best_answer(q_original, config)
    if fuzzy:
        return fuzzy

    # 2) Common identity/contact fallbacks.
    if any(x in q for x in ["full name", "candidate name", " name "]):
        return profile_lookup(config, ["full name", "name"], "")
    if "email" in q or "mail id" in q:
        return profile_lookup(config, ["email"], config.get("username", ""))
    if any(x in q for x in ["phone", "mobile", "contact number"]):
        return profile_lookup(config, ["phone", "mobile", "contact"], "")

    # 3) Salary / notice / location.
    if any(x in q for x in ["current ctc", "current salary", "present ctc", "present salary", "current compensation"]):
        return profile_lookup(config, ["current salary", "current ctc"], "13 LPA")
    if any(x in q for x in ["expected ctc", "expected salary", "salary expectation", "expected compensation"]):
        return profile_lookup(config, ["expected salary", "expected ctc"], "21-24 LPA")
    if any(x in q for x in ["notice", "joining", "available to join", "np"]):
        return profile_lookup(config, ["notice period"], "Serving Notice Period")
    if "current location" in q or "present location" in q:
        return profile_lookup(config, ["current location"], "Noida")
    if "preferred location" in q or "work location" in q:
        return profile_lookup(config, ["preferred location"], "Any")

    # 4) Yes/No.
    yn = _yes_no_answer(q_original, config)
    if yn:
        return yn

    # 5) Total experience.
    if any(x in q for x in ["total experience", "overall experience", "years of experience", "total exp"]):
        return f"{total_exp} years"

    # 6) Skill-specific questions. Add aliases freely as you see new forms.
    skill_aliases = {
        "aws": ["aws", "amazon web services", "ec2", "s3", "iam", "eks", "lambda", "cloudwatch"],
        "azure": ["azure", "microsoft azure", "aks", "azure devops", "entra", "aad"],
        "gcp": ["gcp", "google cloud"],
        "terraform": ["terraform", "iac", "infrastructure as code", "terragrunt"],
        "kubernetes": ["kubernetes", "k8s", "eks", "aks", "helm"],
        "docker": ["docker", "container", "containers"],
        "jenkins": ["jenkins"],
        "gitlab": ["gitlab", "gitlab ci"],
        "github actions": ["github actions", "github workflow"],
        "ansible": ["ansible"],
        "python": ["python"],
        "powershell": ["powershell", "power shell"],
        "linux": ["linux", "unix"],
        "prometheus": ["prometheus"],
        "grafana": ["grafana"],
        "ci/cd": ["ci/cd", "cicd", "pipeline", "pipelines", "deployment pipeline"],
        "monitoring tools": ["monitoring", "observability", "logging", "alerting"],
    }
    for skill, aliases in skill_aliases.items():
        if any(alias in q for alias in aliases):
            if any(x in q for x in ["how many", "year", "experience", "exp"]):
                return skill_experience_answer(skill, config)
            return "Yes"

    # 7) Descriptive answers.
    if any(x in q for x in ["why are you suitable", "why should", "summary", "brief", "describe", "about yourself", "profile summary", "relevant experience"]):
        return (
            f"I have {total_exp} years of DevOps and Cloud experience across AWS, Azure, Terraform, Kubernetes, Docker, "
            "CI/CD, Jenkins/GitLab, Linux, monitoring with Prometheus/Grafana, and automation using Python/PowerShell. "
            "I have worked on infrastructure provisioning, production deployments, observability, cost optimization, "
            "and cloud operations, which aligns well with this role."
        )

    if any(x in q for x in ["reason for change", "why looking", "job change", "change reason"]):
        return "I am looking for a stronger DevOps/Cloud role with more ownership, automation, cloud infrastructure, and platform engineering responsibilities."

    # 8) Last fallback: use a compact role-aligned answer instead of leaving blank.
    return (
        f"I have {total_exp} years of experience in DevOps, Cloud, Terraform, Kubernetes, CI/CD, Linux, monitoring, and automation. "
        "My experience is aligned with the responsibilities mentioned in the job description."
    )


async def visible_text_near_element(element) -> str:
    """Best-effort question text discovery around input/textarea/select/radio."""
    try:
        txt = await element.evaluate("""
        (el) => {
          const aria = el.getAttribute('aria-label') || '';
          const ph = el.getAttribute('placeholder') || '';
          const name = el.getAttribute('name') || '';
          const id = el.getAttribute('id') || '';
          let label = '';
          if (id) {
            const lab = document.querySelector(`label[for='${CSS.escape(id)}']`);
            if (lab) label = lab.innerText || '';
          }
          const parentText = el.closest('li, div, section, form')?.innerText || '';
          return [label, aria, ph, name, parentText].filter(Boolean).join(' | ');
        }
        """)
        return normalize_question_text(txt)
    except Exception:
        return ""


async def is_application_success(page: Page) -> bool:
    """Fast success check after manual or direct Naukri apply."""
    try:
        txt = (await page.locator("body").inner_text(timeout=1200)).lower()
        success_words = [
            "application submitted",
            "applied successfully",
            "successfully applied",
            "you have successfully applied",
            "already applied",
            "application sent",
            "applied",
        ]
        return any(w in txt for w in success_words)
    except Exception:
        return False


async def close_success_popup_fast(page: Page):
    """Close Naukri success/application popup quickly after successful apply."""
    close_selectors = [
        "button:has-text('Done')",
        "button:has-text('Close')",
        "button:has-text('OK')",
        "button:has-text('Okay')",
        "button:has-text('Got it')",
        "[aria-label='Close']",
        "[aria-label='close']",
        ".crossIcon",
        ".close",
        "span:has-text('×')",
    ]

    for selector in close_selectors:
        try:
            loc = page.locator(selector)
            count = await loc.count()
            for i in range(min(count, 5)):
                item = loc.nth(i)
                if await item.is_visible():
                    await item.click(timeout=1000)
                    await page.wait_for_timeout(200)
                    return True
        except Exception:
            continue

    try:
        await page.keyboard.press("Escape")
        await page.wait_for_timeout(200)
        return True
    except Exception:
        return False


async def wait_for_manual_question_completion(page: Page, config: Dict) -> bool:
    """Manual question mode.

    The script no longer tries to answer Naukri screening questions.
    If a Naukri question/form appears, user answers it manually in the browser.
    After submitting manually, user presses Enter in terminal and script continues.
    """
    if await is_application_success(page):
        await close_success_popup_fast(page)
        return True

    print("")
    print("    Manual action needed:")
    print("    Naukri has opened an application form/question screen.")
    print("    Please answer the questions and submit the application manually in the browser.")
    input("    After you see application submitted/applied successfully, press Enter here to continue...")

    await page.wait_for_timeout(500)

    if await is_application_success(page):
        await close_success_popup_fast(page)
        return True

    # Even if success text is not detected, ask a simple confirmation so script can move on.
    confirm = input("    Did you successfully submit/apply this job manually? Type y/n: ").strip().lower()
    if confirm in ["y", "yes"]:
        await close_success_popup_fast(page)
        return True

    return False



async def apply_to_job(page: Page, job_summary: Dict, config: Dict, applied_db: Path, external_report: Path, manual_report: Path, resume_text: str = "", job_description: str = "") -> str:
    """Apply only if the job application stays inside Naukri.

    If the Apply button points to an external website or redirects outside
    Naukri, the job is saved into external_apply_jobs.xlsx. Normal Naukri manual/question cases are saved separately.
    """
    job_url = job_summary.get("url")
    if not job_url:
        return "skipped"

    await page.goto(job_url, wait_until="domcontentloaded", timeout=30000)
    await page.wait_for_timeout(int(config.get("job_page_wait_ms", 1200)))

    # Check if job is already applied by reading from CSV
    job_id_match = re.search(r"(\d{12,})", job_url)
    job_id = job_id_match.group(1) if job_id_match else job_url
    if applied_db.exists():
        applied = pd.read_csv(applied_db)
        if job_id in applied["job_id"].astype(str).values:
            print(f"    Already applied to job {job_id}, skipping.")
            return "already_applied"
    else:
        applied = pd.DataFrame(columns=["job_id", "url"])

    print(f"    Checking apply method for job {job_id}")

    # More flexible Apply selectors.
    apply_selectors = [
        "button.apply-button",
        "a#applyButton",
        "button:has-text('Apply')",
        "a:has-text('Apply')",
        "button:has-text('Apply Now')",
        "a:has-text('Apply Now')",
    ]

    apply_btn = None
    for selector in apply_selectors:
        try:
            candidate = await page.query_selector(selector)
            if candidate:
                apply_btn = candidate
                break
        except Exception:
            continue

    if not apply_btn:
        print("    No Naukri apply button found. Adding to manual Excel report.")
        save_naukri_manual_job(job_summary, "No apply button found on Naukri page", manual_report)
        return "manual"

    # IMPORTANT: detect external/company-site apply BEFORE clicking.
    # Some Naukri jobs count the click as an apply attempt even when the next step
    # redirects to a company site. To preserve your daily Naukri apply quota,
    # do not click when the button/link clearly says company-site/external apply.
    apply_context = await get_apply_button_context(apply_btn)
    if looks_like_external_apply(apply_context):
        print("    External/company-site apply detected before click. Saving Naukri URL to Excel without clicking.")
        save_external_apply_job(
            job_summary,
            "External/company-site apply detected before click - not clicked to save Naukri daily quota",
            external_report,
            job_summary.get("url"),
        )
        return "manual"

    # If Apply is a link and already points outside Naukri, do not click it.
    # Save the original Naukri URL, not the external URL, so you can revisit the
    # same Naukri job manually later without the bot consuming an apply attempt.
    href = apply_context.get("href", "")
    if href:
        resolved_href = href
        if resolved_href.startswith("/"):
            resolved_href = "https://www.naukri.com" + resolved_href
        if await is_external_url(resolved_href):
            print("    Apply link points outside Naukri. Saving Naukri URL to Excel without clicking.")
            save_external_apply_job(
                job_summary,
                "External apply href found before click - not clicked to save Naukri daily quota",
                external_report,
                job_summary.get("url"),
            )
            return "manual"

    before_url = page.url
    popup_page = None

    # Click apply. Some applications open in a new tab; some redirect the same tab.
    try:
        async with page.expect_popup(timeout=5000) as popup_info:
            await apply_btn.click()
        popup_page = await popup_info.value
        await popup_page.wait_for_load_state("domcontentloaded", timeout=15000)
    except Exception:
        # No popup appeared; normal same-tab or modal flow.
        try:
            await apply_btn.click()
        except Exception:
            pass

    await page.wait_for_timeout(int(config.get("post_apply_click_wait_ms", 1500)))

    # If a popup opened, decide whether it is Naukri or external.
    if popup_page:
        popup_url = popup_page.url
        if await is_external_url(popup_url):
            print("    Apply opened an external website. Saving to Excel instead of applying.")
            save_external_apply_job(job_summary, "Apply opened external website in new tab", external_report, job_summary.get("url"))
            await popup_page.close()
            return "manual"
        else:
            # Continue application on the popup if it is still a Naukri page.
            page = popup_page

    # If same tab redirected outside Naukri, do not proceed.
    if await is_external_url(page.url):
        print("    Apply redirected outside Naukri. Saving to Excel instead of applying.")
        save_external_apply_job(job_summary, "Apply redirected outside Naukri", external_report, job_summary.get("url"))
        # Go back to Naukri job page to keep script stable for next jobs.
        try:
            await page.goto(before_url, wait_until="domcontentloaded", timeout=15000)
        except Exception:
            pass
        return "manual"

    # At this point, application is either a Naukri modal/page or quick apply.
    print(f"    Applying on Naukri for job {job_id}")

    # Upload resume if there is a file input.
    resume_path = config.get("resume_path")
    try:
        file_input = await page.query_selector("input[type='file']")
        if file_input and resume_path:
            await file_input.set_input_files(resume_path)
            print("    Resume uploaded/attached.")
    except Exception as e:
        print(f"    Resume upload skipped/failed: {type(e).__name__}: {e}")

    # Manual question mode: user will answer any Naukri questions manually.
    submitted = await wait_for_manual_question_completion(page, config)

    if submitted:
        print(f"    Submitted application for job {job_id}")
        applied_new = pd.DataFrame([{
            "job_id": job_id,
            "url": job_url,
            "applied_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "title": job_summary.get("title", ""),
            "company": job_summary.get("company", ""),
            "questions_mode": "manual",
        }])
        applied = pd.concat([applied, applied_new], ignore_index=True)
        if "job_id" in applied.columns:
            applied = applied.drop_duplicates(subset=["job_id"], keep="last")
        applied.to_csv(applied_db, index=False)
        return "applied"

    print("    Application was not submitted. Adding to manual Excel report.")
    save_naukri_manual_job(job_summary, "Naukri form opened but user did not confirm manual submission", manual_report)
    return "manual"


async def run_agent():
    config = load_config()

    # Always write reports to the script folder by default.
    # Override with REPORT_DIR if you want a different folder.
    script_dir = Path(__file__).resolve().parent
    report_dir = resolve_report_dir(os.getenv("REPORT_DIR") or config.get("report_dir") or DEFAULT_OUTPUT_DIR)

    applied_db = report_dir / "applied_jobs.csv"
    external_report = report_dir / "external_apply_jobs.xlsx"
    manual_report = report_dir / "naukri_manual_jobs.xlsx"
    priority_report = report_dir / "priority_ranked_jobs.xlsx"
    credentials_report = report_dir / "jd_email_passwords.xlsx"

    print(f"Reports/outputs will be written to: {report_dir.resolve()}")
    # Note: Older versions used external_apply_jobs.xlsx for both external and manual jobs.
    # From v19 onward, external_apply_jobs.xlsx is external-only.
    # Normal Naukri manual/question jobs go to naukri_manual_jobs.xlsx.
    if external_report.exists():
        print("Note: external_apply_jobs.xlsx already exists. v19 will append only external/company-site jobs going forward.")
        print("      Old mixed rows, if any, will remain in the existing file. Filter category=external_apply or start with a fresh file.")


    daily_apply_limit = int(config.get("daily_apply_limit", 50))
    minimum_daily_applications = int(config.get("minimum_daily_applications", 35))
    max_jobs_to_score = int(config.get("max_jobs_to_score", 300))
    minimum_score_to_apply = int(config.get("minimum_score_to_apply", 50))
    fallback_minimum_score_to_apply = int(config.get("fallback_minimum_score_to_apply", 35))
    user_years = parse_user_experience_years(config)

    resume_text = read_resume_text(config.get("resume_path"), config)

    async with async_playwright() as p:
        browser: Browser = await p.chromium.launch(headless=bool(config.get("headless", False)))
        page: Page = await browser.new_page()
        await login(page, config)

        summaries = await search_jobs(page, config, job_age=int(config.get("job_age_days", 1)))

        # Remove duplicate job URLs collected from multiple keywords.
        unique = []
        seen_urls = set()
        for item in summaries:
            url = item.get("url")
            if not url or url in seen_urls:
                continue
            seen_urls.add(url)
            unique.append(item)

        print(f"Total job summaries collected: {len(summaries)}")
        print(f"Unique job summaries after removing duplicates: {len(unique)}")
        print(f"Detected user total experience: {user_years} years")
        print(f"Minimum application target: {minimum_daily_applications}; daily hard limit: {daily_apply_limit}")
        print(f"Scoring up to {max_jobs_to_score} jobs, then applying the most suitable Naukri-apply jobs.")

        # v11 speed improvement: two-stage scoring.
        # Stage 1 scores using job card data only, which is fast.
        # Stage 2 opens only the best candidate pages to enrich score with JD text.
        prelim_jobs: List[Dict] = []
        for index, job in enumerate(unique[:max_jobs_to_score], start=1):
            try:
                score_info = score_job(job, "", resume_text, config)
                job.update(score_info)
                job["description_excerpt"] = ""
                job["full_description"] = ""
                prelim_jobs.append(job)
            except Exception as e:
                print(f"    Error while pre-scoring this job, skipping it: {type(e).__name__}: {e}")
                continue

        prelim_jobs = sorted(
            prelim_jobs,
            key=lambda j: (
                bool(j.get("must_apply", False)),
                bool(j.get("naukri_all_green", False)),
                int(j.get("naukri_green_count", 0) or 0),
                int(j.get("score", 0)),
            ),
            reverse=True,
        )

        score_description_limit = int(config.get("score_description_limit", 120))
        must_urls = {j.get("url") for j in prelim_jobs if bool(j.get("must_apply", False)) or bool(j.get("naukri_all_green", False))}
        candidates_to_enrich = []
        seen_enrich = set()
        for job in prelim_jobs:
            if job.get("url") in must_urls and job.get("url") not in seen_enrich:
                candidates_to_enrich.append(job)
                seen_enrich.add(job.get("url"))
        for job in prelim_jobs:
            if len(candidates_to_enrich) >= score_description_limit:
                break
            if job.get("url") not in seen_enrich:
                candidates_to_enrich.append(job)
                seen_enrich.add(job.get("url"))

        print(f"Fast scoring enabled: pre-scored {len(prelim_jobs)} jobs from cards; opening {len(candidates_to_enrich)} best jobs for JD enrichment.")

        scored_jobs: List[Dict] = []
        for index, job in enumerate(candidates_to_enrich, start=1):
            try:
                print(f"\nScoring {index}/{len(candidates_to_enrich)}: {job.get('title')} | {job.get('company')}")
                await page.goto(job["url"], wait_until="domcontentloaded", timeout=25000)
                await page.wait_for_timeout(int(config.get("job_page_wait_ms", 1000)))
                desc = await extract_job_description(page)
                score_info = score_job(job, desc, resume_text, config)
                job.update(score_info)
                job["description_excerpt"] = (desc or "")[:500]
                job["full_description"] = desc or ""
                print(f"    Score: {job['score']} | {job.get('matched_skills', '')}")
                scored_jobs.append(job)
            except Exception as e:
                print(f"    Error while scoring this job, keeping card score only: {type(e).__name__}: {e}")
                scored_jobs.append(job)
                continue

        # Keep remaining pre-scored jobs as fallback candidates without opening their JD now.
        enriched_urls = {j.get("url") for j in scored_jobs}
        for job in prelim_jobs:
            if job.get("url") not in enriched_urls:
                scored_jobs.append(job)

        # v10 ranking: 4/4 Naukri green jobs and explicit must-apply jobs come first,
        # then normal score-based ranking. Hard rejects stay at the bottom and are not auto-applied.
        ranked_jobs = sorted(
            scored_jobs,
            key=lambda j: (
                bool(j.get("must_apply", False)),
                bool(j.get("naukri_all_green", False)),
                int(j.get("naukri_green_count", 0) or 0),
                int(j.get("score", 0)),
            ),
            reverse=True,
        )
        save_priority_report(ranked_jobs, priority_report)

        eligible_jobs = [
            j for j in ranked_jobs
            if not bool(j.get("hard_reject", False))
            and (
                bool(j.get("must_apply", False))
                or (int(j.get("score", 0)) >= minimum_score_to_apply and j.get("experience_reasonable", True))
            )
        ]

        # Minimum target mode: if we do not have enough strong candidates, relax the
        # score threshold but still keep relevance + experience guardrails.
        if len(eligible_jobs) < minimum_daily_applications:
            existing_urls = {j.get("url") for j in eligible_jobs}
            fallback_jobs = [
                j for j in ranked_jobs
                if j.get("url") not in existing_urls
                and not bool(j.get("hard_reject", False))
                and j.get("experience_reasonable", True)
                and int(j.get("score", 0)) >= fallback_minimum_score_to_apply
            ]
            needed = minimum_daily_applications - len(eligible_jobs)
            eligible_jobs.extend(fallback_jobs[: max(0, needed * 3)])
            print(
                f"Minimum target mode enabled: added {min(len(fallback_jobs), max(0, needed * 3))} fallback candidates "
                f"with score >= {fallback_minimum_score_to_apply}."
            )

        must_apply_count = sum(1 for j in eligible_jobs if bool(j.get("must_apply", False)))
        all_green_count = sum(1 for j in eligible_jobs if bool(j.get("naukri_all_green", False)))
        print(f"Eligible jobs above score {minimum_score_to_apply} with reasonable experience match: {len(eligible_jobs)}")
        print(f"Must-apply jobs included regardless of normal score threshold: {must_apply_count}")
        print(f"Naukri 4/4 green jobs included as must-apply: {all_green_count}")

        applied_count = 0
        manual_count = 0
        skipped_count = 0

        for rank, job in enumerate(eligible_jobs, start=1):
            if applied_count >= daily_apply_limit:
                print(f"Daily apply limit reached: {applied_count}/{daily_apply_limit}. Stopping auto-apply.")
                break

            try:
                print(f"\nRank {rank} | Score {job.get('score')} | {job.get('title')} | {job.get('company')}")
                desc = job.get("full_description", "") or ""
                if not desc:
                    await page.goto(job["url"], wait_until="domcontentloaded", timeout=25000)
                    await page.wait_for_timeout(int(config.get("job_page_wait_ms", 1000)))
                    desc = await extract_job_description(page)
                    job["full_description"] = desc or ""

                # If JD contains email/password-like info, save it separately but still apply on Naukri.
                found_credentials = extract_jd_contact_credentials(job, desc, credentials_report)
                if found_credentials:
                    print(f"    JD email/password info found and saved: {found_credentials} item(s). Continuing Naukri apply.")

                result = await apply_to_job(page, job, config, applied_db, external_report, manual_report, resume_text, desc)
                if result == "applied":
                    applied_count += 1
                elif result == "manual":
                    manual_count += 1
                else:
                    skipped_count += 1

                print(f"    Progress: applied={applied_count}, manual/external={manual_count}, skipped={skipped_count}")
            except Exception as e:
                skipped_count += 1
                print(f"    Error while processing this job, skipping it: {type(e).__name__}: {e}")
                continue

        print("\nJob application agent finished.")
        print(f"Final summary: applied={applied_count}, manual/external={manual_count}, skipped={skipped_count}")
        print(f"Ranking report: {priority_report.resolve()}")
        print(f"External apply report: {external_report.resolve()}")
        print(f"Naukri manual jobs report: {manual_report.resolve()}")
        print(f"JD email/password report: {credentials_report.resolve()}")
        print(f"Applied DB: {applied_db.resolve()}")
        await browser.close()


if __name__ == "__main__":
    asyncio.run(run_agent())