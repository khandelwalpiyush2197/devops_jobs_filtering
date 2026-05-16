"""
naukri_ai_agent_priority_v6.py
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

from playwright.async_api import async_playwright, Page, Browser

import pandas as pd

# Regular expression to extract email addresses from job descriptions
EMAIL_PATTERN = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")


def load_config(config_path: str = "config.json") -> Dict:
    """Load user configuration from a JSON file.

    The configuration dictionary should define:

      - username: Naukri email/login
      - password: Naukri password (if you plan to automate login – this
        script currently prompts you to log in manually for safety)
      - search_keywords: list of strings, e.g. ["devops engineer", "site reliability"]
      - resume_path: absolute path to your resume file
      - profile: a mapping of form fields to values (name, phone, experience, etc.)

    Example config.json:

    ```json
    {
      "username": "you@example.com",
      "password": "your_password_here",
      "search_keywords": ["devops engineer", "site reliability"],
      "resume_path": "/absolute/path/to/resume.pdf",
      "profile": {
        "Full Name": "John Doe",
        "Email": "john@example.com",
        "Phone": "9876543210",
        "Notice Period": "Immediate",
        "Current Location": "Bengaluru",
        "Preferred Location": "Remote",
        "Expected Salary (in LPA)": "25",
        "Current Salary (in LPA)": "20"
      }
    }
    ```
    """
    if not os.path.exists(config_path):
        raise FileNotFoundError(
            f"Missing config.json file.  Please create one with your credentials and details."
        )
    with open(config_path, "r", encoding="utf-8") as f:
        return json.load(f)


async def login(page: Page, config: Dict):
    """Navigate to Naukri and prompt the user to complete the login.

    For security reasons, this script requires you to perform the initial
    login manually.  Once logged in, the browser will maintain cookies for
    subsequent requests.  You could automate the login by filling in
    username and password fields, but that increases the risk of
    accidentally exposing credentials.
    """
    # Navigate to the Naukri login page
    await page.goto("https://login.naukri.com/nLogin/Login.php")
    print("Please log in to Naukri in the opened browser window and then press Enter here.")
    input("After completing the login and any CAPTCHAs, press Enter to continue...")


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

    keywords = config.get("search_keywords", [])
    default_pages = int(config.get("default_pages_per_keyword", 1))
    deep_pages = int(config.get("deep_search_pages", 3))
    deep_keywords = [k.lower().strip() for k in config.get("deep_search_keywords", [])]

    def pages_for_keyword(keyword: str) -> int:
        kw_lower = keyword.lower().strip()
        if kw_lower in deep_keywords:
            return deep_pages
        return default_pages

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
            await page.wait_for_timeout(7000)

            print(f"  Page title: {await page.title()}")
            print(f"  Current URL: {page.url}")

            # Save debug files so you can see what Playwright actually received.
            safe_kw = re.sub(r"[^A-Za-z0-9_-]+", "_", kw)
            await page.screenshot(path=f"debug_{safe_kw}_page_{page_no}.png", full_page=True)
            Path(f"debug_{safe_kw}_page_{page_no}.html").write_text(await page.content(), encoding="utf-8")

            for _ in range(5):
                await page.mouse.wheel(0, 2500)
                await page.wait_for_timeout(1500)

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
                job_summaries.append({
                    "keyword": kw,
                    "search_page": page_no,
                    "title": title,
                    "company": company,
                    "location": location,
                    "experience": exp,
                    "posted": posted,
                    "url": job_url,
                })
    return job_summaries


def save_external_apply_job(job_summary: Dict, reason: str, external_report: Path, external_url: Optional[str] = None):
    """Save jobs that cannot be applied directly on Naukri into an Excel report.

    These are normally jobs that redirect to a company career site, Workday,
    Greenhouse, Lever, SuccessFactors, etc. We do not auto-submit those because
    every external website has a different form and may need manual review.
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
        "external_or_manual_url": external_url or job_summary.get("url", ""),
        "reason": reason,
    }

    if external_report.exists():
        try:
            existing = pd.read_excel(external_report)
        except Exception:
            existing = pd.DataFrame()
    else:
        existing = pd.DataFrame()

    # Avoid duplicate rows for the same Naukri job URL.
    if not existing.empty and "naukri_url" in existing.columns:
        if str(row["naukri_url"]) in existing["naukri_url"].astype(str).values:
            print("    Already added to external/manual Excel report, skipping duplicate.")
            return

    updated = pd.concat([existing, pd.DataFrame([row])], ignore_index=True)

    try:
        updated.to_excel(external_report, index=False)
        print(f"    Saved to Excel report: {external_report}")
    except Exception as e:
        # Fallback in case openpyxl is not installed.
        fallback = external_report.with_suffix(".csv")
        updated.to_csv(fallback, index=False)
        print(f"    Could not write XLSX ({type(e).__name__}: {e}). Saved CSV instead: {fallback}")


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
        "technical support", "sales", "marketing", "recruiter", "hr", "faculty", "trainer"
    ]
    penalties = [term for term in negative_terms if term in text]
    score -= len(penalties) * 20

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

    return {
        "score": score,
        "matched_skills": ", ".join(matched_skills[:12]),
        "score_reason": " | ".join(reason),
        "experience_reasonable": is_experience_reasonable(job_summary.get("experience", ""), user_years),
        "location_score": loc_score,
        "location_reason": loc_reason,
    }


def save_priority_report(ranked_jobs: List[Dict], report_path: Path):
    """Save ranked jobs into Excel for review."""
    rows = []
    for idx, job in enumerate(ranked_jobs, start=1):
        rows.append({
            "rank": idx,
            "score": job.get("score", 0),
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
    df = pd.DataFrame(rows)
    try:
        df.to_excel(report_path, index=False)
        print(f"Priority ranking report saved: {report_path}")
    except Exception as e:
        fallback = report_path.with_suffix(".csv")
        df.to_csv(fallback, index=False)
        print(f"Could not write XLSX ({type(e).__name__}: {e}). Saved CSV instead: {fallback}")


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


def generate_answer_for_question(question_text: str, config: Dict, resume_text: str = "", job_description: str = "") -> str:
    """Rule-based AI-like answer generator using config + resume.

    This avoids needing an API key. It handles common Naukri questions such as
    experience, salary, notice period, location, relocation, cloud/tools, and
    short descriptive questions.
    """
    q_original = normalize_question_text(question_text)
    q = q_original.lower()
    profile = config.get("profile", {})
    total_exp = parse_user_experience_years(config)

    # Direct identity/contact fields
    if any(x in q for x in ["full name", "your name", "candidate name"]):
        return profile_lookup(config, ["full name", "name"], "Piyush Khandelwal")
    if "email" in q:
        return profile_lookup(config, ["email"], config.get("username", ""))
    if any(x in q for x in ["phone", "mobile", "contact"]):
        return profile_lookup(config, ["phone", "mobile", "contact"], "")

    # Salary / notice / location
    if "current" in q and "salary" in q:
        return profile_lookup(config, ["current salary"], "13 LPA")
    if any(x in q for x in ["expected salary", "expected ctc", "salary expectation", "expected compensation"]):
        return profile_lookup(config, ["expected salary", "expected ctc"], "21-24 LPA")
    if "notice" in q or "joining" in q or "available to join" in q:
        return profile_lookup(config, ["notice period"], "Serving Notice Period")
    if "current location" in q:
        return profile_lookup(config, ["current location"], "Noida")
    if any(x in q for x in ["preferred location", "work location"]):
        return profile_lookup(config, ["preferred location"], "Any")

    # Yes/No style questions
    if any(x in q for x in ["willing to relocate", "open to relocate", "relocate"]):
        return "Yes"
    if any(x in q for x in ["work from office", "hybrid", "night shift", "rotational shift"]):
        return "Yes, based on project requirement"
    if "serving notice" in q:
        return "Yes"
    if any(x in q for x in ["immediate joiner", "join immediately"]):
        return "No, I am currently serving notice period"

    # Total experience
    if any(x in q for x in ["total experience", "overall experience", "years of experience"]):
        return f"{total_exp} years"

    # Skill-specific experience questions
    skill_aliases = {
        "aws": ["aws", "amazon web services"],
        "azure": ["azure", "microsoft azure"],
        "gcp": ["gcp", "google cloud"],
        "terraform": ["terraform", "iac", "infrastructure as code"],
        "kubernetes": ["kubernetes", "k8s", "eks", "aks"],
        "docker": ["docker", "container"],
        "jenkins": ["jenkins"],
        "gitlab": ["gitlab", "gitlab ci"],
        "ansible": ["ansible"],
        "python": ["python"],
        "powershell": ["powershell"],
        "linux": ["linux"],
        "prometheus": ["prometheus"],
        "grafana": ["grafana"],
        "ci/cd": ["ci/cd", "cicd", "pipeline"]
    }
    for skill, aliases in skill_aliases.items():
        if any(alias in q for alias in aliases):
            if any(x in q for x in ["how many", "years", "experience"]):
                return skill_experience_answer(skill, config)
            return "Yes"

    # Descriptive questions
    if any(x in q for x in ["why are you suitable", "why should", "summary", "brief", "describe", "about yourself"]):
        return (
            f"I have {total_exp} years of DevOps and Cloud experience across AWS, Azure, Terraform, Kubernetes, Docker, "
            "CI/CD, Jenkins/GitLab, Linux, monitoring with Prometheus/Grafana, and automation using Python/PowerShell. "
            "I have worked on infrastructure provisioning, production deployments, observability, cost optimization, "
            "and cloud operations, which aligns well with this role."
        )

    if any(x in q for x in ["reason for change", "why looking", "job change"]):
        return "I am looking for a stronger DevOps/Cloud role with more ownership, automation, cloud infrastructure, and platform engineering responsibilities."

    # Safe default answer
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


async def fill_application_questions(page: Page, config: Dict, resume_text: str, job_description: str) -> int:
    """Fill common Naukri application questions.

    Covers textareas, text/number inputs, dropdowns and simple radio buttons.
    Returns number of fields answered.
    """
    answered = 0

    # Textareas
    textareas = await page.query_selector_all("textarea")
    for ta in textareas:
        try:
            if not await ta.is_visible():
                continue
            existing_value = await ta.input_value()
            if existing_value.strip():
                continue
            question = await visible_text_near_element(ta)
            answer = generate_answer_for_question(question, config, resume_text, job_description)
            await ta.fill(answer[:900])
            print(f"      Answered textarea: {question[:80]} -> {answer[:80]}")
            answered += 1
        except Exception:
            continue

    # Text and number inputs, excluding file/password/search hidden fields
    inputs = await page.query_selector_all("input")
    for inp in inputs:
        try:
            if not await inp.is_visible():
                continue
            typ = (await inp.get_attribute("type") or "text").lower()
            if typ in ["file", "hidden", "password", "checkbox", "radio", "submit", "button", "search"]:
                continue
            existing_value = await inp.input_value()
            if existing_value.strip():
                continue
            question = await visible_text_near_element(inp)
            answer = generate_answer_for_question(question, config, resume_text, job_description)
            if typ == "number":
                num = re.search(r"\d+(?:\.\d+)?", answer)
                answer = num.group(0) if num else "5.1"
            await inp.fill(str(answer)[:120])
            print(f"      Answered input: {question[:80]} -> {answer[:80]}")
            answered += 1
        except Exception:
            continue

    # Dropdowns: choose sensible matching option if possible.
    selects = await page.query_selector_all("select")
    for sel in selects:
        try:
            if not await sel.is_visible():
                continue
            question = await visible_text_near_element(sel)
            desired = generate_answer_for_question(question, config, resume_text, job_description).lower()
            options = await sel.query_selector_all("option")
            chosen_value = None
            fallback_value = None
            for opt in options:
                value = await opt.get_attribute("value")
                label = ((await opt.inner_text()) or "").strip()
                if not value:
                    continue
                if not fallback_value and label and "select" not in label.lower():
                    fallback_value = value
                if label and (label.lower() in desired or desired in label.lower()):
                    chosen_value = value
                    break
            if chosen_value or fallback_value:
                await sel.select_option(chosen_value or fallback_value)
                print(f"      Selected dropdown: {question[:80]}")
                answered += 1
        except Exception:
            continue

    # Simple radio questions: prefer answer-based matching, otherwise Yes when safe.
    radios = await page.query_selector_all("input[type='radio']")
    handled_names = set()
    for radio in radios:
        try:
            name = await radio.get_attribute("name") or await radio.get_attribute("id") or ""
            if name in handled_names or not await radio.is_visible():
                continue
            handled_names.add(name)
            group = await page.query_selector_all(f"input[type='radio'][name='{name}']") if name else [radio]
            question = await visible_text_near_element(radio)
            answer = generate_answer_for_question(question, config, resume_text, job_description).lower()
            chosen = None
            for opt in group:
                label_text = await visible_text_near_element(opt)
                lt = label_text.lower()
                if ("yes" in answer and "yes" in lt) or ("no" in answer and "no" in lt):
                    chosen = opt
                    break
            if not chosen and group:
                chosen = group[0]
            if chosen:
                await chosen.check()
                print(f"      Selected radio: {question[:80]} -> {answer[:30]}")
                answered += 1
        except Exception:
            continue

    return answered


async def apply_to_job(page: Page, job_summary: Dict, config: Dict, applied_db: Path, external_report: Path, resume_text: str = "", job_description: str = "") -> str:
    """Apply only if the job application stays inside Naukri.

    If the Apply button points to an external website or redirects outside
    Naukri, the job is saved into external_apply_jobs.xlsx for manual review.
    """
    job_url = job_summary.get("url")
    if not job_url:
        return "skipped"

    await page.goto(job_url, wait_until="domcontentloaded", timeout=30000)
    await page.wait_for_timeout(3000)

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
        save_external_apply_job(job_summary, "No apply button found on Naukri page", external_report)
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

    await page.wait_for_timeout(4000)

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

    # Fill out form fields
    for field_label, value in config.get("profile", {}).items():
        try:
            label_el = await page.query_selector(f"label:has-text('{field_label}')")
            if label_el:
                input_id = await label_el.get_attribute("for")
                if input_id:
                    input_el = await page.query_selector(f"#{input_id}")
                else:
                    input_el = await label_el.evaluate_handle(
                        "(label) => label.parentElement.querySelector('input, textarea')"
                    )
                if input_el:
                    await input_el.fill(str(value))
        except Exception:
            continue

    # Upload resume if there is a file input
    resume_path = config.get("resume_path")
    try:
        file_input = await page.query_selector("input[type='file']")
        if file_input and resume_path:
            await file_input.set_input_files(resume_path)
    except Exception as e:
        print(f"    Resume upload skipped/failed: {type(e).__name__}: {e}")

    # Handle additional screening questions using config + resume text.
    try:
        answered_count = await fill_application_questions(page, config, resume_text, job_description)
        print(f"    Screening questions answered: {answered_count}")
    except Exception as e:
        print(f"    Screening question auto-fill skipped/failed: {type(e).__name__}: {e}")

    # Submit the application.
    submit_selectors = [
        "button[type='submit']",
        "button:has-text('Submit')",
        "button:has-text('Apply')",
        "button:has-text('Send')",
        "button:has-text('Continue')",
    ]
    submit_btn = None
    for selector in submit_selectors:
        try:
            candidate = await page.query_selector(selector)
            if candidate:
                submit_btn = candidate
                break
        except Exception:
            continue

    if submit_btn:
        await submit_btn.click()
        await page.wait_for_timeout(5000)
        print(f"    Submitted application for job {job_id}")
        applied = pd.concat([applied, pd.DataFrame([{"job_id": job_id, "url": job_url}])], ignore_index=True)
        applied.to_csv(applied_db, index=False)
        return "applied"
    else:
        print("    Unable to find the final Submit button. Adding to manual Excel report.")
        save_external_apply_job(job_summary, "Naukri form opened but final submit button not found", external_report)
        return "manual"


async def run_agent():
    config = load_config()
    applied_db = Path("applied_jobs.csv")
    external_report = Path("external_apply_jobs.xlsx")
    priority_report = Path("priority_ranked_jobs.xlsx")

    daily_apply_limit = int(config.get("daily_apply_limit", 50))
    max_jobs_to_score = int(config.get("max_jobs_to_score", 200))
    minimum_score_to_apply = int(config.get("minimum_score_to_apply", 45))
    user_years = parse_user_experience_years(config)

    resume_text = read_resume_text(config.get("resume_path"), config)

    async with async_playwright() as p:
        browser: Browser = await p.chromium.launch(headless=False)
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
        print(f"Scoring up to {max_jobs_to_score} jobs, then applying only top {daily_apply_limit} suitable Naukri-apply jobs.")

        # Score jobs before applying, so the 50 daily applies are used on best matches.
        scored_jobs: List[Dict] = []
        for index, job in enumerate(unique[:max_jobs_to_score], start=1):
            try:
                print(f"\nScoring {index}/{min(len(unique), max_jobs_to_score)}: {job.get('title')} | {job.get('company')}")
                await page.goto(job["url"], wait_until="domcontentloaded", timeout=30000)
                await page.wait_for_timeout(2000)
                desc = await extract_job_description(page)
                score_info = score_job(job, desc, resume_text, config)
                job.update(score_info)
                job["description_excerpt"] = (desc or "")[:500]
                print(f"    Score: {job['score']} | {job.get('matched_skills', '')}")
                scored_jobs.append(job)
            except Exception as e:
                print(f"    Error while scoring this job, skipping it: {type(e).__name__}: {e}")
                continue

        ranked_jobs = sorted(scored_jobs, key=lambda j: int(j.get("score", 0)), reverse=True)
        save_priority_report(ranked_jobs, priority_report)

        eligible_jobs = [j for j in ranked_jobs if int(j.get("score", 0)) >= minimum_score_to_apply and j.get("experience_reasonable", True)]
        print(f"Eligible jobs above score {minimum_score_to_apply} with reasonable experience match: {len(eligible_jobs)}")

        applied_count = 0
        manual_count = 0
        skipped_count = 0

        for rank, job in enumerate(eligible_jobs, start=1):
            if applied_count >= daily_apply_limit:
                print(f"Daily apply limit reached: {applied_count}/{daily_apply_limit}. Stopping auto-apply.")
                break

            try:
                print(f"\nRank {rank} | Score {job.get('score')} | {job.get('title')} | {job.get('company')}")
                await page.goto(job["url"], wait_until="domcontentloaded", timeout=30000)
                await page.wait_for_timeout(2000)
                desc = await extract_job_description(page)

                # If recruiter email is present, save it for manual action instead of auto applying.
                if EMAIL_PATTERN.search(desc):
                    print("    Recruiter email found. Saving to manual Excel instead of auto-applying.")
                    save_external_apply_job(job, "Recruiter email found in job description - manual apply suggested", external_report)
                    manual_count += 1
                    continue

                result = await apply_to_job(page, job, config, applied_db, external_report, resume_text, desc)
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
        print(f"Ranking report: {priority_report}")
        print(f"External/manual report: {external_report}")
        await browser.close()


if __name__ == "__main__":
    asyncio.run(run_agent())