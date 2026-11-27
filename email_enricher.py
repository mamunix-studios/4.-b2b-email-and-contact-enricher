"""
MAMUNIX Studios - B2B Email & Contact Enricher (v3)

Reads a list of leads from an Excel file, visits each lead's website and
extracts emails, phone numbers and social media links, then saves the
enriched data to a new Excel file.

Pipeline:
    Step 1: Fast scan with `requests` (homepage + contact/about pages).
    Step 2: Optional Playwright browser scan for JavaScript-heavy sites
            where Step 1 found no email.

Requirements:
    pip install pandas requests beautifulsoup4 openpyxl
Optional:
    pip install playwright && playwright install chromium   (browser step)
    pip install dnspython                                    (MX check)
"""

import html as html_lib
import re
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import urljoin, urlparse

import pandas as pd
import requests
from bs4 import BeautifulSoup
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

# Playwright is optional: if it is not installed, the browser step is skipped.
try:
    from playwright.sync_api import sync_playwright
    PLAYWRIGHT_OK = True
except ImportError:
    PLAYWRIGHT_OK = False

# dnspython is optional: it is only needed for MX record checks.
try:
    import dns.resolver
    DNS_OK = True
except ImportError:
    DNS_OK = False

# ==========================================
# Settings (control everything from here)
# ==========================================
INPUT_FILE = "input_leads.xlsx"          # Input Excel file
OUTPUT_FILE = "enriched_b2b_leads.xlsx"  # Output Excel file
MAX_WORKERS = 5                          # Number of websites scanned in parallel
REQUEST_TIMEOUT = 10                     # Max wait per page in seconds
USE_BROWSER_FALLBACK = True              # Retry with Playwright when no email is found
BROWSER_TIMEOUT_MS = 15000               # Max browser page load time in milliseconds
CHECK_MX = False                         # If True, keep only emails whose domain has MX records

# Browser-like headers so sites do not block the script immediately.
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    )
}

# Pattern used both to find emails in text and to validate a full email.
EMAIL_REGEX = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")

# File names such as logo@2x.png must not be treated as emails.
IGNORED_EXTENSIONS = (".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp", ".css", ".js")

# Emails containing any of these words are treated as junk.
JUNK_KEYWORDS = (
    "example.", "sentry", "wixpress", "noreply", "no-reply",
    "yourdomain", "domain.com", "email.com", "test@",
)

# Preferred email prefixes, in priority order (most likely the main business email).
PREFERRED_PREFIXES = (
    "info", "contact", "hello", "office", "appointments", "reception",
    "enquiry", "enquiries", "sales", "support", "admin",
)

# Social media domains and their display names.
SOCIAL_DOMAINS = {
    "facebook.com": "Facebook",
    "linkedin.com": "LinkedIn",
    "instagram.com": "Instagram",
}

# Links containing these words are share/login links, not business pages.
SOCIAL_SKIP = ("sharer", "share.php", "/share", "/intent", "login", "dialog")

# Directory/social domains that are not the business's own website (not scanned).
SKIP_DOMAINS = (
    "facebook.com", "instagram.com", "linkedin.com", "twitter.com", "x.com",
    "tiktok.com", "yelp.com", "yellowpages.com", "zocdoc.com", "hellotend.com",
    "google.com", "maps.google.com",
)

# Common contact page paths that are tried directly.
COMMON_CONTACT_PATHS = ("/contact", "/contact-us", "/about", "/about-us")

# Phone candidate: optional +, brackets, spaces, dashes; 8-20 characters of digits.
PHONE_CANDIDATE = re.compile(r"(?<![\w/])\+?\(?\d[\d\s().\-]{6,18}\d(?![\w/])")

# Date-like text (2024-05-12 or 12/05/2024) is not a phone number.
DATE_LIKE = re.compile(r"\d{4}[-./]\d{1,2}[-./]\d{1,2}|\d{1,2}[-./]\d{1,2}[-./]\d{2,4}")

# A run of years (e.g. 2024 2025 2026) is not a phone number.
YEARS_LIKE = re.compile(r"(?:(?:19|20)\d{2}[\s\-]*){2,}")

# Cache of MX lookup results (avoids checking the same domain repeatedly).
_mx_cache = {}


# ==========================================
# General helper functions
# ==========================================

def clean_url(url) -> str:
    """Add https:// to a website address if the scheme is missing."""
    if not isinstance(url, str) or not url.strip() or url.strip().lower() in ("n/a", "none", "nan"):
        return ""
    url = url.strip()
    if not url.lower().startswith(("http://", "https://")):
        url = "https://" + url
    return url


def get_domain(url: str) -> str:
    """Extract the domain from a URL (without the www. prefix)."""
    host = urlparse(url).netloc.lower()
    if host.startswith("www."):
        host = host[4:]
    return host


def site_key(url) -> str:
    """Key used to detect duplicate websites: domain + path (tracking parameters ignored)."""
    target = clean_url(url)
    if not target:
        return ""
    return get_domain(target) + urlparse(target).path.rstrip("/")


def is_skip_domain(host: str) -> bool:
    """Check whether a domain is in the directory/social skip list."""
    return any(host == d or host.endswith("." + d) for d in SKIP_DOMAINS)


def has_mx(domain: str) -> bool:
    """Check whether a domain has mail exchange (MX) records."""
    if domain in _mx_cache:
        return _mx_cache[domain]
    try:
        dns.resolver.resolve(domain, "MX", lifetime=5)
        ok = True
    except Exception:
        ok = False
    _mx_cache[domain] = ok
    return ok


def is_valid_email(email: str) -> bool:
    """Check that an email looks real (rejects junk and image file names)."""
    email = email.lower().strip(".")
    if not EMAIL_REGEX.fullmatch(email):
        return False
    if ".." in email or len(email) > 100:
        return False
    if email.endswith(IGNORED_EXTENSIONS):
        return False
    if any(bad in email for bad in JUNK_KEYWORDS):
        return False
    return True


def decode_cf_email(encoded: str) -> str:
    """Decode an email hidden by Cloudflare's email protection."""
    key = int(encoded[:2], 16)
    return "".join(
        chr(int(encoded[i:i + 2], 16) ^ key) for i in range(2, len(encoded), 2)
    )


def normalize_phone(value: str, strict: bool = True) -> str:
    """Validate a phone number and return it in a uniform format (only + and digits).

    Returns an empty string if the value does not look like a phone number.
    """
    value = value.strip()
    digits = re.sub(r"\D", "", value)

    # tel: links and JSON-LD hold reliable numbers, so they get a looser limit (7 digits).
    min_len = 9 if strict else 7
    if not (min_len <= len(digits) <= 15):
        return ""

    # Reject numbers where every digit is the same (e.g. 0000000000).
    if len(set(digits)) == 1:
        return ""

    # Avoid mistaking dates or years in normal page text for phone numbers.
    if strict and (DATE_LIKE.fullmatch(value) or YEARS_LIKE.fullmatch(value)):
        return ""

    # Keep a leading + if present; drop spaces and dashes so duplicates match.
    return ("+" if value.startswith("+") else "") + digits


def extract_phones_from_html(html: str) -> set:
    """Extract phone numbers from JSON-LD data and the visible page text."""
    phones = set()

    # "telephone": "..." values in JSON-LD or scripts (a reliable source).
    for value in re.findall(r'"telephone"\s*:\s*"([^"]+)"', html):
        phone = normalize_phone(value, strict=False)
        if phone:
            phones.add(phone)

    # Remove script/style tags and read only visible text
    # (otherwise numbers inside code would be picked up).
    soup = BeautifulSoup(html, "html.parser")
    for tag in soup(["script", "style", "noscript"]):
        tag.decompose()
    visible_text = soup.get_text(" ", strip=True)

    for match in PHONE_CANDIDATE.findall(visible_text):
        phone = normalize_phone(match, strict=True)
        if phone:
            phones.add(phone)

    return phones


def detect_social(full_link: str):
    """Return the network name if the link is a Facebook/LinkedIn/Instagram page, else None."""
    low = full_link.lower()
    if any(skip in low for skip in SOCIAL_SKIP):
        return None
    # Ignore bare homepage links such as facebook.com/.
    if not urlparse(full_link).path.strip("/"):
        return None
    host = get_domain(full_link)
    for domain, name in SOCIAL_DOMAINS.items():
        if host == domain or host.endswith("." + domain):
            return name
    return None


def make_session() -> requests.Session:
    """Create a requests session with automatic retries."""
    session = requests.Session()
    session.headers.update(HEADERS)
    retry = Retry(total=2, backoff_factor=0.5, status_forcelist=(429, 500, 502, 503, 504))
    adapter = HTTPAdapter(max_retries=retry)
    session.mount("http://", adapter)
    session.mount("https://", adapter)
    return session


# ==========================================
# Result structures
# ==========================================

def empty_result(status: str) -> dict:
    """Create an empty result row (N/A in every field)."""
    return {
        "Best Email": "N/A",
        "Extracted Emails": "N/A",
        "Phones": "N/A",
        "Facebook": "N/A",
        "LinkedIn": "N/A",
        "Instagram": "N/A",
        "Status": status,
    }


def new_raw(status: str) -> dict:
    """Create the container used to collect data while scanning one site."""
    return {
        "emails": set(),
        "phones": set(),
        "socials": {"Facebook": "", "LinkedIn": "", "Instagram": ""},
        "status": status,
        "url": "",
    }


def merge_data(raw: dict, data: dict) -> None:
    """Merge newly found data into the data collected so far."""
    raw["emails"].update(data["emails"])
    raw["phones"].update(data["phones"])
    for key in raw["socials"]:
        if not raw["socials"][key] and data["socials"][key]:
            raw["socials"][key] = data["socials"][key]


def email_rank(email: str, site_domain: str):
    """Sort key for emails: same-domain first, then info/contact-style prefixes."""
    local, domain = email.split("@", 1)
    same_domain = bool(site_domain) and (
        domain == site_domain or domain.endswith("." + site_domain)
    )
    if local in PREFERRED_PREFIXES:
        prefix_rank = PREFERRED_PREFIXES.index(local)
    else:
        prefix_rank = len(PREFERRED_PREFIXES)
    return (not same_domain, prefix_rank, email)


def build_result(raw: dict) -> dict:
    """Build the final Excel row from the collected data."""
    result = empty_result(raw["status"])
    emails = raw["emails"]

    # Optional: drop emails whose domain cannot receive mail.
    if CHECK_MX and DNS_OK:
        emails = {e for e in emails if has_mx(e.split("@")[1])}

    if emails:
        site_domain = get_domain(raw["url"]) if raw["url"] else ""
        ordered = sorted(emails, key=lambda e: email_rank(e, site_domain))
        result["Best Email"] = ordered[0]
        result["Extracted Emails"] = ", ".join(ordered)
    if raw["phones"]:
        result["Phones"] = ", ".join(sorted(raw["phones"]))
    for key, link in raw["socials"].items():
        if link:
            result[key] = link
    return result


# ==========================================
# Extracting data from HTML
# ==========================================

def extract_contacts_from_html(html: str, base_url: str) -> dict:
    """Extract emails, phones, social links and contact page links from HTML."""
    soup = BeautifulSoup(html, "html.parser")
    emails, phones = set(), set()
    socials = {"Facebook": "", "LinkedIn": "", "Instagram": ""}
    contact_links = []

    # 1. Emails from visible text (also fixes "info [at] site [dot] com" style).
    text = soup.get_text(" ", strip=True)
    text = re.sub(r"\s*[\[\(]\s*at\s*[\]\)]\s*", "@", text, flags=re.I)
    text = re.sub(r"\s*[\[\(]\s*dot\s*[\]\)]\s*", ".", text, flags=re.I)

    # 2. Emails from the raw HTML (catches emails inside scripts and JSON-LD).
    raw_text = html_lib.unescape(html)
    raw_text = raw_text.replace("\\u0040", "@").replace("\\u003e", " ").replace("\\u003c", " ")
    raw_text = raw_text.replace("%20", " ")

    for source in (text, raw_text):
        for email in EMAIL_REGEX.findall(source):
            if is_valid_email(email):
                emails.add(email.lower().strip("."))

    # 3. Emails hidden by Cloudflare's email protection.
    for tag in soup.find_all(attrs={"data-cfemail": True}):
        try:
            decoded = decode_cf_email(tag["data-cfemail"])
            if is_valid_email(decoded):
                emails.add(decoded.lower())
        except (ValueError, IndexError):
            continue

    # 4. Walk through every link on the page.
    for a_tag in soup.find_all("a", href=True):
        href = a_tag["href"].strip()
        href_lower = href.lower()

        # Email from a mailto: link.
        if href_lower.startswith("mailto:"):
            mail = href.split(":", 1)[1].split("?")[0].strip().lower()
            if is_valid_email(mail):
                emails.add(mail)
            continue

        # Phone number from a tel: link (validated and normalized).
        if href_lower.startswith("tel:"):
            phone = normalize_phone(href.split(":", 1)[1], strict=False)
            if phone:
                phones.add(phone)
            continue

        full_link = urljoin(base_url, href)

        # Social media link (keep the first one found for each network).
        social_name = detect_social(full_link)
        if social_name and not socials[social_name]:
            socials[social_name] = full_link

        # Contact/About pages on the same website.
        if any(k in href_lower for k in ("contact", "about", "get-in-touch")):
            if get_domain(base_url) == get_domain(full_link) and full_link not in contact_links:
                contact_links.append(full_link)

    # 5. Phone numbers from the whole page (done once, not once per link).
    phones.update(extract_phones_from_html(html))

    return {
        "emails": emails,
        "phones": phones,
        "socials": socials,
        "contact_links": contact_links,
    }


def candidate_pages(base_url: str, contact_links: list) -> list:
    """Build the list of contact pages to try (found links + common paths, no duplicates)."""
    parsed = urlparse(base_url)
    root = f"{parsed.scheme}://{parsed.netloc}"
    candidates = list(contact_links) + [root + p for p in COMMON_CONTACT_PATHS]

    seen, pages = set(), []
    for link in candidates:
        key = link.rstrip("/")
        if key != base_url.rstrip("/") and key not in seen:
            seen.add(key)
            pages.append(link)
    return pages


# ==========================================
# Step 1: fast scan (requests)
# ==========================================

def fetch_html(session: requests.Session, url: str, timeout: int = REQUEST_TIMEOUT):
    """Download a page. Returns the HTML text on success, otherwise None."""
    try:
        resp = session.get(url, timeout=timeout)
        content_type = resp.headers.get("Content-Type", "").lower()
        # Accept HTML pages only (no PDFs or images).
        if resp.status_code == 200 and (not content_type or "html" in content_type):
            return resp.text
    except requests.RequestException:
        pass
    return None


def scan_with_requests(url) -> dict:
    """Scan one website's homepage and contact pages using requests."""
    target_url = clean_url(url)
    if not target_url:
        return new_raw("No Website")

    raw = new_raw("OK")
    raw["url"] = target_url

    # Directory/social URLs are not scanned; only the social link itself is kept.
    if is_skip_domain(get_domain(target_url)):
        social = detect_social(target_url)
        if social:
            raw["socials"][social] = target_url
        raw["status"] = "Directory/Social URL"
        raw["url"] = ""  # Also excluded from the browser step.
        return raw

    session = make_session()

    # Homepage; if https fails, retry with http.
    html = fetch_html(session, target_url)
    if html is None and target_url.startswith("https://"):
        target_url = "http://" + target_url[len("https://"):]
        raw["url"] = target_url
        html = fetch_html(session, target_url)

    if html is None:
        raw["status"] = "Failed"
        return raw

    data = extract_contacts_from_html(html, target_url)
    merge_data(raw, data)

    # If the homepage has no email, check up to 3 contact/about pages.
    if not raw["emails"]:
        for page in candidate_pages(target_url, data["contact_links"])[:3]:
            page_html = fetch_html(session, page, timeout=8)
            if not page_html:
                continue
            merge_data(raw, extract_contacts_from_html(page_html, page))
            if raw["emails"]:
                break

    time.sleep(0.3)  # Short pause to be gentle on the website.
    return raw


# ==========================================
# Step 2: browser scan (for JavaScript-loaded sites)
# ==========================================

def render_page(page, url: str):
    """Open a page in the browser and return the HTML after JavaScript has run."""
    try:
        page.goto(url, timeout=BROWSER_TIMEOUT_MS, wait_until="domcontentloaded")
        try:
            # Wait briefly for the network to settle (fine if it never does).
            page.wait_for_load_state("networkidle", timeout=5000)
        except Exception:
            pass
        return page.content()
    except Exception:
        return None


def browser_scan_site(page, raw: dict) -> bool:
    """Scan one site in the browser. Returns True if the page loaded."""
    html = render_page(page, raw["url"])
    if html is None:
        return False

    data = extract_contacts_from_html(html, raw["url"])
    merge_data(raw, data)

    # If the homepage has no email, check up to 2 contact pages in the browser.
    if not raw["emails"]:
        for link in candidate_pages(raw["url"], data["contact_links"])[:2]:
            sub_html = render_page(page, link)
            if sub_html:
                merge_data(raw, extract_contacts_from_html(sub_html, link))
            if raw["emails"]:
                break
    return True


def browser_pass(df: pd.DataFrame, indexes: list, raws: dict) -> int:
    """Scan sites that had no email, one by one, in a single browser."""
    rescued = 0
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        try:
            context = browser.new_context(user_agent=HEADERS["User-Agent"])

            # Blocking images, media and fonts makes scanning faster.
            context.route(
                "**/*",
                lambda route: route.abort()
                if route.request.resource_type in ("image", "media", "font")
                else route.continue_(),
            )

            for count, i in enumerate(indexes, start=1):
                raw = raws[i]
                page = context.new_page()
                try:
                    loaded = browser_scan_site(page, raw)
                except Exception:
                    loaded = False
                finally:
                    page.close()

                # Update the status when the browser step helped.
                if loaded and (raw["emails"] or raw["status"] == "Failed"):
                    raw["status"] = "OK (Browser)"
                if raw["emails"]:
                    rescued += 1

                print(f"[Browser {count}/{len(indexes)}] {df.iloc[i, 0]} -> {raw['status']} | {len(raw['emails'])} email(s)")
        finally:
            browser.close()
    return rescued


# ==========================================
# Main program
# ==========================================

def find_website_column(df: pd.DataFrame):
    """Find the website column: first one containing 'website', else one containing 'url'."""
    for col in df.columns:
        if "website" in str(col).lower():
            return col
    for col in df.columns:
        if "url" in str(col).lower():
            return col
    return None


def main():
    print("=" * 55)
    print("MAMUNIX Studios - B2B Lead & Email Enrichment Pipeline v3")
    print("=" * 55)

    # Read the input Excel file.
    try:
        df = pd.read_excel(INPUT_FILE)
    except FileNotFoundError:
        print(f"[ERROR] '{INPUT_FILE}' not found in the current folder.")
        return

    website_col = find_website_column(df)
    if not website_col:
        print("[ERROR] No 'Website' or 'URL' column found in the Excel file.")
        return

    # Remove only fully identical rows (different businesses sharing one site are flagged later).
    initial_count = len(df)
    df = df.drop_duplicates().reset_index(drop=True)
    total = len(df)
    print(f"[INFO] Loaded {initial_count} rows. Removed {initial_count - total} exact duplicate rows.")

    # Build a website key for every row.
    sites = df[website_col].tolist()
    keys = [site_key(s) for s in sites]

    # Remember the first row where each website appears.
    first_index = {}
    for i, key in enumerate(keys):
        if key and key not in first_index:
            first_index[key] = i

    # Decide which rows are scanned and which are only flagged.
    results = [None] * total
    to_scan = []
    for i, key in enumerate(keys):
        if not key:
            results[i] = empty_result("No Website")
        elif first_index[key] != i:
            results[i] = empty_result("Duplicate Website")
        else:
            to_scan.append(i)

    dup_count = sum(1 for r in results if r and r["Status"] == "Duplicate Website")
    print(f"[INFO] Scanning {len(to_scan)} unique websites from column '{website_col}' ({dup_count} duplicate-website rows will be flagged).\n")

    if CHECK_MX and not DNS_OK:
        print("[INFO] CHECK_MX is on but dnspython is not installed, so MX checks are skipped.")
        print("       Install: pip install dnspython\n")

    # ---------- Step 1: fast scan (several sites in parallel) ----------
    raws = {}
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        futures = {executor.submit(scan_with_requests, sites[i]): i for i in to_scan}
        for done, future in enumerate(as_completed(futures), start=1):
            i = futures[future]
            try:
                raws[i] = future.result()
            except Exception:
                raws[i] = new_raw("Error")
            print(f"[{done}/{len(to_scan)}] {df.iloc[i, 0]} -> {raws[i]['status']} | {len(raws[i]['emails'])} email(s)")

    # ---------- Step 2: browser scan for sites with no email ----------
    rescued = 0
    if USE_BROWSER_FALLBACK:
        if not PLAYWRIGHT_OK:
            print("\n[INFO] Playwright is not installed, so the browser step is skipped.")
            print("       Install: pip install playwright  then  playwright install chromium")
        else:
            retry_list = [
                i for i in to_scan
                if raws[i]["url"] and not raws[i]["emails"] and raws[i]["status"] in ("OK", "Failed")
            ]
            if retry_list:
                print(f"\n[INFO] Browser step: re-checking {len(retry_list)} websites with no email...\n")
                try:
                    rescued = browser_pass(df, retry_list, raws)
                except Exception as err:
                    # Keep the results from Step 1 even if the browser step crashes.
                    print(f"[WARNING] Browser step failed: {err}")
                    print("          Results from the fast scan will still be saved.")

    # ---------- Build the final results ----------
    for i in to_scan:
        results[i] = build_result(raws[i])

    enriched_df = pd.DataFrame(results)
    final_df = pd.concat([df, enriched_df], axis=1)

    # Save to Excel and auto-fit the column widths.
    try:
        with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
            final_df.to_excel(writer, index=False, sheet_name="Leads")
            ws = writer.sheets["Leads"]
            for col_cells in ws.columns:
                longest = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells)
                ws.column_dimensions[col_cells[0].column_letter].width = min(longest + 2, 60)
    except PermissionError:
        print(f"[ERROR] '{OUTPUT_FILE}' is open in Excel. Close it and run again.")
        return

    # Summary.
    found = (final_df["Best Email"] != "N/A").sum()
    print("\n" + "=" * 55)
    print(f"[SUCCESS] Saved to '{OUTPUT_FILE}'")
    print(f"[SUMMARY] Rows: {total} | Unique sites scanned: {len(to_scan)} | Emails found: {found} | Found by browser step: {rescued}")
    print("=" * 55)


if __name__ == "__main__":
    main()