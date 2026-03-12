"""
core.py — LeadPulse combined scraper + email harvester logic.
Called by Django views via a background thread.
All terminal output is sent to a queue so the UI can stream it live.
"""

import re
import time
import queue
import threading
import requests
from bs4 import BeautifulSoup
from urllib.parse import urlencode, urljoin, urlparse
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Constants ─────────────────────────────────────────────────────────────────
BASE_URL = "https://dentons.net"
HEADERS  = {
    "User-Agent":      "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0.0.0 Safari/537.36",
    "Accept":          "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-GB,en;q=0.5",
    "Referer":         "https://dentons.net/",
}
IGNORE_EMAIL_DOMAINS = {
    "example.com","domain.com","email.com","test.com","sentry.io",
    "wixpress.com","w3.org","schema.org","jquery.com","google.com",
    "facebook.com","twitter.com","instagram.com","linkedin.com","youtube.com",
}
EMAIL_REGEX = re.compile(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}")

COL_EMAIL      = 5
COL_WEBSITE    = 6
DATA_START_ROW = 4


# ── Helpers ───────────────────────────────────────────────────────────────────

def to_slug(text):
    return re.sub(r"[^a-z0-9]+", "-", text.lower()).strip("-")


def is_valid_email(email):
    if not email or "@" not in email:
        return False
    domain = email.split("@")[-1].lower()
    if domain in IGNORE_EMAIL_DOMAINS:
        return False
    if re.search(r"\.(png|jpg|gif|svg|css|js|woff)$", domain):
        return False
    return True


def extract_emails_from_html(html):
    soup   = BeautifulSoup(html, "html.parser")
    emails = set()
    for a in soup.select("a[href^='mailto:']"):
        e = a["href"].replace("mailto:", "").split("?")[0].strip().lower()
        if is_valid_email(e):
            emails.add(e)
    for m in EMAIL_REGEX.findall(html):
        if is_valid_email(m.lower()):
            emails.add(m.lower())
    return emails


def get_contact_urls(base_url, soup):
    kw   = re.compile(r"contact|about|get.in.touch|reach.us|email.us|enquir", re.I)
    urls = []
    for a in soup.select("a[href]"):
        href = a.get("href","")
        text = a.get_text(strip=True)
        if kw.search(href) or kw.search(text):
            full = urljoin(base_url, href)
            if urlparse(full).netloc == urlparse(base_url).netloc and full not in urls:
                urls.append(full)
    return urls[:2]


def fetch_email_from_website(url, log):
    sess = requests.Session()
    sess.headers.update(HEADERS)
    pages   = [url]
    checked = set()

    for page_url in pages:
        if page_url in checked:
            continue
        checked.add(page_url)
        try:
            resp = sess.get(page_url, timeout=10, allow_redirects=True)
            if resp.status_code != 200:
                continue
            emails = extract_emails_from_html(resp.text)
            if emails:
                domain = urlparse(url).netloc.replace("www.", "")
                pref   = [e for e in emails if domain in e]
                return pref[0] if pref else sorted(emails)[0]
            if page_url == url and len(pages) < 3:
                soup = BeautifulSoup(resp.text, "html.parser")
                for cu in get_contact_urls(url, soup):
                    if cu not in pages:
                        pages.append(cu)
        except Exception as e:
            log(f"      [FETCH ERROR] {page_url} — {e}")
        time.sleep(0.8)
    return ""


# ── Excel helpers ─────────────────────────────────────────────────────────────

def _style(cell, bg, bold=False, hyperlink=None, font_color="1A1A1A"):
    thin   = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    cell.fill      = PatternFill("solid", fgColor=bg)
    cell.border    = border
    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    cell.font      = Font(name="Arial", bold=bold, size=10, color=font_color,
                          underline="single" if hyperlink else None)
    if hyperlink:
        cell.hyperlink = hyperlink


# ── Email type classifier ────────────────────────────────────────────────────

# Keywords that suggest info/general mailboxes
INFO_PREFIXES = {
    "info", "information", "general", "hello", "hi", "hey", "greetings",
    "enquir", "enquiry", "enquiries", "inquiry", "inquiries",
    "contact", "contactus", "getintouch", "reach", "connect",
    "office", "offices", "admin", "administration", "reception",
    "welcome", "team", "us", "we", "our",
}

# Keywords that suggest media / press / PR mailboxes
MEDIA_PREFIXES = {
    "media", "press", "pr", "publicrelations", "public.relations",
    "communications", "comms", "news", "newsroom", "journalist",
    "editorial", "editor", "broadcast", "photography", "photo",
    "marketing", "mktg", "brand", "branding", "advertis",
    "promotions", "promo", "events", "event", "partnerships", "partner",
    "sponsorship", "sponsor", "collab", "collaboration",
    "digital", "social", "socialmedia", "content",
}


def classify_email(email):
    """
    Returns one of: 'info', 'media', or 'personal'
    - info   : generic business contact (info@, contact@, hello@, enquiries@, etc.)
    - media  : marketing / press / PR (media@, press@, marketing@, events@, etc.)
    - personal: everything else (name@, sales@, john.smith@, etc.)
    """
    if not email or "@" not in email:
        return "personal"
    prefix = email.split("@")[0].lower()
    prefix_clean = re.sub(r"[^a-z]", "", prefix)

    # Check media first (more specific)
    for kw in MEDIA_PREFIXES:
        if prefix_clean == kw or prefix_clean.startswith(kw):
            return "media"

    # Then info/general
    for kw in INFO_PREFIXES:
        if prefix_clean == kw or prefix_clean.startswith(kw):
            return "info"

    return "personal"


# ── Shared sheet writer ───────────────────────────────────────────────────────

def _write_data_sheet(wb, sheet_name, records, category, city,
                      header_color, light_bg, mid_bg, tab_color=None):
    """
    Write a formatted data sheet. Returns the worksheet.
    header_color, light_bg, mid_bg: hex strings without #
    """
    WHITE  = "FFFFFF"
    GREY   = "F5F5F5"
    thin   = Side(style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name)
    if tab_color:
        ws.sheet_properties.tabColor = tab_color

    cols   = ["#", "Business Name", "Phone", "Address", "Email", "Website", "Listing URL"]
    widths = [5,    32,               22,      40,         32,      38,        52]

    # Title row
    ws.merge_cells("A1:G1")
    tc           = ws["A1"]
    tc.value     = f"LeadPulse — {category.title()} in {city.title()}  [{sheet_name}]"
    tc.font      = Font(name="Arial", bold=True, size=13, color=WHITE)
    tc.fill      = PatternFill("solid", fgColor=header_color)
    tc.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    # Meta row
    ws.merge_cells("A2:G2")
    mc           = ws["A2"]
    mc.value     = f"{len(records)} records  |  {sheet_name} emails  |  {category} · {city}"
    mc.font      = Font(name="Arial", size=10, color=header_color)
    mc.fill      = PatternFill("solid", fgColor=light_bg)
    mc.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 18

    # Header row
    for ci, (h, w) in enumerate(zip(cols, widths), 1):
        cell           = ws.cell(row=3, column=ci, value=h)
        cell.font      = Font(name="Arial", bold=True, size=11, color=WHITE)
        cell.fill      = PatternFill("solid", fgColor=header_color)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border    = border
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[3].height = 22

    # Data rows
    for ri, rec in enumerate(records, 1):
        er  = ri + 3
        bg  = mid_bg if ri % 2 == 0 else WHITE
        row = [ri, rec.get("name",""), rec.get("phone",""), rec.get("address",""),
               rec.get("email",""), rec.get("website",""), rec.get("listing_url","")]
        for ci, val in enumerate(row, 1):
            cell           = ws.cell(row=er, column=ci, value=val)
            cell.font      = Font(name="Arial", size=10, color="1A1A1A")
            cell.fill      = PatternFill("solid", fgColor=bg)
            cell.alignment = Alignment(
                horizontal="center" if ci == 1 else "left",
                vertical="center", wrap_text=True
            )
            cell.border = border
            if ci == 5 and val and "@" in str(val):
                cell.hyperlink = f"mailto:{val}"
                cell.font = Font(name="Arial", size=10, color="0563C1", underline="single")
            elif ci in (6, 7) and val and str(val).startswith("http"):
                cell.hyperlink = val
                cell.font = Font(name="Arial", size=10, color="0563C1", underline="single")
        ws.row_dimensions[er].height = 20

    ws.freeze_panes = "A4"
    return ws


# ── Main Excel builder ────────────────────────────────────────────────────────

def build_excel(results, category, city, filepath):
    wb = Workbook()

    # Remove default sheet — we'll create named ones
    default = wb.active
    wb.remove(default)

    # ── Sheet 1: All Results ──────────────────────────────────────────────────
    ws_all = _write_data_sheet(
        wb, "All Results", results, category, city,
        header_color="1A5C38", light_bg="E8F5E9", mid_bg="F0FAF3",
        tab_color="1A5C38",
    )

    # ── Classify emails ───────────────────────────────────────────────────────
    info_recs    = []
    media_recs   = []
    personal_recs = []
    no_email_recs = []

    for rec in results:
        email = rec.get("email", "")
        if not email or "@" not in str(email):
            no_email_recs.append(rec)
            continue
        etype = classify_email(email)
        if etype == "info":
            info_recs.append(rec)
        elif etype == "media":
            media_recs.append(rec)
        else:
            personal_recs.append(rec)

    # ── Sheet 2: Info / General emails ───────────────────────────────────────
    _write_data_sheet(
        wb, "Info Emails", info_recs, category, city,
        header_color="1565C0", light_bg="E3F2FD", mid_bg="EEF5FD",
        tab_color="1565C0",
    )

    # ── Sheet 3: Media / Marketing emails ────────────────────────────────────
    _write_data_sheet(
        wb, "Media Emails", media_recs, category, city,
        header_color="6A1B9A", light_bg="F3E5F5", mid_bg="F8F0FB",
        tab_color="6A1B9A",
    )

    # ── Sheet 4: Personal / Direct emails ────────────────────────────────────
    _write_data_sheet(
        wb, "Personal Emails", personal_recs, category, city,
        header_color="BF360C", light_bg="FBE9E7", mid_bg="FDF2F0",
        tab_color="BF360C",
    )

    # ── Sheet 5: No Email ────────────────────────────────────────────────────
    _write_data_sheet(
        wb, "No Email", no_email_recs, category, city,
        header_color="546E7A", light_bg="ECEFF1", mid_bg="F5F7F8",
        tab_color="546E7A",
    )

    # ── Sheet 6: Summary ─────────────────────────────────────────────────────
    _write_summary(
        wb, results, category, city,
        info_recs, media_recs, personal_recs, no_email_recs,
    )

    wb.save(filepath)
    return filepath


def _write_summary(wb, results, category, city,
                   info_recs, media_recs, personal_recs, no_email_recs):
    DARK_GREEN  = "1A5C38"
    LIGHT_GREEN = "E8F5E9"
    MID_GREEN   = "C8E6C9"
    WHITE       = "FFFFFF"
    thin        = Side(style="thin", color="CCCCCC")
    border      = Border(left=thin, right=thin, top=thin, bottom=thin)

    if "Summary" in wb.sheetnames:
        ws2 = wb["Summary"]
        ws2.delete_rows(1, ws2.max_row)
    else:
        ws2 = wb.create_sheet("Summary")

    ws2.sheet_properties.tabColor = "E65100"
    ws2.column_dimensions["A"].width = 32
    ws2.column_dimensions["B"].width = 14
    ws2.column_dimensions["C"].width = 14

    # ── Title ─────────────────────────────────────────────────────────────────
    ws2.merge_cells("A1:C1")
    st           = ws2["A1"]
    st.value     = "Scrape & Harvest Summary"
    st.font      = Font(name="Arial", bold=True, size=14, color=WHITE)
    st.fill      = PatternFill("solid", fgColor=DARK_GREEN)
    st.alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 32

    filled = lambda f: sum(1 for r in results if r.get(f))
    total_with_email = len(info_recs) + len(media_recs) + len(personal_recs)

    # ── Section helper ────────────────────────────────────────────────────────
    def section_header(row, label, color):
        ws2.merge_cells(f"A{row}:C{row}")
        c           = ws2[f"A{row}"]
        c.value     = label
        c.font      = Font(name="Arial", bold=True, size=11, color=WHITE)
        c.fill      = PatternFill("solid", fgColor=color)
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws2.row_dimensions[row].height = 20

    def data_row(row, label, value, count=None, bg="FFFFFF", bold_label=False):
        a = ws2.cell(row=row, column=1, value=label)
        b = ws2.cell(row=row, column=2, value=value)
        c = ws2.cell(row=row, column=3, value=count if count is not None else "")

        pct_str = ""
        if count is not None and len(results) > 0:
            pct_str = f"{count/len(results)*100:.0f}%"
        c.value = pct_str if count is not None else ""

        for cell in (a, b, c):
            cell.fill      = PatternFill("solid", fgColor=bg)
            cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            cell.border    = border
            cell.font      = Font(name="Arial", size=10,
                                  bold=(cell == a and bold_label))
        b.alignment = Alignment(horizontal="center", vertical="center")
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws2.row_dimensions[row].height = 19

    def divider(row):
        for ci in range(1, 4):
            c      = ws2.cell(row=row, column=ci, value="")
            c.fill = PatternFill("solid", fgColor="E0E0E0")
        ws2.row_dimensions[row].height = 4

    # ── Column headers ────────────────────────────────────────────────────────
    ws2.merge_cells("A2:A2")
    for ci, label in enumerate(["Metric", "Count", "% of Total"], 1):
        c           = ws2.cell(row=2, column=ci, value=label)
        c.font      = Font(name="Arial", bold=True, size=10, color="4A4A4A")
        c.fill      = PatternFill("solid", fgColor="F5F5F5")
        c.alignment = Alignment(horizontal="center" if ci > 1 else "left",
                                vertical="center", indent=1 if ci == 1 else 0)
        c.border    = border
    ws2.row_dimensions[2].height = 20

    r = 3

    # ── Overview ──────────────────────────────────────────────────────────────
    section_header(r, "  📊  Overview", DARK_GREEN); r += 1
    data_row(r, "Category",          category,       bg="F9FFF9"); r += 1
    data_row(r, "City",              city,            bg="FFFFFF"); r += 1
    data_row(r, "Scrape Date",       datetime.now().strftime("%Y-%m-%d %H:%M"), bg="F9FFF9"); r += 1
    data_row(r, "Total Records",     len(results),    len(results), bg="FFFFFF", bold_label=True); r += 1
    divider(r); r += 1

    # ── Record completeness ───────────────────────────────────────────────────
    section_header(r, "  📋  Record Completeness", "2E7D32"); r += 1
    data_row(r, "With Business Name", filled("name"),    filled("name"),    bg="F9FFF9"); r += 1
    data_row(r, "With Phone Number",  filled("phone"),   filled("phone"),   bg="FFFFFF"); r += 1
    data_row(r, "With Address",       filled("address"), filled("address"), bg="F9FFF9"); r += 1
    data_row(r, "With Website",       filled("website"), filled("website"), bg="FFFFFF"); r += 1
    data_row(r, "With Email",         total_with_email,  total_with_email,  bg="F9FFF9", bold_label=True); r += 1
    data_row(r, "No Email Found",     len(no_email_recs),len(no_email_recs),bg="FFF8F8"); r += 1
    divider(r); r += 1

    # ── Email breakdown ───────────────────────────────────────────────────────
    section_header(r, "  📧  Email Type Breakdown", "1565C0"); r += 1
    data_row(r, "ℹ  Info / General Emails",
             len(info_recs), len(info_recs),    bg="EEF5FD", bold_label=True); r += 1
    data_row(r, "   (info@, contact@, hello@, enquiries@…)",
             "", None, bg="F5F9FF"); r += 1
    data_row(r, "📣  Media / Marketing Emails",
             len(media_recs), len(media_recs),  bg="F8F0FB", bold_label=True); r += 1
    data_row(r, "   (media@, press@, marketing@, events@…)",
             "", None, bg="FBF5FF"); r += 1
    data_row(r, "👤  Personal / Direct Emails",
             len(personal_recs), len(personal_recs), bg="FDF2F0", bold_label=True); r += 1
    data_row(r, "   (name@, sales@, direct address…)",
             "", None, bg="FFF7F5"); r += 1
    divider(r); r += 1

    # ── Sheet guide ───────────────────────────────────────────────────────────
    section_header(r, "  📂  Sheet Guide", "37474F"); r += 1
    guide = [
        ("All Results",     "Every record from this scrape",         "F9FFF9"),
        ("Info Emails",     "Generic / contact mailboxes",           "EEF5FD"),
        ("Media Emails",    "Press, marketing & PR mailboxes",       "F8F0FB"),
        ("Personal Emails", "Direct / personal email addresses",     "FDF2F0"),
        ("No Email",        "Records where no email was found",      "F5F7F8"),
        ("Summary",         "This sheet — overview & stats",         "FFF8F0"),
    ]
    for name, desc, bg in guide:
        a = ws2.cell(row=r, column=1, value=name)
        b = ws2.cell(row=r, column=2)
        ws2.merge_cells(f"B{r}:C{r}")
        b.value = desc
        for cell in (a, b):
            cell.fill      = PatternFill("solid", fgColor=bg)
            cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
            cell.border    = border
            cell.font      = Font(name="Arial", size=10)
        a.font = Font(name="Arial", size=10, bold=True)
        ws2.row_dimensions[r].height = 19
        r += 1


# ── Phase 1: Scrape Dentons listings ─────────────────────────────────────────

def scrape_search_page(session, cat_slug, city_slug, page, log):
    base = f"{BASE_URL}/results/{cat_slug}/{city_slug}/within-100-miles/order-by-relevance"
    url  = f"{base}?page={page}" if page > 1 else base
    log(f"  [Page {page}] {url}")

    try:
        resp = session.get(url, timeout=15)
        resp.raise_for_status()
    except Exception as e:
        log(f"  [ERROR] {e}")
        return [], False

    soup    = BeautifulSoup(resp.text, "html.parser")
    records = []

    for li in soup.select("li"):
        name_tag = li.select_one("h3 a, h2 a")
        if not name_tag:
            continue
        name        = name_tag.get_text(strip=True)
        detail_href = name_tag.get("href","")
        detail_url  = (BASE_URL + detail_href) if detail_href.startswith("/") else detail_href

        # Address — confirmed class from DevTools
        address = ""
        for sel in ["div.inline-address-sm","div.inline-address","[class*='inline-address']"]:
            el = li.select_one(sel)
            if el:
                for icon in el.select("i"):
                    icon.decompose()
                txt = re.sub(r"\s+", " ", el.get_text(separator=" ", strip=True)).strip()
                if txt:
                    address = txt
                    break

        phones = []
        for a in li.select("a[href^='tel:']"):
            num = a.get_text(strip=True)
            if num and num not in phones:
                phones.append(num)
        phone = " / ".join(phones)

        website = ""
        for a in li.select("a[href^='http']"):
            href = a.get("href","")
            if "dentons.net" not in href:
                website = href
                break

        if name:
            records.append({
                "name": name, "phone": phone, "address": address,
                "email": "", "website": website, "listing_url": detail_url,
            })

    has_next = bool(soup.find("a", string=re.compile(r"Next", re.I)))
    log(f"  -> {len(records)} listings found on page {page}")
    return records, has_next


def get_email_from_detail(session, url, log):
    if not url:
        return ""
    try:
        resp = session.get(url, timeout=12)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")
        for a in soup.select("a[href^='mailto:']"):
            email = a["href"].replace("mailto:","").split("?")[0].strip()
            if email and "@" in email:
                return email
    except Exception as e:
        log(f"    [DETAIL ERROR] {e}")
    return ""


# ── Main combined runner ──────────────────────────────────────────────────────

def run_scraper(category, city, max_pages, output_path, log_queue, cancel_event=None):
    """
    Main entry point called from Django view in a background thread.
    Sends log lines to log_queue. Puts ("DONE", filepath) or ("ERROR", msg) when finished.
    """
    def log(msg):
        log_queue.put(("LOG", msg))

    def is_cancelled():
        return cancel_event is not None and cancel_event.is_set()


    try:
        cat_slug  = to_slug(category)
        city_slug = to_slug(city)
        session   = requests.Session()
        session.headers.update(HEADERS)

        # ── Phase 1: Scrape search pages ────────────────────────────────
        log("=" * 60)
        log(f"  PHASE 1 — Scraping business listings")
        log(f"  Category : {category}  |  City: {city}  |  Max pages: {max_pages}")
        log("=" * 60)

        all_records = []
        for page in range(1, max_pages + 1):
            records, has_next = scrape_search_page(session, cat_slug, city_slug, page, log)
            all_records.extend(records)
            if not records or not has_next:
                break
            if is_cancelled():
                break
            time.sleep(1.5)

        log(f"\n  Total listings collected: {len(all_records)}")

        if not all_records:
            log_queue.put(("ERROR", "No listings found. Check category/city spelling."))
            return

        # ── Phase 2: Get email from each detail page ─────────────────────
        log("\n" + "=" * 60)
        log(f"  PHASE 2 — Fetching emails from Dentons detail pages")
        log("=" * 60)

        for i, rec in enumerate(all_records, 1):
            log(f"  [{i:>4}/{len(all_records)}] {rec['name'][:45]:<45}", )
            email = get_email_from_detail(session, rec["listing_url"], log)
            rec["email"] = email
            log(f"    -> {email if email else '(no email on Dentons)'}")
            if is_cancelled():
                log("  ⚠  Cancelled by user.")
                log_queue.put(("CANCELLED", ""))
                return
            time.sleep(0.8)

        # ── Phase 3: Email harvester — visit business websites ────────────
        no_email_with_site = [r for r in all_records if not r["email"] and r["website"].startswith("http")]
        log("\n" + "=" * 60)
        log(f"  PHASE 3 — Email Harvester (visiting business websites)")
        log(f"  Records missing email but have website: {len(no_email_with_site)}")
        log("=" * 60)

        for i, rec in enumerate(no_email_with_site, 1):
            log(f"  [{i:>4}/{len(no_email_with_site)}] {rec['name'][:40]:<40} -> {rec['website'][:45]}")
            email = fetch_email_from_website(rec["website"], log)
            if email:
                rec["email"] = email
                log(f"    ✓ Found: {email}")
            else:
                log(f"    ✗ Not found")
            if is_cancelled():
                log("  ⚠  Cancelled by user — saving partial results...")
                break
            time.sleep(1.0)

        # ── Phase 4: Save Excel ──────────────────────────────────────────
        log("\n" + "=" * 60)
        log(f"  PHASE 4 — Saving Excel file")
        log("=" * 60)

        build_excel(all_records, category, city, output_path)

        filled_emails = sum(1 for r in all_records if r.get("email"))
        log(f"\n  ✓ File saved: {output_path}")
        log(f"\n  ── Final Summary ──────────────────────────────────")
        log(f"  Total records   : {len(all_records)}")
        log(f"  With phone      : {sum(1 for r in all_records if r.get('phone'))}")
        log(f"  With address    : {sum(1 for r in all_records if r.get('address'))}")
        log(f"  With website    : {sum(1 for r in all_records if r.get('website'))}")
        log(f"  With email      : {filled_emails}")
        log(f"  ───────────────────────────────────────────────────")

        log_queue.put(("DONE", output_path))

    except Exception as e:
        import traceback
        log(f"\n[FATAL ERROR] {e}")
        log(traceback.format_exc())
        log_queue.put(("ERROR", str(e)))
