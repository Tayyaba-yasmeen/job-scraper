import re
import os
import time
import random
import pandas as pd

from bs4 import BeautifulSoup
from urllib.parse import urljoin, urlsplit
from playwright.sync_api import sync_playwright
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill


BASE = "https://www.rozee.pk"
HEADLESS = False

ROLES = ["software developer", "data analyst", "digital marketing"]
PAGES_PER_ROLE = 1
LIMIT_PER_ROLE = None               

MAX_SCROLLS = 300
SCROLL_PAUSE = 2.5
STABLE_ROUNDS = 4

OUTPUT_FILE = "rozee_jobs.csv"

SEL = {
    "card":         "div#jobs div.job",
    "title_link":   "div.jobt h3 a",
    "panel":        "#job-detail",
    "title":        "h1.jtitle bdi",
    "company":      "h2.cname a",
    "requirements": 'div.jblk > div[dir="ltr"]',
    "skills":       "a.label.label-default",
}
DESC_SEL = f'{SEL["panel"]} {SEL["requirements"]}'
_last_desc = {"text": ""}
_pw = sync_playwright().start()
_browser = _pw.chromium.launch(headless=HEADLESS)
_page = _browser.new_page()          
_page2 = _browser.new_page()         

# ================= Helpers =================
def clean_text(s):
    s = (s or "").replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s.replace(" ,", ",")


def normalize(s):
    s = re.sub(r"[^a-z0-9 ]", "", (s or "").lower())
    return re.sub(r"\s+", " ", s).strip()


def clean_link(href):
    p = urlsplit(urljoin(BASE, href))
    return f"{p.scheme}://{p.netloc}{p.path}"          


def job_id(link):
    m = re.search(r"-(\d+)$", urlsplit(link).path)
    return m.group(1) if m else ""


def pick(soup, selector):
    el = soup.select_one(selector)
    return clean_text(el.get_text(" ", strip=True)) if el else ""


def row_value(soup, label):
    """div.jobd ki row se value, jaise label = 'Posting Date'."""
    for b in soup.select("div.jobd b"):
        if b.get_text(strip=True).lower().startswith(label.lower()):
            row = b.find_parent("div", class_="row")
            if row:
                cols = row.find_all("div", recursive=False)
                if len(cols) > 1:
                    return clean_text(cols[1].get_text(" ", strip=True))
    return ""

INCLUDE_HEADINGS = True     


def split_description(req_el):
   
    for li in req_el.find_all("li"):
        text = clean_text(li.get_text(" ", strip=True))
        li.clear()
        li.string = "- " + text if text else ""

    for br in req_el.find_all("br"):
        br.replace_with("\n")

    for blk in req_el.find_all(["p", "li", "div", "ul", "ol",
                                "h1", "h2", "h3", "h4", "h5", "h6"]):
        blk.insert(0, "\n")
        blk.append("\n")

    for b in req_el.find_all(["b", "strong"]):
        if b.find_parent(["p", "li"]) is None:
            b.insert(0, "\n")
            b.append("\n")

    lines = [clean_text(l) for l in req_el.get_text("").split("\n")]
    lines = [l for l in lines if l]

    DROP = ("responsibilit", "what you will do", "what you'll do", "what youll do",
            "key duties", "your role", "duties",
            "benefit", "we offer", "perks", "compensation", "salary",
            "equal employment", "equal opportunity", "interview process",
            "work location", "job details", "how to apply")
    KEEP = ("qualification", "requirement", "preferred", "skills",
            "will bring", "you bring", "you will need", "you need",
            "looking for", "who you are", "ideal candidate", "your profile",
            "experience", "education", "eligibility", "nice to have",
            "must have", "what we expect")

    kept = []
    mode = "keep"          
    for line in lines:
        low = line.lower()
        is_bullet = line.startswith(("-", "•", "*"))
        is_heading = len(line) < 80 and not is_bullet and not line.endswith(".")

        if is_heading:
            if any(w in low for w in KEEP):
                mode = "keep"
                if INCLUDE_HEADINGS:
                    kept.append(line.rstrip(":"))
                continue
            if any(w in low for w in DROP):
                mode = "drop"
                continue
            if mode == "keep" and INCLUDE_HEADINGS:
                kept.append(line.rstrip(":"))
            continue

        if mode == "keep":
            kept.append(line.lstrip("-•* ").strip())

    result = "\n".join(kept)
    return result if len(result) > 100 else "\n".join(l.lstrip("-•* ").strip() for l in lines)

def get_skills(soup):
    skills = []
    for a in soup.select(SEL["skills"]):
        t = clean_text(a.get_text(" ", strip=True))
        if t and t not in skills:
            skills.append(t)
    return ", ".join(skills)

# ================= Listing page =================
def load_listing_page(url):
    _page.goto(url, wait_until="domcontentloaded", timeout=60000)
    title_sel = f'{SEL["card"]} {SEL["title_link"]}'
    try:
        _page.wait_for_selector(title_sel, timeout=20000)
    except Exception:
        print("Warning: job titles were not found:", url)

    previous, stable = 0, 0
    for scroll in range(MAX_SCROLLS):
        current = _page.locator(title_sel).count()
        print(f"Scroll {scroll + 1}: {current} job titles loaded")

        stable = stable + 1 if current == previous else 0
        if stable >= STABLE_ROUNDS:
            print("No new jobs appearing. Stopping scroll.")
            break
        if LIMIT_PER_ROLE is not None and current >= LIMIT_PER_ROLE + 5:
            print("Test limit reached. Stopping scroll.")
            break

        previous = current
        _page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        time.sleep(SCROLL_PAUSE)

    return BeautifulSoup(_page.content(), "lxml")


def parse_listing_page(url):
    soup = load_listing_page(url)
    _last_desc["text"] = ""
    cards = soup.select(SEL["card"])
    print(f"Found {len(cards)} matching card containers")

    jobs = []
    for c in cards:
        a = c.select_one(SEL["title_link"])
        if not a or not a.get("href"):
            continue                                # placeholder card
        jobs.append({
            "title":  clean_text(a.get_text(" ", strip=True)),
            "link":   clean_link(a["href"]),
            "source": "rozee.pk",
        })
    return jobs

# ================= Detail (side panel) =================
def open_in_panel(job):
    jid = job_id(job["link"])
    link_sel = f'{SEL["card"]} {SEL["title_link"]}[href*="{jid}"]'
    try:
        loc = _page.locator(link_sel).first
        loc.scroll_into_view_if_needed(timeout=10000)
        loc.click(timeout=10000)
    except Exception as e:
        print("  click failed:", e)
        return None
    want = normalize(job["title"])
    matched = False
    for _ in range(30):                              # ~15 second
        try:
            got = normalize(_page.locator(f'{SEL["panel"]} {SEL["title"]}').first
                            .inner_text(timeout=500))
        except Exception:
            got = ""
        if got and (got == want or got in want or want in got):
            matched = True
            break
        time.sleep(0.5)
    if not matched:
        return None

    loaded = False
    for _ in range(40):                              # ~20 second
        try:
            txt = _page.locator(DESC_SEL).first.inner_text(timeout=500).strip()
        except Exception:
            txt = ""
        if txt and txt != _last_desc["text"]:
            _last_desc["text"] = txt
            loaded = True
            break
        time.sleep(0.5)
    if not loaded:
        print("  Warning: description load nahi hui")

    time.sleep(1)
    try:
        html = _page.locator(SEL["panel"]).first.inner_html(timeout=5000)
    except Exception:
        return None
    return BeautifulSoup(html, "lxml")


def open_full_page(job):
    _page2.goto(job["link"], wait_until="domcontentloaded", timeout=60000)
    try:
        _page2.wait_for_selector(SEL["title"], timeout=20000)
    except Exception:
        return None
    time.sleep(random.uniform(1, 2))
    return BeautifulSoup(_page2.content(), "lxml")


def parse_detail(job):
    soup = open_in_panel(job)
    if soup is None:
        print("  panel nahi mila, full page use ho raha hai")
        soup = open_full_page(job)
    if soup is None:
        return None

    req_el = soup.select_one(SEL["requirements"])

    if req_el:
        with open("debug_req.html", "w", encoding="utf-8") as f:
            f.write(str(req_el))
        print("  --- lines jo code dekh raha hai ---")
        for l in req_el.get_text("\n").split("\n"):
            if l.strip():
                print("  |", repr(l.strip())[:100])

    description = split_description(req_el) if req_el else ""
    skills = get_skills(soup)

    parts = [description]
    if skills:
        parts.append("Skills: " + skills)

    job["title"] = pick(soup, SEL["title"]) or job["title"]
    job["company"] = clean_text(pick(soup, SEL["company"]).rstrip(", "))
    job["location"] = row_value(soup, "Job Location")
    job["requirements"] = "\n".join(p for p in parts if p)
    job["posted"] = row_value(soup, "Posting Date")
    job["apply_link"] = job["link"]

    if not job["requirements"]:
        fname = f"debug_{job_id(job['link'])}.html"
        with open(fname, "w", encoding="utf-8") as f:
            f.write(str(soup))
        print("  requirements khali, HTML saved:", fname)

    time.sleep(random.uniform(1, 2))
    return job

# ================= Duplicates =================
def dedupe_listing(jobs):
    seen, out = set(), []
    for j in jobs:
        key = job_id(j["link"]) or j["link"]
        if key in seen:
            continue
        seen.add(key)
        out.append(j)
    return out


def dedupe_final(jobs):
    seen, out = set(), []
    for j in jobs:
        city = (j.get("location") or "").split(",")[0]
        key = (normalize(j["title"]), normalize(j["company"]), normalize(city))
        if key in seen:
            continue
        seen.add(key)
        out.append(j)
    return out


def page_url(role, page):
    url = f"{BASE}/job/jsearch/q/{role.replace(' ', '%20')}"
    if page > 0:
        url += f"/fpn/{page * 20}"
    return url

def save_pretty_excel(df, path="rozee_jobs.xlsx"):
    df.to_excel(path, index=False)
    wb = load_workbook(path)
    ws = wb.active

    widths = {"role": 18, "title": 32, "company": 28, "location": 24,
              "requirements": 90, "posted": 14, "apply_link": 45, "source": 12}
    for i, col in enumerate(df.columns, 1):
        ws.column_dimensions[ws.cell(1, i).column_letter].width = widths.get(col, 20)

    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2F5597")
        cell.alignment = Alignment(vertical="center")

    req_idx = list(df.columns).index("requirements")
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        lines = str(row[req_idx].value or "").count("\n") + 1
        ws.row_dimensions[row[0].row].height = min(15 * lines, 180)

    ws.freeze_panes = "A2"
    wb.save(path)
# ================= Main =================
COLUMNS = ["role", "title", "company", "location", "requirements",
           "posted", "apply_link", "source"]

if __name__ == "__main__":
    try:
        full = []
        for role in ROLES:
            print(f"\nSearching for: {role}")

            role_jobs = []
            for page in range(PAGES_PER_ROLE):
                try:
                    role_jobs += parse_listing_page(page_url(role, page))
                except Exception as e:
                    print("Failed listing:", e)

            role_jobs = dedupe_listing(role_jobs)
            if LIMIT_PER_ROLE is not None:
                role_jobs = role_jobs[:LIMIT_PER_ROLE]
            print(f"Unique jobs to open: {len(role_jobs)}")

            for i, j in enumerate(role_jobs, 1):
                print(f"Detail {i}/{len(role_jobs)}: {j['title']}")
                try:
                    d = parse_detail(j)
                    if d:
                        d["role"] = role
                        full.append(d)
                except Exception as e:
                    print("  Detail failed:", e)

        scraped = len(full)
        full = dedupe_final(full)
        df = pd.DataFrame(full).reindex(columns=COLUMNS).fillna("")

        # ---- missing fields report ----
        print("\n--- Missing fields ---")
        for col in COLUMNS[1:-1]:
            print(f"{col:13}: {(df[col].astype(str).str.strip() == '').sum()} missing")

        # ---- only complete rows ----
        required = ["title", "company", "location", "requirements", "posted", "apply_link"]
        complete = df[df[required].apply(lambda r: all(str(v).strip() for v in r), axis=1)]

        # ---- merge with the existing file and remove duplicates ----
        if os.path.exists(OUTPUT_FILE):
            old = pd.read_csv(OUTPUT_FILE, encoding="utf-8-sig").fillna("")
            print("\nPurani file mein jobs:", len(old))
            combined = pd.concat([old, complete], ignore_index=True)
        else:
            combined = complete.copy()

        combined["_jid"] = combined["apply_link"].apply(job_id)
        combined = combined.drop_duplicates(subset="_jid", keep="last")
        combined["_key"] = (combined["title"].map(normalize) + "|" +
                            combined["company"].map(normalize) + "|" +
                            combined["location"].astype(str).str.split(",").str[0].map(normalize))
        combined = combined.drop_duplicates(subset="_key", keep="last")
        combined = combined.drop(columns=["_jid", "_key"])

        combined.to_csv(OUTPUT_FILE, index=False, encoding="utf-8-sig")
        save_pretty_excel(combined)
        print("Pretty Excel saved: rozee_jobs.xlsx")
        # ---- report ----
        print("\n========== REPORT ==========")
        print("Scraped          :", scraped)
        print("After dedupe     :", len(df))
        print("Complete (new)   :", len(complete))
        print("Total in file    :", len(combined))
        print("Saved to         :", OUTPUT_FILE)
        print("\nPer role:")
        print(combined["role"].value_counts().to_string())

    finally:
        _browser.close()
        _pw.stop()