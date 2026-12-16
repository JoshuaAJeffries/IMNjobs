"""
Rebuilds the Excel macro as a script.

Reads the Ultra-Staff job feed, transforms EVERY job (all branches), and writes:
  output/IMN_jobs_published.xml     - the transformed feed
  output/IMNjobs_transform_notes.csv     - one row per value that didn't match what the
                                   script expects, so a person can check it

Usage:
  python IMNjobs_transform.py                 # fetch from the SOURCE_URL secret
  python IMNjobs_transform.py local.xml       # use a saved copy instead (for testing)
"""
import csv
import os
import re
import sys
import urllib.request
from collections import Counter
from pathlib import Path

from lxml import etree

SOURCE_URL = os.environ.get("SOURCE_URL", "")  # set as a repository SECRET (it contains the API key)
OUTPUT = Path("output/IMN_jobs_published.xml")
NOTES_FILE = Path("output/IMNjobs_transform_notes.csv")

# ---------------------------------------------------------------------------
# COMPANY NAME, by branch code. Branches not listed keep the feed's value.
# To use one name for every job, set COMPANY_DEFAULT = "Clinical Magnet".
# ---------------------------------------------------------------------------
COMPANY_BY_BRANCH = {
    "500": "Clinical Magnet",
}
COMPANY_DEFAULT = None   # None = keep what the feed says ("Icon Medical")

# ---------------------------------------------------------------------------
# BRANCHES TO LEAVE OUT of the published file. Every other branch is kept,
# including new ones that appear later (those also get a note).
#   200 = Anesthesia, 400 = CM Physicians, 500 = Clinical Magnet
# ---------------------------------------------------------------------------
EXCLUDE_BRANCHCODES = {"200", "400", "500"}

# Also leave out any job with one of these job types (exact match, upper/lower case ignored)
EXCLUDE_JOBTYPES = {"Permanent"}
# ...EXCEPT Permanent jobs whose title contains one of these (upper/lower case and
# hyphens ignored, so "Temp-to-Perm" and "TEMP TO PERM" both count)
ALLOW_PERMANENT_TITLE_WORDS = ["Temp to Perm", "Locums to Hire", "Locum to Hire"]
# ...or whose title contains any of these words (upper/lower case ignored).
# This applies even to Temp to Perm / Locums to Hire titles.
EXCLUDE_TITLE_WORDS = ["Direct hire", "Direct-hire", "Directhire"]

# ---------------------------------------------------------------------------
# RENAME branchdesc values (exact match, upper/lower case ignored)
# ---------------------------------------------------------------------------
BRANCHDESC_RENAMES = {
    "Dental": "ICON Dental",
    "Medical": "ICON Medical",
    "Advanced Practice": "ICON Medical",
}

# ---------------------------------------------------------------------------
# WHAT THE SCRIPT EXPECTS. Anything else gets a note in IMNjobs_transform_notes.csv.
# Add a value here once you've checked it and it's fine.
# ---------------------------------------------------------------------------
KNOWN_BRANCHCODES = {"100", "120", "150", "200", "400", "500"}
KNOWN_JOBTYPES = {"Permanent", "Temporary"}
KNOWN_COUNTRIES = {"US"}
EXPECTED_SOURCE_COMPANY = "Icon Medical"
EXPECTED_SOURCE_ELEMENTS = {
    "title", "date", "referencenumber", "url", "company", "city", "state", "country",
    "postalcode", "description", "jobtype", "branchcode", "branchdesc", "lobcode",
    "lobdesc", "category", "salary", "requirements", "orderjobtype", "job_starttime",
    "job_endtime", "additionalinfo", "customfilter1", "customfilter2", "customfilter3",
    "repfirstname", "replastname", "repemail", "featured", "customdisplaylocation",
    "industrycode", "industrydesc",
}
REQUIRED = ["title", "referencenumber", "city", "state", "description",
            "jobtype", "branchcode", "lobdesc", "category"]
ANNUAL_RANGE = (20_000, 1_000_000)   # yearly pay outside this range gets a note
# Characters the description clean-up is meant to convert; a note if any is left over
LEFTOVER_FORMATTING = ["&nbsp;", "&ldquo;", "&rdquo;", "&rsquo;", "&ndash;", "&mdash;", "&bull;"]

# ---------------------------------------------------------------------------
# ELEMENTS IN THE OUTPUT, IN THIS ORDER (everything else is dropped).
# To rename one in the output, change the second name, e.g. ("category", "jobcategory").
# ---------------------------------------------------------------------------
FIELDS = [
    ("title", "title"),
    ("referencenumber", "referencenumber"),
    ("company", "company"),
    ("city", "city"),
    ("state", "state"),
    ("country", "country"),
    ("postalcode", "postalcode"),
    ("description", "description"),
    ("jobtype", "jobtype"),
    ("branchcode", "branchcode"),
    ("branchdesc", "branchdesc"),
    ("lobcode", "lobcode"),
    ("lobdesc", "lobdesc"),
    ("category", "category"),
    ("salarylow", "salarylow"),
    ("salaryhigh", "salaryhigh"),
    ("industrydesc", "industrydesc"),
]

# Elements written even when blank (as <name></name>). Other blank elements are left out.
KEEP_EMPTY = {"salarylow", "salaryhigh", "industrydesc"}

# ---------------------------------------------------------------------------
# SALARY
# ---------------------------------------------------------------------------
DEFAULT_HOURS_PER_WEEK = 40     # used when the salary text doesn't say how many hours
HOURS_PER_DAY = 8               # used to turn a daily rate into a weekly one
WEEKS_PER_YEAR = 52
ANNUALIZE_JOBTYPES = {"Permanent"}

# ---------------------------------------------------------------------------
# FIND / REPLACE  - copied in order from the macro. Like Excel, matching ignores
# upper/lower case and runs top to bottom, each rule on the result of the last.
# ---------------------------------------------------------------------------
DESCRIPTION_REPLACEMENTS = [
    ("</div><div>", "<br>"),
    ("<h6>", "<br>"),
    ('<li data-stringify-border="0" data-stringify-indent="0">', "<li>"),
    ("&bull;", "<br>"),
    ("&ldquo;", '"'),
    ("&rdquo;", '"'),
    ("&rsquo;", "'"),
    ("Never", "<br>Never"),
    ("We offer weekly ", "<br>We offer weekly "),
    ("All ICON ", "<br>All ICON "),
    ('<span style="background-color: initial;">', ""),
    ('<strong style="background-color: initial;">', ""),
    ("</h6>", ""),
    ('<ul data-border="0" data-indent="0" data-stringify-type="unordered-list">', "<ul>"),
    ('<span style="font-family: Arial, Helvetica, sans-serif; font-size: 14px;">', ""),
    ('<span style="font-family: Arial,Helvetica,sans-serif;">', ""),
    ('<span style="font-family: Tahoma,Geneva,sans-serif;"><span style="font-size: 12px;">', ""),
    ('<span style="font-size: 14px;">', ""),
    ('<ul style="list-style-type: disc;">', "<ul>"),
    ("<strong>", ""),
    ("</strong>", ""),
    ("</span>", ""),
    ("<span>", ""),
    ('<ul type="disc">', "<ul>"),
    ("&nbsp;", " "),
    ("&ndash;", " - "),
    ("&mdash;", " -- "),
    ("<br><br>", "<br>"),
    ("<u>", "\n"),
]

CATEGORY_REPLACEMENTS = [
    ("Cardiology Non Invasive", "Cardiologist"),
    ("Cardiology Interventional", "Cardiologist"),
    ("Cardiology Electrophysiology", "Cardiologist"),
    ("Cardiology", "Cardiologist"),
    ("Cardiothoracic Surgery", "Surgeon (Cardiothoracic)"),
    ("Certified Nursing Assistant (CNA)", "CNA"),
    ("Case Management(RN)", "Case Manager (RN)"),
    ("Dentistry", "Dentist"),
    ("Dermatology", "Dermatologist"),
    ("Family Medicine", "Physician (Family Medicine)"),
    ("Emergency Medicine", "Physician (Emergency Medicine)"),
    ("Internal Medicine", "Physician (Internal Medicine)"),
    ("Maternal Fetal Medicine - Perinatology", "Perinatologist"),
    ("Geriatrics", "Geriatrician"),
    ("Gynecologic Oncology", "Oncologist (Gynecologic)"),
    ("Gastroenterology", "Gastroenterologist"),
    ("General Surgery", "Surgeon (General)"),
    ("Orthopaedic Surgery", "Surgeon (Orthopaedic)"),
    ("Hematology Oncology", "Oncologist (Hematology)"),
    ("NICU (RN)", "Nurse Practitioner (NICU)"),
    ("Neurology Hospitalist", "NeuroHospitalist"),
    ("Neurology Adult", "NeuroHospitalist"),
    ("Neurology - Radiology", "Radiologist (Neurology)"),
    ("Obstetrics Gynecology", "OBGYN"),
    ("OT Assistant", "COTA"),
    ("Otolaryngology - Ear, Nose & Throat", "Otolaryngologist (ENT)"),
    ("Physical Medicine and Rehab Physiatry ", "Physical Therapist"),
    ("Pediatrics", "Pediatrician"),
    ("PMHNP", "Nurse Practitioner"),
    ("Psychiatry", "Psychiatrist"),
    ("Radiology", "Radiologist"),
    ("Primary Care (FM/IM)", "Physician (Primary Care)"),
    ("Rheumatology", "Rheumatologist"),
    ("Urology", "Urologist"),
    ("Urgent Care", "Physician (Urgent Care)"),
    ("Nursing Professional Development Specialist", "Registered Nurse"),
    (" Clinical Manager", "Registered Nurse"),
    ("Anesthesia General", "Anesthesiologist"),
    ("Anesthesia Cardiac", "Anesthesiologist (Cardiac)"),
    ("(NeUrologist)", "(Neurology)"),  # undoes "Urology" -> "Urologist" hitting "(Neurology)"
]


# ---------------------------------------------------------------------------
# SET lobdesc BASED ON category  (checked after the category renames above).
# Category must match exactly. Add a line to cover more, e.g.
#     "Pediatric Dentist": "Dentistry",
# ---------------------------------------------------------------------------
LOBDESC_BY_CATEGORY = {
    "Dentist": "Dentistry",
}


def has(text: str, word: str) -> bool:
    """True if `word` appears anywhere in `text`, ignoring upper/lower case."""
    return word.lower() in (text or "").lower()


# ---------------------------------------------------------------------------
# NOTES - collected while the script runs, written to IMNjobs_transform_notes.csv
# ---------------------------------------------------------------------------
NOTES = []


def note(v: dict, field: str, value: str, message: str) -> None:
    NOTES.append({
        "referencenumber": v.get("referencenumber", ""),
        "branchcode": v.get("branchcode", ""),
        "title": v.get("title", ""),
        "field": field,
        "value": (value or "")[:200],
        "note": message,
    })


def check_source(v: dict, tags: list, seen_ids: set) -> None:
    """Checks on the job as it arrives from the feed, before any changes."""
    for tag in sorted(set(tags) - EXPECTED_SOURCE_ELEMENTS):
        note(v, tag, v.get(tag, ""), "New element in feed - not used by the script")
    for tag in sorted(EXPECTED_SOURCE_ELEMENTS - set(tags)):
        note(v, tag, "", "Expected element missing from feed")
    for tag, count in Counter(tags).items():
        if count > 1:
            note(v, tag, "", f"Element appears {count} times - only the last one is used")

    for field in REQUIRED:
        if not v.get(field):
            note(v, field, "", "Blank")

    ref = v.get("referencenumber", "")
    if ref and ref in seen_ids:
        note(v, "referencenumber", ref, "Duplicate job number - job appears more than once")
    seen_ids.add(ref)

    zipcode = v.get("postalcode", "")
    if not zipcode:
        note(v, "postalcode", "", "Blank - element left out of output")
    elif not re.fullmatch(r"\d{5}(-\d{4})?", zipcode):
        note(v, "postalcode", zipcode, "Not a 5-digit ZIP or ZIP+4")

    if v.get("state") and not re.fullmatch(r"[A-Z]{2}", v["state"]):
        note(v, "state", v["state"], "Not a 2-letter state code")
    if v.get("country") and v["country"] not in KNOWN_COUNTRIES:
        note(v, "country", v["country"], "Unexpected country")
    if v.get("jobtype") and v["jobtype"] not in KNOWN_JOBTYPES:
        note(v, "jobtype", v["jobtype"], "Unexpected job type - salary not converted to yearly")
    if v.get("branchcode") and v["branchcode"] not in KNOWN_BRANCHCODES:
        note(v, "branchcode", v["branchcode"], f"New branch code ({v.get('branchdesc', '')})")
    if v.get("company") and v["company"] != EXPECTED_SOURCE_COMPANY:
        note(v, "company", v["company"], "Feed company name changed")
    if not v.get("industrydesc"):
        note(v, "industrydesc", "", "Blank in feed (expected a value or N.A.)")


def apply_custom_rules(v: dict) -> None:
    """
    Extra rules, run after the category renames. They run top to bottom, so if
    two rules change the same element, the LOWER one wins. All "contains" checks
    ignore upper/lower case. Half-matches (one condition true, the other not)
    get a note.
    """
    title = v.get("title", "")
    original_lobdesc = v.get("lobdesc", "")
    lobdesc_rule = None   # which title rule last set lobdesc

    # Bariatric NP: swap -> category "Nurse Practitioner", lobdesc "Bariatrics"
    if has(v.get("category"), "bariatric"):
        if has(v.get("lobdesc"), "Nurse Practitioner"):
            v["category"] = "Nurse Practitioner"
            v["lobdesc"] = "Bariatrics"
        else:
            note(v, "lobdesc", v.get("lobdesc"),
                 "Category has Bariatric but lobdesc isn't Nurse Practitioner - Bariatric rule not applied")

    # Registered Nurse lobdesc: "Oncology" if the title says Oncology, otherwise "General Practice"
    if has(v.get("lobdesc"), "Registered Nurse"):
        v["lobdesc"] = "Oncology" if has(title, "Oncology") else "General Practice"

    # Title-based lobdesc
    if has(title, "Geriatric"):
        v["lobdesc"] = "Geriatrics"
        lobdesc_rule = "Geriatric"
    if has(title, "Nurse Educator"):
        if lobdesc_rule:
            note(v, "lobdesc", v["lobdesc"],
                 f"Title matches both {lobdesc_rule} and Nurse Educator rules - Nurse Educator used")
        v["lobdesc"] = "Nursing Education"

    # Title-based category
    if has(title, "LCSW") or has(title, "Social Worker"):
        v["category"] = "Licensed Social Worker"
    if has(title, "Radiolo"):
        lob = v.get("lobdesc", "").strip().lower()
        if lob == "imaging":
            v["category"] = "Radiology Tech"
        elif lob == "physician":
            v["category"] = "Radiologist"
        else:
            note(v, "lobdesc", v.get("lobdesc"),
                 "Title has Radiolo but lobdesc isn't Imaging or Physician - Radiolo rule not applied")

    # Radiation Oncologist (title) -> category "Radiation Oncologist"
    if has(title, "Radiation Oncologist"):
        v["category"] = "Radiation Oncologist"

    # Acute Care (NP) category -> lobdesc "Acute Care", category "Nurse Practitioner"
    if has(v.get("category"), "Acute Care (NP)"):
        v["lobdesc"] = "Acute Care"
        v["category"] = "Nurse Practitioner"

    # Correctional facility (description) -> lobdesc "Corrections";
    # an Advanced Practice Provider category becomes "Nurse Practitioner"
    if has(v.get("description"), "correctional") or has(v.get("description"), "corrections"):
        v["lobdesc"] = "Corrections"
        if has(v.get("category"), "Advanced Practice Provider"):
            v["category"] = "Nurse Practitioner"

    # Trauma Surgery NP -> lobdesc "Trauma Surgery", category "Nurse Practitioner"
    if has(v.get("category"), "Trauma Surgery"):
        if v.get("lobdesc", "").strip().lower() == "nurse practitioner":
            v["lobdesc"] = "Trauma Surgery"
            v["category"] = "Nurse Practitioner"
        else:
            note(v, "lobdesc", v.get("lobdesc"),
                 "Category has Trauma Surgery but lobdesc isn't Nurse Practitioner - Trauma rule not applied")

    # Cardiovascular Surgery APP -> category "Nurse Practitioner", lobdesc "Cardiovascular Surgery"
    # (exact matches, upper/lower case ignored; Corrections still wins for lobdesc)
    if (v.get("category", "").strip().lower() == "cardiovascular surgery"
            and original_lobdesc.strip().lower() == "advanced practice providers"):
        v["category"] = "Nurse Practitioner"
        if v.get("lobdesc") != "Corrections":
            v["lobdesc"] = "Cardiovascular Surgery"

    # Emergency Medicine NP / PA / NP/PA / APP (title) -> lobdesc "Emergency Medicine",
    # category "Nurse Practitioner". If the job is also correctional, lobdesc stays
    # "Corrections" (Corrections wins).
    if any(has(title, f"Emergency Medicine {x}") for x in ("NP", "PA", "APP")):
        v["category"] = "Nurse Practitioner"
        if v.get("lobdesc") == "Corrections":
            note(v, "lobdesc", "Corrections",
                 "Matches both Corrections and Emergency Medicine rules - Corrections used")
        else:
            v["lobdesc"] = "Emergency Medicine"


def split_salary(text: str, v: dict):
    """
    "$40 to $45 per hour" -> ("83200", "93600") for Permanent jobs (40 hrs x 52 wks).
    Handles "to", "-", single amounts, commas, and hour/day/week/month/year.
    Returns ("", "") if no amount is found or the amount is 0.
    """
    original = text or ""
    jobtype = v.get("jobtype", "")
    text = original.lower()
    if not text:
        return "", ""

    # Hours per week, if the text gives it (e.g. "36 hours per week", "24 hrs/wk")
    hours = DEFAULT_HOURS_PER_WEEK
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:hours|hrs|hr)\s*(?:per|/|a|each)?\s*(?:week|wk)", text)
    if m:
        hours = float(m.group(1))
        text = text.replace(m.group(0), " ")

    amounts = [float(n.replace(",", "")) for n in re.findall(r"\d[\d,]*(?:\.\d+)?", text)]
    if not amounts:
        note(v, "salary", original, "No amount found - salarylow/salaryhigh left blank")
        return "", ""
    if all(a == 0 for a in amounts):
        note(v, "salary", original, "Amount is 0 - salarylow/salaryhigh left blank")
        return "", ""
    amounts = [a for a in amounts if a > 0]
    if len(amounts) > 2:
        note(v, "salary", original, "More than two amounts - used the first two")
    amounts = amounts[:2]
    low, high = min(amounts), max(amounts)

    if re.search(r"hour|hourly|\bhr\b", text):
        period, factor = "hour", hours * WEEKS_PER_YEAR
    elif re.search(r"\bday\b|daily", text):
        period, factor = "day", (hours / HOURS_PER_DAY) * WEEKS_PER_YEAR
    elif re.search(r"week|\bwk\b", text):
        period, factor = "week", WEEKS_PER_YEAR
    elif re.search(r"month", text):
        period, factor = "month", 12
    elif re.search(r"year|annual|\byr\b|salary", text):
        period, factor = "year", 1
    else:
        period, factor = None, 1
        note(v, "salary", original, "No pay period (hour/day/week/year) - treated as yearly")

    if jobtype in ANNUALIZE_JOBTYPES:
        low, high = low * factor, high * factor
        if low < ANNUAL_RANGE[0] or high > ANNUAL_RANGE[1]:
            note(v, "salary", original,
                 f"Yearly pay works out to ${low:,.0f} - ${high:,.0f}; check the posted amount or pay period")
    elif jobtype in KNOWN_JOBTYPES and period is not None and period != "hour":
        note(v, "salary", original, f"{jobtype} job paid per {period} - not converted (left as posted)")

    fmt = lambda x: f"{x:.0f}" if jobtype in ANNUALIZE_JOBTYPES or x == int(x) else f"{x:.2f}"
    return fmt(low), fmt(high)


def replace_all(text: str, rules) -> str:
    for find, repl in rules:
        text = re.sub(re.escape(find), lambda _m: repl, text, flags=re.IGNORECASE)
    return text


def keep_only_br_and_li(html: str) -> str:
    """
    Removes every HTML tag except <br>, <ul>...</ul> and <li>...</li>. Text inside
    removed tags is kept. Where a paragraph, div or heading ended, a <br> is put in
    so the text doesn't run together. Repeated <br>s become one.
    Numbered lists (<ol>) become <ul> so every list uses the same tag.
    """
    h = html
    h = re.sub(r"(?is)<(script|style)\b.*?</\1\s*>", "", h)        # drop code blocks entirely
    h = re.sub(r"(?s)<!--.*?-->", "", h)                            # drop HTML comments
    h = re.sub(r"(?i)<br\b[^>]*>", "<br>", h)                       # <br/>, <BR class=..> -> <br>
    h = re.sub(r"(?i)<li\b[^>]*>", "<li>", h)                       # <li style=..> -> <li>
    h = re.sub(r"(?i)</li\s*>", "</li>", h)
    h = re.sub(r"(?i)<(?:ul|ol)\b[^>]*>", "<ul>", h)                # <ul type=..>, <ol> -> <ul>
    h = re.sub(r"(?i)</(?:ul|ol)\s*>", "</ul>", h)
    h = re.sub(r"(?i)</(p|div|h[1-6]|table|tr|blockquote)\s*>", "<br>", h)  # block ends -> break
    h = re.sub(r"(?i)<(?!br>|li>|/li>|ul>|/ul>)/?[a-z!][^>]*>", "", h)  # remove every other tag
    h = re.sub(r"\s+", " ", h)                                      # tidy spaces
    h = re.sub(r"(?:\s*<br>\s*){2,}", "<br>", h)                     # many breaks -> one
    h = re.sub(r"\s*<br>\s*(?=<li>|<ul>|</ul>|</li>)", "", h)        # no breaks next to list tags
    h = re.sub(r"(?<=<li>|<ul>)\s*<br>\s*", "", h)
    h = re.sub(r"(?<=</ul>)\s*<br>\s*", "", h)
    h = re.sub(r"^(?:\s*<br>\s*)+|(?:\s*<br>\s*)+$", "", h)          # no breaks at start or end
    return h.strip()


def escape(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def load_bytes() -> bytes:
    if len(sys.argv) > 1:
        return Path(sys.argv[1]).read_bytes()
    if not SOURCE_URL:
        sys.exit("SOURCE_URL is not set. Add it as a repository secret.")
    req = urllib.request.Request(SOURCE_URL, headers={"User-Agent": "feed-transform/1.0"})
    with urllib.request.urlopen(req, timeout=120) as resp:
        return resp.read()


def main() -> None:
    raw = load_bytes()
    raw = raw[raw.index(b"<"):]  # ignore anything before the XML (e.g. a browser line in a saved copy)

    parser = etree.XMLParser(strip_cdata=False, resolve_entities=False, no_network=True)
    root = etree.fromstring(raw, parser)

    all_jobs = root.findall("job")
    if not all_jobs:
        sys.exit("Source feed has no <job> elements - not publishing.")

    lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<source xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">',
        "\t<jobs>",
    ]
    seen_ids = set()
    published = 0
    left_out = Counter()
    for job in all_jobs:
        tags = [child.tag for child in job if isinstance(child.tag, str)]
        values = {child.tag: (child.text or "").strip() for child in job if isinstance(child.tag, str)}
        if values.get("branchcode", "") in EXCLUDE_BRANCHCODES:
            continue
        if values.get("jobtype", "").lower() in {t.lower() for t in EXCLUDE_JOBTYPES}:
            plain_title = " ".join(values.get("title", "").replace("-", " ").split())
            if not any(has(plain_title, w) for w in ALLOW_PERMANENT_TITLE_WORDS):
                left_out["job type " + values["jobtype"]] += 1
                continue
        if any(has(values.get("title", ""), w) for w in EXCLUDE_TITLE_WORDS):
            left_out["Direct hire title"] += 1
            continue
        published += 1
        check_source(values, tags, seen_ids)

        renames = {k.lower(): new for k, new in BRANCHDESC_RENAMES.items()}
        if values.get("branchdesc", "").lower() in renames:
            values["branchdesc"] = renames[values["branchdesc"].lower()]

        branch = values.get("branchcode", "")
        if branch in COMPANY_BY_BRANCH:
            values["company"] = COMPANY_BY_BRANCH[branch]
        elif COMPANY_DEFAULT:
            values["company"] = COMPANY_DEFAULT

        values["description"] = keep_only_br_and_li(
            replace_all(values.get("description", ""), DESCRIPTION_REPLACEMENTS))
        leftovers = [f for f in LEFTOVER_FORMATTING if has(values["description"], f)]
        leftovers += sorted(set(re.findall(r"<(?!br>|li>|/li>|ul>|/ul>)/?[a-zA-Z][^>]*>", values["description"])))
        if leftovers:
            note(values, "description", ", ".join(leftovers),
                 "Formatting the clean-up doesn't handle is still in the description")
        if values.get("description") == "":
            note(values, "description", "", "Description is empty after removing HTML")

        values["category"] = replace_all(values.get("category", ""), CATEGORY_REPLACEMENTS)
        if values["category"] in LOBDESC_BY_CATEGORY:
            values["lobdesc"] = LOBDESC_BY_CATEGORY[values["category"]]
        apply_custom_rules(values)

        if values.get("industrydesc", "").upper() == "N.A.":
            values["industrydesc"] = ""
        values["salarylow"], values["salaryhigh"] = split_salary(values.get("salary", ""), values)

        lines.append("\t\t<job>")
        for source_name, output_name in FIELDS:
            value = values.get(source_name, "")
            if value or source_name in KEEP_EMPTY:  # Excel left other empty cells out
                lines.append(f"\t\t\t<{output_name}>{escape(value)}</{output_name}>")
        lines.append("\t\t</job>")

    if published == 0:
        sys.exit("Every job was in an excluded branch - not publishing an empty feed.")

    lines += ["\t</jobs>", "</source>"]
    OUTPUT.parent.mkdir(exist_ok=True)
    OUTPUT.write_bytes("\r\n".join(lines).encode("utf-8"))
    print(f"Published {published} of {len(all_jobs)} jobs "
          f"(left out branches {', '.join(sorted(EXCLUDE_BRANCHCODES))}) -> {OUTPUT}")
    for reason, count in left_out.items():
        print(f"  Also left out {count} job(s): {reason}")
    write_notes()


def write_notes() -> None:
    """Save notes to CSV (opens in Excel) and show a summary in the GitHub Actions run."""
    columns = ["referencenumber", "branchcode", "title", "field", "value", "note"]
    with NOTES_FILE.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=columns)
        writer.writeheader()
        writer.writerows(sorted(NOTES, key=lambda n: (n["field"], n["note"], n["referencenumber"])))

    counts = Counter((n["field"], n["note"]) for n in NOTES)
    jobs = len({n["referencenumber"] for n in NOTES})
    print(f"{len(NOTES)} notes on {jobs} jobs -> {NOTES_FILE}")
    for (field, message), count in counts.most_common():
        print(f"  {count:4d}  {field}: {message}")

    summary = os.environ.get("GITHUB_STEP_SUMMARY")
    if summary:
        with open(summary, "a", encoding="utf-8") as f:
            f.write(f"### Transform notes: {len(NOTES)} notes on {jobs} jobs\n\n")
            f.write("Full list: `output/IMNjobs_transform_notes.csv`\n\n| Count | Field | Note |\n|---:|---|---|\n")
            for (field, message), count in counts.most_common():
                f.write(f"| {count} | {field} | {message.replace('|', '/')} |\n")


if __name__ == "__main__":
    main()
