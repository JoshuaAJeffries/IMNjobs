"""
Rebuilds the "CM only" Excel macro as a script.

Reads the Ultra-Staff job feed, keeps Clinical Magnet jobs, cleans the descriptions,
renames categories, and writes output/CMpublishedJobs.xml in the same layout the
Excel export produced.

Usage:
  python transform.py                 # fetch from the SOURCE_URL secret
  python transform.py local.xml       # use a saved copy instead (for testing)
"""
import os
import re
import sys
import urllib.request
from pathlib import Path

from lxml import etree

SOURCE_URL = os.environ.get("SOURCE_URL", "")  # set as a repository SECRET (it contains the API key)
OUTPUT = Path("output/CMpublishedJobs.xml")

# ---------------------------------------------------------------------------
# WHICH JOBS TO KEEP  (macro: deleted branch 100, 150, 200 rows; the published
# file only ever contained 500 = Clinical Magnet)
# ---------------------------------------------------------------------------
KEEP_BRANCHCODES = {"500"}

# ---------------------------------------------------------------------------
# VALUES SET FOR EVERY JOB
# ---------------------------------------------------------------------------
COMPANY_NAME = "Clinical Magnet"   # feed says "Icon Medical"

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


def apply_custom_rules(v: dict) -> None:
    """
    Extra rules, run after the category renames. They run top to bottom, so if
    two rules change the same element, the LOWER one wins. All "contains" checks
    ignore upper/lower case.
    """
    title = v.get("title", "")

    # Bariatric NP: swap -> category "Nurse Practitioner", lobdesc "Bariatrics"
    if has(v.get("category"), "bariatric") and has(v.get("lobdesc"), "Nurse Practitioner"):
        v["category"] = "Nurse Practitioner"
        v["lobdesc"] = "Bariatrics"

    # Registered Nurse lobdesc: "Oncology" if the title says Oncology, otherwise "General Practice"
    if has(v.get("lobdesc"), "Registered Nurse"):
        v["lobdesc"] = "Oncology" if has(title, "Oncology") else "General Practice"

    # Title-based lobdesc
    if has(title, "Geriatric"):
        v["lobdesc"] = "Geriatrics"
    if has(title, "Nurse Educator"):
        v["lobdesc"] = "Nursing Education"

    # Title-based category
    if has(title, "LCSW") or has(title, "Social Worker"):
        v["category"] = "Licensed Social Worker"
    if has(title, "Radiolo") and v.get("lobdesc", "").strip().lower() == "imaging":
        v["category"] = "Radiology Tech"


def split_salary(text: str, jobtype: str):
    """
    "$40 to $45 per hour" -> ("83200", "93600") for Permanent jobs (40 hrs x 52 wks).
    Handles "to", "-", single amounts, commas, and hour/day/week/month/year.
    Returns ("", "") if no amount is found or the amount is 0.
    """
    text = (text or "").lower()

    # Hours per week, if the text gives it (e.g. "36 hours per week", "24 hrs/wk")
    hours = DEFAULT_HOURS_PER_WEEK
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:hours|hrs|hr)\s*(?:per|/|a|each)?\s*(?:week|wk)", text)
    if m:
        hours = float(m.group(1))
        text = text.replace(m.group(0), " ")

    amounts = [float(n.replace(",", "")) for n in re.findall(r"\d[\d,]*(?:\.\d+)?", text)]
    amounts = [a for a in amounts if a > 0][:2]
    if not amounts:
        return "", ""
    low, high = min(amounts), max(amounts)

    if jobtype in ANNUALIZE_JOBTYPES:
        if re.search(r"hour|hourly|\bhr\b", text):
            factor = hours * WEEKS_PER_YEAR
        elif re.search(r"\bday\b|daily", text):
            factor = (hours / HOURS_PER_DAY) * WEEKS_PER_YEAR
        elif re.search(r"week|\bwk\b", text):
            factor = WEEKS_PER_YEAR
        elif re.search(r"month", text):
            factor = 12
        else:
            factor = 1      # already per year, or no period given
        low, high = low * factor, high * factor

    fmt = lambda x: f"{x:.0f}" if jobtype in ANNUALIZE_JOBTYPES or x == int(x) else f"{x:.2f}"
    return fmt(low), fmt(high)


def replace_all(text: str, rules) -> str:
    for find, repl in rules:
        text = re.sub(re.escape(find), lambda _m: repl, text, flags=re.IGNORECASE)
    return text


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
    kept = 0
    for job in all_jobs:
        values = {child.tag: (child.text or "").strip() for child in job}
        if values.get("branchcode") not in KEEP_BRANCHCODES:
            continue

        values["company"] = COMPANY_NAME
        values["description"] = replace_all(values.get("description", ""), DESCRIPTION_REPLACEMENTS)
        values["category"] = replace_all(values.get("category", ""), CATEGORY_REPLACEMENTS)
        if values["category"] in LOBDESC_BY_CATEGORY:
            values["lobdesc"] = LOBDESC_BY_CATEGORY[values["category"]]
        apply_custom_rules(values)

        if values.get("industrydesc", "").upper() == "N.A.":
            values["industrydesc"] = ""
        values["salarylow"], values["salaryhigh"] = split_salary(values.get("salary", ""), values.get("jobtype", ""))

        lines.append("\t\t<job>")
        for source_name, output_name in FIELDS:
            value = values.get(source_name, "")
            if value or source_name in KEEP_EMPTY:  # Excel left other empty cells out
                lines.append(f"\t\t\t<{output_name}>{escape(value)}</{output_name}>")
        lines.append("\t\t</job>")
        kept += 1

    if kept == 0:
        sys.exit("No jobs matched KEEP_BRANCHCODES - not publishing an empty feed.")

    lines += ["\t</jobs>", "</source>"]
    OUTPUT.parent.mkdir(exist_ok=True)
    OUTPUT.write_bytes("\r\n".join(lines).encode("utf-8"))
    print(f"Kept {kept} of {len(all_jobs)} jobs -> {OUTPUT}")


if __name__ == "__main__":
    main()
