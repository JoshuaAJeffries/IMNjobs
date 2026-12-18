"""
Rebuilds the "CM only" Excel macro as a script.

Reads the Ultra-Staff job feed, keeps Clinical Magnet jobs, cleans the descriptions,
renames categories, and writes output/CMpublishedJobs.xml in the same layout the
Excel export produced.

If anything goes wrong it also writes errors/CM_errors-<time>.csv (one file per run,
only when there are problems). The workflow attaches that file to the run.

Usage:
  python CM_transform.py                 # fetch from the SOURCE_URL secret
  python CM_transform.py local.xml       # use a saved copy instead (for testing)
"""
import csv
import os
import re
import sys
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

from lxml import etree

SOURCE_URL = os.environ.get("SOURCE_URL", "")  # set as a repository SECRET (it contains the API key)
OUTPUT = Path("output/CMpublishedJobs.xml")
ERRORS_DIR = Path("errors")    # not committed; uploaded with the run instead

# ---------------------------------------------------------------------------
# ERROR REPORT
# A kept job missing any of these is still published, but listed in the CSV.
# ---------------------------------------------------------------------------
REQUIRED_FIELDS = ["title", "referencenumber", "city", "state", "description", "category"]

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

# Jobs whose title or description mentions part time keep their hourly pay
# (not turned into a yearly figure). Matches "part time", "part-time", "Part - Time".
# Exceptions, still turned into a yearly figure:
#   "part time to perm", "part-time to W2", "part time to full time"
#   (also "permanent", "W-2", "full-time"), and
#   "full time or part time" / "part time or full time".
_PT = r"part(?:\s+|\s*-\s*)time"
_FT = r"full(?:\s+|\s*-\s*)time"
PART_TIME = re.compile(rf"\b{_PT}\b", re.IGNORECASE)
PART_TIME_TO_FULL = re.compile(
    rf"\b{_PT}[\s-]+to[\s-]+(?:perm(?:anent)?|w-?2|{_FT})\b"
    rf"|\b{_FT}\s+or\s+{_PT}\b"
    rf"|\b{_PT}\s+or\s+{_FT}\b",
    re.IGNORECASE,
)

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


def is_part_time(*texts: str) -> bool:
    """True if any text says part time, unless one says part time to perm / W2 / full time."""
    if any(PART_TIME_TO_FULL.search(t or "") for t in texts):
        return False
    return any(PART_TIME.search(t or "") for t in texts)


def split_salary(text: str, annualize: bool):
    """
    "$40 to $45 per hour" -> ("83200", "93600") when annualize is True (40 hrs x 52 wks),
    or ("40", "45") when it is False.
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

    if annualize:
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

    fmt = lambda x: f"{x:.0f}" if annualize or x == int(x) else f"{x:.2f}"
    return fmt(low), fmt(high)


def replace_all(text: str, rules) -> str:
    for find, repl in rules:
        text = re.sub(re.escape(find), lambda _m: repl, text, flags=re.IGNORECASE)
    return text


def escape(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


class Fatal(Exception):
    """A problem that stops the run - the published feed is left as it was."""


class ErrorLog:
    COLUMNS = ["run_time_utc", "severity", "referencenumber", "title", "field", "problem", "detail"]

    def __init__(self):
        self.started = datetime.now(timezone.utc)
        self.rows = []

    def add(self, severity, problem, values=None, field="", detail=""):
        values = values or {}
        detail = str(detail)
        if SOURCE_URL:
            detail = detail.replace(SOURCE_URL, "[SOURCE_URL]")  # never leak the API key
        self.rows.append({
            "run_time_utc": self.started.strftime("%Y-%m-%d %H:%M:%S"),
            "severity": severity,
            "referencenumber": values.get("referencenumber", ""),
            "title": values.get("title", ""),
            "field": field,
            "problem": problem,
            "detail": detail[:500],
        })

    def write(self):
        if not self.rows:
            return None
        ERRORS_DIR.mkdir(exist_ok=True)
        path = ERRORS_DIR / f"CM_errors-{self.started:%Y-%m-%dT%H-%M-%SZ}.csv"
        with path.open("w", newline="", encoding="utf-8-sig") as f:  # -sig so Excel opens it cleanly
            writer = csv.DictWriter(f, fieldnames=self.COLUMNS)
            writer.writeheader()
            writer.writerows(self.rows)
        return path


def load_bytes() -> bytes:
    if len(sys.argv) > 1:
        return Path(sys.argv[1]).read_bytes()
    if not SOURCE_URL:
        raise Fatal("SOURCE_URL is not set. Add it as a repository secret.")
    req = urllib.request.Request(SOURCE_URL, headers={"User-Agent": "feed-transform/1.0"})
    try:
        with urllib.request.urlopen(req, timeout=120) as resp:
            return resp.read()
    except Exception as e:
        raise Fatal(f"Could not download the feed: {type(e).__name__}: {e}") from None


def transform_job(values: dict, errors: ErrorLog) -> list:
    """Cleans one job in place and returns its output lines."""
    raw_salary = values.get("salary", "")

    values["company"] = COMPANY_NAME
    values["description"] = replace_all(values.get("description", ""), DESCRIPTION_REPLACEMENTS)
    values["category"] = replace_all(values.get("category", ""), CATEGORY_REPLACEMENTS)
    if values["category"] in LOBDESC_BY_CATEGORY:
        values["lobdesc"] = LOBDESC_BY_CATEGORY[values["category"]]
    apply_custom_rules(values)

    if values.get("industrydesc", "").upper() == "N.A.":
        values["industrydesc"] = ""

    part_time = is_part_time(values.get("title", ""), values["description"])
    annualize = values.get("jobtype", "") in ANNUALIZE_JOBTYPES and not part_time
    values["salarylow"], values["salaryhigh"] = split_salary(raw_salary, annualize)
    if raw_salary and not values["salarylow"]:
        errors.add("warning", "salary has no usable amount - left blank", values, "salary", raw_salary)

    for field in REQUIRED_FIELDS:
        if not values.get(field):
            errors.add("warning", "missing value - job still published", values, field)

    out = ["\t\t<job>"]
    for source_name, output_name in FIELDS:
        value = values.get(source_name, "")
        if value or source_name in KEEP_EMPTY:  # Excel left other empty cells out
            out.append(f"\t\t\t<{output_name}>{escape(value)}</{output_name}>")
    out.append("\t\t</job>")
    return out


def run(errors: ErrorLog) -> None:
    raw = load_bytes()
    start = raw.find(b"<")
    if start < 0:
        raise Fatal("Downloaded feed is not XML (no '<' found).")
    raw = raw[start:]  # ignore anything before the XML (e.g. a browser line in a saved copy)

    parser = etree.XMLParser(strip_cdata=False, resolve_entities=False, no_network=True)
    try:
        root = etree.fromstring(raw, parser)
    except etree.XMLSyntaxError as e:
        raise Fatal(f"Feed is not valid XML: {e}") from None

    all_jobs = root.findall("job")
    if not all_jobs:
        raise Fatal("Source feed has no <job> elements - not publishing.")

    lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<source xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">',
        "\t<jobs>",
    ]
    kept = 0
    seen_refs = set()
    for job in all_jobs:
        values = {child.tag: (child.text or "").strip() for child in job if isinstance(child.tag, str)}
        if values.get("branchcode") not in KEEP_BRANCHCODES:
            continue

        ref = values.get("referencenumber", "")
        if ref and ref in seen_refs:
            errors.add("warning", "duplicate referencenumber - job still published", values, "referencenumber")
        seen_refs.add(ref)

        try:
            job_lines = transform_job(values, errors)
        except Exception as e:
            errors.add("error", "job could not be processed - left out of the feed", values,
                       detail=f"{type(e).__name__}: {e}")
            continue
        lines += job_lines
        kept += 1

    if kept == 0:
        raise Fatal("No jobs matched KEEP_BRANCHCODES - not publishing an empty feed.")

    lines += ["\t</jobs>", "</source>"]
    OUTPUT.parent.mkdir(exist_ok=True)
    OUTPUT.write_bytes("\r\n".join(lines).encode("utf-8"))
    print(f"Kept {kept} of {len(all_jobs)} jobs -> {OUTPUT}")


def main() -> None:
    errors = ErrorLog()
    failure = None
    try:
        run(errors)
    except Fatal as e:
        failure = str(e)
    except Exception as e:  # anything unexpected still gets reported
        failure = f"Unexpected {type(e).__name__}: {e}"
    if failure:
        errors.add("fatal", "run stopped - feed not updated", detail=failure)

    path = errors.write()
    if path:
        # Shows as a yellow note on the run's summary page in GitHub Actions
        print(f"::warning::{len(errors.rows)} problem(s) this run - see {path.name} in the run's artifacts")
        print(f"Error report -> {path}")
    if failure:
        sys.exit(failure.replace(SOURCE_URL, "[SOURCE_URL]") if SOURCE_URL else failure)


if __name__ == "__main__":
    main()