#!/usr/bin/env python3
"""
Python port of the Excel macro A_a_Ethesia7_10_26.

Pulls the Ultra-Staff / Icon Medical XML job feed, keeps only the
Anesthesia branch (branchcode 200), cleans the description HTML, and writes
the result in the job-board import layout (same columns, same order, same
values as the macro produced).

Outputs:
  output/IASjobs.csv   - same table the macro produced in Excel
  output/IASjobs.xml   - same data as XML (<source><jobs><job>...), like CMpublishedJobs.xml

The source URL (it contains an API key) is read from the SOURCE_URL secret,
the same one the Clinical Magnet feed in the IMNjobs repo already uses.
"""

import csv
import os
import re
import sys
import urllib.request
import xml.etree.ElementTree as ET
from pathlib import Path

# ---------------------------------------------------------------------------
# Settings (the constant values the macro filled in)
# ---------------------------------------------------------------------------
BRANCH_CODE = "200"                       # "filters out positions nurse cafe doesn't have"
COMPANY_NAME = "Independence Anesthesia Services"
CONTACT_NAME = "IAS Recruiters"
CONTACT_EMAIL = "info@ias.health"
CONTACT_PHONE = "706-425-8545"
EMPLOYMENT_STATUS = "1099"
JOB_DURATION = "Locum Tenens"
FIRST_CALL = "unknown"

OUTPUT_DIR = Path(os.environ.get("OUTPUT_DIR", "output"))

COLUMNS = [
    "job_post_type_required",      # A  lobdesc -> CRNA / Anesthesiologist
    "job_title_required",          # B  title
    "job_description_required",    # C  cleaned description
    "job_duration_required",       # D  Locum Tenens
    "private_notes",               # E  referencenumber
    "facility_name",               # F
    "facility_address",            # G
    "facility_city_required",      # H  city
    "facility_state_required",     # I  state
    "employment_status_required",  # J  1099
    "start_date",                  # K
    "end_date",                    # L
    "first_call_required",         # M  unknown
    "day_off_first_call",          # N
    "second_call_required",        # O
    "state_license_required",      # P  state
    "company_name_required",       # Q  Independence Anesthesia Services
    "name_required",               # R  IAS Recruiters
    "contact_email_required",      # S  info@ias.health
    "contact_city",                # T
    "contact_state",               # U
    "contact_zip_code",            # V
    "contact_phone_required",      # W  706-425-8545
    "prefered_contact_method",     # X  (spelling kept from the original)
    "link_to_apply",               # Y
    "sms_yes_no",                  # Z
    "sms_no",                      # AA
    "new_grad_accepted",           # AB
    "minimum_salary",              # AC
    "maximum_salary",              # AD
    "internal_job_id",             # AE referencenumber
    "job_keywords",                # AF
    "upgrade_job",                 # AG
]

# Description clean-up, in the exact order the macro ran it ("run I cleanup").
# Excel's Replace with MatchCase:=False is case-insensitive, so these are too.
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
    ('<div bis_skin_checked="1">', " "),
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
    ('<li data-stringify-border="0" data-stringify-indent="0">', "<li>\n"),
    ("<h2>", "\n"),
]

_COMPILED = [(re.compile(re.escape(find), re.IGNORECASE), repl)
             for find, repl in DESCRIPTION_REPLACEMENTS]


def clean_description(text: str) -> str:
    for pattern, repl in _COMPILED:
        text = pattern.sub(lambda _m, r=repl: r, text)
    return text


def job_post_type(lobdesc: str) -> str:
    """'Certified Registered Nurse Ane' -> 'CRNA', 'Physician' -> 'Anesthesiologist'."""
    value = re.sub("certified registered nurse ane", "CRNA", lobdesc, flags=re.IGNORECASE)
    value = re.sub("physician", "Anesthesiologist", value, flags=re.IGNORECASE)
    return value


def fetch_feed(url: str) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": "ias-feed-converter/1.0"})
    with urllib.request.urlopen(req, timeout=180) as resp:
        return resp.read()


def text_of(job: ET.Element, tag: str) -> str:
    el = job.find(tag)
    return (el.text or "").strip() if el is not None else ""


def convert(xml_bytes: bytes) -> list[dict]:
    root = ET.fromstring(xml_bytes)
    rows = []
    for job in root.iter("job"):
        if text_of(job, "branchcode") != BRANCH_CODE:
            continue
        ref = text_of(job, "referencenumber")
        state = text_of(job, "state")
        row = dict.fromkeys(COLUMNS, "")
        row.update({
            "job_post_type_required": job_post_type(text_of(job, "lobdesc")),
            "job_title_required": text_of(job, "title"),
            "job_description_required": clean_description(text_of(job, "description")),
            "job_duration_required": JOB_DURATION,
            "private_notes": ref,
            "facility_city_required": text_of(job, "city"),
            "facility_state_required": state,
            "employment_status_required": EMPLOYMENT_STATUS,
            "first_call_required": FIRST_CALL,
            "state_license_required": state,
            "company_name_required": COMPANY_NAME,
            "name_required": CONTACT_NAME,
            "contact_email_required": CONTACT_EMAIL,
            "contact_phone_required": CONTACT_PHONE,
            "internal_job_id": ref,
        })
        rows.append(row)
    return rows


def write_csv(rows: list[dict], path: Path) -> None:
    with path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=COLUMNS, quoting=csv.QUOTE_ALL)
        writer.writeheader()
        writer.writerows(rows)


def write_xml(rows: list[dict], path: Path) -> None:
    root = ET.Element("source")
    jobs_el = ET.SubElement(root, "jobs")
    for row in rows:
        job_el = ET.SubElement(jobs_el, "job")
        for col in COLUMNS:
            ET.SubElement(job_el, col).text = row[col]
    ET.indent(root, space="  ")
    ET.ElementTree(root).write(path, encoding="utf-8", xml_declaration=True)


def main() -> int:
    if len(sys.argv) > 1:                       # local test: python convert_feed.py feed.xml
        xml_bytes = Path(sys.argv[1]).read_bytes()
    else:
        url = os.environ.get("SOURCE_URL")
        if not url:
            print("SOURCE_URL is not set. Add it as a repository secret.", file=sys.stderr)
            return 1
        xml_bytes = fetch_feed(url)

    rows = convert(xml_bytes)
    if not rows:
        # Don't overwrite a good feed with an empty one if the source hiccups.
        print("No branchcode 200 jobs found; leaving existing output unchanged.", file=sys.stderr)
        return 1

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    write_csv(rows, OUTPUT_DIR / "IASjobs.csv")
    write_xml(rows, OUTPUT_DIR / "IASjobs.xml")
    print(f"Wrote {len(rows)} jobs to {OUTPUT_DIR}/")
    return 0


if __name__ == "__main__":
    sys.exit(main())
