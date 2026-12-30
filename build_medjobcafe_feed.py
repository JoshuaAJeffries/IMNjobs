#!/usr/bin/env python3
"""Turn the JBoard "all IMN jobs" XML feed into the MedJobCafe XML feed.

Python version of the Excel macro A_a_NurseCafe. Standard library only.

    python build_medjobcafe_feed.py                     # download, transform, write
    python build_medjobcafe_feed.py --input feed.xml    # use a saved copy instead
    python build_medjobcafe_feed.py --inspect           # only report what is in the feed

A job that fails is skipped and listed in output/MedJobCafe_errors.csv; the rest still
publish. That file is rewritten every run, so it only has a header row when all is well.

The feed isn't written if the feed can't be read, a required field can't be found,
no jobs pass the filter, or more than half of the jobs fail, so a bad run never replaces a good file.
"""
import argparse
import csv
import os
import re
import sys
import time
import urllib.request
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path

FEED_URL = os.environ.get("FEED_URL") or (
    "https://app.jboard.io/board/11277/feeds/fnmfxoy1mu-all-imn-jobs"
)
OUTPUT = "output/MedJobCafe.xml"
ERRORS_CSV = Path("output/MedJobCafe_errors.csv")

# ---------------------------------------------------------------------------
# SETTINGS: edit these the way you used to edit the macro
# ---------------------------------------------------------------------------

# Where each value comes from. First tag found with a value wins.
# Case, "_" and "-" are ignored, so "job_type" and "JobType" both match "jobtype".
SOURCE_TAGS = {
    "jobnumber": ["jobid"],  # <job_id>, the same number your other feeds use
    "jobtitle": ["title", "jobtitle", "position"],
    "city": ["city", "jobcity"],
    "state": ["state", "statecode", "jobstate", "region", "province"],
    "location": ["location", "joblocation", "address"],  # only if no city/state
    "jobdescription": ["description", "jobdescription", "descriptionhtml",
                       "content", "body"],
    "category": ["category", "lob", "lobname", "occupation", "categories",
                 "jobcategory"],
    "specialty": ["specialty", "speciality", "specialties", "subcategory"],
    "positiontype": ["jobtype", "employmenttype", "positiontype", "type",
                     "contracttype", "worktype"],
    "employer": ["employername", "companyname", "company"],
}
REQUIRED = ["jobnumber", "jobtitle", "jobdescription", "category"]

# Categories from the macro. Names on the right are the ones on NursingJobCafe's site
# (the macro sent "NP", "Registered Nurse" and "Certified Nurse Midwife (RN)").
OCCUPATIONS = {
    "Certified Registered Nurse Ane": "CRNA",   # cut to 30 characters in the old feed
    "Certified Registered Nurse Anesthetist": "CRNA",
    "CRNA": "CRNA",
    "Certified Nurse Midwife (RN)": "Midwife",
    "Nurse Practitioner": "Nurse Practitioner",
    "Advanced Practice Providers": "Nurse Practitioner",
    "Registered Nurse": "RN",
}

# Every other job is matched to one of the job types on NursingJobCafe/MedJobCafe's
# Import Jobs page. The category is checked first, then the specialty and title.
# Top to bottom, first match wins. The left side is a regular expression.
JOB_TYPES = [
    (r"nurs(e|ing) admin|director of nursing|chief nurs|nurse manager|nurse supervisor",
     "Nursing Administrator"),
    (r"\bcrnas?\b|nurse anesth|registered nurse ane", "CRNA"),
    (r"midwi(fe|ves)", "Midwife"),
    (r"nurse practitioner|\bnps?\b|\bpmhnp\b|\baprn\b|advanced practi"
     r"|\bapps?\b|\bap ?/ ?pa\b", "Nurse Practitioner"),
    (r"clinical nurse spec|\bcns\b", "Clinical Nurse Specialist"),
    (r"\blpns?\b|\blvns?\b|licensed (practical|vocational)", "LPN/LVN"),
    (r"nurs(e|ing) (assistant|aide)|\bcnas?\b|(patient care|healthcare) tech",
     "Certified Nursing Assistant/Healthcare Technician/Patient Care Technician"),
    (r"registered nurse|\brns?\b|clinical manager", "RN"),
    (r"\bdent(al|ists?|istry)\b|odont(ics?|ists?|ia)\b|\boral\b.*\bsurg", "Dentistry"),
    (r"dialysis", "Dialysis"),
    (r"audiolog", "Audiology"),
    (r"chiropract", "Chiropractic Services"),
    (r"diet(ary|iti|ici|etic)|nutrition", "Dietary and Nutritional Services Providers"),
    (r"emergency medical|\bemts?\b|paramedic", "Emergency Medical Service Providers"),
    (r"genetic", "Genetics"),
    (r"medical assistant", "Medical Assistant"),
    (r"optometr", "Optometrist"),
    (r"ophthalm", "Ophthalmology"),
    (r"pharmac", "Pharmacy"),
    (r"respiratory|neuro ?-?diagnos|\beeg\b|polysom|sleep tech",
     "Respiratory and Neuro Diagnostics Providers"),
    (r"radiolog|radiograph|sonograph|ultrasound|x-?ray|\bmri\b|mammogra|imaging"
     r"|nuclear med|dosimetr|cardiolog|cardiovasc|echocardio|cath lab",
     "Radiology and Cardiology"),
    (r"surgical (tech|serv|assist)|first assist|sterile proc|scrub", "Surgical Services"),
    (r"laborator|\blab\b|phlebotom|histotech|cytotech|medical technologist", "Laboratory"),
    (r"behavior|social (work|serv)|counsel|psycholog|mental health|\blcsw\b|\bbcba\b"
     r"|marriage and family", "Behavioral Health and Social Services"),
    (r"therap(y|ist)|\bcota\b|\bpta\b|rehab|speech|athletic train", "Therapy/Rehabilitation"),
    (r"non-?\s?clinical|administrat|billing|coding|\bcoders?\b|recruiter|receptionist"
     r"|financ|accountant|operations|product manager|human resources|chief executive"
     r"|environmental services|quality management|clinical director|case manage",
     "Non-Clinical"),
]

# Rehab and therapy directors go out as this occupation, by category or title.
REHAB_DIRECTOR = re.compile(r"director of (rehab|therapy)|\b(rehab\w*|therapy) director", re.I)
REHAB_DIRECTOR_OCCUPATION = "Nursing Administrator"

# Therapy jobs that are left out, by category or title: COTAs, speech-language
# pathologists, physical therapists and physical therapist assistants.
# Occupational therapists are kept. Delete a line to bring that group back.
REMOVED_THERAPY = [
    r"\bcotas?\b|occupational therap(y|ist) assistant",
    r"speech.{0,10}patholog|speech therap|\bslps?\b",
    r"physical therap(y|ist)|\bptas?\b",   # includes physical therapist assistants
]

# Physician assistants are left out, including those filed under Advanced Practice
# Providers. Jobs open to either an NP or a PA are kept as NP.
PHYSICIAN_ASSISTANT = re.compile(r"physician ass(istant|ociate)|\bpa-c\b|^pa\b(?!,)", re.I)

# Combined labels in a title ("AP/PA", "APP", "PA/NP", "Nurse Practitioner or
# Physician Assistant") become "NP". "PMHNP/PA" keeps the more specific "PMHNP".
# A comma is not treated as a joiner, because ", PA" is usually Pennsylvania.
_ROLE = (r"(?:nurse practitioners?|physician ass(?:istant|ociate)s?"
         r"|advanced practi(?:ce|tioner) (?:providers?|clinicians?)|apps?|aps?"
         r"|[a-z]{0,5}nps?|aprns?|pa-?cs?|pas?)"
         r"(?:\s*\((?:nps?|pas?|pa-c|apps?)\))?")
COMBINED_NP = re.compile(
    rf"\b{_ROLE}(?:(?:\s*[/&+|]\s*|-|\s+(?:or|and)\s+){_ROLE})+(?![\w])"
    r"|\b(?:apps?|advanced practi(?:ce|tioner) (?:providers?|clinicians?))\b"
    r"(?:\s*\(apps?\))?", re.I)

# Physician jobs are left out unless they are dental.
PHYSICIAN = re.compile(
    r"(?<!non-)(?<!non )\b(physicians?|\w*surgeons?|\w*hospitalists?|\w*psychiatrists?|nocturnists?"
    r"|pediatricians?|intensivists?|obgyn|medical director"
    r"|(?<!speech )(?<!language )(?!\w*(?:audi|psych|techn)ologist)\w+ologists?)\b"
    r"(?! (assistant|associate|liaison|recruit|relations|coordinator|tech))", re.I)

# Contact email. The JBoard feed has no branch code (200, 120, 500), so the employer
# name decides instead. IAS (branch 200) is Independence Anesthesia Services.
EMPLOYER_EMAILS = [
    (r"independence anesthesia|\bias\b", "info@ias.health"),
]
DEFAULT_EMAIL = "marketing@iconmn.com"

# All swaps run top to bottom, ignore case and match part of the text,
# like Excel's Replace with LookAt:=xlPart, MatchCase:=False.
# Nursing jobs: specialty names used on NursingJobCafe's site. Checked against the
# category, specialty and title, then the start of the description. No match: "Other".
NURSING_SPECIALTIES = {
    "CRNA": [(r"", "Anesthesiology")],
    "Nurse Practitioner": [
        (r"correction", "Correctional Medicine"),
        (r"emergency medicine", "Emergency Medicine"),
        (r"urgent care", "Urgent Care"),
        (r"acute care|critical care", "Critical Care/ICU/PICU/NICU"),
        (r"neonatal", "Neonatology"),
        (r"surgery", "Surgery-General"),
        (r"urology", "Urology"),
        (r"bariatric", "Bariatric Medicine"),
        (r"psychiatr|pmhnp", "Psychiatric-Mental Health"),
        (r"pediatric", "Pediatrics"),
        (r"family", "Family Practice/Primary Care"),
        (r"geriatric", "Geriatrics"),
        (r"hematology", "Hematology/Oncology"),
    ],
    "Nursing Administrator": [
        (r"chief nursing", "Director of Nursing"),
        (r"director of nursing", "Director of Nursing"),
        (r"director of (rehab|therapy)|(rehab\w*|therapy) director", "Department Director"),
        (r"supervisor", "Supervisor"),
        (r"nurse manager", "Nurse Manager"),
    ],
    "RN": [
        (r"case manage", "Case Management"),
        (r"educator", "Academic/Faculty/Research"),
        (r"hospice", "Hospice/Palliative Medicine"),
        (r"clinical manager", "Clinical Manager/Admin"),
        (r"geriatric|elderly", "Geriatrics"),
        (r"home (health|care)", "Home Health"),
    ],
}

# The occupations NursingJobCafe and Dentist Job Cafe allow, with their specialties.
# Jobs in any other occupation are left out (pharmacy, therapy, behavioral health,
# respiratory, dietary, non-clinical, radiology and so on).
# A specialty that isn't allowed is sent as the first of FALLBACK_SPECIALTIES that is.
FALLBACK_SPECIALTIES = ["Other", "Clinical Care Specialist/Staff Nurse", "General Dentistry",
                        "Customer Service/Receptionist"]
ALLOWED_SPECIALTIES = {
    "Certified Nursing Assistant/Healthcare Technician/Patient Care Technician": [
        "Academic/Faculty/Research",
        "Clinical Care Specialist/Staff Nurse",
        "Correctional Medicine",
        "Critical Care/ICU/PICU/NICU",
        "Emergency and Trauma",
        "Family Practice/Primary Care",
        "Geriatrics",
        "Hospice/Palliative Medicine",
        "Medsurg",
        "Oncology",
        "Operating Room",
        "Other",
        "Pediatrics",
        "Psychiatric-Mental Health",
        "Womens Health",
    ],
    "Clinical Nurse Specialist": [
        "Academic/Faculty/Research",
        "Addiction Medicine",
        "Clinical Care Specialist/Staff Nurse",
        "Clinical Manager/Admin",
        "Family Practice/Primary Care",
    ],
    "CRNA": [
        "Anesthesiology",
        "Anesthesiology-Cardiac",
        "Anesthesiology-Obstetric",
        "Anesthesiology-Pain Management",
        "Anesthesiology-Pediatrics",
        "Other",
    ],
    "LPN/LVN": [
        "Ambulatory Care",
        "Clinical Care Specialist/Staff Nurse",
        "Clinical Manager/Admin",
        "Family Practice/Primary Care",
        "Geriatrics",
        "Home Health",
        "Hospice/Palliative Medicine",
        "Oncology",
        "Operating Room",
        "Pediatrics",
        "Urgent Care",
    ],
    "Midwife": [
        "Obstetrics",
        "Other",
    ],
    "Nurse Practitioner": [
        "Academic/Faculty/Research",
        "Addiction Medicine",
        "Allergy/Immunology",
        "Anesthesiology",
        "Bariatric Medicine",
        "Cardiology",
        "Correctional Medicine",
        "Critical Care/ICU/PICU/NICU",
        "Dermatology",
        "Emergency Medicine",
        "Endocrinology",
        "Family Practice/Primary Care",
        "Gastroenterology",
        "Geriatrics",
        "Hematology/Oncology",
        "Home Health",
        "Hospice/Palliative Medicine",
        "Hospitalist",
        "Infectious Disease",
        "Internal Medicine",
        "Labor and Delivery",
        "Neonatology",
        "Nephrology",
        "Neurology",
        "Obstetrics",
        "Occupational Medicine",
        "Oncology",
        "Orthopedics",
        "Other",
        "Otolaryngology",
        "Pain Management",
        "Pediatrics",
        "Physiatry/Physical Medicine & Rehabilitation",
        "Podiatric Medicine",
        "Psychiatric-Mental Health",
        "Pulmonology",
        "Rheumatology",
        "Sleep Medicine",
        "Surgery-General",
        "Surgery-Neurosurgery",
        "Surgery-Vascular",
        "Urgent Care",
        "Urology",
        "Womens Health",
        "Wound, Burn and Ostomy",
    ],
    "Nursing Administrator": [
        "Clinical Nurse Manager",
        "Department Director",
        "Director of Nursing",
        "Nurse Manager",
        "Other",
        "Supervisor",
    ],
    "RN": [
        "Academic/Faculty/Research",
        "Acute Care",
        "Addiction Medicine",
        "Anesthesiology",
        "Anesthesiology-Cardiac",
        "Cardiac Care",
        "Case Management",
        "Cath Lab",
        "Clinical Care Specialist/Staff Nurse",
        "Clinical Manager/Admin",
        "Critical Care/ICU/PICU/NICU",
        "Dialysis",
        "Emergency and Trauma",
        "Family Practice/Primary Care",
        "Gastroenterology",
        "Geriatrics",
        "Hematology/Oncology",
        "Home Health",
        "Hospice/Palliative Medicine",
        "Infectious Disease",
        "Infusion",
        "Internal Medicine",
        "Labor and Delivery",
        "Medsurg",
        "Nephrology",
        "Nursery",
        "Occupational Medicine",
        "Oncology",
        "Operating Room",
        "Orthopedics/Neurology",
        "Other",
        "Pain Management",
        "Pediatrics",
        "Psychiatric-Mental Health",
        "Public/Community Health",
        "Pulmonology",
        "Radiology",
        "Recovery Room/PACU",
        "Rehabilitation/Stepdown",
        "Telehealth",
        "Telemetry",
        "Urgent Care",
        "Womens Health",
        "Wound, Burn and Ostomy",
    ],
    # Dentist Job Cafe
    "Dental Assistant": [
        "Dental/Biomaterials",
        "Endodontics",
        "Expanded Function",
        "General Dentistry",
        "Pediatrics",
    ],
    "Dental Hygienist": [
        "Dental/Biomaterials",
        "Expanded Function",
        "General Dentistry",
        "Other",
        "Pediatrics",
    ],
    "Dental Office Administrator": [
        "Dental/Biomaterials",
        "General Dentistry",
        "Orthodontics/Dentofacial Orthopedics",
        "Pediatrics",
    ],
    "Dentist": [
        "Administrative-Medical Director/CEO",
        "Correctional Medicine",
        "Dental/Biomaterials",
        "Endodontics",
        "General Dentistry",
        "Oral and Maxillofacial",
        "Orthodontics/Dentofacial Orthopedics",
        "Other",
        "Pediatrics",
        "Periodontics",
        "Prosthodontics",
        "Public/Community Health",
    ],
    "Receptionist/Customer Service": [
        "Customer Service/Receptionist",
    ],
}

# Dental jobs. Title first, then category; first match wins, otherwise "Dentist".
DENTAL_OCCUPATIONS = [
    (r"hygien", "Dental Hygienist"),
    (r"\befda\b|expanded function|dental assist", "Dental Assistant"),
    (r"receptionist|front desk|customer service", "Receptionist/Customer Service"),
    (r"office (manager|admin)|practice manager", "Dental Office Administrator"),
    (r"dentist|odontist|dental director|surgeon", "Dentist"),
]
# Checked against title, category and JBoard specialty; otherwise "General Dentistry".
DENTAL_SPECIALTIES = [
    (r"correction", "Correctional Medicine"),
    (r"orthodont", "Orthodontics/Dentofacial Orthopedics"),
    (r"endodont", "Endodontics"),
    (r"periodont", "Periodontics"),
    (r"prosthodont", "Prosthodontics"),
    (r"maxillofacial|\boral\b.*\bsurg", "Oral and Maxillofacial"),
    (r"pediatric", "Pediatrics"),
    (r"\befda\b|expanded function", "Expanded Function"),
    (r"dental director", "Administrative-Medical Director/CEO"),
    (r"public health|community health", "Public/Community Health"),
    (r"receptionist|front desk|customer service", "Customer Service/Receptionist"),
]

# Every other job uses its category as the specialty (as the macro did), after these swaps.
SPECIALTY_SWAPS = [
    ("CRNA", "Anesthesiology"),
    ("Anesthesia General", "Anesthesiology"),
    ("Bariatric", "Bariatric Medicine"),
    ("Cardiothoracic Surgery", "Surgery-General"),
    ("Neonatal Intensive Care", "Neonatology"),           # macro searched the wrong text
    ("Critical Care", "Critical Care/ICU/PICU/NICU"),
    ("Case Management(RN)", "Case Management"),
    ("Family Medicine", "Family Practice/Primary Care"),  # macro inserted an email address
    ("Pediatric Nurse Practitioner", "Pediatrics"),       # must run before the next line
    ("Nurse Practitioner", "Other"),
    ("Psychiatry", "Psychiatric-Mental Health"),
    ("PMHNP", "Psychiatric-Mental Health"),
    ("Registered Nurse Assessment Coordinator", "Other"),
    ("Registered Nurse", "Other"),
    ("Hematology Oncology", "Hematology/Oncology"),
]

POSITION_TYPE_SWAPS = [
    ("Temporary", "Locums/Travel"),
    ("Locum Tenens", "Locums/Travel"),
    ("Permanent", "Full-Time"),
]

# The follow-up macros (Dirofnursing, Correction, nursemanager, HomeHealth).
# If the first field contains the text, the second field is set to the new value.
# They run top to bottom, after the swaps above, and ignore case. Order matters:
# "correction" goes last because it overwrites the specialty the others look at.
# Fields: occupation = column G, specialty = column H, jobtitle = column B.
CONTAINS_RULES = [
    # (look in, text to find, field to set, new value)
    ("specialty", "Director of Nursing", "occupation", "Nursing Administrator"),
    ("specialty", "Nurse Manager", "occupation", "Nursing Administrator"),
    # The HomeHealth macro repeated the Nurse Manager rule, so it adds nothing here.
    ("jobtitle", "correction", "specialty", "Correctional Medicine"),
]

DESCRIPTION_SWAPS = [
    ("</div><div>", "<br>"),
    ("<h6>", "<br>"),
    ('<li data-stringify-border="0" data-stringify-indent="0">', "<li>"),
    ("&bull;", "<br>"),
    ("&ldquo;", '"'),
    ("&rdquo;", '"'),
    ("&rsquo;", "'"),
    (re.compile(r"\bnever\b", re.I), "<br>Never"),  # whole word, so "whenever" survives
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
    ("</u>", ""),
    ("<h2>", "\n"),
]

# Output tags, in MedJobCafe's order.
OUTPUT_TAGS = ["occupation", "jobnumber", "jobtitle", "specialty", "city", "state",
               "emailaddress", "degree", "positiontype", "workenvironment",
               "jobdescription"]

# ---------------------------------------------------------------------------
# Code
# ---------------------------------------------------------------------------

NURSING_AND_DENTAL = {name for _pattern, name in JOB_TYPES[:9]}
JOB_TAGS = {"job", "item", "listing", "vacancy"}


class Fatal(Exception):
    """Stops the run. The published feed is left as it was."""


def norm(tag):
    """'{ns}Job_Type' -> 'jobtype'"""
    return re.sub(r"[^a-z0-9]", "", str(tag).rsplit("}", 1)[-1].lower())


def swap(text, pairs):
    for old, new in pairs:
        if isinstance(old, str):
            # Don't expand a value that already has the longer form.
            if old.lower() in new.lower() and not new.startswith("<br>") \
                    and new.lower() in text.lower():
                continue
            old = re.compile(re.escape(old), re.I)
        text = old.sub(lambda _m, new=new: new, text)
    return text


def download(url):
    request = urllib.request.Request(url, headers={
        "User-Agent": "medjobcafe-feed-builder/1.0",
        "Accept": "application/xml, text/xml, */*",
    })
    for attempt in range(1, 4):
        try:
            with urllib.request.urlopen(request, timeout=120) as response:
                return response.read()
        except OSError as error:
            if attempt == 3:
                raise Fatal(f"could not download the feed: {error}")
            time.sleep(10 * attempt)


def find_jobs(root):
    """Outermost <job>/<item> elements."""
    jobs = []

    def walk(element):
        for child in element:
            if norm(child.tag) in JOB_TAGS:
                jobs.append(child)
            else:
                walk(child)

    walk(root)
    return jobs


def read_fields(job):
    """{normalised tag: text}. Direct children win over nested tags."""
    fields = {}
    for element in list(job) + list(job.iter())[1:]:
        text = "".join(element.itertext()).strip()
        if text:
            fields.setdefault(norm(element.tag), text)
    return fields


def pick(fields, name):
    return next((fields[t] for t in SOURCE_TAGS[name] if t in fields), "")


def split_location(location):
    """'Houston, Harris County, Texas, United States' -> ('Houston', 'Texas')"""
    parts = [p.strip() for p in location.split(",") if p.strip()]
    if len(parts) > 1 and parts[-1].lower() in {"us", "usa", "united states",
                                                "united states of america"}:
        parts.pop()
    state = re.sub(r"\s*\d{5}(-\d{4})?$", "", parts[-1]) if len(parts) > 1 else ""
    return (parts[0] if parts else ""), state


def role_of(title):
    """The job itself, without location or perks, so "with Dental Insurance" isn't
    read as a dental job: 'LOCUM Dentist Assignment in Mesa, Arizona...' -> 'LOCUM Dentist'
    """
    return re.split(r"\s+(?:assignment|role|position|job)\b|\s*\*|\s+(?:in|with)\s+",
                    title, maxsplit=1, flags=re.I)[0]


def clean_html(text):
    """Replace tags the site doesn't accept: div becomes a line break, headings bold."""
    text = re.sub(r"<(/?)h[1-6][^>]*>",
                  lambda m: "</b><div>" if m[1] else "<div><b>", text, flags=re.I)
    text = re.sub(r"(?:\s*</?div[^>]*>\s*)+", "\n", text.replace("\n", " "), flags=re.I)
    # Lists and paragraphs already break the line.
    text = re.sub(r"(^|</?(?:ul|li|p)>)\n|\n(?=$|</?(?:ul|li|p)>)", r"\1", text)
    return text.replace("\n", "<br>")


def job_type(text):
    return next((name for pattern, name in JOB_TYPES if re.search(pattern, text, re.I)), None)


def details(fields):
    return pick(fields, "category"), pick(fields, "specialty"), role_of(pick(fields, "jobtitle"))


def is_physician(fields):
    return any(PHYSICIAN.search(text) for text in details(fields))


def np_title(title):
    def label(match):
        specific = re.search(r"\b[a-z]{1,5}np\b", match.group(), re.I)
        return specific.group() if specific else "NP"
    title = COMBINED_NP.sub(label, title)
    return re.sub(r"\b(\w*NP)\s*(?:\(NP\)|[-/:]\s*NP\b)", r"\1", title)


def is_physician_assistant(fields):
    category, specialty, role = details(fields)
    if "Nurse Practitioner" in (job_type(specialty), job_type(role)) \
            and not PHYSICIAN_ASSISTANT.search(role):
        return False
    if job_type(role) == "Nurse Practitioner":
        return False
    return any(PHYSICIAN_ASSISTANT.search(text) for text in (specialty, role)) or (
        bool(PHYSICIAN_ASSISTANT.search(category)) and job_type(category) != "Nurse Practitioner")


def is_removed_therapy(fields):
    category, _specialty, role = details(fields)
    text = f"{category} | {role}"
    return not REHAB_DIRECTOR.search(text) and \
        any(re.search(pattern, text, re.I) for pattern in REMOVED_THERAPY)


def get_occupation(fields):
    """Occupation to send, or None to leave the job out."""
    found = match_job_type(fields)
    if found == "Dentistry":
        category, _specialty, role = details(fields)
        return next((name for text in (role, category) for pattern, name in DENTAL_OCCUPATIONS
                     if re.search(pattern, text, re.I)), "Dentist")
    return found if found in ALLOWED_SPECIALTIES else None


def match_job_type(fields):
    """The job type before the allowed list is applied."""
    category, specialty, role = details(fields)
    exact = {k.lower(): v for k, v in OCCUPATIONS.items()}.get(" ".join(category.split()).lower())
    if exact in ("CRNA", "Midwife"):
        return exact

    # The title beats the category for NP work: "Urgent Care NP/PA" is often filed under
    # "Physician (Urgent Care)". A registered nurse job needs a combined label to move.
    np = job_type(role) == "Nurse Practitioner" or job_type(specialty) == "Nurse Practitioner"
    combined = COMBINED_NP.search(role)  # "Hospitalist NP/PA" is an NP job
    if np and not is_physician_assistant(fields) \
            and (combined or not (exact == "RN" or PHYSICIAN.search(role))):
        return "Nurse Practitioner"

    if job_type(role) == "Nursing Administrator":
        return "Nursing Administrator"
    if exact == "RN":
        return exact
    if is_physician_assistant(fields):
        return None
    if exact:
        return exact
    if REHAB_DIRECTOR.search(f"{category} | {role}"):
        return REHAB_DIRECTOR_OCCUPATION
    if is_removed_therapy(fields):
        return None

    # A category that names a nursing role, or dentistry, is trusted over the rest.
    found = job_type(category)
    if found in NURSING_AND_DENTAL:
        return found
    if is_physician(fields):
        return "Dentistry" if "Dentistry" in (job_type(specialty), job_type(role)) else None
    # For a general "Nursing" category the title says more than the specialty.
    rest = (role, specialty) if "nurs" in category.lower() else (specialty, role)
    return found or job_type(rest[0]) or job_type(rest[1])


def get_specialty(fields, occupation):
    category, specialty, role = details(fields)
    if occupation in {name for _pattern, name in DENTAL_OCCUPATIONS}:
        return next((name for pattern, name in DENTAL_SPECIALTIES
                     if name in ALLOWED_SPECIALTIES[occupation]
                     and re.search(pattern, f"{role} | {category} | {specialty}", re.I)),
                    "General Dentistry")
    rules = NURSING_SPECIALTIES.get(occupation)
    if rules is None:
        return swap(category or specialty, SPECIALTY_SWAPS)
    for text in (f"{role} | {specialty} | {category}", pick(fields, "jobdescription")[:300]):
        for pattern, name in rules:
            if re.search(pattern, text, re.I):
                return name
    return "Other"


def transform(fields, notes):
    """Return the output job, or None if the category isn't one we send."""
    occupation = get_occupation(fields)
    if occupation is None:
        return None

    specialty = get_specialty(fields, occupation)
    if specialty == "Other":
        notes["specialty sent as Other"] += 1

    from_location = split_location(pick(fields, "location"))
    city = pick(fields, "city") or from_location[0]
    state = pick(fields, "state").split(",")[0].strip() or from_location[1]
    if not city or not state:
        notes["city or state is blank"] += 1

    employer = pick(fields, "employer")
    email = next((address for pattern, address in EMPLOYER_EMAILS
                  if re.search(pattern, employer, re.I)), DEFAULT_EMAIL)

    position_type = swap(pick(fields, "positiontype"), POSITION_TYPE_SWAPS)
    if not position_type:
        notes["position type is blank"] += 1

    title = pick(fields, "jobtitle")
    if occupation == "Nurse Practitioner" and np_title(title) != title:
        title = np_title(title)
        notes["titles changed from APP, PA/NP etc. to NP"] += 1

    job = {
        "occupation": occupation,
        "jobnumber": pick(fields, "jobnumber"),
        "jobtitle": title,
        "specialty": specialty,
        "city": city,
        "state": state,
        "emailaddress": email,
        "degree": "",
        "positiontype": position_type,
        "workenvironment": "",
        "jobdescription": swap(clean_html(pick(fields, "jobdescription")), DESCRIPTION_SWAPS),
    }
    for look_in, text, field, value in CONTAINS_RULES:
        if text.lower() in job[look_in].lower():
            job[field] = value

    allowed = ALLOWED_SPECIALTIES.get(job["occupation"])
    if allowed and job["specialty"] not in allowed:
        fallback = next(name for name in FALLBACK_SPECIALTIES if name in allowed)
        notes[f"{job['occupation']}: specialty '{job['specialty']}' is not allowed, sent as {fallback}"] += 1
        job["specialty"] = fallback
    return job


def cdata(value):
    value = re.sub(r"[^\t\n\r\x20-\uD7FF\uE000-\uFFFD\U00010000-\U0010FFFF]", "", value)
    return "<![CDATA[ " + value.replace("]]>", "]]]]><![CDATA[>") + " ]]>"


def to_xml(jobs):
    lines = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
             '<source xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><jobs>']
    for job in jobs:
        lines.append("<job>")
        for tag in OUTPUT_TAGS:
            lines += [f"<{tag}>", cdata(job[tag]), f"</{tag}>"]
        lines.append("</job>")
    lines += ["</jobs>", "</source>"]
    return "\n".join(lines) + "\n"


def report(lines):
    """Print, and also show on the GitHub Actions run page."""
    text = "\n".join(lines)
    print(text)
    summary = os.environ.get("GITHUB_STEP_SUMMARY")
    if summary:
        with open(summary, "a", encoding="utf-8") as handle:
            handle.write(text + "\n")


def counts(counter):
    return [f"- {value or '(blank)'}: {n}" for value, n in counter.most_common(40)]


def run(problem):
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--input", help="read a saved feed file instead of downloading")
    parser.add_argument("--output", default=OUTPUT)
    parser.add_argument("--inspect", action="store_true",
                        help="report on the feed without writing a file")
    args = parser.parse_args()

    raw = Path(args.input).read_bytes() if args.input else download(FEED_URL)
    if b"\x00" not in raw[:100]:  # drop stray control characters (not for UTF-16 files)
        raw = raw.translate(None, bytes(c for c in range(32) if c not in (9, 10, 13)))
    try:
        root = ET.fromstring(raw)
    except ET.ParseError as error:
        raise Fatal(f"the feed is not valid XML ({error}). It starts with: {raw[:200]!r}")

    elements = find_jobs(root)
    if not elements:
        raise Fatal("no <job> or <item> entries found in the feed.")

    notes = Counter()
    source, jobs, dropped, seen, failed = [], [], [], set(), 0
    for element in elements:
        fields = {}
        try:
            fields = read_fields(element)
            source.append(fields)
            job = transform(fields, notes)
            if job is None:
                dropped.append(fields)
                continue
            blank = [t for t in ("jobnumber", "jobtitle", "jobdescription") if not job[t]]
            if blank:
                failed += 1
                problem("error", fields, f"skipped: no {', '.join(blank)}")
                continue
            if job["jobnumber"] in seen:
                problem("warning", fields, "skipped: job number already used by an earlier job")
                continue
            ET.fromstring(to_xml([job]).encode("utf-8"))
        except Exception as error:
            failed += 1
            problem("error", fields, f"skipped: {type(error).__name__}: {error}")
            continue
        blank = [t for t in ("specialty", "city", "state", "positiontype") if not job[t]]
        if blank:
            problem("warning", fields, f"published with blank {', '.join(blank)}")
        seen.add(job["jobnumber"])
        jobs.append(job)

    lines = ["## MedJobCafe feed", f"Jobs in source feed: {len(elements)}  ",
             f"Jobs kept: {len(jobs)}  ",
             f"Jobs that failed and were skipped: {failed}", "", "### Source tag used for each field"]
    tag_count = Counter(tag for fields in source for tag in fields)
    for name, tags in SOURCE_TAGS.items():
        used = Counter(next((t for t in tags if t in f), "NOT FOUND") for f in source)
        lines.append(f"- {name}: " + ", ".join(f"{t} ({n})" for t, n in used.most_common()))
    lines += ["", "### All tags in the feed", ", ".join(sorted(tag_count)),
              "", "### Categories in the feed"]
    lines += counts(Counter(pick(f, "category") for f in source))
    lines += ["", "### Physician jobs left out, by specialty"]
    lines += counts(Counter(pick(f, "specialty") for f in dropped if is_physician(f)))
    lines += ["", f"Physician assistant jobs left out: "
              f"{sum(is_physician_assistant(f) for f in dropped)}"]
    removed = [f for f in dropped if is_removed_therapy(f)]
    lines += ["", "### Therapy jobs left out, by category"]
    lines += counts(Counter(pick(f, "category") for f in removed))
    lines += ["", "### Other jobs left out: not an allowed occupation (category / specialty)"]
    lines += counts(Counter(f"{pick(f, 'category')} / {pick(f, 'specialty')}"
                            for f in dropped
                            if f not in removed and not is_physician(f) and not is_physician_assistant(f)))
    lines += ["", "### Occupations sent"] + counts(Counter(j["occupation"] for j in jobs))
    lines += ["", "### Specialties sent"] + counts(Counter(j["specialty"] for j in jobs))
    lines += ["", "### Contact emails sent"] + counts(Counter(j["emailaddress"] for j in jobs))
    lines += ["", "### Employers in the feed"] + counts(Counter(pick(f, "employer") for f in source))
    lines += ["", "### Position types sent"] + counts(Counter(j["positiontype"] for j in jobs))
    if len(source) in (100, 1000):
        notes[f"feed has exactly {len(source)} jobs: check its Jobs limit setting in JBoard"] = 1
    if notes:
        lines += ["", "### Check these"] + [f"- {text} ({n})" for text, n in notes.items()]
    report(lines)

    missing = [n for n in REQUIRED if not any(pick(f, n) for f in source)]
    if missing:
        raise Fatal(f"no tag found for {', '.join(missing)}. Add the right tag "
                 "name to SOURCE_TAGS (see 'All tags in the feed' above).")
    if not jobs and not failed:
        raise Fatal("no jobs matched OCCUPATIONS or JOB_TYPES. Compare them with "
                 "'Categories in the feed' above.")
    if failed > len(jobs):
        raise Fatal(f"{failed} jobs failed and only {len(jobs)} worked, so something is wrong "
                    "with the whole feed. Publishing would remove most listings.")
    if args.inspect:
        return

    xml = to_xml(jobs)
    ET.fromstring(xml.encode("utf-8"))  # never write a file that doesn't parse
    output = Path(args.output)
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(xml, encoding="utf-8", newline="\n")
    print(f"Wrote {len(jobs)} jobs to {output}")


def main():
    problems, failure = [], ""

    def problem(severity, fields, text):
        problems.append([severity, pick(fields, "jobnumber"), pick(fields, "jobtitle"), text])

    try:
        run(problem)
    except Exception as error:
        failure = str(error) if isinstance(error, Fatal) else f"{type(error).__name__}: {error}"
        problem("fatal", {}, f"run stopped, feed not updated: {failure}")

    if "--inspect" not in sys.argv:
        ERRORS_CSV.parent.mkdir(exist_ok=True)
        with ERRORS_CSV.open("w", newline="", encoding="utf-8-sig") as handle:  # -sig for Excel
            csv.writer(handle).writerows([["severity", "job_id", "title", "problem"], *problems])
    if problems:
        report(["", f"### Problems (full list in {ERRORS_CSV})"]
               + [f"- {severity}: {job_id} {title}: {text}"
                  for severity, job_id, title, text in problems[:20]])
        print(f"::warning::{len(problems)} problem(s) this run. See {ERRORS_CSV}")
    if failure:
        sys.exit(f"ERROR: {failure}")


if __name__ == "__main__":
    main()
