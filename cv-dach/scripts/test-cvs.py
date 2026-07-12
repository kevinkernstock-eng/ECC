#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""ATS testing loop: integrity, keyword coverage, page count for all CV versions."""
import glob
import re
import subprocess
import sys

from docx import Document
from pypdf import PdfReader

OUT = "/tmp/claude-0/-home-user-ECC/4b53feed-f69f-55fd-bc74-716f84648be4/scratchpad/cv-output"

# Keywords recruiter-AI / ATS systems search for in ServiceNow ITSM roles
# (derived from the DACH project listings researched)
KEYWORDS_DE = [
    "ServiceNow", "ITSM", "ITIL", "Service Request Management", "Incident Management",
    "Change Management", "Problem Management", "Asset Management", "Knowledge Management",
    "Service Catalog", "Flow Designer", "KPI", "SLA", "Reporting", "Power BI",
    "UAT", "Prozessoptimierung", "Prozessdesign", "Providermanagement",
    "Stakeholdermanagement", "Governance", "Compliance", "Audit", "Service Delivery",
    "Projektmanagement", "IPMA", "Microsoft 365", "Azure", "Cloud", "PowerShell",
    "JavaScript", "Schulung", "Automatisierung", "Self-Service", "Workflow", "remote",
]
KEYWORDS_EN = [
    "ServiceNow", "ITSM", "ITIL", "Service Request Management", "Incident Management",
    "Change Management", "Problem Management", "Asset Management", "Knowledge Management",
    "Service Catalog", "Flow Designer", "KPI", "SLA", "Reporting", "Power BI",
    "UAT", "Process Optimization", "Process Design", "Vendor Management",
    "Stakeholder Management", "Governance", "Compliance", "Audit", "Service Delivery",
    "Project Management", "IPMA", "Microsoft 365", "Azure", "Cloud", "PowerShell",
    "JavaScript", "Training", "Automation", "Self-Service", "Workflow", "remote",
]
MUST_HAVE_CONTACT = ["Kevin Kernstock", "kevin.kernstock@gmx.at", "+43 676"]
AVAIL_MARKERS_DE = ["25–75", "80–100", "DACH"]
AVAIL_MARKERS_EN = ["25–75", "80–100", "DACH"]

failures = 0

def check(label, cond, detail=""):
    global failures
    mark = "PASS" if cond else "FAIL"
    if not cond:
        failures += 1
    print(f"  [{mark}] {label}{('  -- ' + detail) if detail and not cond else ''}")

def pdf_text(path):
    return "\n".join(p.extract_text() or "" for p in PdfReader(path).pages)

def docx_text(path):
    d = Document(path)
    parts = [p.text for p in d.paragraphs]
    for t in d.tables:
        for row in t.rows:
            for c in row.cells:
                parts.append(c.text)
    return "\n".join(parts)

def norm(s):
    return re.sub(r"[\s ]+", " ", s)

for docx_path in sorted(glob.glob(OUT + "/*.docx")):
    pdf_path = docx_path.replace(".docx", ".pdf")
    is_en = "_EN" in docx_path
    kws = KEYWORDS_EN if is_en else KEYWORDS_DE
    avail = AVAIL_MARKERS_EN if is_en else AVAIL_MARKERS_DE
    name = docx_path.split("/")[-1]
    print(f"\n=== {name} ===")

    # 1. integrity
    try:
        dt = norm(docx_text(docx_path))
        check("DOCX opens & has content", len(dt) > 2000)
    except Exception as e:
        check("DOCX opens", False, str(e)); continue
    try:
        reader = PdfReader(pdf_path)
        pt = norm(pdf_text(pdf_path))
        npages = len(reader.pages)
        check(f"PDF opens ({npages} pages)", len(pt) > 2000)
        check("PDF page count 2-4 (DACH norm)", 2 <= npages <= 4, f"{npages} pages")
    except Exception as e:
        check("PDF opens", False, str(e)); continue

    # 2. contact data present in BODY text (ATS-parseable, not header/footer)
    for m in MUST_HAVE_CONTACT:
        check(f"contact '{m}' in PDF text", m in pt)

    # 3. availability/conditions markers
    for m in avail:
        check(f"availability marker '{m}'", m in pt or m.replace("–", "-") in pt)

    # 4. ATS keyword coverage in both formats
    missing_pdf = [k for k in kws if k.lower() not in pt.lower()]
    missing_docx = [k for k in kws if k.lower() not in dt.lower()]
    cov_pdf = 100 * (len(kws) - len(missing_pdf)) / len(kws)
    cov_docx = 100 * (len(kws) - len(missing_docx)) / len(kws)
    check(f"PDF keyword coverage {cov_pdf:.0f}% (target >=95%)", cov_pdf >= 95, "missing: " + ", ".join(missing_pdf))
    check(f"DOCX keyword coverage {cov_docx:.0f}% (target >=95%)", cov_docx >= 95, "missing: " + ", ".join(missing_docx))

    # 5. no encoding artifacts
    check("no mojibake/artifacts", not re.search(r"[�]|Ã¤|Ã¶|Ã¼", pt))

    # 6. render page images for visual inspection
    subprocess.run(["pdftoppm", "-png", "-r", "60", pdf_path,
                    pdf_path.replace(".pdf", "_page")], check=True)

print(f"\n{'='*50}\nRESULT: {'ALL PASS' if failures == 0 else str(failures) + ' FAILURES'}")
sys.exit(1 if failures else 0)
