#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generate 3 ATS-optimized CV versions (DOCX) for Kevin Kernstock."""
import copy
import os

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

OUT = "/tmp/claude-0/-home-user-ECC/4b53feed-f69f-55fd-bc74-716f84648be4/scratchpad/cv-output"
os.makedirs(OUT, exist_ok=True)

# ---------------------------------------------------------------- helpers

def a4(doc, top=14, bottom=12, left=16, right=16):
    s = doc.sections[0]
    s.page_width, s.page_height = Mm(210), Mm(297)
    s.top_margin, s.bottom_margin = Mm(top), Mm(bottom)
    s.left_margin, s.right_margin = Mm(left), Mm(right)


def base_style(doc, font="Calibri", size=10):
    st = doc.styles["Normal"]
    st.font.name = font
    st.font.size = Pt(size)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), font)
    st.paragraph_format.space_after = Pt(2)
    st.paragraph_format.space_before = Pt(0)


def para(doc, text="", size=10, bold=False, color=None, italic=False,
         space_before=0, space_after=2, align=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    if align:
        p.alignment = align
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    return p


def rule(p, color="1F3864", size=8, space=2):
    """bottom border under a paragraph"""
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement("w:pBdr")
    b = OxmlElement("w:bottom")
    b.set(qn("w:val"), "single")
    b.set(qn("w:sz"), str(size))
    b.set(qn("w:space"), str(space))
    b.set(qn("w:color"), color)
    pbdr.append(b)
    pPr.append(pbdr)


def heading(doc, text, color, size=11.5, space_before=7, with_rule=True, caps=True):
    p = para(doc, text.upper() if caps else text, size=size, bold=True,
             color=color, space_before=space_before, space_after=3)
    if with_rule:
        rule(p, color=color)
    return p


def bullet(doc, text, size=9.5, indent=4.5, hang=3.5, color_text=None, space_after=1.2, bchar="•"):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.left_indent = Mm(indent)
    pf.first_line_indent = Mm(-hang)
    pf.space_after = Pt(space_after)
    rb = p.add_run(bchar + "  ")
    rb.font.size = Pt(size)
    r = p.add_run(text)
    r.font.size = Pt(size)
    if color_text:
        r.font.color.rgb = RGBColor.from_string(color_text)
    return p


def shade_cell(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def no_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement("w:" + edge)
        e.set(qn("w:val"), "none")
        borders.append(e)
    tblPr.append(borders)


def light_borders(table, color="D9D9D9"):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement("w:" + edge)
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:color"), color)
        borders.append(e)
    tblPr.append(borders)


def cell_text(cell, text, size=9.5, bold=False, color=None, space_after=1, space_before=1):
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(space_before)
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.bold = bold
    if color:
        r.font.color.rgb = RGBColor.from_string(color)
    return p


def role_line(doc, left, right, color, size=10.5, space_before=6):
    """bold role left, dates right via right tab stop"""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.tab_stops.add_tab_stop(Mm(178), WD_TAB_ALIGNMENT.RIGHT)
    r = p.add_run(left)
    r.bold = True
    r.font.size = Pt(size)
    r.font.color.rgb = RGBColor.from_string(color)
    r2 = p.add_run("\t" + right)
    r2.font.size = Pt(9.5)
    r2.font.color.rgb = RGBColor.from_string("595959")
    return p

# ---------------------------------------------------------------- content (DE)

CONTACT = dict(
    name="Kevin Kernstock",
    phone="+43 676 761 33 53",
    mail="kevin.kernstock@gmx.at",
    loc="Wien, Österreich",
    birth="04.11.1994",
    nat="Österreich",
)

AVAIL_DE = [
    ("Verfügbarkeit", "ab sofort"),
    ("Auslastung", "25–75 % (flexibel)"),
    ("Remote-Anteil", "80–100 %"),
    ("Einsatzgebiet", "DACH (remote), vor Ort nach Absprache"),
]

PROFILE_V1 = (
    "ServiceNow-ITSM-Berater und Service Delivery Manager mit über 10 Jahren IT-Erfahrung, "
    "davon 3+ Jahre Verantwortung für ServiceNow ITSM (Request-, Change-, Asset-, Knowledge-Management, "
    "Service Catalog, Flow Designer) im internationalen Konzernumfeld der Lufthansa Group. "
    "Schwerpunkte: Prozessdesign und Prozessoptimierung nach ITIL 4, KPI-/SLA-Reporting, "
    "Workflow-Automatisierung, Provider- und Stakeholdermanagement sowie Testkoordination (UAT). "
    "Unternehmerischer Hintergrund als Geschäftsführer mit ausgeprägter Ergebnis- und Kundenorientierung."
)

PROFILE_V2 = (
    "ITSM-Prozess- und Service-Delivery-Manager mit Fokus auf ServiceNow: Aufbau eines internationalen "
    "Service Request Managements bei der Lufthansa Group, Prozessdesign nach ITIL 4, KPI-/SLA-Steuerung, "
    "Automatisierung mit Flow Designer und Request Catalog Governance. Über 10 Jahre IT-Erfahrung von "
    "Netzwerk-Infrastruktur bis Cloud (Microsoft 365, Azure), ergänzt durch Führungserfahrung als "
    "Geschäftsführer. Verfügbar für Freelance-Projekte in der DACH-Region — 80–100 % remote, 25–75 % Auslastung."
)

CORE_DE = [
    "ServiceNow ITSM (Request-, Incident-, Change-, Asset-, Knowledge-Management)",
    "ITIL 4 – Prozessdesign & Prozessoptimierung",
    "Service Catalog & Request Catalog Governance",
    "Workflow-Automatisierung (ServiceNow Flow Designer)",
    "KPI- & SLA-Reporting, Dashboards (Power BI)",
    "Provider- & Stakeholdermanagement, Eskalationsmanagement",
    "Testkoordination & UAT, Systemmigrationen",
    "IT-Projektmanagement (IPMA, agil)",
    "Schulung, Change Enablement & Knowledge-Transfer",
    "Cloud & Infrastruktur (Microsoft 365, Azure, Netzwerk)",
]

PROJECTS_DE = [
    dict(
        period="06/2023 – heute",
        client="Deutsche Lufthansa AG (Lufthansa Group)",
        role="Service Delivery Manager / Prozessmanager — ServiceNow ITSM",
        bullets=[
            "Aufbau und Betrieb eines skalierbaren internationalen Service Request Managements auf ServiceNow über mehrere Länder und Support-Einheiten (Betriebsmodell, Governance)",
            "Prozessdesign und -optimierung nach ITIL 4: Analyse bestehender Abläufe, Definition und Einführung effizienter Workflows",
            "Konzeption und Implementierung von KPI-Dashboards (Time-to-Resolve, SLA-Erfüllung, First Contact Resolution) zur kennzahlenbasierten Steuerung",
            "Workflow-Automatisierung mit ServiceNow Flow Designer zur Reduktion manueller Bearbeitungsschritte",
            "Aufbau eines Request Catalog Governance Frameworks für standardisierte, revisionssichere Serviceangebote",
            "Fachliche Begleitung von ServiceNow-Migrationen und Modul-Integrationen (Knowledge, Asset, Problem Management) inkl. Testkoordination und UAT",
            "Providermanagement und Provider-Onboarding in das ServiceNow-Ökosystem inkl. Schnittstellenkonfiguration sowie Rollen- und Berechtigungskonzepten (u. a. Konica Minolta)",
            "Schnittstellen- und Stakeholdermanagement (IT, Security, Einkauf, HR) sowie Eskalationshandling im internationalen Kontext",
            "Vorbereitung interner und externer Audits im IT Service Delivery; Definition und Überwachung von Compliance-Richtlinien",
            "Business-Case-Entwicklung für Plattforminvestitionen (u. a. Virtual Agent/Chatbot, Predictive Analytics); Beratung zu Self-Service-Portalen inkl. UX",
        ],
        tech="ServiceNow (ITSM, Service Catalog, Flow Designer, Knowledge, Asset, Reporting), ITIL 4, Power BI, Microsoft 365",
    ),
    dict(
        period="07/2022 – 05/2023",
        client="Velartis GmbH",
        role="IT-Projektmanager / Consultant",
        bullets=[
            "Projektleitung von Kundenprojekten: Cloud-Migration (Microsoft 365, Azure, Hybrid), Netzwerkmodernisierung, Backup-Konzepte, VoIP, IT-Security",
            "Analyse von Kundenumgebungen, technische Konzeption, Systemdokumentation und Kostenkalkulation",
            "1st- bis 3rd-Level-Support für KMU-Kunden (remote und vor Ort), Meilenstein- und Ressourcenplanung",
            "Schulungen und Workshops für Kunden (Microsoft Teams, SharePoint, VoIP)",
            "Aufbau eines internen Wissens- und Dokumentationssystems zur Beschleunigung des Onboardings",
        ],
        tech="Microsoft 365, Azure, Entra ID, VoIP, Firewall-Systeme, Backup, VMware",
    ),
    dict(
        period="12/2021 – 06/2022",
        client="Loop21 GmbH (heute Doppelmayr ICT GmbH)",
        role="Netzwerktechniker / Technischer Sales Support",
        bullets=[
            "Planung und Umsetzung von Netzwerktopologien: Routing/Switching, VPN, DHCP/VLAN, Firewall-Segmentierung, Microsoft/Azure Defender",
            "Ausfallsicherheit auf mehreren Ebenen: redundante Switch-Infrastruktur, Out-of-Band-Management, Load Balancer, Dual-WAN/LTE-Failover",
            "1st- bis 3rd-Level-Support für B2B-Kunden; Standardisierung wiederkehrender Konfigurationen per PowerShell",
            "Mitaufbau eines neuen Ticketing- und Dokumentationssystems zur Erhöhung der Serviceeffizienz",
        ],
        tech="TCP/IP, Routing/Switching, VLAN, VPN, PowerShell, Microsoft Defender, WLAN, Digital Signage",
    ),
    dict(
        period="2012 – 2021",
        client="Eigene Unternehmen (The OGs GmbH, Facility-Service-Betrieb)",
        role="Geschäftsführer / Gründer",
        bullets=[
            "Aufbau und Betrieb von E-Commerce (Shop, Hosting, Payment, Datenschutz), ERP-/CRM-Einführung und POS-Systemen",
            "Kennzahlensysteme zur Unternehmenssteuerung (Deckungsbeiträge, Conversion Rates); Prozessoptimierung in Logistik, Retouren und CRM-Automatisierung",
            "Mitarbeiterführung und -entwicklung, Marketing (SEO, Google Ads), B2B-Vertrieb im deutschsprachigen Raum",
        ],
        tech="Shopify, WooCommerce, WordPress, ERP/CRM (WeClapp), Futura4POS, SEO/SEA",
    ),
]

SKILLS_DE = [
    ("ServiceNow ITSM (Request, Change, Asset, Knowledge, Reporting)", "3 Jahre", "Mehrjährige Erfahrung"),
    ("ITIL 4 (Prozessdesign, Service Request Management)", "3 Jahre", "Mehrjährige Erfahrung"),
    ("Projektmanagement (IPMA/GPM, agil)", "7 Jahre", "Mehrjährige Erfahrung"),
    ("Microsoft Power BI (KPI-/SLA-Reporting)", "2 Jahre", "Mehrjährige Erfahrung"),
    ("TCP/IP, DHCP, Routing & Switching", "10 Jahre", "Experte / Berater"),
    ("Microsoft 365 & Teams", "12 Jahre", "Experte / Berater"),
    ("Microsoft Azure / Entra ID, Cloud-Migration", "2 Jahre", "Praktische Erfahrung"),
    ("JavaScript, Java, PowerShell Scripting", "3 Jahre", "Mehrjährige Erfahrung"),
    ("Cisco Firewall / Microsoft & Azure Defender", "4 Jahre", "Mehrjährige Erfahrung"),
    ("VMware ESX/ESXi, vSAN", "3 Jahre", "Mehrjährige Erfahrung"),
    ("Shopify, WooCommerce, WordPress", "4 Jahre", "Mehrjährige Erfahrung"),
]

CERTS_DE = [
    ("2022", "LANCOM Router & Switches – Konfiguration und Presales"),
    ("2014", "Cisco CCNP"),
    ("2013", "Cisco CCNA"),
]

EDU_DE = [
    ("2008 – 2014", "HTL Rennweg, Wien — IT & Mechatronik, Fachrichtung Netzwerktechnik"),
]

LANGS_DE = [
    ("Deutsch", "Muttersprache (C2)"),
    ("Englisch", "Verhandlungssicher (B2)"),
]

KEYWORDS_DE = (
    "ServiceNow, ITSM, ITIL 4, Service Request Management, Incident Management, Change Management, "
    "Problem Management, Asset Management, Knowledge Management, CMDB, Service Catalog, Flow Designer, "
    "Self-Service-Portal, Workflow-Automatisierung, KPI, SLA, Reporting, Power BI, UAT, Testkoordination, "
    "Prozessoptimierung, Prozessdesign, Providermanagement, Stakeholdermanagement, Eskalationsmanagement, "
    "Governance, Compliance, Audit, Service Delivery Management, IT-Projektmanagement, IPMA, agile Methoden, "
    "Microsoft 365, Azure, Entra ID, Cloud-Migration, JavaScript, PowerShell, Schulung, Change Enablement"
)

REFS_DE = [
    "Deutsche Lufthansa AG — Dustin Maurice Riepl, DUMARI IT-Consulting e.K., +49 178 3350939, dustin.riepl@dumari.de",
    "Loop21 GmbH (Doppelmayr ICT) — Andreas Pichler, Projektleiter, +43 664 1784446",
    "Velartis GmbH — Andreas Kühberger, Geschäftsführer, a.fent@velartis.at",
]

# ---------------------------------------------------------------- content (EN)

AVAIL_EN = [
    ("Availability", "immediately"),
    ("Capacity", "25–75% (flexible)"),
    ("Remote share", "80–100%"),
    ("Region", "DACH (remote), on-site by arrangement"),
]

PROFILE_EN = (
    "ServiceNow ITSM consultant and Service Delivery Manager with 10+ years of IT experience, "
    "including 3+ years of hands-on ownership of ServiceNow ITSM (request, change, asset and knowledge "
    "management, service catalog, Flow Designer) in the international enterprise environment of Lufthansa Group. "
    "Core strengths: process design and optimization aligned with ITIL 4, KPI/SLA reporting, workflow "
    "automation, vendor and stakeholder management, and test coordination (UAT). Entrepreneurial background "
    "as a managing director with strong focus on outcomes and customers."
)

CORE_EN = [
    "ServiceNow ITSM (request, incident, change, asset, knowledge management)",
    "ITIL 4 — process design & continuous improvement",
    "Service catalog & request catalog governance",
    "Workflow automation (ServiceNow Flow Designer)",
    "KPI & SLA reporting, dashboards (Power BI)",
    "Vendor & stakeholder management, escalation handling",
    "Test coordination & UAT, platform migrations",
    "IT project management (IPMA, agile)",
    "Training, change enablement & knowledge transfer",
    "Cloud & infrastructure (Microsoft 365, Azure, networking)",
]

PROJECTS_EN = [
    dict(
        period="06/2023 – present",
        client="Deutsche Lufthansa AG (Lufthansa Group)",
        role="Service Delivery Manager / Process Manager — ServiceNow ITSM",
        bullets=[
            "Built and operate a scalable international service request management on ServiceNow across multiple countries and support units (operating model, governance)",
            "Process design and optimization aligned with ITIL 4: analysis of existing workflows, definition and rollout of efficient processes",
            "Designed and implemented KPI dashboards (time-to-resolve, SLA compliance, first contact resolution) for data-driven service steering",
            "Workflow automation with ServiceNow Flow Designer to reduce manual processing steps",
            "Established a request catalog governance framework for standardized, audit-proof service offerings",
            "Functional lead for ServiceNow migrations and module integrations (knowledge, asset, problem management) incl. test coordination and UAT",
            "Vendor management and provider onboarding into the ServiceNow ecosystem incl. interface configuration and role/permission concepts (e.g. Konica Minolta)",
            "Interface and stakeholder management (IT, security, procurement, HR) and international escalation handling",
            "Prepared internal and external audits in IT service delivery; defined and monitored compliance guidelines",
            "Business case development for platform investments (virtual agent/chatbot, predictive analytics); advisory on self-service portals incl. UX",
        ],
        tech="ServiceNow (ITSM, Service Catalog, Flow Designer, Knowledge, Asset, Reporting), ITIL 4, Power BI, Microsoft 365",
    ),
    dict(
        period="07/2022 – 05/2023",
        client="Velartis GmbH",
        role="IT Project Manager / Consultant",
        bullets=[
            "Led customer projects: cloud migration (Microsoft 365, Azure, hybrid), network modernization, backup concepts, VoIP, IT security",
            "Customer environment analysis, technical solution design, documentation and cost calculation",
            "1st to 3rd level support for SME customers (remote and on-site); milestone and resource planning",
            "Customer trainings and workshops (Microsoft Teams, SharePoint, VoIP)",
        ],
        tech="Microsoft 365, Azure, Entra ID, VoIP, firewalls, backup, VMware",
    ),
    dict(
        period="12/2021 – 06/2022",
        client="Loop21 GmbH (now Doppelmayr ICT GmbH)",
        role="Network Engineer / Technical Sales Support",
        bullets=[
            "Planned and implemented network topologies: routing/switching, VPN, DHCP/VLAN, firewall segmentation, Microsoft/Azure Defender",
            "High availability on multiple layers: redundant switch infrastructure, out-of-band management, load balancers, dual-WAN/LTE failover",
            "1st to 3rd level B2B support; standardization of recurring configurations via PowerShell",
        ],
        tech="TCP/IP, routing/switching, VLAN, VPN, PowerShell, Microsoft Defender, Wi-Fi, digital signage",
    ),
    dict(
        period="2012 – 2021",
        client="Own companies (The OGs GmbH, facility services)",
        role="Managing Director / Founder",
        bullets=[
            "Built and ran e-commerce operations (shop, hosting, payments, data protection), ERP/CRM rollout and POS systems",
            "KPI systems for business steering; process optimization in logistics, returns and CRM automation; team leadership",
        ],
        tech="Shopify, WooCommerce, WordPress, ERP/CRM, SEO/SEA",
    ),
]

SKILLS_EN = [
    ("ServiceNow ITSM (request, change, asset, knowledge, reporting)", "3 yrs", "Advanced"),
    ("ITIL 4 (process design, service request management)", "3 yrs", "Advanced"),
    ("Project management (IPMA/GPM, agile)", "7 yrs", "Advanced"),
    ("Microsoft Power BI (KPI/SLA reporting)", "2 yrs", "Proficient"),
    ("TCP/IP, DHCP, routing & switching", "10 yrs", "Expert"),
    ("Microsoft 365 & Teams", "12 yrs", "Expert"),
    ("Microsoft Azure / Entra ID, cloud migration", "2 yrs", "Proficient"),
    ("JavaScript, Java, PowerShell scripting", "3 yrs", "Advanced"),
    ("Cisco firewalls / Microsoft & Azure Defender", "4 yrs", "Advanced"),
    ("VMware ESX/ESXi, vSAN", "3 yrs", "Advanced"),
]

CERTS_EN = [
    ("2022", "LANCOM Routers & Switches — configuration and presales"),
    ("2014", "Cisco CCNP"),
    ("2013", "Cisco CCNA"),
]

EDU_EN = [("2008 – 2014", "HTL Rennweg, Vienna — IT & mechatronics, specialization network engineering")]

LANGS_EN = [("German", "Native (C2)"), ("English", "Business fluent (B2)")]

KEYWORDS_EN = (
    "ServiceNow, ITSM, ITIL 4, Service Request Management, Incident Management, Change Management, "
    "Problem Management, Asset Management, Knowledge Management, CMDB, Service Catalog, Flow Designer, "
    "Self-Service Portal, Workflow Automation, KPI, SLA, Reporting, Power BI, UAT, Test Coordination, "
    "Process Optimization, Process Design, Vendor Management, Stakeholder Management, Escalation Management, "
    "Governance, Compliance, Audit, Service Delivery Management, IT Project Management, IPMA, Agile, "
    "Microsoft 365, Azure, Entra ID, Cloud Migration, JavaScript, PowerShell, Training, Change Enablement"
)

# ---------------------------------------------------------------- shared blocks

def avail_box(doc, items, accent, fill):
    t = doc.add_table(rows=1, cols=len(items))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    light_borders(t, color=accent)
    for i, (k, v) in enumerate(items):
        c = t.rows[0].cells[i]
        shade_cell(c, fill)
        p = c.paragraphs[0]
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(k + "\n")
        r.font.size = Pt(8)
        r.font.color.rgb = RGBColor.from_string("595959")
        r2 = p.add_run(v)
        r2.font.size = Pt(9.5)
        r2.bold = True
        r2.font.color.rgb = RGBColor.from_string(accent)
    return t


def skills_table(doc, skills, header, accent, header_fill, alt_fill="F5F5F5"):
    t = doc.add_table(rows=1, cols=3)
    light_borders(t)
    t.columns[0].width = Mm(102)
    t.columns[1].width = Mm(26)
    t.columns[2].width = Mm(50)
    hdr = t.rows[0].cells
    for i, h in enumerate(header):
        shade_cell(hdr[i], header_fill)
        cell_text(hdr[i], h, size=9, bold=True, color="FFFFFF")
    for j, (skill, yrs, lvl) in enumerate(skills):
        row = t.add_row().cells
        if j % 2 == 1:
            for c in row:
                shade_cell(c, alt_fill)
        cell_text(row[0], skill, size=9)
        cell_text(row[1], yrs, size=9)
        cell_text(row[2], lvl, size=9, color=accent, bold=True)
    for r_ in t.rows:
        r_.cells[0].width = Mm(102)
        r_.cells[1].width = Mm(26)
        r_.cells[2].width = Mm(50)
    return t


def two_col_list(doc, items, accent, check="▪"):
    rows = (len(items) + 1) // 2
    t = doc.add_table(rows=rows, cols=2)
    no_borders(t)
    for idx, item in enumerate(items):
        c = t.rows[idx % rows].cells[idx // rows]
        p = c.paragraphs[0]
        p.paragraph_format.space_after = Pt(1.5)
        r = p.add_run(check + "  ")
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor.from_string(accent)
        r2 = p.add_run(item)
        r2.font.size = Pt(9.5)
    return t


def project_block(doc, pr, accent, tech_label="Technologien"):
    role_line(doc, pr["role"], pr["period"], accent)
    para(doc, pr["client"], size=9.5, italic=True, color="595959", space_after=2)
    for b in pr["bullets"]:
        bullet(doc, b)
    p = para(doc, "", size=8.5, space_before=1, space_after=4)
    r = p.add_run(tech_label + ": ")
    r.bold = True
    r.font.size = Pt(8.5)
    r.font.color.rgb = RGBColor.from_string(accent)
    r2 = p.add_run(pr["tech"])
    r2.font.size = Pt(8.5)
    r2.font.color.rgb = RGBColor.from_string("595959")


def kv_lines(doc, pairs, accent):
    for k, v in pairs:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(1)
        r = p.add_run(k + ":  ")
        r.bold = True
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor.from_string(accent)
        r2 = p.add_run(v)
        r2.font.size = Pt(9.5)


# ================================================================ V1 — classic DE

def build_v1():
    ACC = "1F3864"  # navy
    FILL = "EDF1F8"
    doc = Document()
    a4(doc)
    base_style(doc)

    para(doc, CONTACT["name"], size=22, bold=True, color=ACC, space_after=0)
    para(doc, "ServiceNow ITSM Consultant  |  Service Delivery Manager  |  Freelancer",
         size=11, color="595959", space_after=2)
    p = para(doc, f"{CONTACT['loc']}   ·   {CONTACT['phone']}   ·   {CONTACT['mail']}",
             size=9, color="595959", space_after=4)
    rule(p, color=ACC, size=12)

    avail_box(doc, AVAIL_DE, ACC, FILL)

    heading(doc, "Profil", ACC)
    para(doc, PROFILE_V1, size=9.5, space_after=2)

    heading(doc, "Kernkompetenzen", ACC)
    two_col_list(doc, CORE_DE, ACC)

    heading(doc, "Projekthistorie", ACC)
    for pr in PROJECTS_DE:
        project_block(doc, pr, ACC)

    heading(doc, "Skill-Matrix", ACC)
    skills_table(doc, SKILLS_DE, ("Kompetenz", "Erfahrung", "Level"), ACC, ACC)

    heading(doc, "Zertifizierungen", ACC)
    for y, c in CERTS_DE:
        bullet(doc, f"{c} ({y})")

    heading(doc, "Ausbildung", ACC)
    for y, e in EDU_DE:
        bullet(doc, f"{e} — {y}")

    heading(doc, "Sprachen", ACC)
    kv_lines(doc, LANGS_DE, ACC)

    heading(doc, "Persönliche Daten", ACC)
    kv_lines(doc, [("Geburtsdatum", CONTACT["birth"]), ("Nationalität", CONTACT["nat"]),
                   ("Verfügbarkeit", "ab sofort")], ACC)

    heading(doc, "Referenzen", ACC)
    for ref in REFS_DE:
        bullet(doc, ref, size=9)

    heading(doc, "Technologien & Methoden (Schlagwörter)", ACC)
    para(doc, KEYWORDS_DE, size=8.5, color="595959")

    path = os.path.join(OUT, "Kevin_Kernstock_CV_V1_ServiceNow_ITSM_Consultant_DE.docx")
    doc.save(path)
    return path


# ================================================================ V2 — modern DE

def build_v2():
    ACC = "0E7C7B"   # petrol
    DARK = "0B3C3B"
    FILL = "E5F2F1"
    doc = Document()
    a4(doc)
    base_style(doc)

    # header band
    t = doc.add_table(rows=1, cols=2)
    no_borders(t)
    c1, c2 = t.rows[0].cells
    shade_cell(c1, DARK)
    shade_cell(c2, DARK)
    c1.width, c2.width = Mm(115), Mm(63)
    p = c1.paragraphs[0]
    p.paragraph_format.space_before = Pt(8)
    r = p.add_run(CONTACT["name"])
    r.font.size = Pt(21)
    r.bold = True
    r.font.color.rgb = RGBColor.from_string("FFFFFF")
    p2 = c1.add_paragraph()
    p2.paragraph_format.space_after = Pt(8)
    r = p2.add_run("ITSM Prozess- & Service Delivery Manager — ServiceNow")
    r.font.size = Pt(11)
    r.font.color.rgb = RGBColor.from_string("A7D8D6")
    pc = c2.paragraphs[0]
    pc.paragraph_format.space_before = Pt(10)
    for i, line in enumerate([CONTACT["loc"], CONTACT["phone"], CONTACT["mail"]]):
        rr = pc.add_run(line + ("\n" if i < 2 else ""))
        rr.font.size = Pt(9)
        rr.font.color.rgb = RGBColor.from_string("FFFFFF")

    para(doc, "", size=2, space_after=2)
    avail_box(doc, AVAIL_DE, ACC, FILL)

    heading(doc, "Profil", ACC, caps=True)
    para(doc, PROFILE_V2, size=9.5)

    heading(doc, "Kernkompetenzen", ACC)
    two_col_list(doc, CORE_DE, ACC, check="▸")

    heading(doc, "Skill-Matrix", ACC)
    skills_table(doc, SKILLS_DE, ("Kompetenz", "Erfahrung", "Level"), ACC, ACC, alt_fill=FILL)

    heading(doc, "Projekthistorie", ACC)
    for pr in PROJECTS_DE:
        project_block(doc, pr, ACC)

    heading(doc, "Zertifizierungen & Ausbildung", ACC)
    for y, c in CERTS_DE:
        bullet(doc, f"{c} ({y})", bchar="▸")
    for y, e in EDU_DE:
        bullet(doc, f"{e} — {y}", bchar="▸")

    heading(doc, "Sprachen & Persönliches", ACC)
    kv_lines(doc, LANGS_DE + [("Geburtsdatum", CONTACT["birth"]),
                              ("Nationalität", CONTACT["nat"])], ACC)

    heading(doc, "Referenzen", ACC)
    para(doc, "Referenzen aus allen Projekten auf Anfrage verfügbar (Lufthansa Group, Velartis, Loop21/Doppelmayr ICT).",
         size=9.5)

    heading(doc, "Technologien & Methoden (Schlagwörter)", ACC)
    para(doc, KEYWORDS_DE, size=8.5, color="595959")

    path = os.path.join(OUT, "Kevin_Kernstock_CV_V2_ITSM_Prozessmanager_Modern_DE.docx")
    doc.save(path)
    return path


# ================================================================ V3 — EN

def build_v3():
    ACC = "7B2233"   # bordeaux
    FILL = "F7ECEE"
    doc = Document()
    a4(doc)
    base_style(doc)

    para(doc, CONTACT["name"], size=22, bold=True, color="333333", space_after=0)
    para(doc, "ServiceNow ITSM & Service Delivery Consultant  |  Freelance",
         size=11, color=ACC, space_after=2)
    p = para(doc, f"Vienna, Austria   ·   {CONTACT['phone']}   ·   {CONTACT['mail']}",
             size=9, color="595959", space_after=4)
    rule(p, color=ACC, size=12)

    avail_box(doc, AVAIL_EN, ACC, FILL)

    heading(doc, "Profile", ACC)
    para(doc, PROFILE_EN, size=9.5)

    heading(doc, "Core Competencies", ACC)
    two_col_list(doc, CORE_EN, ACC)

    heading(doc, "Project History", ACC)
    for pr in PROJECTS_EN:
        project_block(doc, pr, ACC, tech_label="Technologies")

    heading(doc, "Skill Matrix", ACC)
    skills_table(doc, SKILLS_EN, ("Competency", "Experience", "Level"), ACC, ACC, alt_fill=FILL)

    heading(doc, "Certifications & Education", ACC)
    for y, c in CERTS_EN:
        bullet(doc, f"{c} ({y})")
    for y, e in EDU_EN:
        bullet(doc, f"{e} — {y}")

    heading(doc, "Languages & Personal Details", ACC)
    kv_lines(doc, LANGS_EN + [("Date of birth", CONTACT["birth"]),
                              ("Nationality", "Austrian")], ACC)

    heading(doc, "References", ACC)
    para(doc, "References from all engagements available on request (Lufthansa Group, Velartis, Loop21/Doppelmayr ICT).",
         size=9.5)

    heading(doc, "Technologies & Methods (Keywords)", ACC)
    para(doc, KEYWORDS_EN, size=8, color="595959")

    path = os.path.join(OUT, "Kevin_Kernstock_CV_V3_ServiceNow_Consultant_EN.docx")
    doc.save(path)
    return path


if __name__ == "__main__":
    for fn in (build_v1, build_v2, build_v3):
        print("wrote", fn())
