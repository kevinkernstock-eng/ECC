# ServiceNow Freelance CV — DACH (Kevin Kernstock)

Drei ATS-optimierte CV-Versionen (Word + PDF), erstellt aus dem Mitarbeiterprofil 10/2025,
plus Projektrecherche für ServiceNow-Freelance-Projekte (80–100 % remote, 25–75 % Auslastung, DACH).

## Versionen

| Version | Positionierung | Sprache | Design | Seiten |
|---------|----------------|---------|--------|--------|
| V1 | ServiceNow ITSM Consultant / Service Delivery Manager | DE | Klassisch (Navy), maximal ATS-sicher | 3 |
| V2 | ITSM Prozess- & Service Delivery Manager | DE | Modern (Petrol, Header-Band, Skill-Matrix) | 3 |
| V3 | ServiceNow ITSM & Service Delivery Consultant | EN | International (Bordeaux), für englischsprachige Ausschreibungen | 2 |

## Reproduzieren

```bash
pip install python-docx pypdf
python3 scripts/generate-cvs.py            # erzeugt DOCX
soffice --headless --convert-to pdf ...    # DOCX -> PDF
python3 scripts/test-cvs.py                # ATS-Testloop (Keywords, Integrität, Seitenzahl)
```

Der Testloop prüft: Datei-Integrität (DOCX+PDF), Kontaktdaten im Fließtext,
Verfügbarkeits-Marker (25–75 %, 80–100 %, DACH), ≥95 % Keyword-Abdeckung
(36 Recruiter-Keywords aus den recherchierten Ausschreibungen), Seitenzahl 2–4,
keine Encoding-Artefakte — plus visueller Render-Check der PDF-Seiten.
