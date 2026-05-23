# ISMS Policy Generator

A Python tool that generates a professional Information Security 
Management System (ISMS) policy register in Excel format, mapped 
to ISO 27001:2022 and BSI IT-Grundschutz controls.

## What it generates

A multi-sheet Excel workbook containing:

- **Policy Index sheet** — complete document register showing all 
  policies, owners, review dates, and control references
- **One sheet per policy** — full policy document with purpose, 
  scope, requirements, rationale, and implementation guidance

## Policies included

| ID | Policy | ISO 27001 Controls | BSI Controls |
|---|---|---|---|
| POL-001 | Access Control | A.5.15–A.5.18 | ORP.4 |
| POL-002 | Information Classification | A.5.12–A.5.14 | CON.2 |
| POL-003 | Incident Response | A.5.24–A.5.27 | DER.2.1 |
| POL-004 | Patch Management | A.8.8, A.8.19 | OPS.1.1.3 |
| POL-005 | Third-Party Risk Management | A.5.19–A.5.22 | OPS.2.3 |

## Frameworks referenced

- **ISO 27001:2022** — International standard for information 
  security management systems. Annex A controls are mapped to 
  every requirement.
- **BSI IT-Grundschutz** — German Federal Office for Information 
  Security framework. The standard followed by German companies 
  and public authorities. Control references included for every 
  requirement.
- **DORA (Digital Operational Resilience Act)** — EU regulation 
  effective January 2025. Third-party risk policy includes 
  DORA Article 28 ICT vendor requirements.
- **GDPR / DSGVO** — Data protection requirements embedded in 
  classification and incident response policies.

## Why BSI IT-Grundschutz matters

BSI IT-Grundschutz is the German national cybersecurity framework 
published by the Bundesamt für Sicherheit in der Informationstechnik. 
German financial institutions, government bodies, and large enterprises 
are expected to align with this framework. Including BSI control 
references makes these policies directly applicable to the German 
corporate environment.

## Tech stack

- Python 3.11
- openpyxl — Excel generation
- json — structured policy data
- No API or internet connection required

## How to run

```bash
pip install openpyxl
python policy_generator.py
```

Output file is saved with today's date:
`ISMS_Policy_Register_YYYYMMDD.xlsx`

## How to customise

Edit `policies.json` to:
- Change the organisation name
- Add new requirements to any policy
- Add new policies following the same structure
- Update control references to match your framework version

No changes to `policy_generator.py` are needed — the script 
reads everything from the JSON file.

## Project structure
isms-policy-generator/
├── policy_generator.py   — generates the Excel policy register
├── policies.json         — all policy content and control mappings
└── README.md

## What I would add next

- Word document (.docx) output for formal policy distribution
- Policy version history tracking
- Gap analysis sheet comparing current vs target control maturity
- Automatic email distribution of policies to owners on review date
