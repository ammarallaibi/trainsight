# SWMS Builder — Safe Work Method Statement for HSE Critical Activities

A step-by-step web app for building **Safe Work Method Statements (SWMS)** for
oil & gas HSE-critical activities — e.g. entry into separators / desalters /
dehydrators for cleaning, repair and maintenance.

It reproduces the exact structure of the company SWMS template
(*Doc. No. NYCO-26-WQ1-DOC-0028 — "Safe Work Method Statement for HSE Critical
Activities"*) and guides the team through it section by section, capturing the
input that needs to come from **Operations, Maintenance, HSE, Risk and Process
Safety**.

## Why

Each contractor activity requires a SWMS explaining how the work will be done
and how it will be done safely. Writing these by hand is slow and error-prone.
This builder makes the document **accurate** (consistent structure, built-in
hazard / control / documentation libraries from real practice) and **easier**
(guided wizard, templates, save & resume, one-click export).

## How it maps to the SWMS template

| Wizard step | SWMS section | Driving disciplines |
|-------------|--------------|---------------------|
| 1 | Section 1 — General Details | Operations, HSE |
| 2 | Section 2 — Picture / Design / Drawing | Operations, Process Safety |
| 3 | Section 3 — Activity Details (staff, qualifications, PPE, isolation) | Operations, Process Safety, HSE |
| 4 | Section 3 — Work Step by Step | Maintenance, Operations |
| 5 | Section 4 — Key Potential Hazards & Key Controls | HSE, Risk, Process Safety |
| 6 | Section 4 — Documentation & Certificates | HSE, Risk |
| 7 | Section 5 — Key Support Required from SHE | HSE |
| 8 | Section 6 — Endorsements / Approvals | All disciplines |
| 9 | Review & Export | — |

## Key features

- **Guided wizard** following the template's section order, with Back / Save /
  Next navigation and a sidebar section jump-list.
- **Multi-disciplinary by design** — every section shows which experts must
  contribute, and each discipline can record a per-section **sign-off**
  (Reviewed / Approved / Needs changes) that is printed in the final document.
- **Built-in libraries** derived from real vessel-cleaning / confined-space
  practice:
  - Standard **work-step phases** (permits & mobilization, isolation & LOTO,
    steam cleaning, ventilation, confined space entry, waste handling…).
  - **Hazard → key control** library (residual hydrocarbons, hot work, confined
    space oxygen deficiency, H₂S, high-pressure jetting, NORM/BTEX, …).
  - **Documentation & certificates** checklist and **SHE support** items.
  - PPE, staff qualifications and standard isolation statements.
- **Pre-fill on create** — start a new SWMS pre-loaded with the standard steps,
  hazards, docs and SHE support, then edit / remove / add freely.
- **Drawings & photos** — attach the vessel sketch and site photos for Section 2.
- **Drafts & revisions** — every SWMS is saved to a local SQLite database; reopen
  and continue any time.
- **Completeness meter** — flags recommended fields that are still missing.
- **Export** — generate a formatted **Word (.docx)** document that mirrors the
  template layout (title block, tables, all six sections + expert sign-off
  appendix), plus a printable **HTML** preview.

## Run

```bash
pip install -r requirements.txt
streamlit run swms_builder.py
```

The app stores drafts in `swms.db` and uploaded drawings under `uploads/swms/`.

## Files

- `swms_builder.py` — Streamlit wizard (UI, navigation, drafts, sign-offs).
- `swms_data.py` — knowledge base (libraries) and the document schema /
  completeness check. No Streamlit dependency — unit-testable.
- `swms_export.py` — Word (.docx) and printable-HTML generation. No Streamlit
  dependency.

> Note: `reviewer_app.py` (TrainSight — Training Material Reviewer) is a separate,
> unrelated app that also lives in this repository.

© developed by Ammar Allaibi
