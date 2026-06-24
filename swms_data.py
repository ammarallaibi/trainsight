# swms_data.py
# SWMS Builder — knowledge base & document schema (no Streamlit dependency).
#
# This module holds the reference libraries and the canonical document schema
# used by the Safe Work Method Statement (SWMS) builder. Everything here is
# derived from the company SWMS template "for HSE Critical Activities"
# (Doc. No. NYCO-26-WQ1-DOC-0028) so the builder produces documents with the
# exact same structure, section order, and wording conventions.

from copy import deepcopy

APP_TITLE = "SWMS Builder — Safe Work Method Statement for HSE Critical Activities"

# --- Disciplines that must contribute to / sign off a SWMS -------------------
# These are the expert functions the user listed: Operations, Maintenance, HSE,
# Risk, and Process Safety. Each wizard section declares which disciplines own
# its inputs so the right experts review the right content.
DISCIPLINES = [
    "Operations",
    "Maintenance",
    "HSE",
    "Risk",
    "Process Safety",
]

DISCIPLINE_COLORS = {
    "Operations": "#2563EB",      # blue
    "Maintenance": "#7C3AED",     # violet
    "HSE": "#059669",             # green
    "Risk": "#DC2626",            # red
    "Process Safety": "#D97706",  # amber
    "Contractor": "#6B7280",      # gray
}

# --- Wizard sections ---------------------------------------------------------
# title, short key, and the disciplines whose expertise drives that section.
SECTIONS = [
    {"key": "general",   "title": "Section 1 · General Details",
     "owners": ["Operations", "HSE"]},
    {"key": "drawings",  "title": "Section 2 · Drawings & Photos",
     "owners": ["Operations", "Process Safety"]},
    {"key": "activity",  "title": "Section 3 · Activity Details",
     "owners": ["Operations", "Process Safety", "HSE"]},
    {"key": "steps",     "title": "Section 3 · Work Step by Step",
     "owners": ["Maintenance", "Operations"]},
    {"key": "hazards",   "title": "Section 4 · Hazards & Key Controls",
     "owners": ["HSE", "Risk", "Process Safety"]},
    {"key": "documents", "title": "Section 4 · Documentation & Certificates",
     "owners": ["HSE", "Risk"]},
    {"key": "support",   "title": "Section 5 · Key Support Required from SHE",
     "owners": ["HSE"]},
    {"key": "approvals", "title": "Section 6 · Endorsements / Approvals",
     "owners": ["HSE", "Operations", "Risk", "Process Safety", "Maintenance"]},
]

# --- Activity types (presets that pre-load relevant content) -----------------
ACTIVITY_TYPES = [
    "Separator / Vessel internal cleaning",
    "Desalter / Dehydrator cleaning",
    "Confined space entry & inspection",
    "Tank cleaning",
    "Piping spool dismantling / replacement",
    "Hot work (welding / grinding)",
    "Other (custom)",
]

# --- Staff qualifications library (Section 3) --------------------------------
QUALIFICATION_LIBRARY = [
    "HSE Supervisor Cert.",
    "Permit Holder Cert.",
    "Rescue Team Cert.",
    "First Aider Cert.",
    "Confined Space Entry Cert.",
    "Authorized Gas Tester (AGT) Cert.",
    "Scaffolding Inspector Cert.",
    "Rigger / Banksman Cert.",
    "High Pressure Jetting Operator Cert.",
    "Hot Work / Welding (WPS-qualified) Cert.",
]

# --- PPE library (Section 3) -------------------------------------------------
PPE_LIBRARY = [
    "Coverall (FR)",
    "Safety helmet",
    "Safety glasses",
    "Safety shoes",
    "Hand gloves (task-specific)",
    "Full body harness",
    "Personal H2S / multi-gas detector",
    "SCBA / escape set",
    "Hearing protection",
    "Face shield",
    "Chemical-resistant suit",
    "Rubber boots",
    "Respiratory protection (RPE)",
]

# --- Standard isolation statements (Section 3) ------------------------------
ISOLATION_LIBRARY = [
    "All Lockout/Tagout (LOTO) procedures shall be applied before starting work.",
    "A valid Isolation Certificate shall be issued and attached to the PTW.",
    "All energy sources shall be properly isolated, locked, and tagged.",
    "Equipment shall be isolated according to the isolation plan received from "
    "Operations; isolation shall be independently verified by a second competent person.",
    "All connected process lines shall be positively isolated using blinds or "
    "spades as per the approved isolation plan.",
    "A formal hand-back process shall be followed after work completion before "
    "re-energization.",
]

# --- Work-step template groups (Section 3) ----------------------------------
# Each group is a logical phase; the builder lets experts pick whole groups or
# individual steps, then re-order / edit / add their own. Steps mirror the
# reference SWMS for vessel cleaning & confined space entry.
WORK_STEP_GROUPS = {
    "Permits & mobilization": [
        ("Obtain the required PTW for mobilization, scaffolding, steam cleaning, "
         "spool dismantling, ventilation, and confined space entry activities.", "Operations"),
        ("An initial gas test shall be conducted by authorized gas testers (AGT) "
         "before commencing any activity.", "HSE"),
        ("Mobilize manpower, tools, equipment, scaffolding materials, boiler, hoses, "
         "jetting unit, IBC tank, and vacuum truck to the work area.", "Maintenance"),
        ("Barricade the work area and install warning signs in English and Arabic.", "HSE"),
    ],
    "Access & scaffolding": [
        ("Install external scaffolding to provide safe access to manways, nozzles, "
         "steam connection points, and spool dismantling areas.", "Maintenance"),
        ("Inspect and certify the scaffolding by a competent scaffolding inspector "
         "before use.", "Maintenance"),
    ],
    "Isolation & LOTO": [
        ("Isolate the equipment according to the isolation plan received from Operations.", "Operations"),
        ("Confirm isolation, LOTO, and blind installation. Attach the isolation "
         "certificate to the PTW.", "Operations"),
        ("Positively isolate all connected process lines using blinds or spades as "
         "per the approved isolation plan.", "Process Safety"),
        ("Fully depressurize, drain, and vent the vessel before opening any manway, "
         "nozzle, or spool connection.", "Process Safety"),
        ("Jointly verify isolation points by Operations, Permit Holder, and "
         "Contractor representative before starting work.", "Operations"),
        ("Conduct gas testing before breaking containment or opening any connection.", "HSE"),
        ("No work shall proceed until isolation is confirmed and approved by the "
         "Area Authority.", "Operations"),
    ],
    "Mechanical preparation": [
        ("Remove/protect instrument components as required and store them safely to "
         "avoid damage.", "Maintenance"),
        ("Dismantle the required inlet line spool as per the approved lifting plan "
         "and vessel sketch.", "Maintenance"),
        ("During nozzle / manway / spool opening, NORM and BTEX checks shall be "
         "carried out by the Industrial Hygiene (IH) team.", "HSE"),
    ],
    "Steam cleaning": [
        ("Set up the boiler, steam hoses, manifold, IBC tank, drain arrangement, "
         "and vacuum truck in the approved safe location.", "Maintenance"),
        ("Connect the boiler to the designated steam injection nozzles as shown in "
         "the approved sketch.", "Maintenance"),
        ("Conduct continuous gas monitoring during hose connection and vessel "
         "interface activities.", "HSE"),
        ("Open the low-point drain during steaming to remove condensate and sludge "
         "into the IBC tank / vacuum truck.", "Operations"),
        ("Conduct steam cleaning continuously for the planned duration; allow an "
         "adequate cooling period before subsequent activities.", "Operations"),
    ],
    "Overpressure protection": [
        ("Set the steaming machine PLC to the maximum allowable pressure and keep it "
         "well below the vessel design pressure.", "Process Safety"),
        ("Verify the steam machine PSVs are set and certified.", "Process Safety"),
        ("Keep the vessel drain open at intervals to prevent pressure build-up.", "Operations"),
    ],
    "Ventilation": [
        ("After steam cleaning, open the required manway for ventilation preparation.", "Operations"),
        ("Install Ex-proof ventilation fans and Ex-proof lighting as per the approved "
         "ventilation plan.", "Maintenance"),
        ("After ventilation, the IH team shall conduct VOC / BTEX testing and confirm "
         "atmosphere suitability.", "HSE"),
    ],
    "Confined space entry & cleaning": [
        ("Conduct gas testing before entry, including O2, LEL, H2S, CO, and VOC.", "HSE"),
        ("Obtain IH / HSE approval for confined space entry.", "HSE"),
        ("Enter the vessel through the designated manway shown in the sketch.", "Operations"),
        ("All entrants shall wear the required PPE, full body harness, and remain "
         "connected to a lifeline for rescue.", "HSE"),
        ("The rescue team shall remain on standby at the designated rescue point "
         "during confined space entry.", "HSE"),
        ("Only authorized personnel shall enter the vessel, with a maximum of two "
         "persons inside at one time during cleaning.", "Operations"),
        ("Conduct hot water jetting to clean internal surfaces in accordance with "
         "SHE, IH, and Emergency Team requirements.", "Maintenance"),
    ],
    "Waste handling & close-out": [
        ("Collect residual cleaning water, sludge, and waste in the IBC tank and "
         "remove using the vacuum truck to the approved disposal location / effluent pit.", "Operations"),
        ("After cleaning, the ST / QC team shall conduct internal inspection and "
         "confirm vessel readiness for further inspection / repair work.", "Operations"),
        ("Remove cleaning equipment, hoses, temporary containment, and waste "
         "materials after completion.", "Maintenance"),
        ("A trained Fire Watch and a First Aider shall remain available on site at "
         "all times while personnel are working inside the vessel.", "HSE"),
        ("Use long hoses for vacuum trucks and keep them away from hazardous areas "
         "as far as practicable.", "Operations"),
        ("Ensure all instruments are protected during steaming/blasting and verify "
         "electrical isolation where required.", "Maintenance"),
    ],
}

# --- Hazard & control library (Section 4) -----------------------------------
# hazard -> suggested key controls. Combines the reference table with standard
# oil & gas confined-space / vessel-entry hazards.
HAZARD_LIBRARY = {
    "Residual hydrocarbons / gas exposure":
        "Positive isolation, gas testing, PTW, fire watch.",
    "Hot work / welding risks":
        "Fire extinguisher, fire watch, approved WPS, PPE.",
    "Grinding injuries":
        "PPE (gloves, glasses), approved equipment, trained personnel.",
    "Heat stress / fatigue":
        "Work/rest cycles, hydration, and monitoring by HSE supervisor.",
    "Manual handling":
        "Proper rigging, team coordination, mechanical aids.",
    "Potential electrical hazard":
        "Ensure Lockout/Tagout (LOTO) is applied before any electrical work.",
    "Trips and falls":
        "Ensure proper routing of cables/hoses (avoid crossing walkways).",
    "Leakage of flammable vapors or gases":
        "Continuous monitoring for leaks during operation.",
    "Lack of experience and training":
        "Ensure all personnel receive proper training and competency certification.",
    "Confined space — oxygen deficiency / asphyxiation":
        "Continuous gas monitoring, forced ventilation, attendant at manway, "
        "rescue team on standby.",
    "H2S exposure":
        "Gas detection, SCBA/escape sets, H2S awareness training, rescue plan, "
        "wind-direction awareness.",
    "High-pressure water jetting injury":
        "Trained operators, exclusion zone, dead-man control, anti-recoil device, "
        "no personnel in line of jet.",
    "NORM / BTEX / chemical exposure":
        "IH survey, suitable RPE, contamination control, decontamination point.",
    "Working at height":
        "Certified scaffolding, inspection tag, full body harness with fall arrest.",
    "Stored energy / overpressure":
        "Depressurize, drain and vent; PSV protection; pressure-limited equipment.",
    "Environmental spill (sludge / effluent)":
        "Bunded containment, IBC/vacuum truck, approved disposal, spill kit on site.",
}

# --- Documentation & certificates checklist (Section 4) ---------------------
# item, criteria, default "required" flag.
DOCUMENTATION_LIBRARY = [
    {"item": "Method Statement",
     "criteria": "Required for all critical activities", "required": True},
    {"item": "Job Safety Analysis (JHA) / Task-Based Risk Assessment",
     "criteria": "Required for all tasks", "required": True},
    {"item": "Lifting Plan (equipment, accessories & team certificates)",
     "criteria": "Required for all non-routine lifts", "required": False},
    {"item": "Confined Space Entry Plan",
     "criteria": "Required for entry to confined spaces", "required": False},
    {"item": "Rescue Plan (rescue team, equipment & accessories certificates)",
     "criteria": "Required for work at heights and confined space activities", "required": False},
    {"item": "Isolation Certificate",
     "criteria": "Required where energy isolation is needed", "required": False},
    {"item": "Gas Test Records",
     "criteria": "Required before breaking containment / entry", "required": False},
    {"item": "Waste Disposal / Environmental Plan",
     "criteria": "Required where sludge / effluent is generated", "required": False},
    {"item": "Emergency Response Plan",
     "criteria": "Required for high-risk activities", "required": False},
]

# --- Key support required from SHE (Section 5) -------------------------------
SHE_SUPPORT_LIBRARY = [
    {"item": "Initial Gas Testing by authorized gas tester",
     "criteria": "All activities", "required": True},
    {"item": "BTEX Test", "criteria": "Required for specific tasks", "required": False},
    {"item": "NORM Test", "criteria": "Required for specific tasks", "required": False},
    {"item": "Fire Truck on location",
     "criteria": "High-risk hot work activities", "required": False},
    {"item": "SCBAs / Emergency Response devices",
     "criteria": "Contractors should provide their emergency equipment", "required": False},
]


def empty_document():
    """Return a fresh, fully-structured SWMS document dict."""
    return deepcopy({
        "meta": {
            "title": "",
            "doc_no": "",
            "revision": "A",
            "rev_date": "",
            "status": "Draft",
            "activity_type": ACTIVITY_TYPES[0],
        },
        "general": {
            "activity_title": "",
            "specific_location": "",
            "date_of_activity": "",
            "duration": "",
            "method_statement_no": "",
            "responsible_dept": "",
            "bl_focal_name": "",
            "bl_focal_email": "",
            "bl_focal_phone": "",
            "contractor_focal_name": "",
            "contractor_focal_email": "",
            "contractor_focal_phone": "",
            "prepared_by": "",
            "short_summary": "",
            "gis_location": "",
        },
        "drawings": {"images": []},   # list of {"filename","caption"}
        "activity": {
            "num_staff": "",
            "qualifications": [],
            "ppe": [],
            "ppe_note": "Full PPE is required.",
            "isolation_points": [],
        },
        "steps": [],            # list of {"text","discipline"}
        "hazards": [],          # list of {"hazard","controls"}
        "documents": [],        # list of {"item","criteria","required","submitted","comments"}
        "support": [],          # list of {"item","criteria","required","comments"}
        "approvals": {
            "prepared_by": "",
            "reviewed_by": "",
            "approved_by": "",
        },
        # Per-discipline expert sign-off: discipline -> {"status","by","at","note"}
        "signoffs": {},
    })


def completeness(doc):
    """Return (missing_list, percent_complete) for a SWMS document."""
    checks = []

    def need(label, ok):
        checks.append((label, bool(ok)))

    g = doc.get("general", {})
    need("Activity title", g.get("activity_title"))
    need("Specific location", g.get("specific_location"))
    need("Activity duration", g.get("duration"))
    need("Short summary", g.get("short_summary"))
    need("Business line focal point", g.get("bl_focal_name"))
    need("Contractor focal point", g.get("contractor_focal_name"))

    a = doc.get("activity", {})
    need("Number of engaged staff", a.get("num_staff"))
    need("Staff qualifications", a.get("qualifications"))
    need("PPE selected", a.get("ppe"))
    need("Isolation summary", a.get("isolation_points"))

    need("Work steps", doc.get("steps"))
    need("Hazards & controls", doc.get("hazards"))
    need("Documentation checklist", doc.get("documents"))

    ap = doc.get("approvals", {})
    need("Prepared by", ap.get("prepared_by"))

    missing = [label for label, ok in checks if not ok]
    pct = round(100 * (len(checks) - len(missing)) / max(1, len(checks)))
    return missing, pct
