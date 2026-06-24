# swms_builder.py
# SWMS Builder — Safe Work Method Statement for HSE Critical Activities
# Streamlit + SQLite. Step-by-step wizard that mirrors the company SWMS template
# (Doc. No. NYCO-26-WQ1-DOC-0028) and captures multi-disciplinary expert input
# from Operations, Maintenance, HSE, Risk, and Process Safety.
#
# Flow:  Start → Section 1..6 wizard → Review & Export (DOCX / printable).
# Drafts are persisted with revisions; experts sign off per section.

import os
import json
import time
from datetime import datetime, date

import streamlit as st

import swms_data as D
from swms_export import build_docx, build_html

# -----------------------------------------------------------------------------
# Config & storage
# -----------------------------------------------------------------------------
st.set_page_config(page_title="SWMS Builder", layout="wide")

DB_PATH = "swms.db"
UPLOAD_DIR = os.path.join("uploads", "swms")
os.makedirs(UPLOAD_DIR, exist_ok=True)

import sqlite3


def get_conn():
    return sqlite3.connect(DB_PATH, check_same_thread=False)


def init_db():
    with get_conn() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS swms (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT,
                doc_no TEXT,
                revision TEXT,
                status TEXT,
                created_at TEXT,
                updated_at TEXT,
                data TEXT
            )
            """
        )
        conn.commit()


init_db()


def create_doc_record(doc):
    m = doc["meta"]
    now = datetime.utcnow().isoformat(timespec="seconds")
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO swms (title, doc_no, revision, status, created_at, updated_at, data) "
            "VALUES (?,?,?,?,?,?,?)",
            (m.get("title", ""), m.get("doc_no", ""), m.get("revision", "A"),
             m.get("status", "Draft"), now, now, json.dumps(doc)),
        )
        conn.commit()
        return cur.lastrowid


def save_doc_record(doc_id, doc):
    m = doc["meta"]
    now = datetime.utcnow().isoformat(timespec="seconds")
    with get_conn() as conn:
        conn.execute(
            "UPDATE swms SET title=?, doc_no=?, revision=?, status=?, updated_at=?, data=? WHERE id=?",
            (m.get("title", ""), m.get("doc_no", ""), m.get("revision", "A"),
             m.get("status", "Draft"), now, json.dumps(doc), doc_id),
        )
        conn.commit()


def list_docs():
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("SELECT id, title, doc_no, revision, status, updated_at FROM swms ORDER BY updated_at DESC")
        cols = [c[0] for c in cur.description]
        return [dict(zip(cols, r)) for r in cur.fetchall()]


def load_doc(doc_id):
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("SELECT data FROM swms WHERE id=?", (doc_id,))
        row = cur.fetchone()
    if not row:
        return None
    data = json.loads(row[0])
    # Merge into a fresh skeleton so older drafts gain any new fields.
    skeleton = D.empty_document()
    _deep_merge(skeleton, data)
    return skeleton


def delete_doc(doc_id):
    with get_conn() as conn:
        conn.execute("DELETE FROM swms WHERE id=?", (doc_id,))
        conn.commit()


def _deep_merge(base, override):
    for k, v in override.items():
        if isinstance(v, dict) and isinstance(base.get(k), dict):
            _deep_merge(base[k], v)
        else:
            base[k] = v
    return base


# -----------------------------------------------------------------------------
# Session helpers
# -----------------------------------------------------------------------------
def doc():
    return st.session_state["doc"]


def persist():
    """Save the current in-memory document to its DB record."""
    if st.session_state.get("doc_id"):
        save_doc_record(st.session_state["doc_id"], doc())


def goto(step_idx):
    st.session_state["__goto__"] = step_idx


def img_dir():
    return os.path.join(UPLOAD_DIR, str(st.session_state.get("doc_id", "tmp")))


def resolve_image(filename):
    path = os.path.join(img_dir(), filename)
    if os.path.exists(path):
        with open(path, "rb") as f:
            return f.read()
    return None


# -----------------------------------------------------------------------------
# Sidebar
# -----------------------------------------------------------------------------
st.sidebar.markdown(
    "<div style='font-weight:800;font-size:22px'>SWMS Builder</div>"
    "<div style='color:#6b7280;margin-bottom:10px'>Safe Work Method Statement<br>"
    "for HSE Critical Activities</div>",
    unsafe_allow_html=True,
)

# Reviewer identity (used to stamp expert sign-offs)
st.session_state.setdefault("reviewer_name", "")
st.session_state.setdefault("reviewer_role", D.DISCIPLINES[0])
st.sidebar.subheader("Your details")
st.sidebar.text_input("Your name", key="reviewer_name", placeholder="e.g., Ammar Allaibi")
st.sidebar.selectbox("Your discipline", D.DISCIPLINES, key="reviewer_role")

st.sidebar.markdown("---")

# -----------------------------------------------------------------------------
# Wizard step definitions
# -----------------------------------------------------------------------------
STEP_TITLES = ["Start"] + [s["title"] for s in D.SECTIONS] + ["Review & Export"]

# Deferred navigation (must run before the radio widget is created)
st.session_state.setdefault("wiz", 0)
if "__goto__" in st.session_state:
    st.session_state["wiz"] = st.session_state.pop("__goto__")

if st.session_state.get("doc_id"):
    st.sidebar.caption("Navigate sections")
    st.sidebar.radio("Steps", list(range(len(STEP_TITLES))),
                     format_func=lambda i: STEP_TITLES[i], key="wiz",
                     label_visibility="collapsed")
else:
    st.sidebar.info("Create or open a SWMS to begin.")

st.sidebar.markdown("---")
st.sidebar.caption("SWMS Builder © developed by Ammar Allaibi")

step = st.session_state["wiz"]


# -----------------------------------------------------------------------------
# Shared UI pieces
# -----------------------------------------------------------------------------
def header_bar(subtitle=""):
    m = doc()["meta"] if "doc" in st.session_state else {}
    right = ""
    if m:
        right = f"Rev {m.get('revision','A')} · {m.get('doc_no','') or 'Doc # pending'} · {m.get('status','Draft')}"
    st.markdown(
        f"""
        <div style="display:flex;justify-content:space-between;align-items:center;
        padding:10px 16px;border:1px solid #e5e7eb;border-radius:12px;
        background:linear-gradient(180deg,#ffffff,#f1f5f9);margin-bottom:8px">
          <div style="font-weight:800;font-size:18px;color:#1F4E79">SAFE WORK METHOD STATEMENT</div>
          <div style="font-size:12px;color:#6b7280">{right}</div>
        </div>
        <div style="color:#6b7280;font-size:13px;margin-bottom:8px">{subtitle}</div>
        """,
        unsafe_allow_html=True,
    )


def owners_badge(owners):
    chips = "".join(
        f"<span style='background:{D.DISCIPLINE_COLORS.get(o,'#6B7280')};color:#fff;"
        f"padding:2px 9px;border-radius:999px;font-size:11px;margin-right:6px'>{o}</span>"
        for o in owners
    )
    st.markdown(
        f"<div style='margin:2px 0 10px'><span style='color:#6b7280;font-size:12px'>"
        f"Expert input required from:</span><br>{chips}</div>",
        unsafe_allow_html=True,
    )


def nav_buttons(prev_idx=None, next_idx=None):
    st.markdown("---")
    c1, c2, c3 = st.columns([1, 1, 1])
    with c1:
        if prev_idx is not None and st.button("← Back", use_container_width=True):
            persist()
            goto(prev_idx)
            st.rerun()
    with c2:
        if st.button("💾 Save draft", use_container_width=True):
            persist()
            st.success("Draft saved.")
    with c3:
        if next_idx is not None and st.button("Save & Next →", type="primary", use_container_width=True):
            persist()
            goto(next_idx)
            st.rerun()


def signoff_panel(section_key, owners):
    """Per-section expert sign-off captured under doc['signoffs'][discipline]."""
    with st.expander("Expert sign-off for this section"):
        st.caption(
            "Each contributing discipline can record their review status. "
            "Sign-offs appear in the exported document."
        )
        name = st.session_state.get("reviewer_name", "").strip()
        role = st.session_state.get("reviewer_role")
        cols = st.columns([1, 1, 2])
        with cols[0]:
            status = st.selectbox("Status", ["Reviewed", "Approved", "Needs changes"],
                                  key=f"so_status_{section_key}")
        with cols[1]:
            st.text_input("As", value=role, disabled=True, key=f"so_role_{section_key}")
        with cols[2]:
            note = st.text_input("Note (optional)", key=f"so_note_{section_key}")
        if st.button("Record sign-off", key=f"so_btn_{section_key}"):
            if not name:
                st.error("Enter your name in the sidebar first.")
            else:
                doc()["signoffs"][role] = {
                    "status": status, "by": name,
                    "at": datetime.utcnow().strftime("%Y-%m-%d %H:%M"),
                    "note": note, "section": section_key,
                }
                persist()
                st.success(f"Recorded {role} sign-off.")
        existing = doc().get("signoffs", {})
        if existing:
            st.markdown("**Recorded sign-offs**")
            for disc, s in existing.items():
                color = D.DISCIPLINE_COLORS.get(disc, "#6B7280")
                st.markdown(
                    f"<span style='color:{color};font-weight:700'>{disc}</span> — "
                    f"{s.get('status')} by {s.get('by')} on {s.get('at')} "
                    f"{'· ' + s.get('note') if s.get('note') else ''}",
                    unsafe_allow_html=True,
                )


# =============================================================================
# STEP 0 — Start / Draft manager
# =============================================================================
if step == 0:
    header_bar("Build a Safe Work Method Statement step by step, with expert input "
               "from Operations, Maintenance, HSE, Risk and Process Safety.")

    st.subheader("Start a new SWMS")
    with st.form("new_swms", clear_on_submit=False):
        c1, c2 = st.columns([2, 1])
        with c1:
            title = st.text_input("Activity title / scope*",
                                  placeholder="e.g., DS8 Train A — Desalter & Dehydrator cleaning")
            atype = st.selectbox("Activity type", D.ACTIVITY_TYPES)
        with c2:
            doc_no = st.text_input("Document No.", placeholder="NYCO-26-WQ1-DOC-0028")
            rev = st.text_input("Revision", value="A")
        prefill = st.checkbox(
            "Pre-load standard work steps, hazards, documentation & SHE support for this activity type",
            value=True,
            help="Recommended. You can edit, remove, or add to everything afterwards.",
        )
        submitted = st.form_submit_button("Create SWMS", type="primary")
        if submitted:
            if not title.strip():
                st.error("Please enter an activity title.")
            else:
                new = D.empty_document()
                new["meta"].update(title=title.strip(), doc_no=doc_no.strip(),
                                   revision=rev.strip() or "A",
                                   rev_date=date.today().strftime("%d.%m.%Y"),
                                   activity_type=atype)
                new["general"]["activity_title"] = title.strip()
                if prefill:
                    for grp in D.WORK_STEP_GROUPS.values():
                        for text, disc in grp:
                            new["steps"].append({"text": text, "discipline": disc})
                    for hz, ctrl in D.HAZARD_LIBRARY.items():
                        new["hazards"].append({"hazard": hz, "controls": ctrl})
                    for d in D.DOCUMENTATION_LIBRARY:
                        new["documents"].append({**d, "submitted": False, "comments": ""})
                    for s in D.SHE_SUPPORT_LIBRARY:
                        new["support"].append({**s, "comments": ""})
                    new["activity"]["isolation_points"] = list(D.ISOLATION_LIBRARY)
                new_id = create_doc_record(new)
                st.session_state["doc"] = new
                st.session_state["doc_id"] = new_id
                os.makedirs(os.path.join(UPLOAD_DIR, str(new_id)), exist_ok=True)
                goto(1)
                st.rerun()

    st.markdown("---")
    st.subheader("Open an existing SWMS")
    rows = list_docs()
    if not rows:
        st.info("No saved SWMS yet.")
    else:
        for r in rows:
            c1, c2, c3, c4 = st.columns([4, 2, 1, 1])
            c1.markdown(f"**{r['title'] or '(untitled)'}**  \n"
                        f"<span style='color:#6b7280;font-size:12px'>{r['doc_no'] or 'no doc #'} · "
                        f"Rev {r['revision']} · {r['status']} · updated {r['updated_at']}</span>",
                        unsafe_allow_html=True)
            c2.write("")
            if c3.button("Open", key=f"open_{r['id']}"):
                st.session_state["doc"] = load_doc(r["id"])
                st.session_state["doc_id"] = r["id"]
                goto(1)
                st.rerun()
            if c4.button("Delete", key=f"del_{r['id']}"):
                delete_doc(r["id"])
                st.rerun()

# Guard: every step beyond Start needs a loaded document
elif "doc" not in st.session_state:
    header_bar()
    st.warning("No SWMS open. Go to **Start** to create or open one.")
    if st.button("← Go to Start"):
        goto(0)
        st.rerun()

# =============================================================================
# STEP 1 — Section 1: General Details
# =============================================================================
elif step == 1:
    sec = D.SECTIONS[0]
    header_bar(sec["title"])
    owners_badge(sec["owners"])
    g = doc()["general"]
    m = doc()["meta"]

    c1, c2 = st.columns(2)
    with c1:
        g["activity_title"] = st.text_input("Activity Title / Scope*", value=g["activity_title"])
        g["specific_location"] = st.text_input("Specific Location*", value=g["specific_location"],
                                               placeholder="e.g., DS8 – Train A")
        g["date_of_activity"] = st.text_input("Date of Activity", value=g["date_of_activity"],
                                              placeholder="e.g., Based on the SD approval")
        g["duration"] = st.text_input("Activity Expected Duration*", value=g["duration"],
                                      placeholder="e.g., 20 days")
        g["method_statement_no"] = st.text_input("Method Statement #", value=g["method_statement_no"])
    with c2:
        g["responsible_dept"] = st.text_input("Responsible FOD Department & Section",
                                              value=g["responsible_dept"],
                                              placeholder="e.g., WQ1 Piping Maintenance")
        m["doc_no"] = st.text_input("Document No.", value=m.get("doc_no", ""))
        m["revision"] = st.text_input("Revision", value=m.get("revision", "A"))
        m["rev_date"] = st.text_input("Revision Date", value=m.get("rev_date", ""))
        m["status"] = st.selectbox("Status", ["Draft", "Under review", "Approved"],
                                   index=["Draft", "Under review", "Approved"].index(m.get("status", "Draft")))
    m["title"] = g["activity_title"]

    st.markdown("**Business Line Focal Point**")
    b1, b2, b3 = st.columns(3)
    g["bl_focal_name"] = b1.text_input("Name", value=g["bl_focal_name"], key="bl_name")
    g["bl_focal_email"] = b2.text_input("Email", value=g["bl_focal_email"], key="bl_email")
    g["bl_focal_phone"] = b3.text_input("Phone", value=g["bl_focal_phone"], key="bl_phone")

    st.markdown("**Contractor Focal Point**")
    k1, k2, k3 = st.columns(3)
    g["contractor_focal_name"] = k1.text_input("Name", value=g["contractor_focal_name"], key="ct_name")
    g["contractor_focal_email"] = k2.text_input("Email", value=g["contractor_focal_email"], key="ct_email")
    g["contractor_focal_phone"] = k3.text_input("Phone", value=g["contractor_focal_phone"], key="ct_phone")

    g["prepared_by"] = st.text_input("Prepared by", value=g["prepared_by"])
    g["short_summary"] = st.text_area("Short Summary for the task / activity being planned*",
                                      value=g["short_summary"], height=90,
                                      placeholder="Concise description of the work and how it will be done safely.")
    g["gis_location"] = st.text_input("Location on GIS Map (where available)", value=g["gis_location"])

    signoff_panel(sec["key"], sec["owners"])
    nav_buttons(prev_idx=0, next_idx=2)

# =============================================================================
# STEP 2 — Section 2: Drawings & Photos
# =============================================================================
elif step == 2:
    sec = D.SECTIONS[1]
    header_bar(sec["title"])
    owners_badge(sec["owners"])
    st.caption("Attach the vessel sketch, photos of manways/nozzles/drain & ventilation "
               "points, P&ID extracts, or design drawings. These appear in Section 2 of the SWMS.")

    os.makedirs(img_dir(), exist_ok=True)
    up = st.file_uploader("Add images (PNG / JPG)", type=["png", "jpg", "jpeg", "webp"],
                          accept_multiple_files=True)
    cap = st.text_input("Caption to apply to newly added image(s)", placeholder="e.g., Sketch-1 (DS+DH)")
    if up and st.button("Add to SWMS"):
        for f in up:
            fname = f"{int(time.time()*1000)}_{f.name}".replace(" ", "_")
            with open(os.path.join(img_dir(), fname), "wb") as out:
                out.write(f.read())
            doc()["drawings"]["images"].append({"filename": fname, "caption": cap})
        persist()
        st.success(f"Added {len(up)} image(s).")
        st.rerun()

    images = doc()["drawings"]["images"]
    if not images:
        st.info("No drawings/photos added yet (Section 2 will show “N/A”).")
    else:
        st.markdown("**Attached drawings / photos**")
        for i, img in enumerate(list(images)):
            c1, c2, c3 = st.columns([1, 3, 1])
            data = resolve_image(img["filename"])
            if data:
                c1.image(data, use_container_width=True)
            new_cap = c2.text_input("Caption", value=img.get("caption", ""), key=f"cap_{i}")
            images[i]["caption"] = new_cap
            if c3.button("Remove", key=f"rm_img_{i}"):
                path = os.path.join(img_dir(), img["filename"])
                if os.path.exists(path):
                    os.remove(path)
                images.pop(i)
                persist()
                st.rerun()

    signoff_panel(sec["key"], sec["owners"])
    nav_buttons(prev_idx=1, next_idx=3)

# =============================================================================
# STEP 3 — Section 3: Activity Details
# =============================================================================
elif step == 3:
    sec = D.SECTIONS[2]
    header_bar(sec["title"])
    owners_badge(sec["owners"])
    a = doc()["activity"]

    a["num_staff"] = st.text_input("# of Engaged Staff", value=a["num_staff"],
                                   placeholder="e.g., 15 persons")

    st.markdown("**Staff Qualifications**")
    a["qualifications"] = st.multiselect("Required certifications", D.QUALIFICATION_LIBRARY,
                                         default=[q for q in a["qualifications"] if q in D.QUALIFICATION_LIBRARY])
    extra_q = st.text_input("Add other qualification", key="extra_qual")
    if st.button("Add qualification") and extra_q.strip():
        if extra_q.strip() not in a["qualifications"]:
            a["qualifications"].append(extra_q.strip())
        persist()
        st.rerun()
    custom_quals = [q for q in a["qualifications"] if q not in D.QUALIFICATION_LIBRARY]
    if custom_quals:
        st.caption("Custom: " + ", ".join(custom_quals))

    st.markdown("**PPE Planned for the activity**")
    a["ppe_note"] = st.text_input("PPE summary note", value=a.get("ppe_note", "Full PPE is required."))
    a["ppe"] = st.multiselect("PPE items", D.PPE_LIBRARY,
                              default=[p for p in a["ppe"] if p in D.PPE_LIBRARY])

    st.markdown("**Summary of the Isolation Planned**")
    st.caption("Select standard isolation statements and/or add site-specific ones.")
    selected_iso = st.multiselect("Standard isolation statements", D.ISOLATION_LIBRARY,
                                  default=[i for i in a["isolation_points"] if i in D.ISOLATION_LIBRARY])
    custom_iso = [i for i in a["isolation_points"] if i not in D.ISOLATION_LIBRARY]
    new_iso = st.text_area("Add site-specific isolation points (one per line)",
                           value="\n".join(custom_iso), height=80)
    a["isolation_points"] = selected_iso + [ln.strip() for ln in new_iso.splitlines() if ln.strip()]

    signoff_panel(sec["key"], sec["owners"])
    nav_buttons(prev_idx=2, next_idx=4)

# =============================================================================
# STEP 4 — Section 3: Work step by step
# =============================================================================
elif step == 4:
    sec = D.SECTIONS[3]
    header_bar(sec["title"])
    owners_badge(sec["owners"])
    steps_list = doc()["steps"]

    st.caption("Build the sequence of work. Add template phases, then edit, reorder, "
               "assign the responsible discipline, or add your own steps.")

    with st.expander("➕ Add steps from template phases"):
        phase = st.selectbox("Phase", list(D.WORK_STEP_GROUPS.keys()))
        if st.button("Add all steps in this phase"):
            for text, disc in D.WORK_STEP_GROUPS[phase]:
                steps_list.append({"text": text, "discipline": disc})
            persist()
            st.rerun()

    with st.expander("➕ Add a custom step"):
        ctext = st.text_area("Step text", key="new_step_text")
        cdisc = st.selectbox("Responsible discipline", D.DISCIPLINES, key="new_step_disc")
        if st.button("Add step") and ctext.strip():
            steps_list.append({"text": ctext.strip(), "discipline": cdisc})
            persist()
            st.rerun()

    st.markdown(f"**Work steps ({len(steps_list)})**")
    if not steps_list:
        st.info("No steps yet. Add from a template phase or create your own.")
    for i, s in enumerate(steps_list):
        c1, c2, c3, c4, c5 = st.columns([0.4, 5, 1.6, 0.5, 0.5])
        c1.markdown(f"**{i+1}**")
        s["text"] = c2.text_area("step", value=s["text"], key=f"step_txt_{i}",
                                 label_visibility="collapsed", height=70)
        disc_default = s.get("discipline", D.DISCIPLINES[0])
        s["discipline"] = c3.selectbox("disc", D.DISCIPLINES,
                                       index=D.DISCIPLINES.index(disc_default) if disc_default in D.DISCIPLINES else 0,
                                       key=f"step_disc_{i}", label_visibility="collapsed")
        if c4.button("↑", key=f"up_{i}") and i > 0:
            steps_list[i - 1], steps_list[i] = steps_list[i], steps_list[i - 1]
            persist()
            st.rerun()
        if c5.button("✕", key=f"delstep_{i}"):
            steps_list.pop(i)
            persist()
            st.rerun()

    signoff_panel(sec["key"], sec["owners"])
    nav_buttons(prev_idx=3, next_idx=5)

# =============================================================================
# STEP 5 — Section 4: Hazards & Key Controls
# =============================================================================
elif step == 5:
    sec = D.SECTIONS[4]
    header_bar(sec["title"])
    owners_badge(sec["owners"])
    hazards = doc()["hazards"]

    st.caption("Identify the key potential hazards and their controls. Pick from the "
               "library (controls auto-fill and remain editable) or add your own.")

    with st.expander("➕ Add hazard from library"):
        choice = st.selectbox("Hazard", list(D.HAZARD_LIBRARY.keys()))
        if st.button("Add this hazard"):
            hazards.append({"hazard": choice, "controls": D.HAZARD_LIBRARY[choice]})
            persist()
            st.rerun()
        if st.button("Add ALL library hazards"):
            existing = {h["hazard"] for h in hazards}
            for hz, ctrl in D.HAZARD_LIBRARY.items():
                if hz not in existing:
                    hazards.append({"hazard": hz, "controls": ctrl})
            persist()
            st.rerun()

    with st.expander("➕ Add custom hazard"):
        hname = st.text_input("Hazard", key="cust_haz")
        hctrl = st.text_area("Key controls", key="cust_ctrl")
        if st.button("Add custom hazard") and hname.strip():
            hazards.append({"hazard": hname.strip(), "controls": hctrl.strip()})
            persist()
            st.rerun()

    st.markdown(f"**Hazards & controls ({len(hazards)})**")
    if not hazards:
        st.info("No hazards yet.")
    for i, h in enumerate(hazards):
        c1, c2, c3 = st.columns([2.5, 4, 0.5])
        h["hazard"] = c1.text_area("hazard", value=h["hazard"], key=f"haz_{i}",
                                   label_visibility="collapsed", height=70)
        h["controls"] = c2.text_area("controls", value=h["controls"], key=f"ctrl_{i}",
                                     label_visibility="collapsed", height=70)
        if c3.button("✕", key=f"delhaz_{i}"):
            hazards.pop(i)
            persist()
            st.rerun()

    signoff_panel(sec["key"], sec["owners"])
    nav_buttons(prev_idx=4, next_idx=6)

# =============================================================================
# STEP 6 — Section 4: Documentation & Certificates
# =============================================================================
elif step == 6:
    sec = D.SECTIONS[5]
    header_bar(sec["title"])
    owners_badge(sec["owners"])
    docs_list = doc()["documents"]

    st.caption("Confirm which supporting documents are required and submitted for HSE review.")

    if not docs_list and st.button("Load standard documentation checklist"):
        for d in D.DOCUMENTATION_LIBRARY:
            docs_list.append({**d, "submitted": False, "comments": ""})
        persist()
        st.rerun()

    for i, d in enumerate(docs_list):
        st.markdown(f"**{i+1}. {d['item']}**")
        c1, c2, c3, c4 = st.columns([3, 1, 1, 3])
        c1.caption(d.get("criteria", ""))
        d["required"] = c2.checkbox("Required", value=bool(d.get("required")), key=f"doc_req_{i}")
        d["submitted"] = c3.checkbox("Submitted", value=bool(d.get("submitted")), key=f"doc_sub_{i}")
        d["comments"] = c4.text_input("HSE comments", value=d.get("comments", ""),
                                      key=f"doc_com_{i}", label_visibility="collapsed",
                                      placeholder="HSE comments")
        if st.button("Remove item", key=f"del_doc_{i}"):
            docs_list.pop(i)
            persist()
            st.rerun()

    with st.expander("➕ Add custom document"):
        di = st.text_input("Item", key="cust_doc_item")
        dc = st.text_input("Criteria", key="cust_doc_crit")
        if st.button("Add document") and di.strip():
            docs_list.append({"item": di.strip(), "criteria": dc.strip(),
                              "required": True, "submitted": False, "comments": ""})
            persist()
            st.rerun()

    signoff_panel(sec["key"], sec["owners"])
    nav_buttons(prev_idx=5, next_idx=7)

# =============================================================================
# STEP 7 — Section 5: Key Support Required from SHE
# =============================================================================
elif step == 7:
    sec = D.SECTIONS[6]
    header_bar(sec["title"])
    owners_badge(sec["owners"])
    support = doc()["support"]

    st.caption("Specify the support needed from the SHE / HSE team for this activity.")

    if not support and st.button("Load standard SHE support list"):
        for s in D.SHE_SUPPORT_LIBRARY:
            support.append({**s, "comments": ""})
        persist()
        st.rerun()

    for i, s in enumerate(support):
        st.markdown(f"**{i+1}. {s['item']}**")
        c1, c2, c3 = st.columns([3, 1, 3])
        c1.caption(s.get("criteria", ""))
        s["required"] = c2.checkbox("Required", value=bool(s.get("required")), key=f"sup_req_{i}")
        s["comments"] = c3.text_input("HSE comments", value=s.get("comments", ""),
                                      key=f"sup_com_{i}", label_visibility="collapsed",
                                      placeholder="HSE comments")
        if st.button("Remove item", key=f"del_sup_{i}"):
            support.pop(i)
            persist()
            st.rerun()

    with st.expander("➕ Add other special safety requirement"):
        si = st.text_input("Support item", key="cust_sup_item")
        sc = st.text_input("Criteria", key="cust_sup_crit")
        if st.button("Add support item") and si.strip():
            support.append({"item": si.strip(), "criteria": sc.strip(),
                            "required": True, "comments": ""})
            persist()
            st.rerun()

    signoff_panel(sec["key"], sec["owners"])
    nav_buttons(prev_idx=6, next_idx=8)

# =============================================================================
# STEP 8 — Section 6: Endorsements / Approvals
# =============================================================================
elif step == 8:
    sec = D.SECTIONS[7]
    header_bar(sec["title"])
    owners_badge(sec["owners"])
    ap = doc()["approvals"]

    ap["prepared_by"] = st.text_input("Prepared by", value=ap["prepared_by"],
                                      placeholder="e.g., NYCO HSE Team")
    ap["reviewed_by"] = st.text_input("Reviewed by (HSE Team)", value=ap["reviewed_by"])
    ap["approved_by"] = st.text_input("Approved by (Business Line)", value=ap["approved_by"])

    st.markdown("---")
    st.subheader("Multi-disciplinary review status")
    st.caption("Summary of expert sign-offs recorded across the sections.")
    signoffs = doc().get("signoffs", {})
    cols = st.columns(len(D.DISCIPLINES))
    for idx, disc in enumerate(D.DISCIPLINES):
        s = signoffs.get(disc)
        color = D.DISCIPLINE_COLORS.get(disc, "#6B7280")
        with cols[idx]:
            st.markdown(f"<div style='font-weight:700;color:{color}'>{disc}</div>", unsafe_allow_html=True)
            if s:
                st.markdown(f"<span style='font-size:12px'>{s.get('status')}<br>"
                            f"{s.get('by')}<br>{s.get('at')}</span>", unsafe_allow_html=True)
            else:
                st.markdown("<span style='color:#9ca3af;font-size:12px'>— pending —</span>",
                            unsafe_allow_html=True)

    signoff_panel(sec["key"], sec["owners"])
    nav_buttons(prev_idx=7, next_idx=9)

# =============================================================================
# STEP 9 — Review & Export
# =============================================================================
elif step == 9:
    header_bar("Review & Export")
    d = doc()

    missing, pct = D.completeness(d)
    st.progress(pct / 100, text=f"Completeness: {pct}%")
    if missing:
        st.warning("Recommended fields still missing: " + ", ".join(missing))
    else:
        st.success("All recommended fields are complete.")

    c1, c2, c3 = st.columns(3)
    with c1:
        if st.button("💾 Save", use_container_width=True):
            persist()
            st.success("Saved.")
    with c2:
        try:
            docx_bytes = build_docx(d, image_resolver=resolve_image)
            fname = (d["meta"].get("doc_no") or d["meta"].get("title") or "SWMS").replace(" ", "_")
            st.download_button("⬇ Download Word (.docx)", docx_bytes,
                               file_name=f"{fname}.docx",
                               mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                               use_container_width=True)
        except Exception as ex:
            st.error(f"DOCX export failed: {ex}")
    with c3:
        html_doc = build_html(d)
        st.download_button("⬇ Download printable HTML", html_doc.encode("utf-8"),
                           file_name="SWMS_preview.html", mime="text/html",
                           use_container_width=True)

    st.markdown("---")
    st.subheader("Document preview")
    st.markdown(build_html(d), unsafe_allow_html=True)

    nav_buttons(prev_idx=8, next_idx=None)

# -----------------------------------------------------------------------------
# Footer
# -----------------------------------------------------------------------------
st.markdown(
    "<div style='position:fixed;right:16px;bottom:8px;color:#9ca3af;font-size:12px'>"
    "SWMS Builder · © developed by Ammar Allaibi</div>",
    unsafe_allow_html=True,
)
