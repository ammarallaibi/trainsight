# reviewer_app.py
# TrainSight — Training Material Reviewer (Streamlit + SQLite)
# v3_patch (no email): Upload → Preview → Comment → Dashboard + KPIs.
# Features:
# - Single-page review flow: upload, preview slides/pages, add comments.
# - Slide # equals page #; auto-detect page count (PDF via PyMuPDF; PPTX via python-pptx; images=1).
# - Full-screen preview (Streamlit dialog) and PNG download.
# - Comments table with filters + CSV/Excel export.
# - Dashboard: reviewed slides with color-coded comments + KPIs (integer-only chart).
# - No email/SMTP. Clean, deploy-ready for Streamlit Cloud or Hugging Face Spaces.

import os
import io
import csv
import time
import html
import sqlite3
from datetime import datetime
from typing import List, Dict, Optional, Any

import streamlit as st

# Optional deps (auto-detected)
try:
    import pandas as pd  # type: ignore
    PANDAS_AVAILABLE = True
except Exception:
    pd = None  # type: ignore
    PANDAS_AVAILABLE = False

try:
    import xlsxwriter  # noqa: F401
    XLSXWRITER_AVAILABLE = True
except Exception:
    XLSXWRITER_AVAILABLE = False

try:
    import altair as alt  # for integer-only charts with colors
    ALTAIR_AVAILABLE = True
except Exception:
    alt = None  # type: ignore
    ALTAIR_AVAILABLE = False

# Preview/analysis optional deps
try:
    import fitz  # PyMuPDF
    PYMUPDF_AVAILABLE = True
except Exception:
    fitz = None  # type: ignore
    PYMUPDF_AVAILABLE = False

try:
    from pptx import Presentation  # python-pptx
    PYTHON_PPTX_AVAILABLE = True
except Exception:
    Presentation = None  # type: ignore
    PYTHON_PPTX_AVAILABLE = False

# -----------------------------
# App Config
# -----------------------------
st.set_page_config(page_title="TrainSight — Training Material Reviewer", layout="wide")

# --- Deferred navigation fix (must happen BEFORE creating radio widget) ---
st.session_state.setdefault("nav", "Review & Upload")
if st.session_state.get("__goto_dashboard__", False):
    st.session_state["nav"] = "Dashboard"
    st.session_state["__goto_dashboard__"] = False

# Sidebar branding
st.sidebar.markdown(
    "<div style='font-weight:800;font-size:22px;margin-bottom:4px'>TrainSight</div>"
    "<div style='color:#6b7280;margin-bottom:12px'>Training Material Reviewer</div>",
    unsafe_allow_html=True
)

# Sidebar: reviewer identity (applied automatically on all comments)
st.sidebar.subheader("Reviewer")
st.session_state.setdefault("reviewer_name", "")
st.sidebar.text_input("Your name", key="reviewer_name", placeholder="Type once — applied to all comments")

# ---- Robust Name Modal (st.dialog → experimental_dialog → inline fallback)
HAS_DIALOG = hasattr(st, "dialog")
HAS_EXPERIMENTAL_DIALOG = hasattr(st, "experimental_dialog")

if HAS_DIALOG:
    @st.dialog("Set your name")
    def _name_dialog():
        st.write("Please enter your name. It will be saved in the sidebar and used for all comments.")
        name = st.text_input("Your name", key="reviewer_name_modal")
        c1, c2 = st.columns([1,3])
        with c1:
            if st.button("Continue", key="name_continue"):
                if name and name.strip():
                    st.session_state["reviewer_name"] = name.strip()
                    st.rerun()
                else:
                    st.warning("Please enter your name.")
        with c2:
            st.caption("You can change your name later from the sidebar.")
elif HAS_EXPERIMENTAL_DIALOG:
    @st.experimental_dialog("Set your name")
    def _name_dialog():
        st.write("Please enter your name. It will be saved in the sidebar and used for all comments.")
        name = st.text_input("Your name", key="reviewer_name_modal")
        c1, c2 = st.columns([1,3])
        with c1:
            if st.button("Continue", key="name_continue"):
                if name and name.strip():
                    st.session_state["reviewer_name"] = name.strip()
                    st.rerun()
                else:
                    st.warning("Please enter your name.")
        with c2:
            st.caption("You can change your name later from the sidebar.")
else:
    def _name_dialog():
        st.warning("Enter your name (top-left sidebar) to start reviewing.")

if not st.session_state.get("reviewer_name"):
    _name_dialog()

# Navigation (includes Help page)
PAGES = ["Review & Upload", "Dashboard", "Help"]
page = st.sidebar.radio("Navigate", PAGES, key="nav")

st.sidebar.markdown("---")
st.sidebar.caption("TrainSight © developed by Ammar Allaibi")

# Ensure folders
UPLOAD_DIR = "uploads"
os.makedirs(UPLOAD_DIR, exist_ok=True)

# -----------------------------
# Database helpers
# -----------------------------
DB_PATH = "reviewer.db"

COMMENT_TYPES = [
    "Addition",
    "Deletion",
    "Translation Error",
    "General Comment",
]

COLOR_MAP = {
    "Addition": "#10B981",           # green
    "Deletion": "#EF4444",           # red
    "Translation Error": "#F59E0B",  # amber
    "General Comment": "#3B82F6",    # blue
}

# Light tints for backgrounds (same hue family)
TINT_MAP = {
    "Addition": "#ECFDF5",
    "Deletion": "#FEF2F2",
    "Translation Error": "#FFFBEB",
    "General Comment": "#EFF6FF",
}


def get_conn():
    return sqlite3.connect(DB_PATH, check_same_thread=False)


def dict_rows(cur: sqlite3.Cursor) -> List[Dict[str, Any]]:
    cols = [c[0] for c in cur.description]
    return [dict(zip(cols, row)) for row in cur.fetchall()]


def init_db():
    with get_conn() as conn:
        cur = conn.cursor()
        # Materials
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS materials (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT NOT NULL,
                filename TEXT NOT NULL,
                filetype TEXT,
                uploaded_at TEXT NOT NULL,
                current_revision INTEGER DEFAULT 1,
                page_count INTEGER
            )
            """
        )
        # Comments
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS comments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                material_id INTEGER NOT NULL,
                revision INTEGER NOT NULL,
                slide INTEGER NOT NULL,
                reviewer_name TEXT NOT NULL,
                comment TEXT NOT NULL,
                comment_type TEXT NOT NULL,
                created_at TEXT NOT NULL,
                FOREIGN KEY(material_id) REFERENCES materials(id)
            )
            """
        )
        conn.commit()
        # --- Migrations for older DBs ---
        for sql in [
            "ALTER TABLE materials ADD COLUMN current_revision INTEGER DEFAULT 1",
            "ALTER TABLE materials ADD COLUMN page_count INTEGER",
        ]:
            try:
                cur.execute(sql)
            except Exception:
                pass
        try:
            cur.execute("UPDATE materials SET current_revision=1 WHERE current_revision IS NULL")
        except Exception:
            pass
        conn.commit()


init_db()

# -----------------------------
# Data utilities
# -----------------------------

def _ext(filename: str) -> str:
    return os.path.splitext(filename.lower())[1]


def material_path(material: Dict[str, Any]) -> str:
    return os.path.join(UPLOAD_DIR, material["filename"])


def save_uploaded_file(uploaded_file, title: str) -> int:
    """Save file to disk and register a new material record. Return material_id."""
    fname = f"{int(time.time())}_{uploaded_file.name}".replace(" ", "_")
    path = os.path.join(UPLOAD_DIR, fname)
    with open(path, "wb") as f:
        f.write(uploaded_file.read())

    # Try to compute page count now (best effort)
    pcount = compute_page_count_for_file(path)

    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO materials (title, filename, filetype, uploaded_at, current_revision, page_count)
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (title.strip(), fname, uploaded_file.type, datetime.utcnow().isoformat(), 1, pcount),
        )
        conn.commit()
        return cur.lastrowid


def list_materials() -> List[Dict[str, Any]]:
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute(
            "SELECT id, title, filename, filetype, uploaded_at, current_revision, page_count FROM materials ORDER BY uploaded_at DESC"
        )
        return dict_rows(cur)


def get_material(material_id: int) -> Optional[Dict[str, Any]]:
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("SELECT id, title, filename, filetype, uploaded_at, current_revision, page_count FROM materials WHERE id=?", (material_id,))
        rows = dict_rows(cur)
        return rows[0] if rows else None


def add_comment(material_id: int, revision: int, slide: int, reviewer_name: str, text: str, ctype: str):
    if ctype not in COMMENT_TYPES:
        raise ValueError("Invalid comment type")
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO comments (material_id, revision, slide, reviewer_name, comment, comment_type, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                material_id,
                int(revision),
                int(slide),
                reviewer_name.strip(),
                text.strip(),
                ctype,
                datetime.utcnow().isoformat(),
            ),
        )
        conn.commit()


def query_comments(material_id: int, revision: Optional[int] = None, slide: Optional[int] = None,
                   reviewer: Optional[str] = None, types: Optional[List[str]] = None,
                   search: Optional[str] = None) -> List[Dict[str, Any]]:
    with get_conn() as conn:
        cur = conn.cursor()
        base = "SELECT id, material_id, revision, slide, reviewer_name, comment, comment_type, created_at FROM comments WHERE material_id=?"
        params: List[Any] = [material_id]
        if revision is not None:
            base += " AND revision=?"; params.append(int(revision))
        if slide is not None:
            base += " AND slide=?"; params.append(int(slide))
        if reviewer:
            base += " AND reviewer_name LIKE ?"; params.append(f"%{reviewer}%")
        if types:
            placeholders = ",".join(["?"]*len(types))
            base += f" AND comment_type IN ({placeholders})"; params.extend(types)
        if search:
            base += " AND comment LIKE ?"; params.append(f"%{search}%")
        base += " ORDER BY created_at DESC"
        cur.execute(base, params)
        return dict_rows(cur)


def slides_with_comments(material_id: int, revision: Optional[int] = None) -> List[Dict[str, Any]]:
    with get_conn() as conn:
        cur = conn.cursor()
        base = "SELECT slide, MAX(created_at) as latest_at FROM comments WHERE material_id=?"
        params: List[Any] = [material_id]
        if revision is not None:
            base += " AND revision=?"; params.append(int(revision))
        base += " GROUP BY slide ORDER BY slide ASC"
        cur.execute(base, params)
        return dict_rows(cur)

# -----------------------------
# Page/slide counting + preview
# -----------------------------

def compute_page_count_for_file(path: str) -> Optional[int]:
    ext = _ext(path)
    if ext == ".pdf" and PYMUPDF_AVAILABLE:
        try:
            with fitz.open(path) as doc:  # type: ignore
                return int(doc.page_count)
        except Exception:
            return None
    if ext in (".png", ".jpg", ".jpeg", ".webp"):
        return 1
    if ext == ".pptx" and PYTHON_PPTX_AVAILABLE:
        try:
            prs = Presentation(path)  # type: ignore
            return int(len(prs.slides))
        except Exception:
            return None
    # Unsupported types
    return None


@st.cache_data(show_spinner=False)
def render_preview_image_bytes(path: str, page: int, scale: float = 1.6) -> Optional[bytes]:
    """Return PNG bytes for a given path+page. Supports PDF (via PyMuPDF) and static images (page=1)."""
    ext = _ext(path)
    if ext == ".pdf" and PYMUPDF_AVAILABLE:
        try:
            with fitz.open(path) as doc:  # type: ignore
                if 1 <= page <= doc.page_count:
                    p = doc.load_page(page - 1)
                    mat = fitz.Matrix(scale, scale)
                    pix = p.get_pixmap(matrix=mat, alpha=False)
                    return pix.tobytes("png")
        except Exception:
            return None
    if ext in (".png", ".jpg", ".jpeg", ".webp"):
        if page == 1:
            try:
                with open(path, "rb") as f:
                    return f.read()
            except Exception:
                return None
    # PPTX rendering not supported natively; advise uploading PDF export for previews
    return None

# -----------------------------
# UI helpers (color coding + tables + KPI chart)
# -----------------------------

def type_badge(label: str) -> str:
    bg = COLOR_MAP.get(label, "#6B7280")
    style = (
        f"background:{bg};color:white;padding:2px 8px;border-radius:999px;"
        f"font-size:12px;line-height:20px;display:inline-block"
    )
    return f"<span style='{style}'>{html.escape(label)}</span>"


def comment_block(comment_row: Dict[str, Any]) -> str:
    ctype = comment_row.get("comment_type", "")
    border = COLOR_MAP.get(ctype, "#D1D5DB")
    tint = TINT_MAP.get(ctype, "#F9FAFB")
    created = html.escape(comment_row.get("created_at", ""))
    reviewer = html.escape(comment_row.get("reviewer_name", ""))
    text = html.escape(comment_row.get("comment", ""))
    pill = type_badge(ctype)
    return (
        f"<div style='background:{tint};border-left:4px solid {border};padding:10px 12px;"
        f"border-radius:10px;margin:8px 0;box-shadow:0 1px 2px rgba(0,0,0,0.04)'>"
        f"<div style='display:flex;justify-content:space-between;align-items:center;margin-bottom:6px'>"
        f"<div style='font-size:13px;color:#374151'><b>{reviewer}</b></div>"
        f"<div>{pill}</div>"
        f"</div>"
        f"<div style='font-size:13px'>{text}</div>"
        f"<div style='font-size:12px;color:#6b7280;margin-top:6px'>{created}</div>"
        f"</div>"
    )


def comments_table_html(rows: List[Dict[str, Any]]) -> str:
    headers = [
        ("id", "Comment ID"),
        ("revision", "Revision #"),
        ("slide", "Slide #"),
        ("reviewer_name", "Reviewer"),
        ("comment", "Comment"),
        ("comment_type", "Type"),
        ("created_at", "Created"),
    ]
    thead = "".join(
        f"<th style='text-align:left;padding:8px;border-bottom:1px solid #e5e7eb;color:#111827'>{html.escape(title)}</th>"
        for _, title in headers
    )
    trs = []
    for r in rows:
        tds = []
        for key, _ in headers:
            val = r.get(key, "")
            if key == "comment_type":
                cell = type_badge(str(val))
            else:
                cell = html.escape(str(val))
            tds.append(f"<td style='padding:8px;border-bottom:1px solid #f3f4f6;vertical-align:top'>{cell}</td>")
        trs.append("<tr>"+"".join(tds)+"</tr>")
    table = (
        "<div style='overflow-x:auto'>"
        + f"<table style='width:100%;border-collapse:collapse;border:1px solid #e5e7eb;border-radius:12px'>"
        + f"<thead style='background:#F9FAFB'><tr>{thead}</tr></thead><tbody>{''.join(trs)}</tbody></table>"
        + "</div>"
    )
    return table

# -----------------------------
# Export utilities (CSV/Excel)
# -----------------------------

def download_csv_button(filename: str, rows: List[Dict[str, Any]], columns: Optional[List[str]] = None, label: str = "Download CSV"):
    if not rows:
        st.warning("Nothing to export.")
        return
    if columns is None:
        columns = list(rows[0].keys())
    buf = io.StringIO()
    writer = csv.DictWriter(buf, fieldnames=columns)
    writer.writeheader(); writer.writerows(rows)
    st.download_button(label=label, data=buf.getvalue().encode("utf-8"), file_name=filename, mime="text/csv")


def export_excel_pack(filename: str, comments: List[Dict[str, Any]], slides: List[Dict[str, Any]], kpis: Dict[str, Any]):
    if not (PANDAS_AVAILABLE and XLSXWRITER_AVAILABLE):
        st.button("Export Excel (Comments + Slides + KPIs)", disabled=True, help="Install pandas + xlsxwriter to enable Excel export.")
        return
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="xlsxwriter") as writer:
        # Comments sheet
        if comments:
            pd.DataFrame(comments).to_excel(writer, sheet_name="Comments", index=False)
        else:
            pd.DataFrame(columns=["id","material_id","revision","slide","reviewer_name","comment","comment_type","created_at"]).to_excel(writer, sheet_name="Comments", index=False)
        # Reviewed slides
        if slides:
            pd.DataFrame(slides).to_excel(writer, sheet_name="ReviewedSlides", index=False)
        else:
            pd.DataFrame(columns=["slide","latest_at"]).to_excel(writer, sheet_name="ReviewedSlides", index=False)
        # KPIs
        kpi_items = [(k, kpis[k]) for k in ["Total Comments", "Slides with Comments", *[f"# {t}" for t in COMMENT_TYPES]] if k in kpis]
        pd.DataFrame(kpi_items, columns=["Metric","Value"]).to_excel(writer, sheet_name="KPIs", index=False)
    st.download_button("Export Excel (Comments + Slides + KPIs)", out.getvalue(), file_name=filename, mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def kpis_for(comments: List[Dict[str, Any]]) -> Dict[str, int]:
    total = len(comments)
    slides = len({c["slide"] for c in comments}) if comments else 0
    by_type: Dict[str, int] = {t: 0 for t in COMMENT_TYPES}
    for c in comments:
        by_type[c["comment_type"]] = by_type.get(c["comment_type"], 0) + 1
    return {
        "Total Comments": total,
        "Slides with Comments": slides,
        **{f"# {t}": by_type[t] for t in COMMENT_TYPES},
    }


def kpis_order():
    return ["Total Comments", "Slides with Comments", *[f"# {t}" for t in COMMENT_TYPES]]


def chart_series_from_kpis(kpis: Dict[str, int]):
    rows = []
    for k in kpis_order():
        if k in kpis:
            rows.append({"Metric": k, "Value": int(kpis[k])})
    return rows


def render_kpi_chart(kpi_rows: List[Dict[str, Any]]):
    if not kpi_rows:
        return
    domain = ["# Addition", "# Deletion", "# Translation Error", "# General Comment", "Total Comments", "Slides with Comments"]
    range_ = [COLOR_MAP["Addition"], COLOR_MAP["Deletion"], COLOR_MAP["Translation Error"], COLOR_MAP["General Comment"], "#6B7280", "#9CA3AF"]
    if ALTAIR_AVAILABLE:
        data = kpi_rows if not PANDAS_AVAILABLE else pd.DataFrame(kpi_rows)
        chart = (
            alt.Chart(data)
            .mark_bar()
            .encode(
                x=alt.X("Metric:N", sort=domain),
                y=alt.Y("Value:Q", axis=alt.Axis(format="d")),
                color=alt.Color("Metric:N", scale=alt.Scale(domain=domain, range=range_), legend=None),
                tooltip=["Metric:N", "Value:Q"],
            )
            .properties(height=260)
        )
        st.altair_chart(chart, use_container_width=True)
    else:
        st.bar_chart({r["Metric"]: int(r["Value"]) for r in kpi_rows})

# -----------------------------
# Full-screen image modal helper
# -----------------------------
if HAS_DIALOG:
    @st.dialog("Slide Preview")
    def image_modal():
        img = st.session_state.get("__fs_image__")
        title = st.session_state.get("__fs_title__", "Preview")
        if img:
            st.image(img, caption=title, use_container_width=True)
            c1, c2 = st.columns(2)
            with c1:
                st.download_button("Download PNG", img, file_name="slide.png", mime="image/png")
            with c2:
                if st.button("Close", key="fs_close"):
                    st.session_state.pop("__fs_image__", None)
                    st.session_state.pop("__fs_title__", None)
                    st.rerun()
        else:
            st.info("No preview available.")
elif HAS_EXPERIMENTAL_DIALOG:
    @st.experimental_dialog("Slide Preview")
    def image_modal():
        img = st.session_state.get("__fs_image__")
        title = st.session_state.get("__fs_title__", "Preview")
        if img:
            st.image(img, caption=title, use_container_width=True)
            c1, c2 = st.columns(2)
            with c1:
                st.download_button("Download PNG", img, file_name="slide.png", mime="image/png")
            with c2:
                if st.button("Close", key="fs_close"):
                    st.session_state.pop("__fs_image__", None)
                    st.session_state.pop("__fs_title__", None)
                    st.rerun()
        else:
            st.info("No preview available.")
else:
    def image_modal():
        st.info("Update Streamlit for full-screen modal support.")

# -----------------------------
# Pages
# -----------------------------
def header_bar(subtitle: str = ""):
    st.markdown(
        f"""
        <div style="display:flex;justify-content:space-between;align-items:center;padding:10px 14px;border:1px solid #e5e7eb;border-radius:14px;background:linear-gradient(180deg,#ffffff,#f8fafc);margin-bottom:10px">
          <div style="font-weight:800;font-size:18px">TrainSight</div>
          <div style="font-size:13px;color:#6b7280">{html.escape(subtitle)}</div>
        </div>
        """,
        unsafe_allow_html=True
    )

if page == "Review & Upload":
    header_bar("Upload, preview, and comment in one place")
    st.title("Upload, then Review")

    # Upload first
    with st.form("upload_form", clear_on_submit=True):
        c1, c2 = st.columns([2, 1])
        with c1:
            title = st.text_input("Material Title*", placeholder="e.g., H2S Awareness v1")
        with c2:
            uploaded = st.file_uploader("File*", type=["pdf","pptx","png","jpg","jpeg","webp"], accept_multiple_files=False)
        submit = st.form_submit_button("Save Material")
        if submit:
            if not title or not uploaded:
                st.error("Please provide both a Title and a File.")
            else:
                try:
                    mid = save_uploaded_file(uploaded, title)
                    st.success(f"Saved ✓ Material ID: {mid}")
                    st.session_state["current_material_id"] = mid
                except Exception as e:
                    st.error(f"Upload failed: {e}")

    # Determine current material automatically
    mats = list_materials()
    if not mats:
        st.warning("No materials yet — upload one above to start reviewing.")
        st.stop()

    if st.session_state.get("current_material_id"):
        material_id = int(st.session_state["current_material_id"])
    else:
        material_id = int(mats[0]["id"])  # most recent
        st.session_state["current_material_id"] = material_id

    mat = get_material(material_id)
    st.caption(f"Working on: **[{mat['id']}] {mat['title']}**")

    # Defaults
    default_rev = int(mat.get("current_revision", 1)) if mat else 1

    # Page/Slide chooser + preview
    st.markdown("---")
    pcount = int(mat.get("page_count") or 0) if mat else 0
    if mat:
        path = material_path(mat)
        if not pcount:
            new_count = compute_page_count_for_file(path)
            if new_count:
                pcount = new_count
                try:
                    with get_conn() as conn:
                        conn.execute("UPDATE materials SET page_count=? WHERE id=?", (pcount, material_id))
                        conn.commit()
                except Exception:
                    pass

    st.subheader("Choose Slide # (Page)")
    if pcount:
        st.session_state.setdefault("current_slide", 1)
        if st.session_state["current_slide"] > pcount:
            st.session_state["current_slide"] = pcount
        current_slide = st.number_input(
            "Slide # (1 - %d)" % pcount,
            min_value=1,
            max_value=pcount,
            value=st.session_state.get("current_slide", 1),
            step=1,
            key="current_slide",
        )
    else:
        st.session_state.setdefault("current_slide", 1)
        current_slide = st.number_input("Slide #", min_value=1, value=st.session_state.get("current_slide", 1), step=1, key="current_slide")
        if mat and _ext(mat["filename"]) == ".pdf" and not PYMUPDF_AVAILABLE:
            st.info("Install PyMuPDF (`pip install pymupdf`) to enable PDF page previews.")

    # Live preview + full-screen
    if mat:
        img_bytes = render_preview_image_bytes(material_path(mat), int(st.session_state.get("current_slide", 1)))
        if img_bytes:
            st.image(img_bytes, caption=f"{mat['title']} – Slide #{int(st.session_state.get('current_slide', 1))}", use_container_width=True)
            if st.button("🔍 Full-screen preview", key="open_fs_review"):
                st.session_state["__fs_image__"] = img_bytes
                st.session_state["__fs_title__"] = f"{mat['title']} – Slide #{int(st.session_state.get('current_slide', 1))}"
                image_modal()
        else:
            ext = _ext(mat["filename"]) if mat else ""
            if ext == ".pptx":
                st.info("PPTX previews are not rendered in-app. Upload a PDF export to view slide images.")
            else:
                st.info("Preview unavailable for this file type.")

    # Add a Comment (uses the chosen slide/page automatically)
    st.markdown("---")
    st.subheader("Add a Comment")

    with st.form("add_comment_form", clear_on_submit=True):
        col1, col2 = st.columns([1, 2])
        with col1:
            revision = st.number_input("Revision #", min_value=1, value=default_rev, step=1)
            st.caption(f"Slide # used: {int(st.session_state.get('current_slide', 1))}")
        with col2:
            ctype = st.selectbox("Type", COMMENT_TYPES, index=0)
        comment = st.text_area("Comment", placeholder="Clear, actionable feedback…")
        save = st.form_submit_button("Save Comment")
        if save:
            if not st.session_state.get("reviewer_name"):
                st.error("Please type your name in the sidebar (or in the pop-up).")
            elif not comment:
                st.error("Comment cannot be empty.")
            else:
                try:
                    add_comment(material_id, revision, int(st.session_state.get("current_slide", 1)), st.session_state["reviewer_name"], comment, ctype)
                    st.success("Comment added ✓")
                except Exception as e:
                    st.error(f"Failed to add comment: {e}")

    # Filters
    st.markdown("---")
    st.subheader("Comments Table")
    st.caption("Filter and review all comments for the current material.")
    fl1, fl2, fl3, fl4, fl5 = st.columns([1,1,1,2,2])
    with fl1:
        rev_filter = st.number_input("Revision #", min_value=1, value=default_rev, step=1)
    with fl2:
        if pcount:
            slide_filter_val = st.number_input("Slide # (0 = all)", min_value=0, max_value=pcount, value=0, step=1)
        else:
            slide_filter_val = st.number_input("Slide # (0 = all)", min_value=0, value=0, step=1)
        slide_filter = slide_filter_val or None
    with fl3:
        type_filter = st.multiselect("Type", COMMENT_TYPES, default=COMMENT_TYPES)
    with fl4:
        reviewer_filter = st.text_input("Reviewer contains", value="")
    with fl5:
        text_filter = st.text_input("Comment contains", value="")

    dfc = query_comments(material_id, rev_filter, slide_filter,
                         reviewer=reviewer_filter or None,
                         types=type_filter if type_filter and len(type_filter) != len(COMMENT_TYPES) else None,
                         search=text_filter or None)

    if not dfc:
        st.info("No comments match your filters.")
    else:
        st.markdown(comments_table_html(dfc), unsafe_allow_html=True)

        # Export buttons
        cex1, cex2 = st.columns(2)
        with cex1:
            download_csv_button(
                filename=f"comments_material_{material_id}_rev_{rev_filter or 'all'}.csv",
                rows=dfc,
                columns=["id","material_id","revision","slide","reviewer_name","comment","comment_type","created_at"],
                label="Download CSV (Comments)",
            )
        with cex2:
            reviewed = slides_with_comments(material_id, rev_filter)
            kpis = kpis_for(dfc)
            export_excel_pack(
                filename=f"review_pack_material_{material_id}_rev_{rev_filter}.xlsx",
                comments=dfc,
                slides=reviewed,
                kpis=kpis,
            )

    st.markdown("---")
    # Review completion
    st.subheader("Finish")
    done_col1, done_col2 = st.columns([1,4])
    with done_col1:
        if st.button("Review completed", key="review_done"):
            st.success("Review marked as completed for this revision.")
            st.session_state["__goto_dashboard__"] = True  # defer nav until next run
            st.rerun()
    with done_col2:
        st.caption("Next step: export your review pack above, then switch to the Dashboard for a consolidated view and KPIs.")

# -----------------------------
# Dashboard
# -----------------------------
elif page == "Dashboard":
    header_bar("Overview of reviewed slides, comments, and KPIs")
    st.title("Dashboard")

    mats = list_materials()
    if not mats:
        st.warning("No materials found. Please upload a material first in 'Review & Upload'.")
        st.stop()

    # Current material only
    if st.session_state.get("current_material_id"):
        material_id = int(st.session_state["current_material_id"])
    else:
        material_id = int(mats[0]["id"])
        st.session_state["current_material_id"] = material_id

    mat = get_material(material_id)
    st.caption(f"Working on: **[{mat['id']}] {mat['title']}**")

    default_rev = int(mat.get("current_revision", 1)) if mat else 1
    revision = st.number_input("Revision #", min_value=1, value=default_rev, step=1, key="dash_rev")

    st.markdown("---")
    st.subheader("Reviewed Slides (with comments)")

    # Remember this toggle in the session
    st.session_state.setdefault("dash_show_previews", True)
    st.checkbox("Show slide previews", key="dash_show_previews")

    slide_rows = slides_with_comments(material_id, revision)
    latest_all = query_comments(material_id, revision)
    path = material_path(mat) if mat else None

    if not slide_rows:
        st.info("No reviewed slides yet for this material/revision.")
    else:
        cols_per_row = 3
        for i in range(0, len(slide_rows), cols_per_row):
            cols = st.columns(cols_per_row)
            for j, row in enumerate(slide_rows[i:i+cols_per_row]):
                with cols[j]:
                    slide_num = int(row["slide"]) if row["slide"] is not None else None
                    if slide_num is None:
                        continue
                    slide_comments = [c for c in latest_all if int(c["slide"]) == slide_num]
                    # Header card
                    st.markdown(
                        f"<div style='border:1px solid #e5e7eb;border-radius:14px;padding:14px;margin-bottom:10px;"
                        f"background:linear-gradient(180deg,#ffffff, #f9fafb)'>"
                        f"<div style='font-size:14px;font-weight:700;color:#111827'>Slide #{slide_num}</div>"
                        f"<div style='color:#6b7280;font-size:12px'>Comments: {len(slide_comments)}</div>"
                        f"</div>",
                        unsafe_allow_html=True,
                    )
                    # Thumbnail preview if available + Full-screen (respect toggle)
                    if st.session_state["dash_show_previews"] and path:
                        img_bytes = render_preview_image_bytes(path, slide_num)
                        if img_bytes:
                            st.image(img_bytes, caption=f"Slide #{slide_num}", use_container_width=True)
                            if st.button(f"🔍 Full-screen preview – Slide {slide_num}", key=f"open_fs_dash_{slide_num}"):
                                st.session_state["__fs_image__"] = img_bytes
                                st.session_state["__fs_title__"] = f"{mat['title']} – Slide #{slide_num}"
                                image_modal()
                    # Comments list with color pills and tint backgrounds
                    for c in slide_comments:
                        st.markdown(comment_block(c), unsafe_allow_html=True)

    st.markdown("---")
    st.subheader("KPIs & Analysis")

    dash_comments = query_comments(material_id, revision)
    kpis = kpis_for(dash_comments)

    # KPI tiles
    kpi_cols = st.columns(len(kpis))
    for idx, key in enumerate(kpis_order()):
        if key in kpis:
            with kpi_cols[idx]:
                st.metric(key, int(kpis[key]))

    st.markdown("**Comments breakdown**")
    render_kpi_chart(chart_series_from_kpis(kpis))

# -----------------------------
# Help page
# -----------------------------
elif page == "Help":
    header_bar("User Guide & Tips")
    st.title("Help — TrainSight")

    st.markdown("""
**TrainSight** streamlines training-material review. Upload your file, preview slides/pages, and add structured comments with one click.

### Quick Start
1. Go to **Review & Upload**.
2. Enter a **Material Title** and upload your **PDF** (or image). *(PPTX supported for slide count; use PDF for visual previews.)*
3. Use **Slide #** to jump between pages. The preview updates instantly.
4. Type your feedback in **Add a Comment** and click **Save Comment**.  
   Your **name** is taken from the sidebar and attached automatically.
5. When done, click **Review completed** to jump to the **Dashboard**.

### Color Legend
- <span style='color:#10B981;font-weight:600'>Addition</span> — additions/suggestions to include  
- <span style='color:#EF4444;font-weight:600'>Deletion</span> — deletions/removals  
- <span style='color:#F59E0B;font-weight:600'>Translation Error</span> — translation/wording issues  
- <span style='color:#3B82F6;font-weight:600'>General Comment</span> — general notes
""", unsafe_allow_html=True)

    with st.expander("Review & Upload page"):
        st.markdown("""
- **Slide # (Page)**: The number you select equals the page shown and is auto-attached to your comment.
- **Full-screen preview**: Click **🔍 Full-screen preview** to open the page large; you can **Download PNG** or **Close**.
- **Comments Table**: Filter by Revision, Slide, Type, Reviewer, or free text. Export to **CSV** or **Excel pack**.
- **Excel pack** includes: Comments, ReviewedSlides, and KPIs.
""")

    with st.expander("Dashboard page"):
        st.markdown("""
- **Reviewed Slides (with comments)**: Shows each slide with all its comments.
- Toggle **Show slide previews** to speed things up or hide thumbnails.
- Open any slide full-screen from here too.
- **KPIs & Analysis**: Tiles + bar chart, all integer counts. Colors match the comment-type legend.
""")

# -----------------------------
# Footer credit (fixed, bottom-right)
# -----------------------------
st.markdown(
    "<div style='position:fixed;right:16px;bottom:10px;color:#6b7280;font-size:12px'>© developed by Ammar Allaibi</div>",
    unsafe_allow_html=True
)

# -----------------------------
# Self-test (optional): use st.query_params
# -----------------------------
params = st.query_params
selftest = params.get("selftest")
if isinstance(selftest, list):
    selftest = selftest[0] if selftest else None
if selftest == "1":
    st.info("Running self-test…")
    with get_conn() as conn:
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name in ('materials','comments')")
        existing = {r[0] for r in cur.fetchall()}
        st.write({"tables": sorted(existing)})
    sample = [{"id": 1, "material_id": 1, "revision": 1, "slide": 1, "reviewer_name": "Alice", "comment": "Fix typo", "comment_type": "Deletion", "created_at": datetime.utcnow().isoformat()}]
    st.markdown(comments_table_html(sample), unsafe_allow_html=True)
    st.success("Self-test complete.")
