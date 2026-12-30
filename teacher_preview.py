"""Optional teacher workspace, independent of the existing Streamlit entry point.

Run locally: streamlit run teacher_preview.py --browser.gatherUsageStats=false
The legacy conversion functions are intentionally reused (no new grading formula).
"""
import io
import json
import hashlib
import stat
from math import isfinite
import zipfile

import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from app import (
    NONE_OPTION, build_student_mask, categorize_columns, create_attendance_excel,
    create_student_excel, detect_date_columns, has_recorded_score,
    normalize_optional_column, parse_numbers_file, sort_date_columns,
)

MAX_BYTES = 20 * 1024 * 1024
MAX_CELLS = 45_000
MAX_STUDENTS = 500
MAX_COLUMNS = 200
DEFAULT = {
    "Exams": {"keywords": ["exam", "test", "midterm", "final"], "points": 100, "weight": 25},
    "Assignments": {"keywords": ["assignment", "homework", "hw"], "points": 100, "weight": 25},
    "Participation": {"keywords": ["participation", "attendance"], "points": 1, "weight": 30},
    "El Civics": {"keywords": ["el civics", "civics", "elcivics"], "points": 100, "weight": 20},
    "Other": {"keywords": [], "points": 100, "weight": 0},
}
CSS = """
<style>
.block-container {max-width: 1180px; padding-top: 2rem; padding-bottom: 4rem;}
.teacher-eyebrow {font-size:.8rem; font-weight:700; letter-spacing:.14em; color:#397d70; text-transform:uppercase;}
.teacher-intro {max-width: 720px; line-height: 1.65; font-size:1.02rem;}
[data-testid="stMetric"] {padding:1rem 1.15rem; border:1px solid rgba(92,125,120,.28); border-radius:14px;}
[data-testid="stMetricValue"] {font-size:1.8rem;}
[data-testid="stExpander"] {border-radius:12px;}
</style>
"""


class ReviewError(ValueError):
    """Human-readable, non-sensitive validation error."""


def check_archive(file_bytes):
    if len(file_bytes) > MAX_BYTES:
        raise ReviewError("Choose a Numbers file no larger than 20 MB.")
    try:
        with zipfile.ZipFile(io.BytesIO(file_bytes)) as archive:
            infos = archive.infolist()
            if len(infos) > 4000 or sum(x.file_size for x in infos) > 100 * 1024 * 1024:
                raise ReviewError("The archive expands beyond the preview's limits.")
            for info in infos:
                name = info.filename.replace("\\", "/")
                pieces = name.split("/")
                mode = info.external_attr >> 16
                if (name.startswith("/") or ".." in pieces or ":" in name
                    or stat.S_ISLNK(mode) or info.flag_bits & 1):
                    raise ReviewError("The archive contains unsupported entries.")
    except (zipfile.BadZipFile, OSError):
        raise ReviewError("Choose a valid, unencrypted Numbers file.") from None


def validate_frame(frame):
    if not len(frame.columns) or not len(frame):
        raise ReviewError("The first Numbers table is empty.")
    if len(frame) > MAX_STUDENTS or len(frame.columns) > MAX_COLUMNS or frame.size > MAX_CELLS:
        raise ReviewError("This preview supports up to 500 rows, 200 columns and 45,000 cells.")
    if not frame.columns.is_unique or "_sort_key" in frame.columns or NONE_OPTION in frame.columns:
        raise ReviewError("Rename duplicate or reserved headers in Numbers, then upload again.")
    return frame


def read_numbers(upload):
    raw = upload.getvalue()
    check_archive(raw)
    return validate_frame(parse_numbers_file(io.BytesIO(raw)))


def example_frame(mode):
    roster = {
        "Student ID": ["DEMO-01", "DEMO-02", "DEMO-03", "DEMO-04"],
        "First Name": ["Sample A", "Sample B", "Sample C", "Sample D"],
        "Last Name": ["Demo", "Demo", "Demo", "Demo"],
    }
    if mode == "Grade transfer":
        roster.update({"Exam 1": [91, 78, 100, 0], "Exam 2": [97, "", "E", 90],
                       "Assignment 1": [95, 82, 95, 86], "Participation 1": [1, 1, 0, 1],
                       "Civics 1": [92, 88, 90, 80]})
    else:
        roster.update({"01/13/2027": [1, 1, 0, ""], "01/11/2027": [1, 0, 1, 1],
                       "01/12/2027": [1, 1, 1, 0]})
    return pd.DataFrame(roster)


def normalize_template(raw):
    """Schema-limited grading configuration; never serialize student rows or column mappings."""
    if not isinstance(raw, dict) or not 1 <= len(raw) <= 12 or "Other" not in raw:
        raise ReviewError("A template must contain 1–12 categories, including Other.")
    cleaned = {}
    for name, setting in raw.items():
        if (not isinstance(name, str) or not 1 <= len(name.strip()) <= 40
            or name != name.strip() or not isinstance(setting, dict)
            or set(setting) != {"keywords", "points", "weight"}):
            raise ReviewError("A category name or setting is invalid.")
        keys = setting["keywords"]
        points, weight = setting["points"], setting["weight"]
        if (not isinstance(keys, list) or len(keys) > 20
            or any(not isinstance(k, str) or not 1 <= len(k.strip()) <= 40 for k in keys)
            or (name == "Other" and keys) or (name != "Other" and not keys)
            or type(points) is not int or not 1 <= points <= 100000
            or type(weight) is not int or not 0 <= weight <= 100):
            raise ReviewError("Use keyword lists, positive integer points, and weights from 0 to 100.")
        cleaned[name] = {"keywords": [k.strip() for k in keys], "points": points, "weight": weight}
    if len({n.casefold() for n in cleaned}) != len(cleaned):
        raise ReviewError("Category names must be unique.")
    if sum(item["weight"] for item in cleaned.values()) != 100:
        raise ReviewError("Category weights must total 100%.")
    return cleaned


def template_bytes(template):
    return json.dumps(normalize_template(template), indent=2).encode("utf-8")


def load_template(upload):
    raw = upload.getvalue()
    if len(raw) > 20_000:
        raise ReviewError("This template is too large.")
    try:
        return normalize_template(json.loads(raw))
    except (ValueError, UnicodeError):
        raise ReviewError("Choose a valid grading-template JSON file.") from None


def select_roster(frame, identifiers):
    selected = [value for value in identifiers if value is not None]
    if not selected or len(set(selected)) != len(selected):
        raise ReviewError("Choose at least one distinct student identifier.")
    return frame.loc[build_student_mask(frame, selected)]


def grade_settings(frame, identifiers, template):
    if None in identifiers:
        raise ReviewError("Grade transfer requires ID, first name and last name columns.")
    roster = select_roster(frame, identifiers)
    if roster.empty:
        raise ReviewError("No students found with those identifiers.")
    columns = [col for col in frame.columns if col not in identifiers]
    if not columns:
        raise ReviewError("Select identifiers that leave at least one score column.")
    template = normalize_template(template)
    keywords = {cat: row["keywords"] for cat, row in template.items() if cat != "Other"}
    categorized, other = categorize_columns(columns, keywords)
    sections = {**categorized, **({"Other": other} if other else {})}
    return roster, columns, keywords, sections


def score_status(value):
    if pd.isna(value) or (isinstance(value, str) and not value.strip()):
        return "Blank"
    if isinstance(value, str) and value.strip().upper() == "E":
        return "Excused"
    if has_recorded_score(value):
        return "Recorded"
    return "Invalid"


def grade_counts(roster, columns):
    return pd.DataFrame({col: roster[col].map(score_status) for col in columns}, index=roster.index)


def protect_excel(raw):
    """The generated file contains only values. Force formula/error-looking input to literal text."""
    original = raw.getvalue()
    book = load_workbook(io.BytesIO(original))
    try:
        needs_sanitization = False
        for sheet in book:
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.data_type in ("f", "e"):
                        cell.data_type = "s"
                        needs_sanitization = True
        # Keep the original workbook bytes when there is nothing to sanitize.
        # This preserves every existing Excel detail, not just rendered values.
        if not needs_sanitization:
            return original
        result = io.BytesIO()
        book.save(result)
        return result.getvalue()
    finally:
        book.close()


def unsupported_number(value):
    if pd.isna(value):
        return False
    try:
        return not isfinite(float(value))
    except (TypeError, ValueError, OverflowError):
        return False


def grade_export(frame, identifiers, template, item_points, averages):
    roster, columns, keywords, sections = grade_settings(frame, identifiers, template)
    status = grade_counts(roster, columns)
    # Reject malformed non-finite scores rather than exporting Excel errors.
    for col in columns:
        for value in roster[col]:
            if unsupported_number(value):
                raise ReviewError("Remove infinite or otherwise unsupported numeric scores.")
    points = {name: settings["points"] for name, settings in template.items()}
    weights = {name: settings["weight"] for name, settings in template.items()}
    workbook = protect_excel(create_student_excel(
        frame, *identifiers, keywords, averages, points, weights,
        {col: max_points for col, max_points in item_points.items() if col in columns},
    ))
    return workbook, status, sections


def attendance_export(frame, identifiers, dates):
    roster = select_roster(frame, identifiers)
    if roster.empty or not dates:
        raise ReviewError("Select at least one attendance date and a nonempty student roster.")
    if len(set(dates)) != len(dates) or set(dates).intersection(identifiers):
        raise ReviewError("Select distinct attendance columns, separate from identifiers.")
    for col in dates:
        for value in roster[col]:
            if unsupported_number(value):
                raise ReviewError("Remove unsupported non-finite attendance values.")
    workbook = protect_excel(create_attendance_excel(frame, *identifiers, dates))
    # Missing/invalid inputs are zero in existing attendance exports, but should be visible for review.
    values = roster[dates]
    statuses = values.apply(lambda series: series.map(
        lambda value: "Missing / invalid" if not has_recorded_score(value)
        or float(value) not in (0, 1) else ("Present" if float(value) == 1 else "Absent")))
    return workbook, statuses


def workbook_summary(data):
    """Read the actual downloadable workbook rather than recalculate grading totals."""
    wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    try:
        rows = list(wb["Class Summary"].values)
        header = rows[0]
        split = next((i for i, row in enumerate(rows[1:], 1)
                      if all(v is None for v in row)), len(rows))
        students = pd.DataFrame(rows[1:split], columns=header)
        item_rows = rows[split+2:] if split+1 < len(rows) else []
        items = pd.DataFrame([row[:3] for row in item_rows],
                             columns=["Section", "Item / date", "Coverage"])
        return students, items, list(wb.sheetnames)
    finally:
        wb.close()


def percentage(text):
    try:
        a, b = map(float, str(text).split("/"))
        return a / b * 100 if b else None
    except (ValueError, ZeroDivisionError):
        return None


def student_search(table, query):
    if not query:
        return table
    match = table.iloc[:, :3].fillna("").astype(str).apply(
        lambda row: query.casefold() in " ".join(row).casefold(), axis=1)
    return table[match]


def identifiers_ui(frame, prefix, mode):
    cols = frame.columns.tolist()
    options = [NONE_OPTION, *cols]
    names = ("Student ID", "First name", "Last name")
    synonyms = (("studentid", "id"), ("firstname", "fname"), ("lastname", "lname"))
    cols_ui = st.columns(3)
    selected = []
    for box, title, keywords in zip(cols_ui, names, synonyms):
        index = next((i+1 for i, col in enumerate(cols)
                      if "".join(str(col).lower().split()).replace("_", "") in keywords), 0)
        with box:
            value = st.selectbox(title, options, index=index, key=f"{prefix}-{title}")
            selected.append(normalize_optional_column(value))
    return tuple(selected)


def grading_ui(prefix):
    st.caption("Use the existing defaults, add categories, or import a reusable template. Never include student information in a template.")
    saved = st.file_uploader("Import grading template (optional)", type=["json"], key=prefix+"-template")
    template = load_template(saved) if saved else DEFAULT
    template_digest = hashlib.sha256(template_bytes(template)).hexdigest()[:12]
    template_ui = pd.DataFrame([{"Category": name, "Keywords (comma-separated)": ", ".join(row["keywords"]),
                                 "Max points": row["points"], "Weight (%)": row["weight"]}
                                for name, row in template.items()])
    editor = st.data_editor(template_ui, num_rows="dynamic", use_container_width=True, hide_index=True,
                            key=prefix+"-editor-"+template_digest)
    if editor.empty:
        raise ReviewError("Add at least one category, including Other.")
    if editor["Category"].duplicated().any():
        raise ReviewError("Category names must be unique.")
    result = {}
    try:
        for _, row in editor.iterrows():
            name = str(row["Category"]).strip()
            values = [row["Max points"], row["Weight (%)"]]
            if any(pd.isna(val) or not float(val).is_integer() for val in values):
                raise ReviewError("Max points and weights must be whole numbers.")
            keywords = row["Keywords (comma-separated)"]
            result[name] = {"keywords": [] if pd.isna(keywords) else [x.strip() for x in str(keywords).split(",") if x.strip()],
                            "points": int(values[0]), "weight": int(values[1])}
    except (ValueError, TypeError, OverflowError):
        raise ReviewError("Provide valid category names, points and weights.") from None
    result = normalize_template(result)
    st.success("Category weights total 100%.")
    st.download_button("Save grading template", template_bytes(result), "grading-template.json",
                       "application/json", key=prefix+"-save")
    averages = st.checkbox("Include category averages in export", key=prefix+"-averages")
    return result, averages


def review_dashboard(data, status, mode, prefix):
    students, items, sheets = workbook_summary(data)
    if mode == "Grade transfer":
        fractions = students.iloc[:, -1].map(percentage)
        rate = fractions.dropna().mean()
        blanks = int((status == "Blank").to_numpy().sum())
        invalid = int((status == "Invalid").to_numpy().sum())
        cards = st.columns(4)
        cards[0].metric("Students", len(students))
        cards[1].metric("Mean unweighted grade", f"{rate:.1f}%" if pd.notna(rate) else "—")
        cards[2].metric("Blank scores", blanks)
        cards[3].metric("Invalid scores", invalid)
        st.caption("Class mean and histogram use unweighted points from the generated workbook; a weighted final grade is calculated separately in each student's sheet. Existing grading rules count blanks and invalid scores as zero, but exclude excused (E) scores.")
        if len(fractions.dropna()):
            bands = pd.cut(fractions, bins=[float("-inf"), 60, 70, 80, 90, float("inf")],
                           labels=["<60", "60–69", "70–79", "80–89", "90+"], right=False)
            st.bar_chart(bands.value_counts(sort=False).rename("Students"))
        if blanks or invalid:
            st.warning("Review blank or invalid values in the source file before using final grades.")
        item_counts = status.apply(lambda col: col.value_counts()).fillna(0).T
        with st.expander("Score status by assignment", expanded=True):
            st.dataframe(item_counts, use_container_width=True)
    else:
        fractions = students.iloc[:, -1].map(percentage)
        rate = fractions.dropna().mean()
        cards = st.columns(3)
        cards[0].metric("Students", len(students))
        cards[1].metric("Class attendance", f"{rate:.1f}%" if pd.notna(rate) else "—")
        cards[2].metric("Missing / invalid entries", int((status == "Missing / invalid").to_numpy().sum()))
        st.caption("Only a numeric 1 is present. All selected dates count toward attendance, matching the existing export.")
        by_day = status.apply(lambda col: (col == "Present").sum()).reindex(sort_date_columns(status.columns))
        st.bar_chart(by_day.rename("Students present"))
        if (status == "Missing / invalid").to_numpy().any():
            st.warning("Some attendance entries are missing or not 0/1. Review them before exporting.")
    query = st.text_input("Find a student by name or ID", key=prefix+"-search")
    st.dataframe(student_search(students, query), use_container_width=True, hide_index=True)
    with st.expander("Class Summary · coverage detail"):
        st.dataframe(items.fillna("").astype(str), use_container_width=True, hide_index=True)
    with st.expander("Excel preview · select a sheet", expanded=False):
        chosen = st.selectbox("Worksheet", sheets, key=prefix+"-sheet")
        book = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        try:
            rows = list(book[chosen].values)[:100]
            st.dataframe(pd.DataFrame(rows).fillna("").astype(str), use_container_width=True, hide_index=True)
            st.caption("Values from the downloadable file (first 100 rows; Excel formatting is preserved in the download).")
        finally:
            book.close()


def main():
    st.set_page_config(page_title="Grading Tool — teacher workspace", layout="wide", initial_sidebar_state="collapsed")
    st.markdown(CSS, unsafe_allow_html=True)
    st.markdown('<p class="teacher-eyebrow">TEACHER WORKSPACE · PREVIEW</p>', unsafe_allow_html=True)
    st.title("Gradebooks, made simpler.")
    st.markdown('<p class="teacher-intro">Turn an Apple Numbers file into an organized Excel workbook. Review your class, catch missing entries, and download with confidence.</p>', unsafe_allow_html=True)
    st.info("Preview for synthetic or de-identified files only. Run locally; real student records must stay in a school-approved environment. No external AI, analytics calls, database or file-retention feature is used by this preview.")
    mode = st.radio("Choose workflow", ["Grade transfer", "Attendance"], horizontal=True)
    st.divider()
    st.subheader("01 · Upload")
    source = st.radio("Data source", ["Practice with sample data", "Upload Numbers file"], horizontal=True, key=mode+"-source")
    try:
        if source == "Practice with sample data":
            frame = example_frame(mode)
            prefix = mode+"-demo"
            st.caption("Fictional demonstration records, not real students.")
        else:
            uploaded = st.file_uploader("Choose a .numbers file", type=["numbers"], key=mode+"-file")
            if uploaded is None:
                st.stop()
            if uploaded.size > MAX_BYTES:
                raise ReviewError("Choose a Numbers file no larger than 20 MB.")
            frame = read_numbers(uploaded)
            prefix = mode+"-"+hashlib.sha256(uploaded.getvalue()).hexdigest()[:12]
        with st.expander("Source preview"):
            st.dataframe(frame.head(10).fillna("").astype(str), use_container_width=True, hide_index=True)
        st.divider()
        st.subheader("02 · Configure")
        identifiers = identifiers_ui(frame, prefix, mode)
        if mode == "Grade transfer":
            template, averages = grading_ui(prefix)
            roster, columns, keywords, sections = grade_settings(frame, identifiers, template)
            st.caption("Automatically matched categories")
            item_points = {}
            with st.expander("Review assignments and adjust individual point limits"):
                for name, cols in sections.items():
                    st.write(name)
                    for i, col in enumerate(cols):
                        item_points[col] = st.number_input(str(col), min_value=1, max_value=100000,
                            value=template[name]["points"], key=prefix+"-points-"+name+"-"+str(i)+"-"+str(template[name]["points"]))
            st.divider()
            st.subheader("03 · Review")
            data, status, sections = grade_export(frame, identifiers, template, item_points, averages)
        else:
            roster = select_roster(frame, identifiers)
            available = [col for col in frame.columns if col not in identifiers]
            dates = st.multiselect("Attendance dates", available,
                                   default=sort_date_columns(detect_date_columns(available)), key=prefix+"-dates")
            st.divider()
            st.subheader("03 · Review")
            data, status = attendance_export(frame, identifiers, dates)
        review_dashboard(data, status, mode, prefix)
        st.divider()
        st.subheader("04 · Export")
        st.caption("The Excel preview above and download are generated from the same workbook.")
        st.download_button("Download Excel workbook", data,
                           "gradebook_transfer.xlsx" if mode == "Grade transfer" else "attendance_report.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           type="primary", key=prefix+"-download")
    except ReviewError as error:
        st.info(str(error))
    except Exception:
        # Do not echo uploaded content, paths, or parser diagnostics.
        st.error("The file could not be processed. Check the first table and try again with a supported Numbers file.")


if __name__ == "__main__":
    main()
