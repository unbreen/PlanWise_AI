
import streamlit as st
import pandas as pd
import sqlite3
import fitz
import pytesseract
import re
import os
import shutil

from io import BytesIO
from docx import Document
from PIL import Image
from datetime import date, datetime, timedelta
from dateutil import parser


# =====================================================
# 1. APPLICATION CONFIGURATION
# =====================================================

st.set_page_config(
    page_title="PlanWise AI",
    page_icon="📅",
    layout="wide"
)

st.title("📅 PlanWise AI")
st.caption("Turn documents, images and information into actionable plans.")


# =====================================================
# 2. OCR CONFIGURATION - PORTABLE
# =====================================================

def configure_ocr():

    # First look for Tesseract in the system PATH
    executable = shutil.which("tesseract")

    # Windows local installation fallback
    if not executable:
        possible_path = (
            r"C:\Program Files\Tesseract-OCR\tesseract.exe"
        )

        if os.path.exists(possible_path):
            executable = possible_path

    # Optional custom executable path
    custom_path = os.environ.get("PLANWISE_TESSERACT_CMD")

    if custom_path and os.path.exists(custom_path):
        executable = custom_path

    if executable:
        pytesseract.pytesseract.tesseract_cmd = executable
        return True

    return False


OCR_AVAILABLE = configure_ocr()


# =====================================================
# 3. DATABASE
# =====================================================

DB_PATH = "planwise.db"

conn = sqlite3.connect(
    DB_PATH,
    check_same_thread=False
)

conn.execute("""
CREATE TABLE IF NOT EXISTS tasks (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    task TEXT,
    deadline TEXT,
    priority TEXT,
    status TEXT,
    source TEXT
)
""")

# Migrate an existing database if source column is missing
columns = [
    row[1]
    for row in conn.execute("PRAGMA table_info(tasks)").fetchall()
]

if "source" not in columns:
    conn.execute(
        "ALTER TABLE tasks ADD COLUMN source TEXT DEFAULT 'Manual entry'"
    )

conn.commit()


# =====================================================
# 4. TEXT EXTRACTION FROM IMAGES
# =====================================================

def extract_image_text(image):

    if not OCR_AVAILABLE:
        raise RuntimeError(
            "Tesseract OCR is not installed or not available. "
            "Install Tesseract OCR on this computer."
        )

    image = image.convert("RGB")

    return pytesseract.image_to_string(
        image,
        config="--psm 6"
    )


# =====================================================
# 5. DOCUMENT EXTRACTION
# =====================================================

def extract_text(uploaded_file):

    name = uploaded_file.name.lower()

    file_bytes = uploaded_file.getvalue()

    # PDF FILE
    if name.endswith(".pdf"):

        pdf = fitz.open(
            stream=file_bytes,
            filetype="pdf"
        )

        extracted_pages = []

        for page in pdf:

            text = page.get_text()

            # Use OCR for scanned pages
            if not text.strip():

                if not OCR_AVAILABLE:
                    extracted_pages.append(
                        "[Scanned page: OCR unavailable]"
                    )
                    continue

                pix = page.get_pixmap(dpi=200)

                image = Image.open(
                    BytesIO(pix.tobytes("png"))
                )

                text = extract_image_text(image)

            extracted_pages.append(text)

        return "\n".join(extracted_pages)

    # WORD FILE
    elif name.endswith(".docx"):

        doc = Document(BytesIO(file_bytes))

        extracted = []

        # Read paragraphs
        for paragraph in doc.paragraphs:

            if paragraph.text.strip():
                extracted.append(paragraph.text)

        # Read tables
        for table in doc.tables:

            for row in table.rows:

                row_text = " | ".join(
                    cell.text for cell in row.cells
                )

                if row_text.strip():
                    extracted.append(row_text)

        # Read embedded pictures
        for shape in doc.inline_shapes:

            try:

                image_data = shape._inline.graphic.graphicData.pic.blipFill.blip.embed

                image_blob = doc.part.related_parts[image_data].blob

                image = Image.open(
                    BytesIO(image_blob)
                )

                if OCR_AVAILABLE:
                    image_text = extract_image_text(image)

                    if image_text.strip():
                        extracted.append(image_text)

            except Exception:
                continue

        return "\n".join(extracted)

    # TEXT FILE
    elif name.endswith(".txt"):

        return file_bytes.decode(
            "utf-8",
            errors="replace"
        )

    # IMAGE FILE
    elif name.endswith((".png", ".jpg", ".jpeg")):

        image = Image.open(
            BytesIO(file_bytes)
        )

        return extract_image_text(image)

    return ""


# =====================================================
# 6. DATE IDENTIFICATION
# =====================================================

def find_deadline(text):

    patterns = [

        # 30th June 2027
        r"\b\d{1,2}(?:st|nd|rd|th)?\s+"
        r"(?:January|February|March|April|May|June|July|"
        r"August|September|October|November|December)"
        r"\s+\d{4}\b",

        # June 30, 2027
        r"\b(?:January|February|March|April|May|June|July|"
        r"August|September|October|November|December)"
        r"\s+\d{1,2},?\s+\d{4}\b",

        # 30/06/2027 or 30-06-2027
        r"\b\d{1,2}[/-]\d{1,2}[/-]\d{4}\b"
    ]

    for pattern in patterns:

        match = re.search(
            pattern,
            text,
            re.IGNORECASE
        )

        if match:
            return match.group()

    return "Not specified"


# =====================================================
# 7. TASK IDENTIFICATION
# =====================================================

def identify_tasks(text):

    lines = [
        line.strip()
        for line in text.splitlines()
        if line.strip()
    ]

    keywords = [
        "submit",
        "submission",
        "submissions",
        "call for papers",
        "prepare",
        "complete",
        "deadline",
        "due",
        "review",
        "finalize",
        "presentation",
        "report",
        "assignment",
        "meeting",
        "collect",
        "upload",
        "apply",
        "register",
        "payment",
        "pay",
        "send",
        "deliver"
    ]

    results = []

    full_text = "\n".join(lines)

    global_deadline = find_deadline(full_text)

    # Detect research paper announcements
    lower_text = full_text.lower()

    if (
        "call for papers" in lower_text
        or "special issue" in lower_text
    ):

        results.append({
            "Task": "Prepare and submit research paper",
            "Deadline": global_deadline,
            "Priority": "High",
            "Source": "Extracted from document"
        })

    for line in lines:

        lower_line = line.lower()

        if any(word in lower_line for word in keywords):

            if (
                "call for papers" in lower_line
                or "special issue" in lower_line
            ):
                continue

            deadline = find_deadline(line)

            if deadline == "Not specified":
                deadline = global_deadline

            results.append({
                "Task": line[:200],
                "Deadline": deadline,
                "Priority": "Medium",
                "Source": "Extracted from document"
            })

    # Remove duplicate tasks
    unique_results = []
    seen = set()

    for item in results:

        key = item["Task"].lower()

        if key not in seen:
            seen.add(key)
            unique_results.append(item)

    return unique_results


# =====================================================
# 8. SIDEBAR NAVIGATION
# =====================================================

st.sidebar.title("📅 PlanWise AI")

page = st.sidebar.radio(
    "Navigation",
    [
        "Dashboard",
        "Upload & Extract",
        "Add Tasks",
        "My Planner",
        "Update Schedule"
    ]
)


# =====================================================
# 9. DASHBOARD
# =====================================================

if page == "Dashboard":

    st.header("Your Productivity Dashboard")

    df = pd.read_sql_query(
        "SELECT * FROM tasks",
        conn
    )

    total = len(df)

    completed = (
        len(df[df["status"] == "Completed"])
        if total else 0
    )

    pending = total - completed

    c1, c2, c3 = st.columns(3)

    c1.metric("Total Tasks", total)
    c2.metric("Completed", completed)
    c3.metric("Pending", pending)

    if total:

        st.subheader("Recent Tasks")

        st.dataframe(
            df,
            use_container_width=True,
            hide_index=True
        )

    else:

        st.info(
            "Upload a document or add your first task."
        )


# =====================================================
# 10. UPLOAD AND EXTRACT
# =====================================================

elif page == "Upload & Extract":

    st.header("📂 Upload Your Information")

    st.write(
        "Upload PDF, Word, TXT files, photographs or screenshots."
    )

    if not OCR_AVAILABLE:

        st.warning(
            "OCR is not available. Ordinary PDF and Word text "
            "can still be processed. Screenshot and scanned-page "
            "reading requires Tesseract OCR."
        )

    uploaded_file = st.file_uploader(
        "Choose your file",
        type=[
            "pdf",
            "docx",
            "txt",
            "png",
            "jpg",
            "jpeg"
        ]
    )

    if uploaded_file:

        st.success(
            f"Uploaded successfully: {uploaded_file.name}"
        )

        if st.button(
            "Extract Tasks and Deadlines",
            type="primary"
        ):

            try:

                with st.spinner(
                    "Reading your file and identifying tasks..."
                ):

                    extracted_text = extract_text(uploaded_file)

                    tasks = identify_tasks(extracted_text)

                    st.session_state["extracted_text"] = extracted_text

                    st.session_state["extracted_tasks"] = tasks

                    st.session_state["source_name"] = uploaded_file.name

            except Exception as error:

                st.error(
                    f"File processing error: {error}"
                )

        if "extracted_text" in st.session_state:

            st.divider()

            st.subheader("Extracted Text")

            st.text_area(
                "Review extracted information",
                st.session_state["extracted_text"],
                height=200
            )

            tasks = st.session_state["extracted_tasks"]

            st.subheader("Identified Tasks")

            if tasks:

                edited = st.data_editor(
                    pd.DataFrame(tasks),
                    num_rows="dynamic",
                    use_container_width=True,
                    hide_index=True
                )

                if st.button(
                    "Save Tasks to My Planner",
                    type="primary"
                ):

                    for _, row in edited.iterrows():

                        task_name = str(row["Task"]).strip()

                        if not task_name:
                            continue

                        deadline = str(row["Deadline"]).strip()

                        if deadline == "Not specified":
                            deadline = ""

                        conn.execute("""
                            INSERT INTO tasks
                            (task, deadline, priority, status, source)
                            VALUES (?, ?, ?, ?, ?)
                        """, (
                            task_name,
                            deadline,
                            str(row["Priority"]),
                            "Pending",
                            st.session_state["source_name"]
                        ))

                    conn.commit()

                    st.success(
                        "Tasks successfully saved to My Planner!"
                    )

            else:

                st.warning(
                    "No recognizable tasks found. "
                    "Review the extracted text or add tasks manually."
                )


# =====================================================
# 11. MANUAL TASK ENTRY
# =====================================================

elif page == "Add Tasks":

    st.header("➕ Add a New Task")

    with st.form("task_form"):

        task = st.text_input("Task name")

        deadline = st.date_input(
            "Deadline",
            value=date.today() + timedelta(days=1)
        )

        priority = st.selectbox(
            "Priority",
            ["High", "Medium", "Low"]
        )

        submitted = st.form_submit_button(
            "Save Task"
        )

        if submitted:

            if task.strip():

                conn.execute("""
                    INSERT INTO tasks
                    (task, deadline, priority, status, source)
                    VALUES (?, ?, ?, ?, ?)
                """, (
                    task,
                    str(deadline),
                    priority,
                    "Pending",
                    "Manual entry"
                ))

                conn.commit()

                st.success("Task saved successfully!")

            else:

                st.warning("Please enter a task name.")


# =====================================================
# 12. MY PLANNER
# =====================================================

elif page == "My Planner":

    st.header("📅 My Planner")

    df = pd.read_sql_query(
        "SELECT * FROM tasks ORDER BY deadline",
        conn
    )

    if not df.empty:

        st.subheader("All Scheduled Tasks")

        st.dataframe(
            df,
            use_container_width=True,
            hide_index=True
        )

        st.subheader("Upcoming Deadlines")

        today = date.today()

        valid_dates = pd.to_datetime(
            df["deadline"],
            errors="coerce"
        )

        upcoming = df[
            (valid_dates >= pd.Timestamp(today))
            & (df["status"] != "Completed")
        ]

        st.dataframe(
            upcoming,
            use_container_width=True,
            hide_index=True
        )

    else:

        st.info("Your planner is currently empty.")


# =====================================================
# 13. UPDATE SCHEDULE
# =====================================================

elif page == "Update Schedule":

    st.header("🔄 Update Your Schedule")

    df = pd.read_sql_query(
        "SELECT * FROM tasks",
        conn
    )

    if not df.empty:

        selected = st.selectbox(
            "Choose a task",
            df["id"].tolist(),
            format_func=lambda x: df.loc[
                df["id"] == x, "task"
            ].iloc[0]
        )

        status = st.selectbox(
            "Update task status",
            [
                "Pending",
                "In Progress",
                "Completed",
                "Delayed"
            ]
        )

        if st.button("Update Status"):

            conn.execute(
                "UPDATE tasks SET status = ? WHERE id = ?",
                (status, selected)
            )

            conn.commit()

            st.success("Task status updated!")

        st.divider()

        st.subheader("Propose Revised Deadline")

        new_deadline = st.date_input(
            "Suggested new deadline",
            value=date.today() + timedelta(days=7),
            key="revised_date"
        )

        if st.button("Generate Update Proposal"):

            st.session_state["proposal"] = {
                "id": selected,
                "deadline": str(new_deadline)
            }

        if "proposal" in st.session_state:

            proposal = st.session_state["proposal"]

            st.info(
                f"Proposed deadline: {proposal['deadline']}"
            )

            col1, col2 = st.columns(2)

            with col1:

                if st.button("Approve Change"):

                    conn.execute(
                        "UPDATE tasks SET deadline = ? WHERE id = ?",
                        (
                            proposal["deadline"],
                            proposal["id"]
                        )
                    )

                    conn.commit()

                    del st.session_state["proposal"]

                    st.success(
                        "Revised deadline approved and saved!"
                    )

            with col2:

                if st.button("Reject Change"):

                    del st.session_state["proposal"]

                    st.warning("Proposed change rejected.")

    else:

        st.info(
            "Add or upload tasks before updating your schedule."
        )


# =====================================================
# 14. FOOTER
# =====================================================

st.divider()

st.caption(
    "PlanWise AI | Multimodal Task Extraction and "
    "Intelligent Schedule Management"
)
