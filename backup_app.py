import streamlit as st
import requests
import shutil
import pandas as pd
from pathlib import Path
from typing import Dict, List, Optional
from openpyxl import load_workbook
import time

st.set_page_config(page_title="ODK Central QC Manager", layout="wide")

# ====================== CONFIG ======================
if "token" not in st.session_state:
    st.session_state.token = None
if "user_email" not in st.session_state:
    st.session_state.user_email = None
if "current_page" not in st.session_state:
    st.session_state.current_page = "login"
if "selected_project" not in st.session_state:
    st.session_state.selected_project = None

#odk_url = st.sidebar.text_input(
#    "ODK Central URL",
#    value="https://odk.aurainst.com",
#    help="Base URL without trailing slash"
#)
odk_url = "https://odk.aurainst.com"

# ====================== HELPER FUNCTIONS ======================

def login_to_odk(email: str, password: str) -> Optional[str]:
    try:
        response = requests.post(
            f"{odk_url.rstrip('/')}/v1/sessions",
            json={"email": email, "password": password},
            timeout=12
        )
        response.raise_for_status()
        return response.json().get("token")
    except Exception as e:
        st.error(f"Login failed: {e}")
        return None


def get_projects(token: str) -> List[Dict]:
    headers = {
        "Authorization": f"Bearer {token}",
        "X-Extended-Metadata": "true"
    }
    try:
        resp = requests.get(f"{odk_url.rstrip('/')}/v1/projects", headers=headers, timeout=15)
        resp.raise_for_status()
        # Filter only active (non-archived) projects by default
        projects = resp.json()
        return [p for p in projects if not p.get("archived")]
    except Exception as e:
        st.error(f"Failed to fetch projects: {e}")
        return []

import pandas as pd
from typing import Dict, Tuple, Optional

def get_form_details(token: str, project_id: int, xml_form_id: str) -> Tuple[Dict, Dict]:
    """
    Returns:
        form_detail: dict with form metadata
        submission_stats: dict with submission counts
    """
    headers = {"Authorization": f"Bearer {token}"}
    
    try:
        # 1. Get Form Metadata
        resp1 = requests.get(
            f"{odk_url.rstrip('/')}/v1/projects/{project_id}/forms/{xml_form_id}",
            headers=headers,
            timeout=15
        )
        resp1.raise_for_status()
        form_detail = resp1.json()

        # 2. Get Submissions
        resp2 = requests.get(
            f"{odk_url.rstrip('/')}/v1/projects/{project_id}/forms/{xml_form_id}/submissions",
            headers=headers,
            timeout=20
        )
        resp2.raise_for_status()
        
        submissions = resp2.json()

        # 3. Calculate submission statistics safely
        if not submissions:
            submission_stats = {
                "total": 0,
                "approved": 0,
                "rejected": 0,
                "edited": 0
            }
        else:
            df = pd.DataFrame(submissions)
            
            # Safe column check
            review_states = df.get('reviewState', pd.Series([], dtype='object'))
            
            submission_stats = {
                "total": len(df),
                "rejected": int((review_states == 'rejected').sum()),
                "edited":   int((review_states == 'edited').sum()),
                "approved": len(df) - int((review_states == 'rejected').sum()) - int((review_states == 'edited').sum())
            }

        return form_detail, submission_stats

    except requests.exceptions.HTTPError as e:
        st.error(f"HTTP Error {e.response.status_code}: {e.response.text[:200]}")
    except Exception as e:
        st.error(f"Failed to fetch form details: {str(e)}")
    
    # Return empty dicts on failure
    return {}, {
        "total": 0, "approved": 0, "rejected": 0, "edited": 0, "pending": 0
    }


def get_forms_in_project(token: str, project_id: int) -> List[Dict]:
    """Fetch all forms in a specific project"""
    headers = {"Authorization": f"Bearer {token}"}
    try:
        resp = requests.get(
            f"{odk_url.rstrip('/')}/v1/projects/{project_id}/forms",
            headers=headers,
            timeout=15
        )
        resp.raise_for_status()
        return resp.json()
    except Exception as e:
        st.error(f"Failed to fetch forms: {e}")
        return []

def get_forms_for_project(project_id: int) -> List[Dict]:
    """Get forms with caching per project"""
    cache_key = f"forms_{project_id}"
    
    if cache_key not in st.session_state:
        with st.spinner(f"Loading forms for project {project_id}..."):
            st.session_state[cache_key] = get_forms_in_project(st.session_state.token, project_id)
    
    return st.session_state[cache_key]


def clear_form_cache(project_id: int):
    """Clear form cache for a specific project"""
    cache_key = f"forms_{project_id}"
    if cache_key in st.session_state:
        del st.session_state[cache_key]


def display_forms(forms: List[Dict], project: Dict):
    """Display forms in a nice table with View Details buttons"""
    
    if not forms:
        st.info("No forms found in this project.")
        return

    # Prepare data for display (without button column)
    form_data = []
    for form in forms:
        xml_form_id = form.get("xmlFormId", "")
        
        status = "✅ Open" if form.get("state") == "open" else "🗄️ Closed"
        
        # Decide whether to show "View Details" button
        is_special_form = xml_form_id in ("fro_reg_form", "qco_reg_form")
        
        form_data.append({
            "Form Name": form.get("name") or form.get("title", "Untitled Form"),
            "Form ID": xml_form_id,
            "Status": status,
            "Submissions": form.get("submissions", 0),
            "Version": form.get("version", "—"),
            "Actions": "View Details" if not is_special_form else "—"
        })

    # Display the dataframe
    st.dataframe(
        form_data,
        use_container_width=True,
        hide_index=True,
        column_config={
            "Form Name": st.column_config.TextColumn("Form Name", width="large"),
            "Form ID": st.column_config.TextColumn("Form ID"),
            "Status": st.column_config.TextColumn("Status"),
            "Submissions": st.column_config.NumberColumn("Submissions", format="%d"),
            "Version": st.column_config.TextColumn("Version"),
            "Actions": st.column_config.TextColumn("Actions", width="small"),
        }
    )

    # Add individual buttons below the dataframe (Best current approach)
    st.write("### Actions")
    cols = st.columns(3) if len(forms) > 2 else st.columns(len(forms))
    
    for idx, form in enumerate(forms):
        xml_form_id = form.get("xmlFormId", "")
        if xml_form_id in ("fro_reg_form", "qco_reg_form") or "acc" in xml_form_id \
        or "bcc" in xml_form_id or "tbc" in xml_form_id or form.get("state") != "open":
            continue  # Skip special forms as requested

        with cols[idx % len(cols)]:
            form_name = form.get("name") or form.get("title", xml_form_id)
            if st.button(f"🔍 View Details - {form_name}", 
                        key=f"view_form_{project['id']}_{xml_form_id}"):
                go_to_form_details(project, form)
                st.rerun()

import streamlit as st

def show_question_modal(form_type, project_id, xml_form_id, display_name):
    st.markdown(f"### Insert Form Specific Questions To Verify - {form_type}")
    st.write(f"{xml_form_id}")

    # Select number of questions
    num_questions = st.number_input(
        "Number of questions", min_value=1, max_value=5, value=1, step=1
    )

    questions = []
    for i in range(num_questions):
        st.markdown(f"**Question {i+1}**")
        col1, col2, col3 = st.columns(3)
        with col1:
            en = st.text_input(f"English Q{i+1}", key=f"{form_type}_en_{i}")
        with col2:
            si = st.text_input(f"Sinhala Q{i+1}", key=f"{form_type}_si_{i}")
        with col3:
            ta = st.text_input(f"Tamil Q{i+1}", key=f"{form_type}_ta_{i}")
        questions.append({"en": en, "si": si, "ta": ta})

    col_ok, col_cancel = st.columns(2)
    with col_ok:
        if st.button("✅ Ok", key=f"{form_type}_ok"):

            validated_questions = []
            has_error = False

            for idx, q in enumerate(questions):
                en = (q["en"] or "").strip()
                si = (q["si"] or "").strip()
                ta = (q["ta"] or "").strip()

                # Validation: English is mandatory
                if not en:
                    st.error(f"Question {idx+1}: English question required")
                    has_error = True
                    continue

                # Auto-fill Sinhala/Tamil if empty
                if not si:
                    si = en
                if not ta:
                    ta = en

                validated_questions.append({
                    "en": en,
                    "si": si,
                    "ta": ta
                })

            # Only proceed if no errors
            if not has_error:
                if form_type == "tbc":
                    success, msg = upload_tbc_form(
                        st.session_state.token,
                        project_id,
                        xml_form_id,
                        display_name,
                        validated_questions
                    )
                elif form_type == "bcc":
                    success, msg = upload_bcc_form(
                        st.session_state.token,
                        project_id,
                        xml_form_id,
                        display_name,
                        validated_questions
                    )

                if success:
                    st.success(msg)
                    st.toast(f"{display_name} uploaded!", icon="✅")
                    clear_form_cache(project_id)
                    st.rerun()
                else:
                    st.error(msg)

    with col_cancel:
        if st.button("❌ Cancel", key=f"{form_type}_cancel"):
            st.session_state[f"{form_type}_modal_open"] = False
            st.rerun()

def upload_fro_reg_form(token: str, project_id: int) -> tuple[bool, str]:
    """Upload fro_reg_form.xlsx to the project"""
    try:
        file_path = "templates/fro_reg_form.xlsx"   # Put the file in the same folder as app.py
        
        with open(file_path, "rb") as f:
            file_bytes = f.read()

        headers = {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "X-XlsForm-FormId-Fallback": "fro_reg_form"   # Fallback formId
        }

        params = {
            "publish": "true",
            "ignoreWarnings": "true"
        }

        response = requests.post(
            f"{odk_url.rstrip('/')}/v1/projects/{project_id}/forms",
            params=params,
            headers=headers,
            data=file_bytes,
            timeout=30
        )

        if response.status_code in (200, 201):
            return True, "✅ FRO Registration Form uploaded successfully!"
        else:
            error_msg = response.json().get("message", response.text[:300])
            return False, f"❌ Upload failed: {error_msg}"
            
    except FileNotFoundError:
        return False, "❌ File 'fro_reg_form.xlsx' not found in the app directory."
    except Exception as e:
        return False, f"❌ Error uploading FRO form: {str(e)}"


def upload_qco_reg_form(token: str, project_id: int) -> tuple[bool, str]:
    """Upload qco_reg_form.xlsx to the project"""
    try:
        file_path = "templates/qco_reg_form.xlsx"   # Put the file in the same folder as app.py
        
        with open(file_path, "rb") as f:
            file_bytes = f.read()

        headers = {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "X-XlsForm-FormId-Fallback": "qco_reg_form"
        }

        params = {
            "publish": "true",
            "ignoreWarnings": "true"
        }

        response = requests.post(
            f"{odk_url.rstrip('/')}/v1/projects/{project_id}/forms",
            params=params,
            headers=headers,
            data=file_bytes,
            timeout=30
        )

        if response.status_code in (200, 201):
            return True, "✅ QCO Registration Form uploaded successfully!"
        else:
            error_msg = response.json().get("message", response.text[:300])
            return False, f"❌ Upload failed: {error_msg}"
            
    except FileNotFoundError:
        return False, "❌ File 'qco_reg_form.xlsx' not found in the app directory."
    except Exception as e:
        return False, f"❌ Error uploading QCO form: {str(e)}"

def upload_template_form(token: str, project_id: int, template_name: str, 
                        form_id: str, display_name: str) -> tuple[bool, str]:
    """Generic function to upload ACC, BCC, TBC forms"""
    try:
        source_path = Path("templates") / f"{template_name}.xlsx"
        if not source_path.exists():
            return False, f"❌ Template file '{source_path}' not found."

        # Create destination filename: acc-{form_id}.xlsx
        dest_filename = f"{template_name}-{form_id}.xlsx"
        dest_path = Path("qcforms") / dest_filename

        # Copy and rename
        shutil.copy2(source_path, dest_path)

        # Read the copied file for upload
        with open(dest_path, "rb") as f:
            file_bytes = f.read()

        headers = {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "X-XlsForm-FormId-Fallback": f"{template_name}-{form_id}"
        }

        params = {
            "publish": "true",
            "ignoreWarnings": "true"
        }

        response = requests.post(
            f"{odk_url.rstrip('/')}/v1/projects/{project_id}/forms",
            headers=headers,
            params=params,
            data=file_bytes,
            timeout=45
        )

        if response.status_code in (200, 201):
            return True, f"✅ {display_name} uploaded successfully as **{dest_filename}**"
        else:
            error_msg = response.json().get("message", response.text[:300])
            return False, f"❌ Upload failed: {error_msg}"

    except Exception as e:
        return False, f"❌ Error uploading {display_name}: {str(e)}"

def upload_tbc_form(token: str, project_id: int, form_id: str, 
                    display_name: str, questions: list[dict]) -> tuple[bool, str]:
    """Upload TBC form with dynamic questions"""

    try:
        source_path = Path("templates") / "tbc.xlsx"
        if not source_path.exists():
            return False, f"❌ Template file '{source_path}' not found."

        # Destination path
        dest_filename = f"tbc-{form_id}.xlsx"
        dest_path = Path("qcforms") / dest_filename

        # Copy template
        shutil.copy2(source_path, dest_path)

        # Load workbook
        wb = load_workbook(dest_path)
        ws = wb["survey"]  # assuming questions are in the first sheet
        ws_settings = wb["settings"]

        ws_settings["B2"] = f"tbc-{form_id}-{int(time.time())}"

        # Base row
        start_row = 15

        # Write questions
        for i, q in enumerate(questions):
            row = start_row + i
            ws[f"C{row}"] = q["en"]
            ws[f"U{row}"] = q["si"]
            ws[f"V{row}"] = q["ta"]

        # Delete excess rows if less than 5 questions
        total_rows = 5
        num_questions = len(questions)

        if num_questions < total_rows:
            rows_to_delete = total_rows - num_questions
            ws.delete_rows(start_row + num_questions, rows_to_delete)

        # Save updated file
        wb.save(dest_path)

        # Read file for upload
        with open(dest_path, "rb") as f:
            file_bytes = f.read()

        headers = {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "X-XlsForm-FormId-Fallback": f"tbc-{form_id}"
        }

        params = {
            "publish": "true",
            "ignoreWarnings": "true"
        }

        response = requests.post(
            f"{odk_url.rstrip('/')}/v1/projects/{project_id}/forms",
            headers=headers,
            params=params,
            data=file_bytes,
            timeout=45
        )

        if response.status_code in (200, 201):
            return True, f"✅ {display_name} uploaded successfully as **{dest_filename}**"
        else:
            error_msg = response.json().get("message", response.text[:300])
            return False, f"❌ Upload failed: {error_msg}"

    except Exception as e:
        return False, f"❌ Error uploading {display_name}: {str(e)}"

def upload_bcc_form(token: str, project_id: int, form_id: str, 
                    display_name: str, questions: list[dict]) -> tuple[bool, str]:
    """Upload BCC form with dynamic questions"""

    try:
        source_path = Path("templates") / "bcc.xlsx"
        if not source_path.exists():
            return False, f"❌ Template file '{source_path}' not found."

        # Destination path
        dest_filename = f"bcc-{form_id}.xlsx"
        dest_path = Path("qcforms") / dest_filename

        # Copy template
        shutil.copy2(source_path, dest_path)

        # Load workbook
        wb = load_workbook(dest_path)
        ws = wb["survey"]  # assuming questions are in the first sheet
        ws_settings = wb["settings"]
        
        ws_settings["B2"] = f"bcc-{form_id}-{int(time.time())}"

        # Base row
        start_row = 19

        # Write questions
        for i, q in enumerate(questions):
            row = start_row + i
            ws[f"C{row}"] = q["en"]
            ws[f"U{row}"] = q["si"]
            ws[f"V{row}"] = q["ta"]

        # Delete excess rows if less than 5 questions
        total_rows = 5
        num_questions = len(questions)

        if num_questions < total_rows:
            rows_to_delete = total_rows - num_questions
            ws.delete_rows(start_row + num_questions, rows_to_delete)

        # Save updated file
        wb.save(dest_path)

        # Read file for upload
        with open(dest_path, "rb") as f:
            file_bytes = f.read()

        headers = {
            "Authorization": f"Bearer {token}",
            "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "X-XlsForm-FormId-Fallback": f"bcc-{form_id}"
        }

        params = {
            "publish": "true",
            "ignoreWarnings": "true"
        }

        response = requests.post(
            f"{odk_url.rstrip('/')}/v1/projects/{project_id}/forms",
            headers=headers,
            params=params,
            data=file_bytes,
            timeout=45
        )

        if response.status_code in (200, 201):
            return True, f"✅ {display_name} uploaded successfully as **{dest_filename}**"
        else:
            error_msg = response.json().get("message", response.text[:300])
            return False, f"❌ Upload failed: {error_msg}"

    except Exception as e:
        return False, f"❌ Error uploading {display_name}: {str(e)}"


def get_qc_forms_in_project(forms_list: List[Dict], base_form_id: str) -> List[Dict]:
    """Filter forms that match the pattern like acc-*, bcc-*, tbc-*"""
    return [f for f in forms_list if f.get("xmlFormId", "").startswith(f"{base_form_id}-")]

# ====================== NAVIGATION ======================

def go_to_projects():
    st.session_state.current_page = "projects"
    st.session_state.selected_project = None

def go_to_project_details(project):
    st.session_state.current_page = "project_details"
    st.session_state.selected_project = project

def go_to_form_details(project, form):
    st.session_state.current_page = "form_details"
    st.session_state.selected_project = project
    st.session_state.selected_form = form

# ====================== PAGES ======================

def login_page():
    st.title("🔐 ODK Central Login")

    with st.form("login_form"):
        email = st.text_input("Email", placeholder="your.email@example.com")
        password = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Login", type="primary")

        if submitted:
            if not email or not password:
                st.error("Please enter email and password")
            else:
                with st.spinner("Authenticating..."):
                    token = login_to_odk(email, password)
                    if token:
                        st.session_state.token = token
                        st.session_state.user_email = email
                        st.session_state.current_page = "projects"
                        st.success(f"Welcome, {email}!")
                        st.rerun()

def projects_page():
    st.title("📋 Active Projects")

    col1, col2 = st.columns([4, 1])
    with col2:
        if st.button("Logout", type="tertiary"):
            for key in list(st.session_state.keys()):
                del st.session_state[key]
            st.rerun()
    
    with st.spinner("Loading your projects..."):
        projects = get_projects(st.session_state.token)

    if not projects:
        st.info("You have no active projects.")
        return

    st.success(f"Showing {len(projects)} active project(s)")

    for project in projects:
        with st.container(border=True):
            col_a, col_b = st.columns([5, 2])
            with col_a:
                st.subheader(project.get("name") or project.get("displayName", "Untitled"))
                st.caption(f"Project ID: `{project['id']}`")
            with col_b:
                st.metric("Forms", project.get("forms", "—"))

            if st.button("View Forms →", key=f"view_{project['id']}", use_container_width=True):
                go_to_project_details(project)
                st.rerun()

def project_details_page():
    project = st.session_state.selected_project
    if not project:
        st.error("No project selected.")
        if st.button("← Back to Projects"):
            go_to_projects()
            st.rerun()
        return

    project_id = project['id']
    project_name = project.get('name') or project.get('displayName', 'Project')

    st.title(f"📄 {project_name}")
    st.caption(f"Project ID: `{project_id}`")

    # Back button
    if st.button("← Back to Projects"):
        go_to_projects()
        st.rerun()

    st.divider()

    # ====================== Quick Upload Section ======================
    st.subheader("Quick Form Upload")
    st.caption("Forms will be automatically published.")

    # Check existing forms for this project
    forms = get_forms_for_project(project_id)   # We'll define this helper below

    existing_form_ids = {form.get("xmlFormId") for form in forms if form.get("xmlFormId")}

    fro_exists = "fro_reg_form" in existing_form_ids
    qco_exists = "qco_reg_form" in existing_form_ids

    col1, col2 = st.columns(2)

    with col1:
        if st.button("📤 FRO Reg. Form", disabled=fro_exists, use_container_width=True, type="primary"):
            with st.spinner("Uploading FRO Registration Form..."):
                success, message = upload_fro_reg_form(st.session_state.token, project_id)
                if success:
                    st.success(message)
                    st.toast("FRO Form uploaded successfully!", icon="✅")
                    clear_form_cache(project_id)   # Clear cache for this project
                    st.rerun()
                else:
                    st.error(message)

    with col2:
        if st.button("📤 QCO Reg. Form", disabled=qco_exists, use_container_width=True, type="primary"):
            with st.spinner("Uploading QCO Registration Form..."):
                success, message = upload_qco_reg_form(st.session_state.token, project_id)
                if success:
                    st.success(message)
                    st.toast("QCO Form uploaded successfully!", icon="✅")
                    clear_form_cache(project_id)
                    st.rerun()
                else:
                    st.error(message)

    if fro_exists and qco_exists:
        st.info("Both standard registration forms are already uploaded.")

    st.divider()

    # ====================== Forms List ======================
    st.subheader("All Forms in this Project")

    # Use project-specific cache
    if forms:
        display_forms(forms, project)
    else:
        st.warning("No forms found in this project.")

def form_details_page():
    project = st.session_state.get("selected_project")
    form = st.session_state.get("selected_form")

    if not project or not form:
        st.error("Project or Form not selected.")
        if st.button("← Back to Projects"):
            go_to_projects()
            st.rerun()
        return

    project_id = project['id']
    xml_form_id = form.get("xmlFormId")

    st.title(f"Form Details")
    st.subheader(form.get("name") or form.get("title", "Untitled Form"))
    st.caption(f"Form ID: `{xml_form_id}` | Project: {project.get('name')}")

    col1, _ = st.columns([1, 4])
    with col1:
        if st.button("← Back to Project"):
            go_to_project_details(project)
            st.rerun()

    st.divider()

    # Fetch detailed form info
    form_detail, status = get_form_details(st.session_state.token, project_id, xml_form_id)

    # Display basic info + submission stats
    col_a, col_b, col_c, col_d = st.columns(4)
    with col_a:
        st.metric("Total", status["total"])
    with col_b:
        st.metric("Edited", status["edited"])
    with col_c:
        st.metric("Approved", status["approved"])
    with col_d:
        st.metric("Rejected", status["rejected"])

    st.divider()

    # ====================== QC Form Upload Section ======================
    st.subheader("Upload QC Forms (ACC / BCC / TBC)")
    st.caption("Templates will be copied to `qcforms/` folder with naming: `type-{form_id}.xlsx`")

    # Get all forms in project to check existing QC forms
    all_forms = get_forms_for_project(project_id)
    qc_forms = {
        "acc": get_qc_forms_in_project(all_forms, "acc"),
        "bcc": get_qc_forms_in_project(all_forms, "bcc"),
        "tbc": get_qc_forms_in_project(all_forms, "tbc")
    }

    col1, col2, col3 = st.columns(3)

    with col1:
        if st.button("📤 ACC Form", disabled=bool(qc_forms["acc"]), use_container_width=True, type="primary"):
            success, msg = upload_template_form(st.session_state.token, project_id, 
                                              "acc", xml_form_id, "ACC Form")
            if success:
                st.success(msg)
                st.toast("ACC Form uploaded!", icon="✅")
                clear_form_cache(project_id)
                st.rerun()
            else:
                st.error(msg)
    
    with col2:
        if st.button("📤 BCC Form", disabled=bool(qc_forms["bcc"]), use_container_width=True, type="primary"):
            st.session_state["bcc_modal_open"] = True

    if st.session_state.get("bcc_modal_open"):
        show_question_modal("bcc", project_id, xml_form_id, "BCC Form")

    with col3:
        if st.button("📤 TBC Form", disabled=bool(qc_forms["tbc"]), use_container_width=True, type="primary"):
            st.session_state["tbc_modal_open"] = True

    if st.session_state.get("tbc_modal_open"):
        show_question_modal("tbc", project_id, xml_form_id, "TBC Form")

    st.divider()

    # ====================== Show Uploaded QC Forms ======================
    st.subheader("Uploaded QC Forms for this Form")

    uploaded_qc = []
    for form_type in ["acc", "bcc", "tbc"]:
        for f in qc_forms[form_type]:
            uploaded_qc.append({
                "Type": form_type.upper(),
                "Form Name": f.get("name") or f.get("title"),
                "Form ID": f.get("xmlFormId"),
                "Submissions": f.get("submissions", 0),
                "Version": f.get("version", "—")
            })

    if uploaded_qc:
        st.dataframe(uploaded_qc, use_container_width=True, hide_index=True)
    else:
        st.info("No QC forms (ACC/BCC/TBC) have been uploaded for this form yet.")


# ====================== MAIN APP ==============================

if not st.session_state.token:
    login_page()
else:
    if st.session_state.current_page == "projects":
        projects_page()
    elif st.session_state.current_page == "project_details":
        project_details_page()
    elif st.session_state.current_page == "form_details":
        form_details_page()
    else:
        go_to_projects()
        st.rerun()