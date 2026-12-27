
from __future__ import annotations

import io
import uuid
import hashlib
import secrets
from pathlib import Path

import pandas as pd
import streamlit as st
from supabase import create_client


# ==========================================================
# KYVEX GLOBAL - FOLLOW-UP AUTOMATION PORTAL
# ==========================================================

st.set_page_config(
    page_title="KYVEX Follow-Up Portal",
    page_icon="📨",
    layout="wide"
)

BUCKET_NAME = st.secrets.get(
    "SUPABASE_BUCKET",
    "kyvex-followup-files"
)

NAME_COLUMN = "Name"


st.markdown("""
<style>
.block-container {
    max-width: 1100px;
    padding-top: 2rem;
}
div[data-testid="stMetric"] {
    background: #f5f8fc;
    padding: 14px;
    border-radius: 12px;
}
</style>
""", unsafe_allow_html=True)


# ==========================================================
# SUPABASE CONNECTION
# ==========================================================

@st.cache_resource
def get_supabase():
    supabase_url = st.secrets.get("SUPABASE_URL")
    supabase_key = st.secrets.get("SUPABASE_SECRET_KEY")

    if not supabase_url or not supabase_key:
        raise RuntimeError(
            "Supabase URL or Secret Key is missing from Streamlit Secrets."
        )

    return create_client(supabase_url, supabase_key)


# ==========================================================
# LOGIN
# ==========================================================

def verify_login(username: str, password: str):
    try:
        users = st.secrets["users"]
        record = users.get(username)

        if record and password == record.get("password"):
            return {
                "username": username,
                "role": record.get("role", "user")
            }

    except Exception:
        return None

    return None


def login_screen():
    st.title("KYVEX GLOBAL")
    st.subheader("Follow-Up Automation Portal")
    st.caption("Sign in with your account credentials.")

    with st.form("login_form"):
        username = st.text_input("User ID")
        password = st.text_input("Password", type="password")

        submitted = st.form_submit_button(
            "Login",
            use_container_width=True
        )

    if submitted:
        user = verify_login(username.strip(), password)

        if user:
            st.session_state.user = user
            st.rerun()
        else:
            st.error("Invalid User ID or Password.")

    st.divider()
    st.caption("For account access, contact your website administrator.")


# ==========================================================
# EXCEL VALIDATION
# ==========================================================

def validate_excel(file_data: bytes, sheet_name: str):
    try:
        df = pd.read_excel(
            io.BytesIO(file_data),
            sheet_name=sheet_name
        )

        if df.empty:
            return False, "The selected worksheet is empty.", 0, df

        if NAME_COLUMN not in df.columns:
            return (
                False,
                f"Required column '{NAME_COLUMN}' was not found. "
                f"Available columns: {list(df.columns)}",
                0,
                df
            )

        customer_names = (
            df[NAME_COLUMN]
            .fillna("")
            .astype(str)
            .str.strip()
        )

        total_customers = int(customer_names.ne("").sum())

        if total_customers == 0:
            return False, "No customer names were found.", 0, df

        return True, "Excel file validated successfully.", total_customers, df

    except Exception as exc:
        return False, f"Excel validation failed: {exc}", 0, None


# ==========================================================
# CREATE AUTOMATION JOB
# ==========================================================

def create_job(username, filename, file_data, total_customers):
    supabase = get_supabase()

    job_id = str(uuid.uuid4())
    safe_name = Path(filename).name.replace(" ", "_")

    storage_path = f"incoming/{username}/{job_id}_{safe_name}"

    supabase.storage.from_(BUCKET_NAME).upload(
        path=storage_path,
        file=file_data,
        file_options={
            "content-type":
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            "upsert": "false"
        }
    )

    job_data = {
        "id": job_id,
        "user_id": username,
        "original_filename": filename,
        "input_file_path": storage_path,
        "status": "queued",
        "total_customers": int(total_customers),
        "processed_customers": 0,
        "sent_count": 0,
        "skipped_count": 0,
        "failed_count": 0
    }

    try:
        result = (
            supabase
            .table("automation_jobs")
            .insert(job_data)
            .execute()
        )

        if not result.data:
            raise RuntimeError("The job was not saved in the database.")

        return job_id

    except Exception:
        try:
            supabase.storage.from_(BUCKET_NAME).remove([storage_path])
        except Exception:
            pass

        raise


# ==========================================================
# LOAD USER JOBS
# ==========================================================

def load_jobs(username):
    result = (
        get_supabase()
        .table("automation_jobs")
        .select("*")
        .eq("user_id", username)
        .order("created_at", desc=True)
        .limit(100)
        .execute()
    )

    return result.data or []


# ==========================================================
# ADMIN - DEVICE TOKEN GENERATION
# ==========================================================

def admin_device_manager():
    st.divider()
    st.subheader("Administrator")
    st.markdown("### Generate Windows Helper Device Token")

    st.info(
        "Generate a separate device token for each user's Windows PC. "
        "The database stores only the token hash."
    )

    try:
        configured_users = list(st.secrets["users"].keys())

        if not configured_users:
            st.warning("No website users are configured.")
            return

        selected_user = st.selectbox(
            "Select user account",
            configured_users,
            key="admin_device_user"
        )

        device_name = st.text_input(
            "Device name",
            value=f"{selected_user} Windows PC",
            key="admin_device_name"
        )

        if st.button(
            "Generate Device Token",
            type="primary",
            use_container_width=True
        ):

            if not device_name.strip():
                st.error("Please enter a device name.")

            else:
                # Generate a cryptographically secure 64-character token.
                raw_token = secrets.token_hex(32)

                # Store only SHA-256 hash in Supabase.
                token_hash = hashlib.sha256(
                    raw_token.encode("utf-8")
                ).hexdigest()

                response = (
                    get_supabase()
                    .table("kyvex_devices")
                    .insert({
                        "user_id": selected_user,
                        "token_hash": token_hash,
                        "device_name": device_name.strip(),
                        "active": True
                    })
                    .execute()
                )

                if not response.data:
                    raise RuntimeError("Device registration failed.")

                st.session_state["new_device_token"] = raw_token
                st.session_state["new_device_user"] = selected_user
                st.session_state["new_device_name"] = device_name.strip()

        if st.session_state.get("new_device_token"):

            st.success(
                "Device token generated successfully."
            )

            st.write(
                f"**User:** {st.session_state['new_device_user']}"
            )

            st.write(
                f"**Device:** {st.session_state['new_device_name']}"
            )

            st.warning(
                "Copy this token now. It will be hidden when you close "
                "this message. Never share it publicly or upload it to GitHub."
            )

            st.code(
                st.session_state["new_device_token"],
                language="text"
            )

            st.button(
                "Hide Token",
                on_click=lambda: (
                    st.session_state.pop("new_device_token", None),
                    st.session_state.pop("new_device_user", None),
                    st.session_state.pop("new_device_name", None)
                )
            )

    except Exception as exc:
        st.error(f"Device token generation failed: {exc}")

    st.caption(
        "Each device requires its own token. Do not reuse tokens "
        "between users or computers."
    )


# ==========================================================
# DASHBOARD
# ==========================================================

def dashboard():

    user = st.session_state.user
    username = user["username"]

    left, right = st.columns([4, 1])

    with left:
        st.title("Follow-Up Dashboard")
        st.caption(f"Signed in as **{username}**")

    with right:
        if st.button("Log out", use_container_width=True):
            st.session_state.pop("user", None)
            st.rerun()

    # CONNECTION STATUS

    st.subheader("System Connection")

    try:
        supabase = get_supabase()
        st.success("Supabase connection configured successfully.")

    except Exception as exc:
        st.error(f"Supabase connection error: {exc}")
        st.stop()

    st.divider()

    # EXCEL UPLOAD

    st.subheader("1. Upload Customer Excel")

    uploaded_file = st.file_uploader(
        "Choose your customer Excel file",
        type=["xlsx"],
        key=f"excel_upload_{username}"
    )

    if uploaded_file is not None:

        file_data = uploaded_file.getvalue()

        try:
            workbook = pd.ExcelFile(io.BytesIO(file_data))

            selected_sheet = st.selectbox(
                "Select worksheet",
                workbook.sheet_names,
                key=f"sheet_{username}"
            )

            valid, message, total_customers, df = validate_excel(
                file_data,
                selected_sheet
            )

            if valid:

                st.success(message)
                st.write(f"**File:** {uploaded_file.name}")
                st.write(f"**Customer records:** {total_customers}")

                st.dataframe(
                    df.head(10),
                    use_container_width=True
                )

                st.caption(
                    "Previewing the file does not send any messages."
                )

                st.divider()

                confirm_upload = st.checkbox(
                    "I confirm that this is the correct customer Excel file.",
                    key=f"confirm_{username}"
                )

                if st.button(
                    "Create Automation Job",
                    type="primary",
                    use_container_width=True,
                    disabled=not confirm_upload
                ):

                    try:
                        with st.spinner(
                            "Uploading Excel and creating job..."
                        ):

                            job_id = create_job(
                                username=username,
                                filename=uploaded_file.name,
                                file_data=file_data,
                                total_customers=total_customers
                            )

                        st.success(
                            "Automation job successfully added to the queue."
                        )

                        st.write("**Job ID:**")
                        st.code(job_id)

                        st.info(
                            f"Job status: QUEUED. "
                            f"Total customers: {total_customers}. "
                            "No messages have been sent."
                        )

                        st.rerun()

                    except Exception as exc:
                        st.error(
                            f"Could not create automation job: {exc}"
                        )

            else:
                st.error(message)

        except Exception as exc:
            st.error(f"Could not read Excel file: {exc}")

    # AUTOMATION JOBS

    st.divider()
    st.subheader("2. Automation Jobs")

    if st.button("Refresh Jobs"):
        st.rerun()

    try:
        jobs = load_jobs(username)

        if not jobs:
            st.info("No automation jobs found.")

        else:

            total_jobs = len(jobs)

            queued = sum(
                1 for job in jobs
                if job.get("status") == "queued"
            )

            processing = sum(
                1 for job in jobs
                if job.get("status") == "processing"
            )

            completed = sum(
                1 for job in jobs
                if job.get("status") == "completed"
            )

            failed = sum(
                1 for job in jobs
                if job.get("status") == "failed"
            )

            c1, c2, c3, c4, c5 = st.columns(5)

            c1.metric("Total Jobs", total_jobs)
            c2.metric("Queued", queued)
            c3.metric("Processing", processing)
            c4.metric("Completed", completed)
            c5.metric("Failed", failed)

            st.divider()

            for job in jobs:

                job_id = job.get("id", "")
                status = job.get("status", "unknown")
                filename = job.get("original_filename", "Excel file")

                with st.expander(
                    f"{filename} — {status.upper()}"
                ):

                    st.write(f"**Job ID:** {job_id}")
                    st.write(f"**Status:** {status}")
                    st.write(
                        f"**Created:** {job.get('created_at', 'Not available')}"
                    )

                    total = job.get("total_customers") or 0
                    processed = job.get("processed_customers") or 0
                    sent = job.get("sent_count") or 0
                    skipped = job.get("skipped_count") or 0
                    failed_count = job.get("failed_count") or 0

                    st.write(f"**Total customers:** {total}")
                    st.write(f"**Processed customers:** {processed}")
                    st.write(f"**Sent:** {sent}")
                    st.write(f"**Skipped:** {skipped}")
                    st.write(f"**Failed:** {failed_count}")

                    if total:
                        progress = min(processed / total, 1.0)
                        st.progress(progress)

                    if job.get("error_message"):
                        st.error(job["error_message"])

                    if job.get("result_file_path"):
                        st.info(
                            "A result file is recorded for this job. "
                            "Download functionality will be connected "
                            "in the next integration stage."
                        )

    except Exception as exc:
        st.error(f"Could not load automation jobs: {exc}")

    # ADMIN SECTION

    if user.get("role") == "admin":
        admin_device_manager()

    # AUTOMATION STATUS

    st.divider()

    st.warning(
        "Website upload, login and Supabase job queue are connected. "
        "The Windows Helper and original Playwright bot are not connected "
        "yet. Jobs remain QUEUED until the helper integration is completed. "
        "No automatic sending is active."
    )


# ==========================================================
# APPLICATION ENTRY POINT
# ==========================================================

if "user" not in st.session_state:
    login_screen()
else:
    dashboard()
