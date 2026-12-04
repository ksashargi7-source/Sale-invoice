"""Enterprise UI for Sale Matcher — Sales Invoice & Excel Data Auditor."""

from __future__ import annotations

from pathlib import Path
import threading

import pandas as pd
import streamlit as st

from src.config import AppConfig
from src.database import DatabaseStore
from src.excel_processor import read_excel_headers
from src.invoice_matcher import LocalInvoiceRepository
from src.llm_comparator import GeminiInvoiceComparator
from src.ocr_engine import Chandra2OcrEngine
from src.pipeline import run_sale_matching_pipeline

st.set_page_config(
    page_title="Sale Matcher — Invoice Auditor",
    page_icon="🧾",
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
        [data-testid="stSidebar"],
        [data-testid="stSidebarCollapsedControl"] {
            display: none !important;
        }
        [data-testid="InputInstructions"] {
            display: none !important;
        }
        #MainMenu, footer, [data-testid="stAppDeployButton"] {
            display: none !important;
        }
        header[data-testid="stHeader"] {
            background: transparent !important;
        }
        .stApp {
            background: #f1f5f9 !important;
            color: #18181b !important;
        }
        .stApp h1, .stApp h2, .stApp h3, .stApp p, .stApp label,
        [data-testid="stWidgetLabel"] p,
        [data-testid="stMetricLabel"] p,
        [data-testid="stMetricValue"] {
            color: #18181b !important;
        }
        .app-header h1 {
            margin: 0;
            font-size: 1.6rem;
            font-weight: 700;
            letter-spacing: -0.02em;
            color: #ffffff !important;
        }
        .app-header p {
            margin: 0.3rem 0 0 0;
            font-size: 0.92rem;
            color: #d4d4d8 !important;
        }
        .block-container {
            padding-top: 1.75rem;
            padding-bottom: 2.5rem;
            max-width: 1240px;
        }
        .app-header {
            background: linear-gradient(135deg, #18181b 0%, #27272a 100%);
            color: #fafafa;
            padding: 1.35rem 1.65rem;
            border-radius: 12px;
            margin-bottom: 1.25rem;
            border: 1px solid #3f3f46;
            border-bottom: 3px solid #0f766e;
            box-shadow: 0 6px 18px -4px rgba(24, 24, 27, 0.16);
        }
        .login-card {
            background: #ffffff;
            border: 1px solid #e4e4e7;
            border-top: 4px solid #0f766e;
            border-radius: 14px;
            padding: 1.85rem 2rem 1.4rem 2rem;
            box-shadow: 0 12px 28px -6px rgba(24, 24, 27, 0.08);
            margin-top: 2.5rem;
            margin-bottom: 0.75rem;
        }
        .login-title {
            font-size: 1.45rem;
            font-weight: 700;
            color: #18181b;
            margin-bottom: 0.25rem;
        }
        .login-sub {
            font-size: 0.88rem;
            color: #71717a;
            margin-bottom: 0.25rem;
        }
        button[kind="primary"] {
            background: linear-gradient(135deg, #0f766e 0%, #0d9488 100%) !important;
            border: 1px solid #0f766e !important;
            color: #ffffff !important;
            border-radius: 8px !important;
            font-weight: 600 !important;
            transition: all 0.18s ease !important;
            box-shadow: 0 2px 6px rgba(15, 118, 110, 0.2) !important;
        }
        button[kind="primary"]:hover {
            background: linear-gradient(135deg, #115e59 0%, #0f766e 100%) !important;
            transform: translateY(-1px);
            box-shadow: 0 6px 14px rgba(15, 118, 110, 0.25) !important;
        }
        button[kind="secondary"] {
            background-color: #ffffff !important;
            border: 1px solid #d4d4d8 !important;
            color: #18181b !important;
            border-radius: 8px !important;
            font-weight: 600 !important;
            transition: all 0.18s ease !important;
        }
        button[kind="secondary"]:hover {
            border-color: #0f766e !important;
            color: #0f766e !important;
            background-color: #f8fafc !important;
        }
        .stTabs [data-baseweb="tab-list"] {
            gap: 0.5rem;
            border-bottom: 1px solid #d4d4d8;
        }
        .stTabs [data-baseweb="tab"] {
            border-radius: 8px 8px 0 0;
            padding: 0.55rem 1.15rem;
            font-weight: 600;
            color: #52525b;
            transition: all 0.15s ease;
        }
        .stTabs [data-baseweb="tab"]:hover {
            color: #0f766e;
            background-color: rgba(255, 255, 255, 0.7);
        }
        .stTabs [aria-selected="true"] {
            color: #0f766e !important;
            background-color: #ffffff !important;
        }
        [data-testid="stFileUploader"] section {
            background-color: #ffffff;
            border: 1.5px dashed #cbd5e1;
            border-radius: 12px;
            transition: all 0.2s ease;
        }
        [data-testid="stFileUploader"] section:hover {
            border-color: #0f766e;
            background-color: #f8fafc;
            box-shadow: 0 4px 14px rgba(15, 118, 110, 0.08);
        }
        span[data-baseweb="tag"] {
            background-color: #f0fdfa !important;
            color: #115e59 !important;
            border: 1px solid #99f6e4 !important;
            border-radius: 6px !important;
            font-weight: 500 !important;
        }
        span[data-baseweb="tag"] svg {
            fill: #115e59 !important;
        }
        [data-baseweb="input"] > div,
        [data-baseweb="select"] > div {
            background-color: #ffffff !important;
            border-radius: 8px !important;
            transition: border-color 0.15s ease, box-shadow 0.15s ease !important;
        }
        [data-baseweb="input"] > div:focus-within,
        [data-baseweb="select"] > div:focus-within {
            border-color: #0f766e !important;
            box-shadow: 0 0 0 2px rgba(15, 118, 110, 0.15) !important;
        }
        div[data-testid="stMetric"] {
            background: #ffffff;
            border: 1px solid #e4e4e7;
            border-left: 4px solid #0f766e;
            border-radius: 10px;
            padding: 0.9rem 1.05rem;
            box-shadow: 0 2px 6px rgba(24, 24, 27, 0.04);
            transition: transform 0.15s ease, box-shadow 0.15s ease;
        }
        div[data-testid="stMetric"]:hover {
            transform: translateY(-2px);
            box-shadow: 0 6px 14px rgba(24, 24, 27, 0.08);
        }
    </style>
    """,
    unsafe_allow_html=True,
)

config = AppConfig()
if config.database_url:
    try:
        _saved_settings = DatabaseStore(config.database_url).get_settings()
        if _saved_settings.get("gemini_api_key"):
            config.gemini_api_key = _saved_settings["gemini_api_key"]
        if _saved_settings.get("gemini_model"):
            config.gemini_model = _saved_settings["gemini_model"]
        if _saved_settings.get("chandra_ocr_method"):
            config.chandra_ocr_method = _saved_settings["chandra_ocr_method"]
    except Exception:
        pass

if "auth_user" not in st.session_state:
    st.session_state["auth_user"] = None
if "auth_role" not in st.session_state:
    st.session_state["auth_role"] = None
if "sale_audit_job" not in st.session_state:
    st.session_state["sale_audit_job"] = None


def _render_login_gate() -> None:
    """Render a centered enterprise sign-in card."""
    if st.session_state["auth_user"]:
        return

    _, center_col, _ = st.columns([1.2, 1.3, 1.2])
    with center_col:
        st.markdown(
            """
            <div class="login-card">
                <div class="login-title">Sale Matcher</div>
                <div class="login-sub">Sign in to access automated Sales Invoice verification</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        with st.form("login_form", clear_on_submit=False):
            username = st.text_input(
                "Username",
                key="login_username",
                placeholder="Enter your username",
                autocomplete="username",
            )
            password = st.text_input(
                "Password",
                type="password",
                key="login_password",
                placeholder="Enter your password",
                autocomplete="current-password",
            )
            submitted = st.form_submit_button("Sign In", type="primary", width="stretch")

        if submitted:
            if not config.database_url:
                st.error("Database connection (`DATABASE_URL`) is not configured.")
            else:
                try:
                    db_store = DatabaseStore(config.database_url)
                    auth_result = db_store.authenticate_user(username, password)
                    if auth_result is not None:
                        auth_user, auth_role = auth_result
                        role_key = (auth_role or "").strip().lower()
                        if role_key in config.blocked_roles or (
                            config.allowed_roles and role_key not in config.allowed_roles
                        ):
                            st.error(
                                f"Access denied: account '{auth_user}' (role: {auth_role}) "
                                "is not permitted to access Sale Matcher."
                            )
                        else:
                            st.session_state["auth_user"] = auth_user
                            st.session_state["auth_role"] = auth_role
                            st.rerun()
                    else:
                        st.error("Invalid username or password.")
                except Exception as exc:
                    st.error(f"Authentication error: {exc}")

    st.stop()


_render_login_gate()

hdr_left, hdr_right = st.columns([5.2, 1])
with hdr_left:
    st.markdown(
        """
        <div class="app-header">
            <h1>Sale Matcher</h1>
            <p>Automated Sales Register &amp; Tax Invoice Reconciliation</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
with hdr_right:
    st.write("")
    if st.button("Sign Out", width="stretch"):
        st.session_state["auth_user"] = None
        st.session_state["auth_role"] = None
        st.rerun()

is_admin = (st.session_state.get("auth_role") or "").strip().lower() == "admin"
if is_admin:
    tab_audit, tab_files, tab_admin = st.tabs(["Run Audit", "Uploaded Invoices", "Admin Settings"])
else:
    tab_audit, tab_files = st.tabs(["Run Audit", "Uploaded Invoices"])
    tab_admin = None

# ---------------------------------------------------------------------------
# TAB 1: RUN AUDIT (DUAL LOCAL UPLOAD: EXCEL + INVOICE FILES)
# ---------------------------------------------------------------------------
with tab_audit:
    up_left, up_right = st.columns(2)
    with up_left:
        uploaded_excel = st.file_uploader(
            "Step 1 — Upload Sales Excel Workbook (.xlsx)",
            type=["xlsx"],
        )
    with up_right:
        uploaded_invoices = st.file_uploader(
            "Step 2 — Upload Local Sales Invoices (PDF, Images, or .zip)",
            type=["pdf", "png", "jpg", "jpeg", "tif", "tiff", "zip"],
            accept_multiple_files=True,
        )

    if uploaded_excel is not None:
        excel_bytes = uploaded_excel.getvalue()
        headers, sheet_name = read_excel_headers(excel_bytes)

        if not headers:
            st.error("No column headers found in the first row of the uploaded Excel file.")
        else:
            st.success(f"Loaded **{uploaded_excel.name}**")

            col1, col2, col3 = st.columns([1, 1, 2])
            with col1:
                default_inv_idx = next(
                    (i for i, h in enumerate(headers) if "invoice" in h.lower() and ("no" in h.lower() or "num" in h.lower())),
                    0,
                )
                invoice_column = st.selectbox(
                    "Step 3 — Invoice Number (Key)",
                    options=headers,
                    index=default_inv_idx,
                )

            with col2:
                hsn_options = ["(None)"] + [h for h in headers if h != invoice_column]
                default_hsn_idx = next(
                    (i for i, h in enumerate(hsn_options) if "hsn" in h.lower()),
                    0,
                )
                selected_hsn = st.selectbox(
                    "HSN Code (Line-Item Key)",
                    options=hsn_options,
                    index=default_hsn_idx,
                )
                hsn_column = None if selected_hsn == "(None)" else selected_hsn

            with col3:
                remaining_cols = [h for h in headers if h != invoice_column]
                parameter_columns = st.multiselect(
                    "Step 4 — Parameters to Compare (Date, Client, GST No, Material, Qty, Rate)",
                    options=remaining_cols,
                    default=remaining_cols,
                )

            job = st.session_state.get("sale_audit_job")
            is_running = bool(job and job.get("running"))

            run_clicked = st.button(
                "Run Verification Pipeline",
                type="primary",
                disabled=(not parameter_columns) or (not uploaded_invoices) or is_running,
            )

            if not uploaded_invoices:
                st.info("Upload your local Sales Invoice files (PDFs, images, or a `.zip`) to enable verification.")

            if run_clicked:
                if not config.gemini_api_key:
                    st.error("Service configuration error: Gemini API key is not configured.")
                else:
                    file_payloads = [(f.name, f.getvalue()) for f in uploaded_invoices]
                    invoice_repo = LocalInvoiceRepository(
                        uploaded_files=file_payloads,
                        supported_extensions=config.supported_invoice_extensions,
                    )
                    ocr_engine = Chandra2OcrEngine(
                        method=config.chandra_ocr_method,
                        model_id=config.chandra_model_id,
                        gemini_api_key=config.gemini_api_key,
                        gemini_model=config.gemini_model,
                    )
                    comparator = GeminiInvoiceComparator(
                        api_key=config.gemini_api_key,
                        model=config.gemini_model,
                    )

                    job_state: dict[str, object] = {
                        "running": True,
                        "current": 0,
                        "total": 1,
                        "message": "Initializing verification...",
                        "result": None,
                        "error": None,
                        "parameter_columns": list(parameter_columns),
                        "output_name": f"{Path(uploaded_excel.name).stem}_matched.xlsx",
                        "original_filename": uploaded_excel.name,
                    }
                    st.session_state["sale_audit_job"] = job_state

                    def _run_in_background() -> None:
                        try:
                            def on_progress(current: int, total: int, message: str) -> None:
                                job_state["current"] = current
                                job_state["total"] = max(total, 1)
                                job_state["message"] = message

                            res = run_sale_matching_pipeline(
                                excel_bytes=excel_bytes,
                                invoice_column=invoice_column,
                                parameter_columns=list(parameter_columns),
                                invoice_repo=invoice_repo,
                                ocr_engine=ocr_engine,
                                comparator=comparator,
                                hsn_column=hsn_column,
                                sheet_name=sheet_name,
                                comment_author=config.comment_author,
                                progress_callback=on_progress,
                            )
                            job_state["result"] = res

                            if config.database_url:
                                try:
                                    db_store = DatabaseStore(config.database_url)
                                    db_store.save_run(
                                        original_filename=str(job_state["original_filename"]),
                                        output_filename=str(job_state["output_name"]),
                                        total_rows=res.total_rows,
                                        matched_count=res.matched_count,
                                        red_count=res.red_count,
                                        yellow_count=res.yellow_count,
                                        output_excel=res.annotated_excel_bytes,
                                    )
                                except Exception:
                                    pass
                        except Exception as exc:
                            job_state["error"] = str(exc)
                        finally:
                            job_state["running"] = False

                    threading.Thread(target=_run_in_background, daemon=True).start()
                    st.rerun()

    @st.fragment(run_every=1)
    def _render_audit_status_and_results() -> None:
        job = st.session_state.get("sale_audit_job")
        if not job:
            return

        if job.get("running"):
            curr = int(job.get("current", 0))
            tot = max(int(job.get("total", 1)), 1)
            msg = str(job.get("message", "Auditing Sales Invoices..."))
            st.progress(min(curr / tot, 1.0), text=msg)
            st.info("Verification is running in the background. You can safely switch tabs without stopping it.")
            return

        if job.get("error"):
            st.error(f"Verification failed: {job['error']}")
            return

        result = job.get("result")
        if result is None:
            return

        param_cols: list[str] = list(job.get("parameter_columns") or [])
        output_name = str(job.get("output_name") or "sale_matched_output.xlsx")

        st.subheader("Audit Summary")
        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("Total Rows", result.total_rows)
        m2.metric("All Matched (Green)", result.matched_count)
        m3.metric("Discrepancies (Red)", result.red_count)
        m4.metric("Missing Invoice (Yellow)", result.yellow_count)
        m5.metric("Duplicate Invoices (Yellow)", getattr(result, "duplicate_count", 0))

        summary_records = []
        status_lookup: dict[int, dict[str, str]] = {}
        for row_pos, s in enumerate(result.summaries):
            status_lookup[row_pos] = s.parameter_statuses or {}
            rec = {
                "Row": s.row_index,
                "Invoice Number": s.invoice_number,
                "Status": s.overall_status,
                "Matched File": s.invoice_file or "-",
            }
            for p in param_cols:
                rec[p] = (s.parameter_display or {}).get(p, "-")
            rec["Details"] = s.details
            summary_records.append(rec)

        summary_df = pd.DataFrame(summary_records)

        def _style_summary_row(row: pd.Series) -> list[str]:
            styles: list[str] = []
            status = row["Status"]
            row_param_statuses = status_lookup.get(row.name, {})
            for col in row.index:
                if status in ("INVOICE_MISSING", "DUPLICATE_INVOICE"):
                    if col in ("Invoice Number", "Status"):
                        styles.append("background-color: #FFEB9C; color: #000000;")
                    else:
                        styles.append("")
                elif status == "FIXED_MATCHED":
                    styles.append(
                        "background-color: #A7F3D0; color: #064E3B; font-weight: 600; border-top: 2px solid #047857; border-bottom: 2px solid #047857;"
                    )
                elif status == "MATCHED":
                    if col in ("Invoice Number", "Status", *param_cols):
                        styles.append("background-color: #C6EFCE; color: #000000;")
                    else:
                        styles.append("")
                else:
                    if col in param_cols:
                        p_status = row_param_statuses.get(col, "MISSING")
                        if p_status == "MATCH":
                            styles.append("background-color: #C6EFCE; color: #000000;")
                        else:
                            styles.append("background-color: #FFC7CE; color: #000000;")
                    elif col == "Status":
                        styles.append("background-color: #FFC7CE; color: #000000;")
                    else:
                        styles.append("")
            return styles

        styled_df = summary_df.style.apply(_style_summary_row, axis=1)
        st.dataframe(styled_df, width="stretch", hide_index=True)

        unmatched = getattr(result, "unmatched_files", None) or []
        if unmatched:
            with st.expander(f"Uploaded Invoices Not Found in Excel ({len(unmatched)})", expanded=False):
                st.dataframe(
                    pd.DataFrame([{"Invoice File": fn} for fn in unmatched]),
                    width="stretch",
                    hide_index=True,
                )

        st.download_button(
            label="Download Annotated Excel Copy (.xlsx)",
            data=result.annotated_excel_bytes,
            file_name=output_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

    _render_audit_status_and_results()

# ---------------------------------------------------------------------------
# TAB 2: UPLOADED INVOICES
# ---------------------------------------------------------------------------
with tab_files:
    st.subheader("Uploaded Local Sales Invoices")
    if not uploaded_invoices:
        st.info("No invoice files uploaded yet. Upload PDFs, images, or a `.zip` in the **Run Audit** tab.")
    else:
        file_rows = [
            {
                "File Name": f.name,
                "Size (KB)": round(len(f.getvalue()) / 1024, 1),
                "Type": Path(f.name).suffix.upper().lstrip("."),
            }
            for f in uploaded_invoices
        ]
        st.dataframe(pd.DataFrame(file_rows), width="stretch", hide_index=True)

# ---------------------------------------------------------------------------
# TAB 3: ADMIN SETTINGS (INTEGRATIONS & USER MANAGEMENT)
# ---------------------------------------------------------------------------
if tab_admin is not None:
    with tab_admin:
        if not config.database_url:
            st.error("Database connection (`DATABASE_URL`) is not configured.")
        else:
            admin_store = DatabaseStore(config.database_url)
            col_cfg, col_usr = st.columns(2)

            with col_cfg:
                st.subheader("Integration Settings")
                st.caption("Saved in `sale_app_settings` and applied to all Sale Matcher runs.")
                masked_key = (
                    f"{config.gemini_api_key[:6]}...{config.gemini_api_key[-4:]}"
                    if len(config.gemini_api_key) > 10
                    else ("Configured" if config.gemini_api_key else "Not set")
                )
                ocr_options = ["gemini_vision", "pymupdf_fallback", "hf", "vllm", "transformers"]
                ocr_idx = (
                    ocr_options.index(config.chandra_ocr_method)
                    if config.chandra_ocr_method in ocr_options
                    else 0
                )
                with st.form("admin_integration_form", clear_on_submit=False):
                    new_api_key = st.text_input(
                        "Gemini API Key",
                        type="password",
                        placeholder=f"Current: {masked_key} (leave blank to keep)",
                    )
                    new_model = st.text_input(
                        "Gemini Model",
                        value=config.gemini_model,
                    )
                    new_ocr = st.selectbox(
                        "OCR Method",
                        options=ocr_options,
                        index=ocr_idx,
                    )
                    save_cfg = st.form_submit_button("Save Integration Settings", type="primary")

                if save_cfg:
                    updates: dict[str, str] = {
                        "gemini_model": new_model.strip() or config.gemini_model,
                        "chandra_ocr_method": new_ocr,
                    }
                    if new_api_key.strip():
                        updates["gemini_api_key"] = new_api_key.strip()
                    admin_store.set_settings(updates)
                    st.success("Integration settings saved.")
                    st.rerun()

            with col_usr:
                st.subheader("User Management (Shared DB)")
                st.caption("Roles: `sales` / `admin` / `both` can access Sale Matcher; `po` is blocked.")
                role_options = ["sales", "admin", "both", "po", "user"]
                with st.form("admin_user_form", clear_on_submit=True):
                    u_name = st.text_input("Username", placeholder="e.g. sales_user1")
                    u_pass = st.text_input(
                        "Password",
                        type="password",
                        placeholder="Required for new user; optional to update existing",
                    )
                    u_role = st.selectbox("Role", options=role_options, index=0)
                    save_usr = st.form_submit_button("Add / Update User", type="primary")

                if save_usr:
                    if not u_name.strip():
                        st.error("Username is required.")
                    else:
                        try:
                            action = admin_store.upsert_user(
                                u_name.strip(),
                                u_pass if u_pass else None,
                                u_role,
                            )
                            st.success(f"User '{u_name.strip()}' {action} (role: {u_role}).")
                            st.rerun()
                        except ValueError as exc:
                            st.error(str(exc))

            st.divider()
            st.subheader("Existing Users")
            users_list = admin_store.list_users()
            if users_list:
                st.dataframe(
                    pd.DataFrame(
                        [
                            {
                                "Username": uname,
                                "Role": urole,
                                "Created": ucreated.strftime("%Y-%m-%d %H:%M") if ucreated else "",
                            }
                            for uname, urole, ucreated in users_list
                        ]
                    ),
                    width="stretch",
                    hide_index=True,
                )
                deletable = [
                    uname
                    for uname, _, _ in users_list
                    if uname.lower() != (st.session_state.get("auth_user") or "").lower()
                ]
                if deletable:
                    del_col1, del_col2 = st.columns([3, 1])
                    with del_col1:
                        del_user = st.selectbox("Select user to remove", options=deletable)
                    with del_col2:
                        st.write("")
                        if st.button("Remove User", width="stretch"):
                            if admin_store.delete_user(del_user):
                                st.success(f"Removed user '{del_user}'.")
                                st.rerun()
