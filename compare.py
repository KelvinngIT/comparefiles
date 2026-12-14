import streamlit as st
import streamlit.components.v1 as components
from difflib import HtmlDiff, unified_diff
from io import BytesIO
import re
import random
import string


# ---------- Helpers ----------

def is_valid_email(email: str) -> bool:
    pattern = r"^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$"
    return bool(re.match(pattern, email.strip()))


def generate_verification_code(length: int = 6) -> str:
    return "".join(random.choices(string.digits, k=length))


# ---------- Extractors ----------

def extract_text_file(file) -> str:
    try:
        return file.getvalue().decode("utf-8", errors="replace")
    except Exception as e:
        return f"[Error reading text file: {e}]"


def extract_docx(file) -> str:
    try:
        from docx import Document
        doc = Document(BytesIO(file.getvalue()))
        paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                row_text = " | ".join(cell.text.strip() for cell in row.cells)
                if row_text.strip():
                    paragraphs.append(row_text)
        return "\n".join(paragraphs)
    except ImportError:
        return "[Error: python-docx is not installed. Add it to requirements.txt]"
    except Exception as e:
        return f"[Error reading Word file: {e}]"


def extract_xlsx(file) -> str:
    try:
        from openpyxl import load_workbook
        wb = load_workbook(BytesIO(file.getvalue()), data_only=True)
        lines = []
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            lines.append(f"=== Sheet: {sheet_name} ===")
            for row in ws.iter_rows(values_only=True):
                row_vals = [str(cell) if cell is not None else "" for cell in row]
                if any(str(v).strip() for v in row_vals):
                    lines.append("\t".join(row_vals))
            lines.append("")
        return "\n".join(lines)
    except ImportError:
        return "[Error: openpyxl is not installed. Add it to requirements.txt]"
    except Exception as e:
        return f"[Error reading Excel file: {e}]"


def extract_pdf(file) -> str:
    try:
        from pypdf import PdfReader
        reader = PdfReader(BytesIO(file.getvalue()))
        pages = []
        for i, page in enumerate(reader.pages, 1):
            text = page.extract_text() or ""
            if text.strip():
                pages.append(f"--- Page {i} ---\n{text}")
        return "\n\n".join(pages)
    except ImportError:
        return "[Error: pypdf is not installed. Add it to requirements.txt]"
    except Exception as e:
        return f"[Error reading PDF: {e}]"


def get_content(file) -> str:
    name = file.name.lower()
    if name.endswith(".docx"):
        return extract_docx(file)
    elif name.endswith((".xlsx", ".xlsm")):
        return extract_xlsx(file)
    elif name.endswith(".pdf"):
        return extract_pdf(file)
    else:
        return extract_text_file(file)


# ---------- Diff helpers ----------

def make_html_diff(text1: str, text2: str, name1: str, name2: str) -> str:
    """Return only the HTML table (cleaner than full page)"""
    html_diff = HtmlDiff(wrapcolumn=80)
    table = html_diff.make_table(
        text1.splitlines(),
        text2.splitlines(),
        fromdesc=name1,
        todesc=name2,
        context=True,
        numlines=3
    )

    style = """
    <style>
        table.diff {
            font-family: Consolas, Monaco, monospace;
            font-size: 13px;
            width: 100%;
            border-collapse: collapse;
        }
        .diff_header { background-color: #e0e0e0; }
        td.diff_header { text-align: right; padding: 2px 8px; }
        .diff_next { background-color: #c0c0c0; }
        .diff_add { background-color: #aaffaa; }
        .diff_chg { background-color: #ffff77; }
        .diff_sub { background-color: #ffaaaa; }
        td { padding: 2px 6px; vertical-align: top; }
    </style>
    """
    return style + table


def make_unified_diff(text1: str, text2: str, name1: str, name2: str) -> str:
    diff = unified_diff(
        text1.splitlines(keepends=True),
        text2.splitlines(keepends=True),
        fromfile=name1,
        tofile=name2,
        n=3
    )
    return "".join(diff)


# ---------- Session State ----------
if "logged_in" not in st.session_state:
    st.session_state.logged_in = False
if "user_email" not in st.session_state:
    st.session_state.user_email = None
if "verification_code" not in st.session_state:
    st.session_state.verification_code = None
if "pending_email" not in st.session_state:
    st.session_state.pending_email = None
if "code_sent" not in st.session_state:
    st.session_state.code_sent = False


# ---------- Streamlit UI ----------
st.set_page_config(
    page_title="File Comparator",
    page_icon="📄",
    layout="wide"
)

# ======================
# Sidebar - Login + Support
# ======================
st.sidebar.header("🔐 Login with Email")

if not st.session_state.logged_in:
    if not st.session_state.code_sent:
        with st.sidebar.form("email_form"):
            email = st.text_input("Email address", placeholder="you@example.com")
            send_btn = st.form_submit_button(
                "Send One-Time Password", use_container_width=True, type="primary"
            )
            if send_btn:
                email = email.strip().lower()
                if not email:
                    st.error("Please enter your email.")
                elif not is_valid_email(email):
                    st.error("Please enter a valid email address.")
                else:
                    code = generate_verification_code()
                    st.session_state.verification_code = code
                    st.session_state.pending_email = email
                    st.session_state.code_sent = True
                    st.rerun()
    else:
        st.sidebar.info(f"OTP sent to:\n**{st.session_state.pending_email}**")
        st.sidebar.warning(f"🧪 Demo OTP: **{st.session_state.verification_code}**")

        with st.sidebar.form("verify_form"):
            user_code = st.text_input("Enter 6-digit One-Time Password", max_chars=6)
            col1, col2 = st.columns(2)
            with col1:
                verify_btn = st.form_submit_button(
                    "Verify & Login", use_container_width=True, type="primary"
                )
            with col2:
                back_btn = st.form_submit_button("← Back", use_container_width=True)

            if back_btn:
                st.session_state.code_sent = False
                st.session_state.verification_code = None
                st.session_state.pending_email = None
                st.rerun()

            if verify_btn:
                if user_code.strip() == st.session_state.verification_code:
                    st.session_state.logged_in = True
                    st.session_state.user_email = st.session_state.pending_email
                    st.session_state.code_sent = False
                    st.session_state.verification_code = None
                    st.session_state.pending_email = None
                    st.success("Login successful!")
                    st.rerun()
                else:
                    st.error("Incorrect OTP. Please try again.")
else:
    st.sidebar.success(f"Logged in as:\n**{st.session_state.user_email}**")
    if st.sidebar.button("Logout", use_container_width=True):
        st.session_state.logged_in = False
        st.session_state.user_email = None
        st.session_state.verification_code = None
        st.session_state.pending_email = None
        st.session_state.code_sent = False
        st.rerun()

# Support the Writer
st.sidebar.markdown("---")
st.sidebar.subheader("💖 Support the Writer")
st.sidebar.markdown("If this tool helped you, consider buying me a coffee!")
st.sidebar.markdown(
    '''
    <a href="https://www.buymeacoffee.com/itmasterngw" target="_blank">
        <img src="https://cdn.buymeacoffee.com/buttons/v2/default-yellow.png"
             alt="Buy Me A Coffee"
             style="height: 60px !important; width: 217px !important;">
    </a>
    ''',
    unsafe_allow_html=True
)
st.sidebar.caption("Thank you for your support! ☕")

# ======================
# Main App
# ======================
if not st.session_state.logged_in:
    st.title("📄 File Comparator")
    st.info("👈 Please login with your email in the sidebar to continue.")
    st.stop()

st.title("📄 File Comparator")
st.markdown(f"Welcome, **{st.session_state.user_email}**!")
st.markdown("Compare **Word**, **Excel**, **PDF**, **code**, and **text** files side by side.")

# Sidebar settings (only shown when logged in)
with st.sidebar:
    st.markdown("---")
    st.header("Settings")
    view_mode = st.radio(
        "View mode",
        ["Side-by-side (HTML)", "Unified Diff", "Raw Text"],
        index=0
    )
    st.markdown("---")
    st.markdown("### Supported formats")
    st.markdown("""
    - `.docx` (Word)
    - `.xlsx` / `.xlsm` (Excel)
    - `.pdf`
    - `.txt`, `.py`, `.js`, `.java`, `.cpp`, `.md`, etc.
    """)
    st.markdown("---")
    st.info("Make sure these packages are in requirements.txt:\n- python-docx\n- openpyxl\n- pypdf")

# Main area
col1, col2 = st.columns(2)

with col1:
    st.subheader("File 1 (Old / Original)")
    file1 = st.file_uploader("Upload first file", key="file1")

with col2:
    st.subheader("File 2 (New / Modified)")
    file2 = st.file_uploader("Upload second file", key="file2")

# Compare button
if st.button("🔍 Compare Files", type="primary", use_container_width=True):
    if not file1 or not file2:
        st.warning("Please upload **both** files.")
    else:
        with st.spinner("Extracting content and generating diff..."):
            content1 = get_content(file1)
            content2 = get_content(file2)

            name1 = file1.name
            name2 = file2.name

            st.success(f"Compared: **{name1}**  ↔  **{name2}**")

            lines1 = len(content1.splitlines())
            lines2 = len(content2.splitlines())
            st.caption(f"File 1: {lines1} lines  |  File 2: {lines2} lines")

            # Check for extraction errors
            if content1.startswith("[Error") or content2.startswith("[Error"):
                st.error("One or both files could not be read properly.")
                st.code(content1 if content1.startswith("[Error") else content2)
            elif content1 == content2:
                st.balloons()
                st.success("✅ The two files are identical!")
            else:
                st.info("Differences found ↓")

                if view_mode == "Side-by-side (HTML)":
                    html = make_html_diff(content1, content2, name1, name2)

                    # Display the HTML table
                    components.html(html, height=700, scrolling=True)

                    st.download_button(
                        label="⬇️ Download HTML Report",
                        data=html,
                        file_name="diff_report.html",
                        mime="text/html"
                    )

                elif view_mode == "Unified Diff":
                    diff_text = make_unified_diff(content1, content2, name1, name2)
                    st.code(diff_text, language="diff")

                    st.download_button(
                        label="⬇️ Download Diff",
                        data=diff_text,
                        file_name="diff.txt",
                        mime="text/plain"
                    )

                else:  # Raw Text
                    c1, c2 = st.columns(2)
                    with c1:
                        st.subheader(name1)
                        st.text_area("Content", content1, height=500, key="raw1")
                    with c2:
                        st.subheader(name2)
                        st.text_area("Content", content2, height=500, key="raw2")

# Footer
st.markdown("---")
