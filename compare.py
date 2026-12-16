import streamlit as st
import streamlit.components.v1 as components
from difflib import HtmlDiff, unified_diff
from io import BytesIO
import re
import random
import string
import os
import hashlib
import tempfile
from pathlib import Path
from collections import defaultdict
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# For local folder selection
import tkinter as tk
from tkinter import filedialog


# ---------- Helpers ----------

def is_valid_email(email: str) -> bool:
    pattern = r"^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$"
    return bool(re.match(pattern, email.strip()))


def generate_verification_code(length: int = 6) -> str:
    return "".join(random.choices(string.digits, k=length))


def select_folder():
    """Open a native folder selection dialog (works only when running locally)."""
    root = tk.Tk()
    root.withdraw()  # Hide the main window
    root.wm_attributes('-topmost', 1)  # Bring dialog to front
    folder_path = filedialog.askdirectory(master=root)
    root.destroy()
    return folder_path if folder_path else None


# ---------- Extractors (Single File) ----------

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


# ---------- Folder Comparison Functions ----------

def get_file_hash(filepath, chunk_size=8192):
    sha256 = hashlib.sha256()
    try:
        with open(filepath, "rb") as f:
            while chunk := f.read(chunk_size):
                sha256.update(chunk)
        return sha256.hexdigest()
    except Exception:
        return None


def scan_folder(folder_path):
    folder = Path(folder_path).resolve()
    path_to_hash = {}
    hash_to_paths = defaultdict(list)

    for root, _, files in os.walk(folder):
        for file in files:
            full_path = Path(root) / file
            try:
                rel_path = str(full_path.relative_to(folder)).replace("\\", "/")
                file_hash = get_file_hash(full_path)
                if file_hash:
                    path_to_hash[rel_path] = file_hash
                    hash_to_paths[file_hash].append(rel_path)
            except Exception:
                continue

    return path_to_hash, hash_to_paths


def compare_folders(folder_a, folder_b):
    path_a, hash_a = scan_folder(folder_a)
    path_b, hash_b = scan_folder(folder_b)

    identical = []
    renamed = []
    modified = []
    only_a = []
    only_b = []

    all_paths = set(path_a.keys()) | set(path_b.keys())
    matched_hashes = set()

    for rel_path in sorted(all_paths):
        in_a = rel_path in path_a
        in_b = rel_path in path_b

        if in_a and in_b:
            if path_a[rel_path] == path_b[rel_path]:
                identical.append({"path": rel_path, "hash": path_a[rel_path]})
                matched_hashes.add(path_a[rel_path])
            else:
                modified.append({
                    "path": rel_path,
                    "hash_a": path_a[rel_path],
                    "hash_b": path_b[rel_path]
                })
        elif in_a:
            only_a.append(rel_path)
        elif in_b:
            only_b.append(rel_path)

    common_hashes = set(hash_a.keys()) & set(hash_b.keys())

    for h in common_hashes:
        if h in matched_hashes:
            continue

        paths_in_a = [p for p in hash_a[h] if p not in path_b or path_b.get(p) != h]
        paths_in_b = [p for p in hash_b[h] if p not in path_a or path_a.get(p) != h]

        for pa, pb in zip(paths_in_a, paths_in_b):
            renamed.append({"path_a": pa, "path_b": pb, "hash": h})
            if pa in only_a:
                only_a.remove(pa)
            if pb in only_b:
                only_b.remove(pb)

        if len(paths_in_a) > len(paths_in_b):
            for extra in paths_in_a[len(paths_in_b):]:
                if extra not in only_a:
                    only_a.append(extra)
        elif len(paths_in_b) > len(paths_in_a):
            for extra in paths_in_b[len(paths_in_a):]:
                if extra not in only_b:
                    only_b.append(extra)

    return {
        "identical": identical,
        "renamed": renamed,
        "modified": modified,
        "only_a": sorted(only_a),
        "only_b": sorted(only_b)
    }


def create_excel_report(results, folder_a_name="Folder A", folder_b_name="Folder B"):
    wb = Workbook()

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="2F5496")
    green_fill = PatternFill("solid", fgColor="C6EFCE")
    yellow_fill = PatternFill("solid", fgColor="FFEB9C")
    red_fill = PatternFill("solid", fgColor="FFC7CE")
    blue_fill = PatternFill("solid", fgColor="BDD7EE")

    def style_header(ws):
        for cell in ws[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center")

    def auto_width(ws):
        for column in ws.columns:
            max_length = 0
            column_letter = get_column_letter(column[0].column)
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            ws.column_dimensions[column_letter].width = min(max_length + 2, 80)

    # Summary
    ws = wb.active
    ws.title = "Summary"
    ws.append(["Folder Comparison Report"])
    ws.append([])
    ws.append(["Folder A", folder_a_name])
    ws.append(["Folder B", folder_b_name])
    ws.append([])
    ws.append(["Category", "Count"])
    ws.append(["Identical (same path + content)", len(results["identical"])])
    ws.append(["Renamed / Moved (same content, different name)", len(results["renamed"])])
    ws.append(["Modified (same path, different content)", len(results["modified"])])
    ws.append(["Only in Folder A", len(results["only_a"])])
    ws.append(["Only in Folder B", len(results["only_b"])])

    # Renamed / Moved
    ws = wb.create_sheet("Renamed_Moved")
    ws.append(["Path in Folder A", "Path in Folder B", "Content Hash (SHA-256)"])
    style_header(ws)
    for item in results["renamed"]:
        ws.append([item["path_a"], item["path_b"], item["hash"]])
        for cell in ws[ws.max_row]:
            cell.fill = yellow_fill
    auto_width(ws)

    # Modified
    ws = wb.create_sheet("Modified")
    ws.append(["Path", "Hash in Folder A", "Hash in Folder B"])
    style_header(ws)
    for item in results["modified"]:
        ws.append([item["path"], item["hash_a"], item["hash_b"]])
        for cell in ws[ws.max_row]:
            cell.fill = red_fill
    auto_width(ws)

    # Only in A
    ws = wb.create_sheet("Only_in_A")
    ws.append(["Path in Folder A"])
    style_header(ws)
    for path in results["only_a"]:
        ws.append([path])
        ws.cell(row=ws.max_row, column=1).fill = blue_fill
    auto_width(ws)

    # Only in B
    ws = wb.create_sheet("Only_in_B")
    ws.append(["Path in Folder B"])
    style_header(ws)
    for path in results["only_b"]:
        ws.append([path])
        ws.cell(row=ws.max_row, column=1).fill = green_fill
    auto_width(ws)

    # Identical
    ws = wb.create_sheet("Identical")
    ws.append(["Path", "Content Hash (SHA-256)"])
    style_header(ws)
    for item in results["identical"]:
        ws.append([item["path"], item["hash"]])
    auto_width(ws)

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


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

# Folder paths
if "folder_a" not in st.session_state:
    st.session_state.folder_a = None
if "folder_b" not in st.session_state:
    st.session_state.folder_b = None


# ---------- Streamlit UI ----------
st.set_page_config(
    page_title="File & Folder Comparator",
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
    st.title("📄 File & Folder Comparator")
    st.info("👈 Please login with your email in the sidebar to continue.")
    st.stop()

st.title("📄 File & Folder Comparator")
st.markdown(f"Welcome, **{st.session_state.user_email}**!")

# Mode selection
compare_mode = st.radio(
    "Choose comparison mode",
    ["📄 Single Files", "📁 Folders"],
    horizontal=True
)

# Sidebar settings
with st.sidebar:
    st.markdown("---")
    st.header("Settings")
    if compare_mode == "📄 Single Files":
        view_mode = st.radio(
            "View mode",
            ["Side-by-side (HTML)", "Unified Diff", "Raw Text"],
            index=0
        )
    st.markdown("---")
    st.markdown("### Supported formats")
    st.markdown("""
    **Single Files:**
    - `.docx` (Word)
    - `.xlsx` / `.xlsm` (Excel)
    - `.pdf`
    - Text / Code files

    **Folders:**
    - Select real folders on your computer
    - Detects renamed files by content hash
    """)
    st.markdown("---")
    st.info("Required packages:\n- python-docx\n- openpyxl\n- pypdf")

# ======================
# SINGLE FILE MODE
# ======================
if compare_mode == "📄 Single Files":
    st.markdown("Compare **Word**, **Excel**, **PDF**, **code**, and **text** files side by side.")

    col1, col2 = st.columns(2)

    with col1:
        st.subheader("File 1 (Old / Original)")
        file1 = st.file_uploader("Upload first file", key="file1")

    with col2:
        st.subheader("File 2 (New / Modified)")
        file2 = st.file_uploader("Upload second file", key="file2")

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
                    else:
                        c1, c2 = st.columns(2)
                        with c1:
                            st.subheader(name1)
                            st.text_area("Content", content1, height=500, key="raw1")
                        with c2:
                            st.subheader(name2)
                            st.text_area("Content", content2, height=500, key="raw2")

# ======================
# FOLDER MODE (Direct Folder Selection)
# ======================
else:
    st.markdown("""
    Select two folders on your computer.  
    The tool compares them by **content hash** and detects files that have the **same content but different names**.
    """)

    st.info("⚠️ Folder selection only works when you run this app **locally** on your computer (`streamlit run your_script.py`).")

    col1, col2 = st.columns(2)

    with col1:
        st.subheader("Folder A")
        if st.button("📂 Select Folder A", use_container_width=True):
            folder = select_folder()
            if folder:
                st.session_state.folder_a = folder
                st.rerun()

        if st.session_state.folder_a:
            st.success(f"Selected:\n`{st.session_state.folder_a}`")
        else:
            st.caption("No folder selected yet")

    with col2:
        st.subheader("Folder B")
        if st.button("📂 Select Folder B", use_container_width=True):
            folder = select_folder()
            if folder:
                st.session_state.folder_b = folder
                st.rerun()

        if st.session_state.folder_b:
            st.success(f"Selected:\n`{st.session_state.folder_b}`")
        else:
            st.caption("No folder selected yet")

    st.markdown("---")

    # Clear buttons
    c1, c2, c3 = st.columns([1, 1, 2])
    with c1:
        if st.button("Clear Folder A"):
            st.session_state.folder_a = None
            st.rerun()
    with c2:
        if st.button("Clear Folder B"):
            st.session_state.folder_b = None
            st.rerun()

    if st.button("🔍 Compare Folders", type="primary", use_container_width=True):
        if not st.session_state.folder_a or not st.session_state.folder_b:
            st.warning("Please select **both** folders first.")
        elif not os.path.isdir(st.session_state.folder_a) or not os.path.isdir(st.session_state.folder_b):
            st.error("One or both selected paths are not valid folders.")
        else:
            with st.spinner("Scanning folders and comparing by content hash... This may take a while for large folders."):
                try:
                    results = compare_folders(
                        st.session_state.folder_a,
                        st.session_state.folder_b
                    )

                    st.success("Folder comparison completed!")

                    m1, m2, m3, m4, m5 = st.columns(5)
                    m1.metric("Identical", len(results["identical"]))
                    m2.metric("Renamed / Moved", len(results["renamed"]))
                    m3.metric("Modified", len(results["modified"]))
                    m4.metric("Only in A", len(results["only_a"]))
                    m5.metric("Only in B", len(results["only_b"]))

                    if results["renamed"]:
                        st.subheader("🔄 Renamed / Moved Files (same content, different name)")
                        renamed_data = [
                            {"Folder A Path": r["path_a"], "Folder B Path": r["path_b"]}
                            for r in results["renamed"]
                        ]
                        st.dataframe(renamed_data, use_container_width=True)

                    if results["modified"]:
                        st.subheader("✏️ Modified Files (same path, different content)")
                        modified_data = [{"Path": m["path"]} for m in results["modified"]]
                        st.dataframe(modified_data, use_container_width=True)

                    if results["only_a"]:
                        with st.expander(f"📁 Only in Folder A ({len(results['only_a'])} files)"):
                            st.write(results["only_a"])

                    if results["only_b"]:
                        with st.expander(f"📁 Only in Folder B ({len(results['only_b'])} files)"):
                            st.write(results["only_b"])

                    # Excel download
                    excel_data = create_excel_report(
                        results,
                        folder_a_name=st.session_state.folder_a,
                        folder_b_name=st.session_state.folder_b
                    )

                    st.download_button(
                        label="⬇️ Download Full Excel Report",
                        data=excel_data,
                        file_name="folder_comparison_report.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        type="primary"
                    )

                except Exception as e:
                    st.error(f"Error during folder comparison: {e}")

# Footer
st.markdown("---")
