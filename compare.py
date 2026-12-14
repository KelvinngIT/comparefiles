import streamlit as st
from pypdf import PdfWriter, PdfReader
from datetime import datetime
import re
import random
import string
import io
import zipfile
from typing import List, Dict, Optional

# Optional dependencies
try:
    from reportlab.pdfgen import canvas
    from reportlab.lib.colors import HexColor
    from reportlab.lib.utils import ImageReader
    REPORTLAB_AVAILABLE = True
except ImportError:
    REPORTLAB_AVAILABLE = False

try:
    from PIL import Image as PILImage
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

try:
    import pandas as pd
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    PANDAS_AVAILABLE = True
except ImportError:
    PANDAS_AVAILABLE = False

# ======================
# Page Config
# ======================
st.set_page_config(
    page_title="PDF Tools",
    page_icon="📄",
    layout="centered"
)

# ======================
# Helper Functions
# ======================
def is_valid_email(email: str) -> bool:
    pattern = r"^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$"
    return bool(re.match(pattern, email.strip()))


def merge_pdfs(uploaded_files):
    writer = PdfWriter()
    for uploaded_file in uploaded_files:
        try:
            reader = PdfReader(uploaded_file)
            for page in reader.pages:
                writer.add_page(page)
        except Exception as e:
            st.error(f"Error reading {uploaded_file.name}: {e}")
            return None
    return writer


def extract_pages(pdf_bytes, selected_pages):
    reader = PdfReader(io.BytesIO(pdf_bytes))
    writer = PdfWriter()
    for page_num in selected_pages:
        idx = page_num - 1
        if 0 <= idx < len(reader.pages):
            writer.add_page(reader.pages[idx])
    buffer = io.BytesIO()
    writer.write(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def rotate_pages(pdf_bytes, selected_pages, angle):
    reader = PdfReader(io.BytesIO(pdf_bytes))
    writer = PdfWriter()
    selected_set = set(selected_pages)
    for i, page in enumerate(reader.pages):
        page_num = i + 1
        if page_num in selected_set:
            writer.add_page(page.rotate(angle))
        else:
            writer.add_page(page)
    buffer = io.BytesIO()
    writer.write(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def has_extractable_text(pdf_bytes: bytes, min_chars: int = 30) -> bool:
    try:
        reader = PdfReader(io.BytesIO(pdf_bytes))
        total_text = ""
        for page in reader.pages[:5]:
            text = page.extract_text() or ""
            total_text += text
            if len(total_text.strip()) >= min_chars:
                return True
        return len(total_text.strip()) >= min_chars
    except Exception:
        return False


def pdf_to_word_with_pdf2docx(pdf_bytes: bytes) -> bytes:
    from pdf2docx import Converter
    docx_stream = io.BytesIO()
    cv = Converter(stream=pdf_bytes)
    try:
        cv.convert(docx_stream)
    finally:
        cv.close()
    docx_stream.seek(0)
    return docx_stream.getvalue()


def pdf_to_word_with_ocr(pdf_bytes: bytes, lang: str = "eng") -> bytes:
    import pypdfium2 as pdfium
    import pytesseract
    from docx import Document
    from docx.shared import Pt

    pdf = pdfium.PdfDocument(pdf_bytes)
    doc = Document()
    style = doc.styles["Normal"]
    font = style.font
    font.name = "Arial"
    font.size = Pt(11)

    for i in range(len(pdf)):
        page = pdf[i]
        bitmap = page.render(scale=2.0)
        pil_image = bitmap.to_pil()
        text = pytesseract.image_to_string(pil_image, lang=lang)
        if i > 0:
            doc.add_page_break()
        doc.add_paragraph(f"--- Page {i + 1} ---")
        doc.add_paragraph(text.strip() if text.strip() else "[No text detected on this page]")

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def pdf_to_word(pdf_bytes: bytes, force_ocr: bool = False, ocr_lang: str = "eng") -> bytes:
    try:
        from pdf2docx import Converter
    except ImportError:
        raise ImportError("Missing package: pdf2docx\nPlease install it with: pip install pdf2docx")

    if force_ocr or not has_extractable_text(pdf_bytes):
        try:
            return pdf_to_word_with_ocr(pdf_bytes, lang=ocr_lang)
        except Exception as e:
            raise RuntimeError(f"OCR conversion failed: {e}")
    else:
        return pdf_to_word_with_pdf2docx(pdf_bytes)


def preview_pdf(pdf_bytes: bytes, key: str = "pdf_preview", max_pages: int = 8):
    if not pdf_bytes:
        st.warning("No PDF data to preview.")
        return

    missing = []
    try:
        import pypdfium2 as pdfium
    except ImportError:
        missing.append("pypdfium2")
    try:
        from PIL import Image  # noqa: F401
    except ImportError:
        missing.append("Pillow")

    if missing:
        st.error(f"❌ Missing package(s): {', '.join(missing)}")
        st.code(f"pip install {' '.join(missing)}", language="bash")
        return

    try:
        pdf = pdfium.PdfDocument(pdf_bytes)
        n_pages = len(pdf)
        st.caption(f"📄 Preview — showing {min(n_pages, max_pages)} of {n_pages} page(s)")
        for i in range(min(n_pages, max_pages)):
            page = pdf[i]
            bitmap = page.render(scale=1.5)
            pil_image = bitmap.to_pil()
            st.image(pil_image, caption=f"Page {i + 1}", use_container_width=True)
        if n_pages > max_pages:
            st.info(f"Only the first {max_pages} pages are shown for performance.")
    except Exception as e:
        st.error(f"Could not render PDF preview: {e}")


def preview_and_edit_pdf(pdf_bytes: bytes, key: str = "pdf_edit", max_pages: int = 20):
    if not pdf_bytes:
        st.warning("No PDF data to preview/edit.")
        return None

    try:
        import pypdfium2 as pdfium
        from PIL import Image
    except ImportError as e:
        st.error(f"Missing package: {e}")
        st.code("pip install pypdfium2 Pillow")
        return None

    try:
        pdf = pdfium.PdfDocument(pdf_bytes)
        n_pages = len(pdf)
    except Exception as e:
        st.error(f"Cannot open PDF: {e}")
        return None

    st.caption(f"📄 Preview & Edit — {n_pages} page(s)")
    st.markdown("**1. Select pages to keep**")
    page_options = list(range(1, n_pages + 1))
    selected_pages = st.multiselect(
        "Pages to include in the final PDF (order will be preserved)",
        options=page_options,
        default=page_options,
        key=f"{key}_select_pages"
    )
    if not selected_pages:
        st.warning("Please select at least one page.")
        return None

    st.markdown("**2. Rotate pages (optional)**")
    rotate_choice = st.selectbox(
        "Rotate selected pages by",
        options=[0, 90, 180, 270],
        format_func=lambda x: "No rotation" if x == 0 else f"{x}° clockwise",
        key=f"{key}_rotate"
    )

    st.markdown("**3. Preview of selected pages**")
    cols = st.columns(2)
    for idx, page_num in enumerate(selected_pages[:max_pages]):
        page = pdf[page_num - 1]
        bitmap = page.render(scale=1.3)
        pil_image = bitmap.to_pil()
        if rotate_choice != 0:
            pil_image = pil_image.rotate(-rotate_choice, expand=True)
        with cols[idx % 2]:
            st.image(
                pil_image,
                caption=f"Page {page_num}" + (f" (rotated {rotate_choice}°)" if rotate_choice else ""),
                use_container_width=True
            )
    if len(selected_pages) > max_pages:
        st.info(f"Showing first {max_pages} of {len(selected_pages)} selected pages.")

    st.markdown("---")
    if st.button("✅ Apply edits & create new PDF", type="primary", key=f"{key}_apply"):
        with st.spinner("Building edited PDF..."):
            try:
                reader = PdfReader(io.BytesIO(pdf_bytes))
                writer = PdfWriter()
                for page_num in selected_pages:
                    page = reader.pages[page_num - 1]
                    if rotate_choice != 0:
                        page = page.rotate(rotate_choice)
                    writer.add_page(page)
                buffer = io.BytesIO()
                writer.write(buffer)
                buffer.seek(0)
                edited_bytes = buffer.getvalue()
                st.success(
                    f"✅ Edited PDF created! "
                    f"{len(selected_pages)} page(s)"
                    + (f", rotated {rotate_choice}°" if rotate_choice else "")
                )
                return edited_bytes
            except Exception as e:
                st.error(f"Failed to create edited PDF: {e}")
                return None
    return None


def create_text_overlay(page_width, page_height, text, x, y, font_size, color_hex, opacity=1.0):
    packet = io.BytesIO()
    c = canvas.Canvas(packet, pagesize=(page_width, page_height))
    try:
        color = HexColor(color_hex)
    except Exception:
        color = HexColor("#000000")
    c.setFillColor(color, alpha=opacity)
    c.setFont("Helvetica", font_size)
    c.drawString(x, y, text)
    c.save()
    packet.seek(0)
    return PdfReader(packet)


def create_image_overlay(page_width, page_height, image_bytes, x, y, width, height, opacity=1.0):
    packet = io.BytesIO()
    c = canvas.Canvas(packet, pagesize=(page_width, page_height))
    img = PILImage.open(io.BytesIO(image_bytes))
    if img.mode in ("RGBA", "P"):
        img = img.convert("RGB")
    img_buffer = io.BytesIO()
    img.save(img_buffer, format="PNG")
    img_buffer.seek(0)
    img_reader = ImageReader(img_buffer)
    c.setFillAlpha(opacity)
    c.drawImage(img_reader, x, y, width=width, height=height, mask='auto')
    c.save()
    packet.seek(0)
    return PdfReader(packet)


def add_overlay_to_pdf(pdf_bytes: bytes, pages_to_modify: list, overlay_reader):
    reader = PdfReader(io.BytesIO(pdf_bytes))
    writer = PdfWriter()
    selected_set = set(pages_to_modify)
    for i, page in enumerate(reader.pages):
        page_num = i + 1
        if page_num in selected_set:
            overlay_page = overlay_reader.pages[0]
            page.merge_page(overlay_page)
        writer.add_page(page)
    buffer = io.BytesIO()
    writer.write(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def pdf_to_images(pdf_bytes: bytes, dpi: int = 150, image_format: str = "PNG"):
    try:
        import pypdfium2 as pdfium
    except ImportError:
        raise ImportError("Missing package: pypdfium2\nInstall with: pip install pypdfium2")

    pdf = pdfium.PdfDocument(pdf_bytes)
    results = []
    scale = dpi / 72.0

    for i in range(len(pdf)):
        page = pdf[i]
        bitmap = page.render(scale=scale)
        pil_image = bitmap.to_pil()

        img_buffer = io.BytesIO()
        if image_format.upper() in ("JPEG", "JPG"):
            if pil_image.mode in ("RGBA", "P"):
                pil_image = pil_image.convert("RGB")
            pil_image.save(img_buffer, format="JPEG", quality=92)
            ext = "jpg"
        else:
            pil_image.save(img_buffer, format="PNG")
            ext = "png"

        img_buffer.seek(0)
        results.append({
            "page": i + 1,
            "bytes": img_buffer.getvalue(),
            "pil": pil_image,
            "ext": ext
        })
    return results


# ======================
# Bank Statement helpers
# ======================
def extract_text_from_pdf(pdf_bytes: bytes, force_ocr: bool = False, ocr_lang: str = "eng") -> str:
    if force_ocr or not has_extractable_text(pdf_bytes):
        try:
            import pypdfium2 as pdfium
            import pytesseract
            pdf = pdfium.PdfDocument(pdf_bytes)
            pages_text = []
            for i in range(len(pdf)):
                page = pdf[i]
                bitmap = page.render(scale=2.0)
                pil_image = bitmap.to_pil()
                text = pytesseract.image_to_string(pil_image, lang=ocr_lang)
                pages_text.append(f"--- Page {i + 1} ---\n{text.strip()}")
            return "\n\n".join(pages_text)
        except Exception as e:
            raise RuntimeError(f"OCR failed: {e}")
    else:
        reader = PdfReader(io.BytesIO(pdf_bytes))
        pages_text = []
        for i, page in enumerate(reader.pages):
            text = page.extract_text() or ""
            pages_text.append(f"--- Page {i + 1} ---\n{text.strip()}")
        return "\n\n".join(pages_text)


def parse_amount(s: str) -> Optional[float]:
    if not s:
        return None
    s = s.strip().replace(",", "").replace(" ", "")
    s = re.sub(r"[^\d.\-]", "", s)
    try:
        return float(s) if s else None
    except ValueError:
        return None


def try_parse_bank_statement(text: str) -> List[Dict]:
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    transactions = []

    date_patterns = [
        r"(\d{1,2}[/\-\.]\d{1,2}[/\-\.]\d{2,4})",
        r"(\d{1,2}\s+[A-Za-z]{3,9}\s+\d{2,4})",
        r"(\d{4}[/\-\.]\d{1,2}[/\-\.]\d{1,2})",
    ]
    date_re = re.compile("|".join(date_patterns))
    amount_re = re.compile(r"[-+]?\d{1,3}(?:,\d{3})*(?:\.\d{1,2})?|\d+\.\d{1,2}")

    for line in lines:
        lower = line.lower()
        if any(kw in lower for kw in [
            "opening balance", "closing balance", "page ", "statement period",
            "account number", "customer name", "total", "balance brought",
            "balance carried", "date description", "transaction"
        ]):
            continue

        date_match = date_re.search(line)
        if not date_match:
            continue

        date_str = date_match.group(0)
        rest = line[date_match.end():].strip()

        amounts = amount_re.findall(rest)
        amounts = [a for a in amounts if parse_amount(a) is not None]

        if not amounts:
            transactions.append({
                "Date": date_str,
                "Period": "",
                "Description": rest,
                "DR Amount": None,
                "CR Amount": None,
                "Balance": None,
            })
            continue

        balance = parse_amount(amounts[-1]) if len(amounts) >= 1 else None
        dr = None
        cr = None

        if len(amounts) >= 2:
            desc_lower = rest.lower()
            first_amt = parse_amount(amounts[0])
            second_amt = parse_amount(amounts[1]) if len(amounts) > 1 else None

            if any(w in desc_lower for w in ["debit", "withdrawal", "payment", "dr ", "charge"]):
                dr = first_amt
            elif any(w in desc_lower for w in ["credit", "deposit", "salary", "cr ", "transfer in"]):
                cr = first_amt
            else:
                dr = first_amt
                if second_amt is not None and len(amounts) > 2:
                    cr = second_amt

        desc = rest
        for a in amounts:
            desc = desc.replace(a, " ", 1)
        desc = re.sub(r"\s+", " ", desc).strip(" -|")

        transactions.append({
            "Date": date_str,
            "Period": "",
            "Description": desc,
            "DR Amount": dr,
            "CR Amount": cr,
            "Balance": balance,
        })

    return transactions


def create_bank_statement_excel(
    rows: List[Dict],
    bank: str = "",
    company_name: str = "",
    statement_date: str = ""
) -> bytes:
    if not PANDAS_AVAILABLE:
        raise ImportError("pandas and openpyxl are required. Install with: pip install pandas openpyxl")

    data = []
    for r in rows:
        data.append({
            "Date": r.get("Date", ""),
            "Period": r.get("Period", ""),
            "Description": r.get("Description", ""),
            "DR Amount": r.get("DR Amount"),
            "CR Amount": r.get("CR Amount"),
            "Balance": r.get("Balance"),
            "Bank": bank,
            "Company name": company_name,
            "statement date": statement_date,
        })

    df = pd.DataFrame(data, columns=[
        "Date", "Period", "Description", "DR Amount", "CR Amount",
        "Balance", "Bank", "Company name", "statement date"
    ])

    wb = Workbook()
    ws = wb.active
    ws.title = "Bank Statement"

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    headers = list(df.columns)
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align
        cell.border = thin_border

    for row_idx, row in enumerate(df.itertuples(index=False), 2):
        for col_idx, value in enumerate(row, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=value)
            cell.border = thin_border
            if col_idx in (4, 5, 6):
                cell.number_format = '#,##0.00'
                cell.alignment = Alignment(horizontal="right")
            else:
                cell.alignment = Alignment(vertical="center", wrap_text=True)

    col_widths = {
        "A": 14, "B": 12, "C": 45, "D": 14, "E": 14,
        "F": 14, "G": 16, "H": 22, "I": 16,
    }
    for col, width in col_widths.items():
        ws.column_dimensions[col].width = width

    ws.freeze_panes = "A2"

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


# ======================
# Session State Init
# ======================
if "logged_in" not in st.session_state:
    st.session_state.logged_in = False
if "user_email" not in st.session_state:
    st.session_state.user_email = None
if "merged_pdf" not in st.session_state:
    st.session_state.merged_pdf = None
if "single_pdf_bytes" not in st.session_state:
    st.session_state.single_pdf_bytes = None
if "single_pdf_name" not in st.session_state:
    st.session_state.single_pdf_name = None
if "total_pages" not in st.session_state:
    st.session_state.total_pages = 0
if "converted_docx" not in st.session_state:
    st.session_state.converted_docx = None
if "extracted_text" not in st.session_state:
    st.session_state.extracted_text = None
if "overlay_result" not in st.session_state:
    st.session_state.overlay_result = None
if "pdf_images" not in st.session_state:
    st.session_state.pdf_images = None
if "pdf_images_name" not in st.session_state:
    st.session_state.pdf_images_name = None
if "bank_stmt_text" not in st.session_state:
    st.session_state.bank_stmt_text = None
if "bank_stmt_rows" not in st.session_state:
    st.session_state.bank_stmt_rows = None
if "bank_stmt_excel" not in st.session_state:
    st.session_state.bank_stmt_excel = None


# ======================
# Sidebar - Login + Support
# ======================
st.sidebar.header("🔐 Login")

if not st.session_state.logged_in:
    with st.sidebar.form("login_form"):
        email = st.text_input("Email address", placeholder="you@example.com")
        password = st.text_input("Password", type="password", placeholder="Enter password")
        login_btn = st.form_submit_button("Login", use_container_width=True, type="primary")

        if login_btn:
            email = email.strip().lower()
            if not email:
                st.error("Please enter your email.")
            elif not is_valid_email(email):
                st.error("Please enter a valid email address.")
            elif not password:
                st.error("Please enter your password.")
            # Demo authentication – accept any valid email + the demo password
            elif password != "pdftools2024":
                st.error("Incorrect password. (Demo password: `pdftools2024`)")
            else:
                st.session_state.logged_in = True
                st.session_state.user_email = email
                st.success("Login successful!")
                st.rerun()

    st.sidebar.info(
        "**Demo credentials**\n\n"
        "Any valid email + password:\n"
        "`pdftools2024`"
    )
else:
    st.sidebar.success(f"Logged in as:\n**{st.session_state.user_email}**")
    if st.sidebar.button("Logout", use_container_width=True):
        # Clear everything
        for key in list(st.session_state.keys()):
            del st.session_state[key]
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
    st.title("📄 PDF Tools")
    st.info("👈 Please login with your email and password in the sidebar to continue.")
    st.stop()

st.title("📄 PDF Tools")
st.markdown(f"Welcome, **{st.session_state.user_email}**!")

tab1, tab2, tab3, tab4, tab5, tab6, tab7 = st.tabs([
    "🔗 Combine Multiple PDFs",
    "📄 Select Pages & Download",
    "🔄 Rotate Pages",
    "📝 PDF to Word",
    "✏️ Add Text / Image",
    "🖼️ PDF to Images",
    "🏦 Bank Statement → Excel"
])

# =====================================================
# TAB 1: Combine Multiple PDFs
# =====================================================
with tab1:
    st.subheader("Combine Multiple PDFs into One")
    st.markdown("Upload several PDF files → Merge them → Download the combined file")
    uploaded_files = st.file_uploader(
        "Choose one or more PDF files",
        type=["pdf"],
        accept_multiple_files=True,
        key="multi_uploader"
    )
    if uploaded_files:
        st.success(f"✅ {len(uploaded_files)} file(s) uploaded")
        st.markdown("**Files in merge order:**")
        for i, f in enumerate(uploaded_files, 1):
            st.write(f"{i}. `{f.name}` ({f.size / 1024:.1f} KB)")
        st.markdown("---")
        if st.button("🔗 Combine All PDFs", type="primary", use_container_width=True, key="merge_btn"):
            with st.spinner("Merging PDFs..."):
                writer = merge_pdfs(uploaded_files)
                if writer is not None:
                    buffer = io.BytesIO()
                    writer.write(buffer)
                    buffer.seek(0)
                    st.session_state.merged_pdf = buffer.getvalue()
                    st.success(f"✅ Successfully combined {len(uploaded_files)} PDFs!")
                else:
                    st.error("Failed to merge PDFs.")
    if st.session_state.merged_pdf is not None:
        st.markdown("---")
        st.subheader("Download Combined PDF")
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        default_name = f"combined_{timestamp}.pdf"
        custom_name = st.text_input(
            "Custom file name (optional)",
            value=default_name,
            key="merge_custom_name"
        )
        if not custom_name.lower().endswith(".pdf"):
            custom_name += ".pdf"
        st.download_button(
            label="📥 Download Combined PDF",
            data=st.session_state.merged_pdf,
            file_name=custom_name,
            mime="application/pdf",
            use_container_width=True,
            type="primary",
            key="download_merged"
        )
        st.caption(f"File size: {len(st.session_state.merged_pdf) / 1024:.1f} KB")
        with st.expander("👁️ Preview & Edit Combined PDF", expanded=False):
            edited = preview_and_edit_pdf(st.session_state.merged_pdf, key="merged_edit")
            if edited is not None:
                st.session_state.merged_pdf = edited
                st.rerun()

# =====================================================
# TAB 2: Select Pages & Download
# =====================================================
with tab2:
    st.subheader("Select Pages from PDF & Download")
    st.markdown("Upload a PDF → Choose which pages you want → Download with your own file name")
    single_file = st.file_uploader(
        "Upload a PDF file",
        type=["pdf"],
        accept_multiple_files=False,
        key="single_uploader"
    )
    if single_file is not None:
        pdf_bytes = single_file.read()
        st.session_state.single_pdf_bytes = pdf_bytes
        st.session_state.single_pdf_name = single_file.name
        try:
            reader = PdfReader(io.BytesIO(pdf_bytes))
            total_pages = len(reader.pages)
            st.session_state.total_pages = total_pages
        except Exception as e:
            st.error(f"Cannot read this PDF: {e}")
            st.stop()
        st.success(f"✅ Uploaded: **{single_file.name}**")
        st.info(f"This PDF has **{total_pages}** page(s)")
        with st.expander("👁️ Preview & Edit Uploaded PDF", expanded=False):
            edited = preview_and_edit_pdf(pdf_bytes, key="single_edit")
            if edited is not None:
                st.session_state.single_pdf_bytes = edited
                st.session_state.total_pages = len(PdfReader(io.BytesIO(edited)).pages)
                st.rerun()
        st.markdown("---")
        st.subheader("1️⃣ Select Pages")
        selection_mode = st.radio(
            "How do you want to select pages?",
            options=["Select specific pages", "Select page range", "Download all pages"],
            horizontal=True,
            key="select_mode"
        )
        selected_pages = []
        if selection_mode == "Select specific pages":
            page_options = list(range(1, total_pages + 1))
            selected_pages = st.multiselect(
                "Choose pages (you can select multiple)",
                options=page_options,
                default=[1] if total_pages >= 1 else [],
                key="select_multiselect"
            )
        elif selection_mode == "Select page range":
            col1, col2 = st.columns(2)
            with col1:
                start_page = st.number_input(
                    "From page", min_value=1, max_value=total_pages, value=1, key="select_start"
                )
            with col2:
                end_page = st.number_input(
                    "To page", min_value=1, max_value=total_pages, value=total_pages, key="select_end"
                )
            if start_page > end_page:
                st.warning("Start page cannot be greater than end page.")
            else:
                selected_pages = list(range(start_page, end_page + 1))
                st.write(f"Selected pages: **{start_page} to {end_page}** ({len(selected_pages)} pages)")
        else:
            selected_pages = list(range(1, total_pages + 1))
            st.write(f"All **{total_pages}** pages will be included.")
        st.markdown("---")
        st.subheader("2️⃣ Download Selected Pages")
        if selected_pages:
            original_name = single_file.name
            if original_name.lower().endswith(".pdf"):
                original_name = original_name[:-4]
            custom_filename = st.text_input(
                "Enter your preferred file name",
                value=f"{original_name}_selected",
                key="single_custom_name"
            )
            custom_filename = custom_filename.strip()
            if not custom_filename:
                custom_filename = "selected_pages"
            if not custom_filename.lower().endswith(".pdf"):
                custom_filename += ".pdf"
            try:
                with st.spinner("Preparing your PDF..."):
                    extracted_pdf = extract_pages(pdf_bytes, selected_pages)
                st.download_button(
                    label="📥 Download Selected Pages",
                    data=extracted_pdf,
                    file_name=custom_filename,
                    mime="application/pdf",
                    use_container_width=True,
                    type="primary",
                    key="download_selected"
                )
                st.success(f"Ready to download **{len(selected_pages)}** page(s)")
                st.caption(f"File name: **{custom_filename}**")
                st.caption(f"File size: {len(extracted_pdf) / 1024:.1f} KB")
                with st.expander("👁️ Preview Selected Pages", expanded=False):
                    preview_pdf(extracted_pdf, key="selected_preview")
            except Exception as e:
                st.error(f"Error preparing PDF: {e}")
        else:
            st.warning("Please select at least one page.")

# =====================================================
# TAB 3: Rotate Pages
# =====================================================
with tab3:
    st.subheader("Rotate Pages in PDF")
    st.markdown("Upload a PDF → Select pages → Choose rotation angle → Download the rotated file")
    rotate_file = st.file_uploader(
        "Upload a PDF file to rotate",
        type=["pdf"],
        accept_multiple_files=False,
        key="rotate_uploader"
    )
    if rotate_file is not None:
        rotate_pdf_bytes = rotate_file.read()
        try:
            reader = PdfReader(io.BytesIO(rotate_pdf_bytes))
            total_pages = len(reader.pages)
        except Exception as e:
            st.error(f"Cannot read this PDF: {e}")
            st.stop()
        st.success(f"✅ Uploaded: **{rotate_file.name}**")
        st.info(f"This PDF has **{total_pages}** page(s)")
        with st.expander("👁️ Preview & Edit Uploaded PDF", expanded=False):
            edited = preview_and_edit_pdf(rotate_pdf_bytes, key="rotate_edit")
            if edited is not None:
                st.download_button(
                    "📥 Download Edited PDF",
                    data=edited,
                    file_name="edited.pdf",
                    mime="application/pdf",
                    key="download_edited_rotate"
                )
        st.markdown("---")
        st.subheader("1️⃣ Select Pages to Rotate")
        rotate_mode = st.radio(
            "How do you want to select pages?",
            options=["Select specific pages", "Select page range", "Rotate all pages"],
            horizontal=True,
            key="rotate_mode"
        )
        pages_to_rotate = []
        if rotate_mode == "Select specific pages":
            page_options = list(range(1, total_pages + 1))
            pages_to_rotate = st.multiselect(
                "Choose pages to rotate",
                options=page_options,
                default=[1] if total_pages >= 1 else [],
                key="rotate_multiselect"
            )
        elif rotate_mode == "Select page range":
            col1, col2 = st.columns(2)
            with col1:
                start_page = st.number_input(
                    "From page", min_value=1, max_value=total_pages, value=1, key="rotate_start"
                )
            with col2:
                end_page = st.number_input(
                    "To page", min_value=1, max_value=total_pages, value=total_pages, key="rotate_end"
                )
            if start_page > end_page:
                st.warning("Start page cannot be greater than end page.")
            else:
                pages_to_rotate = list(range(start_page, end_page + 1))
                st.write(f"Pages to rotate: **{start_page} to {end_page}** ({len(pages_to_rotate)} pages)")
        else:
            pages_to_rotate = list(range(1, total_pages + 1))
            st.write(f"All **{total_pages}** pages will be rotated.")
        st.markdown("---")
        st.subheader("2️⃣ Choose Rotation Angle")
        angle = st.selectbox(
            "Rotate clockwise by",
            options=[90, 180, 270],
            format_func=lambda x: f"{x}° clockwise",
            key="rotate_angle"
        )
        st.markdown("---")
        st.subheader("3️⃣ Download Rotated PDF")
        if pages_to_rotate:
            original_name = rotate_file.name
            if original_name.lower().endswith(".pdf"):
                original_name = original_name[:-4]
            custom_filename = st.text_input(
                "Enter your preferred file name",
                value=f"{original_name}_rotated_{angle}",
                key="rotate_custom_name"
            )
            custom_filename = custom_filename.strip()
            if not custom_filename:
                custom_filename = f"rotated_{angle}"
            if not custom_filename.lower().endswith(".pdf"):
                custom_filename += ".pdf"
            try:
                with st.spinner("Rotating pages..."):
                    rotated_pdf = rotate_pages(rotate_pdf_bytes, pages_to_rotate, angle)
                st.download_button(
                    label="📥 Download Rotated PDF",
                    data=rotated_pdf,
                    file_name=custom_filename,
                    mime="application/pdf",
                    use_container_width=True,
                    type="primary",
                    key="download_rotated"
                )
                st.success(
                    f"Ready! **{len(pages_to_rotate)}** page(s) rotated by **{angle}°** clockwise"
                )
                st.caption(f"File name: **{custom_filename}**")
                st.caption(f"File size: {len(rotated_pdf) / 1024:.1f} KB")
                with st.expander("👁️ Preview Rotated PDF", expanded=False):
                    preview_pdf(rotated_pdf, key="rotated_preview")
            except Exception as e:
                st.error(f"Error rotating PDF: {e}")
        else:
            st.warning("Please select at least one page to rotate.")

# =====================================================
# TAB 4: PDF to Word
# =====================================================
with tab4:
    st.subheader("Convert PDF to Word (.docx)")
    st.markdown(
        "Upload a PDF → Convert it → **Edit the text** → Download editable Word file"
    )
    pdf_to_word_file = st.file_uploader(
        "Upload a PDF file to convert",
        type=["pdf"],
        accept_multiple_files=False,
        key="pdf2word_uploader"
    )
    if pdf_to_word_file is not None:
        pdf_bytes = pdf_to_word_file.read()
        st.success(f"✅ Uploaded: **{pdf_to_word_file.name}**")
        st.caption(f"File size: {len(pdf_bytes) / 1024:.1f} KB")
        is_scanned = not has_extractable_text(pdf_bytes)
        if is_scanned:
            st.warning(
                "⚠️ This looks like a **scanned / image-only PDF**. "
                "OCR will be used to extract real editable text."
            )
        else:
            st.info("✅ This PDF already contains selectable text.")
        with st.expander("👁️ Preview PDF", expanded=False):
            preview_pdf(pdf_bytes, key="pdf2word_preview")
        st.markdown("---")
        col1, col2 = st.columns(2)
        with col1:
            force_ocr = st.checkbox(
                "Force OCR (even if text is present)",
                value=False
            )
        with col2:
            ocr_lang = st.selectbox(
                "OCR Language",
                options=["eng", "chi_sim", "chi_tra", "jpn", "kor", "fra", "deu", "spa"],
                index=0
            )
        if st.button("📝 Convert / Extract Text", type="primary", use_container_width=True, key="convert_btn"):
            with st.spinner(
                "Extracting text... "
                + ("(using OCR – this may take longer)" if (force_ocr or is_scanned) else "")
            ):
                try:
                    if force_ocr or is_scanned:
                        import pypdfium2 as pdfium
                        import pytesseract
                        pdf = pdfium.PdfDocument(pdf_bytes)
                        all_text = []
                        for i in range(len(pdf)):
                            page = pdf[i]
                            bitmap = page.render(scale=2.0)
                            pil_image = bitmap.to_pil()
                            text = pytesseract.image_to_string(pil_image, lang=ocr_lang)
                            all_text.append(f"--- Page {i + 1} ---\n{text.strip()}")
                        extracted_text = "\n\n".join(all_text)
                    else:
                        reader = PdfReader(io.BytesIO(pdf_bytes))
                        pages_text = []
                        for i, page in enumerate(reader.pages):
                            text = page.extract_text() or ""
                            pages_text.append(f"--- Page {i + 1} ---\n{text.strip()}")
                        extracted_text = "\n\n".join(pages_text)
                    st.session_state.extracted_text = extracted_text
                    st.session_state.converted_docx = None
                    st.success("✅ Text extracted! You can now edit it below.")
                except Exception as e:
                    st.error(f"Extraction failed: {e}")
        if st.session_state.extracted_text:
            st.markdown("---")
            st.subheader("✏️ Edit the extracted text")
            edited_text = st.text_area(
                "You can freely edit the text below before generating the Word file:",
                value=st.session_state.extracted_text,
                height=400,
                key="edit_text_area"
            )
            st.session_state.extracted_text = edited_text
            if st.button("📄 Generate Word from edited text", type="primary", use_container_width=True):
                from docx import Document
                from docx.shared import Pt
                doc = Document()
                style = doc.styles["Normal"]
                font = style.font
                font.name = "Arial"
                font.size = Pt(11)
                pages = edited_text.split("--- Page ")
                for i, page_content in enumerate(pages):
                    if not page_content.strip():
                        continue
                    if i > 0:
                        doc.add_page_break()
                    content = page_content
                    if "---" in content[:30]:
                        content = content.split("---", 1)[-1].lstrip()
                    doc.add_paragraph(content.strip())
                buffer = io.BytesIO()
                doc.save(buffer)
                buffer.seek(0)
                st.session_state.converted_docx = buffer.getvalue()
                st.success("✅ Word document generated from your edited text!")
        if st.session_state.converted_docx is not None:
            st.markdown("---")
            st.subheader("Download Word File")
            original_name = pdf_to_word_file.name
            if original_name.lower().endswith(".pdf"):
                original_name = original_name[:-4]
            custom_name = st.text_input(
                "Custom file name (optional)",
                value=f"{original_name}.docx",
                key="docx_custom_name"
            )
            if not custom_name.lower().endswith(".docx"):
                custom_name += ".docx"
            st.download_button(
                label="📥 Download Word Document",
                data=st.session_state.converted_docx,
                file_name=custom_name,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
                type="primary",
                key="download_docx"
            )
            st.caption(f"File size: {len(st.session_state.converted_docx) / 1024:.1f} KB")

# =====================================================
# TAB 5: Add Text / Image
# =====================================================
with tab5:
    st.subheader("Add Text or Image to PDF")
    if not REPORTLAB_AVAILABLE:
        st.error("Missing required package: **reportlab**")
        st.code("pip install reportlab", language="bash")
        st.stop()
    if not PIL_AVAILABLE:
        st.error("Missing required package: **Pillow**")
        st.code("pip install Pillow", language="bash")
        st.stop()

    st.markdown("Upload a PDF → Choose text or image → Position it → Apply to selected pages → Download")
    overlay_file = st.file_uploader(
        "Upload a PDF file",
        type=["pdf"],
        accept_multiple_files=False,
        key="overlay_uploader"
    )
    if overlay_file is not None:
        overlay_pdf_bytes = overlay_file.read()
        try:
            reader = PdfReader(io.BytesIO(overlay_pdf_bytes))
            total_pages = len(reader.pages)
            first_page = reader.pages[0]
            page_width = float(first_page.mediabox.width)
            page_height = float(first_page.mediabox.height)
        except Exception as e:
            st.error(f"Cannot read this PDF: {e}")
            st.stop()
        st.success(f"✅ Uploaded: **{overlay_file.name}**")
        st.info(f"This PDF has **{total_pages}** page(s) • Page size: {page_width:.0f} × {page_height:.0f} pts")
        with st.expander("👁️ Preview original PDF", expanded=False):
            preview_pdf(overlay_pdf_bytes, key="overlay_original_preview")
        st.markdown("---")
        st.subheader("1️⃣ Choose what to add")
        add_type = st.radio(
            "Add",
            options=["Text", "Image"],
            horizontal=True,
            key="add_type"
        )
        st.markdown("---")
        st.subheader("2️⃣ Select pages")
        page_mode = st.radio(
            "Apply to",
            options=["Specific pages", "Page range", "All pages"],
            horizontal=True,
            key="overlay_page_mode"
        )
        pages_to_modify = []
        if page_mode == "Specific pages":
            pages_to_modify = st.multiselect(
                "Select pages",
                options=list(range(1, total_pages + 1)),
                default=[1],
                key="overlay_pages_multi"
            )
        elif page_mode == "Page range":
            col1, col2 = st.columns(2)
            with col1:
                start_p = st.number_input("From page", 1, total_pages, 1, key="overlay_start")
            with col2:
                end_p = st.number_input("To page", 1, total_pages, total_pages, key="overlay_end")
            if start_p <= end_p:
                pages_to_modify = list(range(start_p, end_p + 1))
                st.write(f"Pages: **{start_p} – {end_p}** ({len(pages_to_modify)} pages)")
            else:
                st.warning("Start page cannot be greater than end page.")
        else:
            pages_to_modify = list(range(1, total_pages + 1))
            st.write(f"All **{total_pages}** pages will be modified.")
        st.markdown("---")
        st.subheader("3️⃣ Configure overlay")
        if add_type == "Text":
            text_content = st.text_input("Text to add", value="Confidential", key="overlay_text")
            col1, col2, col3 = st.columns(3)
            with col1:
                font_size = st.number_input("Font size", min_value=8, max_value=120, value=24, key="font_size")
            with col2:
                text_color = st.color_picker("Text color", value="#FF0000", key="text_color")
            with col3:
                opacity = st.slider("Opacity", 0.1, 1.0, 0.7, 0.05, key="text_opacity")
            st.markdown("**Position** (from bottom-left corner, in points)")
            if "text_x" not in st.session_state:
                st.session_state.text_x = 50.0
            if "text_y" not in st.session_state:
                st.session_state.text_y = page_height - 50
            st.caption("Quick positions:")
            pcols = st.columns(4)
            if pcols[0].button("Top-Left", key="tl"):
                st.session_state.text_x = 50.0
                st.session_state.text_y = page_height - 50
                st.rerun()
            if pcols[1].button("Top-Right", key="tr"):
                st.session_state.text_x = max(50.0, page_width - 200)
                st.session_state.text_y = page_height - 50
                st.rerun()
            if pcols[2].button("Bottom-Left", key="bl"):
                st.session_state.text_x = 50.0
                st.session_state.text_y = 30.0
                st.rerun()
            if pcols[3].button("Center", key="ct"):
                st.session_state.text_x = page_width / 2 - 50
                st.session_state.text_y = page_height / 2
                st.rerun()
            colx, coly = st.columns(2)
            with colx:
                pos_x = st.number_input("X position", key="text_x")
            with coly:
                pos_y = st.number_input("Y position", key="text_y")
        else:
            image_file = st.file_uploader(
                "Upload image (PNG / JPG)",
                type=["png", "jpg", "jpeg"],
                key="overlay_image"
            )
            if image_file:
                img_bytes = image_file.read()
                img = PILImage.open(io.BytesIO(img_bytes))
                st.image(img, caption="Uploaded image", width=200)
                col1, col2 = st.columns(2)
                with col1:
                    img_width = st.number_input("Image width (pts)", min_value=20.0, value=150.0, key="img_w")
                with col2:
                    keep_ratio = st.checkbox("Keep aspect ratio", value=True, key="keep_ratio")
                    if keep_ratio:
                        aspect = img.height / img.width
                        img_height = img_width * aspect
                        st.write(f"Height will be: **{img_height:.1f}** pts")
                    else:
                        img_height = st.number_input("Image height (pts)", min_value=20.0, value=100.0, key="img_h")
                opacity = st.slider("Opacity", 0.1, 1.0, 0.8, 0.05, key="img_opacity")
                st.markdown("**Position** (from bottom-left corner)")
                if "img_x" not in st.session_state:
                    st.session_state.img_x = 50.0
                if "img_y" not in st.session_state:
                    st.session_state.img_y = page_height - 180
                final_h = img_height if keep_ratio else img_height
                st.caption("Quick positions:")
                pcols = st.columns(4)
                if pcols[0].button("Top-Left", key="img_tl"):
                    st.session_state.img_x = 50.0
                    st.session_state.img_y = page_height - final_h - 20
                    st.rerun()
                if pcols[1].button("Top-Right", key="img_tr"):
                    st.session_state.img_x = page_width - img_width - 20
                    st.session_state.img_y = page_height - final_h - 20
                    st.rerun()
                if pcols[2].button("Bottom-Right", key="img_br"):
                    st.session_state.img_x = page_width - img_width - 20
                    st.session_state.img_y = 20.0
                    st.rerun()
                if pcols[3].button("Center", key="img_ct"):
                    st.session_state.img_x = (page_width - img_width) / 2
                    st.session_state.img_y = (page_height - final_h) / 2
                    st.rerun()
                colx, coly = st.columns(2)
                with colx:
                    pos_x = st.number_input("X position", key="img_x")
                with coly:
                    pos_y = st.number_input("Y position", key="img_y")
        st.markdown("---")
        st.subheader("4️⃣ Apply & Download")
        if pages_to_modify:
            can_proceed = True
            if add_type == "Text" and not text_content.strip():
                st.warning("Please enter some text.")
                can_proceed = False
            if add_type == "Image" and (image_file is None):
                st.warning("Please upload an image.")
                can_proceed = False
            if can_proceed and st.button("✨ Apply Overlay", type="primary", use_container_width=True, key="apply_overlay"):
                with st.spinner("Adding overlay to PDF..."):
                    try:
                        if add_type == "Text":
                            overlay = create_text_overlay(
                                page_width, page_height,
                                text_content, pos_x, pos_y,
                                font_size, text_color, opacity
                            )
                        else:
                            if keep_ratio:
                                aspect = img.height / img.width
                                final_height = img_width * aspect
                            else:
                                final_height = img_height
                            overlay = create_image_overlay(
                                page_width, page_height,
                                img_bytes, pos_x, pos_y,
                                img_width, final_height, opacity
                            )
                        result_bytes = add_overlay_to_pdf(
                            overlay_pdf_bytes, pages_to_modify, overlay
                        )
                        st.session_state.overlay_result = result_bytes
                        st.success(f"✅ Overlay applied to {len(pages_to_modify)} page(s)!")
                    except Exception as e:
                        st.error(f"Failed to apply overlay: {e}")
            if st.session_state.overlay_result is not None:
                st.markdown("---")
                original_name = overlay_file.name
                if original_name.lower().endswith(".pdf"):
                    original_name = original_name[:-4]
                custom_name = st.text_input(
                    "Download file name",
                    value=f"{original_name}_with_overlay.pdf",
                    key="overlay_filename"
                )
                if not custom_name.lower().endswith(".pdf"):
                    custom_name += ".pdf"
                st.download_button(
                    label="📥 Download PDF with Overlay",
                    data=st.session_state.overlay_result,
                    file_name=custom_name,
                    mime="application/pdf",
                    use_container_width=True,
                    type="primary",
                    key="download_overlay"
                )
                st.caption(f"File size: {len(st.session_state.overlay_result) / 1024:.1f} KB")
                with st.expander("👁️ Preview result", expanded=True):
                    preview_pdf(st.session_state.overlay_result, key="overlay_result_preview", max_pages=6)
        else:
            st.warning("Please select at least one page.")

# =====================================================
# TAB 6: PDF to Images
# =====================================================
with tab6:
    st.subheader("Convert PDF Pages to Images")
    st.markdown("Upload a PDF → Convert pages to high-quality **PNG / JPEG** images → Download individually or as ZIP")

    pdf_img_file = st.file_uploader(
        "Upload a PDF file",
        type=["pdf"],
        accept_multiple_files=False,
        key="pdf_to_img_uploader"
    )

    if pdf_img_file is not None:
        pdf_bytes = pdf_img_file.read()

        try:
            reader = PdfReader(io.BytesIO(pdf_bytes))
            total_pages = len(reader.pages)
        except Exception as e:
            st.error(f"Cannot read this PDF: {e}")
            st.stop()

        st.success(f"✅ Uploaded: **{pdf_img_file.name}**")
        st.info(f"This PDF has **{total_pages}** page(s)")

        st.markdown("---")
        st.subheader("1️⃣ Settings")

        col1, col2, col3 = st.columns(3)
        with col1:
            dpi = st.select_slider(
                "Image Quality (DPI)",
                options=[72, 100, 150, 200, 250, 300],
                value=150,
                help="Higher DPI = better quality but larger file size"
            )
        with col2:
            img_format = st.selectbox(
                "Image Format",
                options=["PNG", "JPEG"],
                index=0
            )
        with col3:
            page_mode = st.radio(
                "Pages to convert",
                options=["All pages", "Select pages"],
                horizontal=True,
                key="img_page_mode"
            )

        selected_pages = list(range(1, total_pages + 1))
        if page_mode == "Select pages":
            selected_pages = st.multiselect(
                "Choose pages",
                options=list(range(1, total_pages + 1)),
                default=list(range(1, min(6, total_pages + 1))),
                key="img_selected_pages"
            )

        st.markdown("---")
        st.subheader("2️⃣ Convert")

        if st.button("🖼️ Convert PDF to Images", type="primary", use_container_width=True, key="convert_to_img_btn"):
            if not selected_pages:
                st.warning("Please select at least one page.")
            else:
                with st.spinner(f"Converting {len(selected_pages)} page(s) at {dpi} DPI..."):
                    try:
                        all_images = pdf_to_images(pdf_bytes, dpi=dpi, image_format=img_format)
                        images = [img for img in all_images if img["page"] in selected_pages]
                        st.session_state.pdf_images = images
                        st.session_state.pdf_images_name = pdf_img_file.name
                        st.success(f"✅ Successfully converted **{len(images)}** page(s)!")
                    except Exception as e:
                        st.error(f"Conversion failed: {e}")

        if st.session_state.pdf_images:
            images = st.session_state.pdf_images
            original_name = st.session_state.pdf_images_name
            if original_name.lower().endswith(".pdf"):
                original_name = original_name[:-4]

            st.markdown("---")
            st.subheader("3️⃣ Download Images")

            st.markdown("**Preview & Download individual pages:**")
            cols = st.columns(3)
            for idx, img in enumerate(images):
                with cols[idx % 3]:
                    st.image(img["pil"], caption=f"Page {img['page']}", use_container_width=True)
                    st.download_button(
                        label=f"📥 Page {img['page']}",
                        data=img["bytes"],
                        file_name=f"{original_name}_page_{img['page']:02d}.{img['ext']}",
                        mime=f"image/{img['ext']}",
                        key=f"dl_img_{img['page']}_{idx}"
                    )

            st.markdown("---")
            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                for img in images:
                    zf.writestr(
                        f"{original_name}_page_{img['page']:02d}.{img['ext']}",
                        img["bytes"]
                    )
            zip_buffer.seek(0)

            st.download_button(
                label="📦 Download All Pages as ZIP",
                data=zip_buffer.getvalue(),
                file_name=f"{original_name}_images.zip",
                mime="application/zip",
                use_container_width=True,
                type="primary",
                key="download_zip_images"
            )

# =====================================================
# TAB 7: Bank Statement → Excel
# =====================================================
with tab7:
    st.subheader("🏦 Convert Bank Statement PDF to Excel")
    st.markdown(
        "Upload a bank statement PDF → Extract transactions → Edit the table → "
        "Download an Excel file that matches the template columns:\n\n"
        "`Date | Period | Description | DR Amount | CR Amount | Balance | Bank | Company name | statement date`"
    )

    if not PANDAS_AVAILABLE:
        st.error("Missing required packages: **pandas** and **openpyxl**")
        st.code("pip install pandas openpyxl", language="bash")
        st.stop()

    bank_file = st.file_uploader(
        "Upload Bank Statement PDF",
        type=["pdf"],
        accept_multiple_files=False,
        key="bank_stmt_uploader"
    )

    if bank_file is not None:
        pdf_bytes = bank_file.read()
        st.success(f"✅ Uploaded: **{bank_file.name}** ({len(pdf_bytes)/1024:.1f} KB)")

        is_scanned = not has_extractable_text(pdf_bytes)
        if is_scanned:
            st.warning("⚠️ This appears to be a scanned / image-only PDF. OCR will be used.")
        else:
            st.info("✅ Text layer detected.")

        with st.expander("👁️ Preview PDF", expanded=False):
            preview_pdf(pdf_bytes, key="bank_preview", max_pages=6)

        st.markdown("---")
        st.subheader("1️⃣ Extraction Settings")

        col1, col2 = st.columns(2)
        with col1:
            force_ocr = st.checkbox("Force OCR", value=is_scanned, key="bank_force_ocr")
        with col2:
            ocr_lang = st.selectbox(
                "OCR Language",
                options=["eng", "chi_sim", "chi_tra", "jpn", "kor", "fra", "deu", "spa"],
                index=0,
                key="bank_ocr_lang"
            )

        if st.button("🔍 Extract Text & Parse Transactions", type="primary", use_container_width=True):
            with st.spinner("Extracting text and parsing transactions..."):
                try:
                    text = extract_text_from_pdf(pdf_bytes, force_ocr=force_ocr, ocr_lang=ocr_lang)
                    st.session_state.bank_stmt_text = text
                    rows = try_parse_bank_statement(text)
                    st.session_state.bank_stmt_rows = rows
                    st.session_state.bank_stmt_excel = None
                    st.success(f"✅ Extracted text and found **{len(rows)}** potential transaction(s).")
                except Exception as e:
                    st.error(f"Extraction failed: {e}")

        if st.session_state.bank_stmt_text:
            with st.expander("📄 View extracted text (for debugging)", expanded=False):
                st.text_area("Raw text", value=st.session_state.bank_stmt_text, height=300, key="raw_bank_text")

        if st.session_state.bank_stmt_rows is not None:
            st.markdown("---")
            st.subheader("2️⃣ Review & Edit Transactions")

            st.info(
                "The parser uses heuristics and may miss or mis-classify some rows. "
                "Please review and correct the table below before exporting."
            )

            df = pd.DataFrame(st.session_state.bank_stmt_rows)
            for col in ["Date", "Period", "Description", "DR Amount", "CR Amount", "Balance"]:
                if col not in df.columns:
                    df[col] = None

            edited_df = st.data_editor(
                df[["Date", "Period", "Description", "DR Amount", "CR Amount", "Balance"]],
                num_rows="dynamic",
                use_container_width=True,
                key="bank_editor",
                column_config={
                    "DR Amount": st.column_config.NumberColumn("DR Amount", format="%.2f"),
                    "CR Amount": st.column_config.NumberColumn("CR Amount", format="%.2f"),
                    "Balance": st.column_config.NumberColumn("Balance", format="%.2f"),
                }
            )

            st.markdown("---")
            st.subheader("3️⃣ Meta Information")

            col_a, col_b, col_c = st.columns(3)
            with col_a:
                bank_name = st.text_input("Bank", value="", placeholder="e.g. HSBC, Chase, DBS", key="meta_bank")
            with col_b:
                company_name = st.text_input("Company name", value="", placeholder="Account holder / company", key="meta_company")
            with col_c:
                stmt_date = st.text_input("Statement date", value="", placeholder="e.g. 2024-11-30", key="meta_stmt_date")

            st.markdown("---")
            st.subheader("4️⃣ Export to Excel")

            if st.button("📊 Generate Excel File", type="primary", use_container_width=True):
                with st.spinner("Creating Excel..."):
                    try:
                        rows = edited_df.to_dict(orient="records")
                        excel_bytes = create_bank_statement_excel(
                            rows=rows,
                            bank=bank_name.strip(),
                            company_name=company_name.strip(),
                            statement_date=stmt_date.strip()
                        )
                        st.session_state.bank_stmt_excel = excel_bytes
                        st.success("✅ Excel file ready!")
                    except Exception as e:
                        st.error(f"Failed to create Excel: {e}")

            if st.session_state.bank_stmt_excel is not None:
                original_name = bank_file.name
                if original_name.lower().endswith(".pdf"):
                    original_name = original_name[:-4]
                default_xlsx = f"{original_name}_bank_statement.xlsx"

                custom_xlsx = st.text_input(
                    "Excel file name",
                    value=default_xlsx,
                    key="bank_xlsx_name"
                )
                if not custom_xlsx.lower().endswith(".xlsx"):
                    custom_xlsx += ".xlsx"

                st.download_button(
                    label="📥 Download Excel Bank Statement",
                    data=st.session_state.bank_stmt_excel,
                    file_name=custom_xlsx,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    type="primary",
                    key="download_bank_excel"
                )
                st.caption(f"File size: {len(st.session_state.bank_stmt_excel) / 1024:.1f} KB")
                st.caption("Columns: Date • Period • Description • DR Amount • CR Amount • Balance • Bank • Company name • statement date")
