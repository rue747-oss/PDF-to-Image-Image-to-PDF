import base64
import hmac
import io
import os
import re
import urllib.request
import zipfile
from docx import Document
from docx.shared import Pt
import fitz  # PyMuPDF
from openai import OpenAI
from PIL import Image
import streamlit as st

st.set_page_config(
    page_title="จัดการ PDF และรูปภาพ",
    page_icon="📄",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# ==============================================================================
# 📱 Custom CSS สำหรับปรับแต่งหน้าตาให้ใช้งานบนจอมือถือได้สะดวกขึ้น (Mobile-Friendly UI)
# ==============================================================================
st.markdown(
    """
    <style>
    .block-container {
        padding-top: 1.2rem !important;
        padding-bottom: 2rem !important;
        padding-left: 1rem !important;
        padding-right: 1rem !important;
    }

    h1 {
        font-size: 1.55rem !important;
        line-height: 1.3 !important;
        margin-bottom: 0.5rem !important;
    }
    h2, h3 {
        font-size: 1.2rem !important;
        line-height: 1.35 !important;
    }

    .stButton > button, .stDownloadButton > button {
        width: 100% !important;
        min-height: 48px !important;
        font-size: 1rem !important;
        font-weight: 600 !important;
        border-radius: 10px !important;
        margin-top: 0.25rem !important;
        margin-bottom: 0.25rem !important;
    }

    .stTabs [data-baseweb="tab-list"] {
        gap: 6px;
    }
    .stTabs [data-baseweb="tab"] {
        flex: 1;
        justify-content: center;
        padding: 10px 8px !important;
        font-size: 0.95rem !important;
        font-weight: 600 !important;
        border-radius: 8px 8px 0 0 !important;
    }

    [data-testid="stFileUploader"] section {
        padding: 1rem !important;
        border-radius: 12px !important;
    }

    @media (max-width: 640px) {
        [data-testid="column"] {
            width: 100% !important;
            flex: 1 1 100% !important;
            min-width: 100% !important;
        }
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# ==============================================================================
# 🔒 ระบบตรวจสอบรหัสผ่านเข้าใช้งานเว็บแอป (App Password Protection)
# ==============================================================================
def get_app_password():
    try:
        if "APP_PASSWORD" in st.secrets:
            val = str(st.secrets["APP_PASSWORD"]).strip()
            if val:
                return val
    except Exception:
        pass
    return os.environ.get("APP_PASSWORD", "").strip()


def check_password():
    """ตรวจสอบรหัสผ่านก่อนเข้าถึงหน้าใช้งานหลัก (หากไม่ได้ตั้ง APP_PASSWORD ไว้จะเปิดให้เข้าทันที)"""
    expected_password = get_app_password()
    if not expected_password:
        return True

    if st.session_state.get("password_correct", False):
        return True

    st.title("🔒 เข้าสู่ระบบ")
    st.caption("กรุณากรอกรหัสผ่านเพื่อเข้าใช้งานแอปแปลงไฟล์ PDF ⇄ รูปภาพ")

    with st.form("login_form"):
        entered_pw = st.text_input("รหัสผ่านเข้าใช้งาน", type="password")
        submitted = st.form_submit_button("🔓 เข้าสู่ระบบ", type="primary")

        if submitted:
            if hmac.compare_digest(entered_pw, expected_password):
                st.session_state["password_correct"] = True
                st.rerun()
            else:
                st.error("❌ รหัสผ่านไม่ถูกต้อง กรุณาลองใหม่อีกครั้ง")

    return False


if not check_password():
    st.stop()


# ==============================================================================
# 🔑 ระบบดึง Typhoon API Key อัตโนมัติ (ซ่อนช่องกรอกหากตั้งค่าไว้แล้ว)
# ==============================================================================
def get_saved_api_key():
    try:
        if "TYPHOON_API_KEY" in st.secrets:
            val = str(st.secrets["TYPHOON_API_KEY"]).strip()
            if val:
                return val
    except Exception:
        pass
    return os.environ.get("TYPHOON_API_KEY", "").strip()


if "img_uploader_key" not in st.session_state:
    st.session_state["img_uploader_key"] = 0


def clear_uploaded_images():
    st.session_state["img_uploader_key"] += 1


st.title("📄 PDF ⇄ รูปภาพ (Typhoon OCR)")

# แสดงปุ่มออกจากระบบเฉพาะตอนที่เปิดใช้งานระบบรหัสผ่าน
if get_app_password():
    with st.expander("👤 สถานะการเข้าสู่ระบบ", expanded=False):
        if st.button("🚪 ออกจากระบบ (Lock App)"):
            st.session_state["password_correct"] = False
            st.rerun()

# ==========================================
# จัดการฟอนต์ภาษาไทยสำหรับฝังใน PDF (รองรับ Linux บน Cloud)
# ==========================================
FONT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fonts")
THAI_FONT_PATH = os.path.join(FONT_DIR, "Sarabun-Regular.ttf")


def ensure_thai_font():
    """ตรวจสอบและดาวน์โหลดฟอนต์ Sarabun (Google Fonts) อัตโนมัติสำหรับ Cloud Server"""
    if os.path.exists(THAI_FONT_PATH):
        return THAI_FONT_PATH

    system_fonts = [
        r"C:\Windows\Fonts\THSarabunNew.ttf",
        r"C:\Windows\Fonts\tahoma.ttf",
        "/usr/share/fonts/truetype/thai/Sarabun-Regular.ttf",
        "/usr/share/fonts/truetype/tlwg/Garuda.ttf",
    ]
    for sf in system_fonts:
        if os.path.exists(sf):
            return sf

    try:
        os.makedirs(FONT_DIR, exist_ok=True)
        url = "https://github.com/google/fonts/raw/main/ofl/sarabun/Sarabun-Regular.ttf"
        urllib.request.urlretrieve(url, THAI_FONT_PATH)
        return THAI_FONT_PATH
    except Exception:
        return None


def parse_page_ranges(range_str, max_pages):
    """แปลงข้อความระบุหน้า (เช่น '1-3, 5') เป็นลิสต์เลขหน้า (เริ่มนับจาก 0)"""
    pages = set()
    if not range_str.strip():
        return list(range(max_pages))

    parts = range_str.split(",")
    for part in parts:
        part = part.strip()
        if "-" in part:
            try:
                start, end = map(int, part.split("-"))
                for p in range(max(1, start), min(max_pages, end) + 1):
                    pages.add(p - 1)
            except ValueError:
                continue
        else:
            try:
                p = int(part)
                if 1 <= p <= max_pages:
                    pages.add(p - 1)
            except ValueError:
                continue
    return sorted(list(pages))


def natural_sort_key(filename):
    """เรียงลำดับชื่อไฟล์ตามตัวเลขจริง (เช่น page_2 มาก่อน page_10)"""
    return [
        int(text) if text.isdigit() else text.lower()
        for text in re.split(r"(\d+)", filename)
    ]


def run_typhoon_ocr(img_bytes, mime_type, api_key, base_url, model_name):
    """เรียกใช้ Typhoon OCR ผ่าน OpenAI-compatible API"""
    client = OpenAI(api_key=api_key, base_url=base_url)
    b64_img = base64.b64encode(img_bytes).decode("utf-8")

    response = client.chat.completions.create(
        model=model_name,
        messages=[
            {
                "role": "user",
                "content": [
                    {
                        "type": "text",
                        "text": "Extract all text from this document image accurately in reading order. Preserve Thai and English text cleanly.",
                    },
                    {
                        "type": "image_url",
                        "image_url": {"url": f"data:{mime_type};base64,{b64_img}"},
                    },
                ],
            }
        ],
        max_tokens=4096,
        temperature=0.1,
    )
    return response.choices[0].message.content.strip()


def clean_markdown_to_plain_text(md_text):
    """ล้างแท็ก HTML/Markdown เบื้องต้นเพื่อให้ฝังลงชั้นข้อความ PDF และ Word ได้สะอาด"""
    text = re.sub(r"<[^>]+>", " ", md_text)
    text = re.sub(r"[#*`]", "", text)
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    return "\n".join(lines)


def embed_hidden_thai_text(page, text, font_path):
    """ฝังข้อความภาษาไทยแบบโปร่งใส (render_mode=3) ลงบนหน้า PDF เพื่อให้ค้นหาและคัดลอกได้"""
    if not text.strip():
        return

    rect = page.rect
    margin = 20
    usable_height = max(100, rect.height - (margin * 2))

    lines = text.splitlines()
    line_height = min(14.0, usable_height / max(len(lines), 1))
    font_size = max(6.0, min(11.0, line_height * 0.8))

    fontname = "helv"
    fontfile = None
    if font_path and os.path.exists(font_path):
        fontname = "thai_sarabun"
        fontfile = font_path

    y_pos = margin + font_size
    for line in lines:
        if y_pos > rect.height - margin:
            break
        page.insert_text(
            fitz.Point(margin, y_pos),
            line,
            fontsize=font_size,
            fontname=fontname,
            fontfile=fontfile,
            render_mode=3,
        )
        y_pos += line_height


def create_word_doc_bytes(extracted_texts):
    """สร้างไฟล์ Word (.docx) จากข้อความที่อ่านได้ แยกหน้าให้อัตโนมัติ"""
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "TH Sarabun New"
    style.font.size = Pt(16)

    for idx, (page_num, raw_text) in enumerate(extracted_texts):
        if idx > 0:
            doc.add_page_break()

        heading = doc.add_heading(f"หน้าที่ {page_num}", level=2)
        for run in heading.runs:
            run.font.name = "TH Sarabun New"

        clean_text = clean_markdown_to_plain_text(raw_text)
        if clean_text.strip():
            for line in clean_text.splitlines():
                p = doc.add_paragraph(line)
                for run in p.runs:
                    run.font.name = "TH Sarabun New"
                    run.font.size = Pt(16)
        else:
            p = doc.add_paragraph("(ไม่พบข้อความในหน้านี้)")
            for run in p.runs:
                run.font.name = "TH Sarabun New"
                run.font.size = Pt(16)

    docx_buffer = io.BytesIO()
    doc.save(docx_buffer)
    return docx_buffer.getvalue()


tab1, tab2 = st.tabs(["🖼️ PDF → รูปภาพ", "📑 รูปภาพ → PDF/Word"])

# ==========================================
# แท็บที่ 1: แปลง PDF เป็น รูปภาพ
# ==========================================
with tab1:
    st.subheader("แปลงไฟล์ PDF เป็นรูปภาพ")
    st.caption("รองรับไฟล์ติดรหัสผ่าน และเลือกช่วงหน้าได้")

    uploaded_pdf = st.file_uploader(
        "แตะเพื่อเลือกไฟล์ PDF", type=["pdf"], key="pdf_uploader"
    )

    if uploaded_pdf is not None:
        pdf_bytes = uploaded_pdf.read()
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")

        is_unlocked = True
        if doc.needs_pass:
            is_unlocked = False
            st.warning("🔒 ไฟล์ PDF นี้มีการป้องกันด้วยรหัสผ่าน")
            password = st.text_input(
                "กรอกรหัสผ่านเพื่อปลดล็อก", type="password"
            )

            if password:
                if doc.authenticate(password):
                    st.success("🔓 ปลดล็อกไฟล์สำเร็จ!")
                    is_unlocked = True
                else:
                    st.error("❌ รหัสผ่านไม่ถูกต้อง กรุณาลองใหม่")

        if is_unlocked:
            total_pages = len(doc)
            st.info(f"จำนวนหน้าทั้งหมด: **{total_pages}** หน้า")

            col1, col2 = st.columns(2)
            with col1:
                img_format = st.selectbox("รูปแบบไฟล์ภาพ", ["PNG", "JPG"])
            with col2:
                dpi = st.slider(
                    "ความคมชัด (DPI)",
                    min_value=72,
                    max_value=300,
                    value=150,
                    step=24,
                )

            page_option = st.radio(
                "เลือกหน้าที่ต้องการแปลง",
                ["แปลงทุกหน้า", "ระบุเลขหน้าเอง"],
                horizontal=True,
            )

            selected_pages = list(range(total_pages))
            if page_option == "ระบุเลขหน้าเอง":
                page_input = st.text_input(
                    "ระบุเลขหน้าหรือช่วงหน้า (เช่น 1-3, 5, 8)",
                    value=f"1-{min(3, total_pages)}",
                )
                selected_pages = parse_page_ranges(page_input, total_pages)
                st.caption(
                    f"หน้าที่เลือก: {[p + 1 for p in selected_pages]} (รวม {len(selected_pages)} หน้า)"
                )

            if st.button("🚀 เริ่มแปลง PDF เป็นรูปภาพ", type="primary"):
                if not selected_pages:
                    st.error("กรุณาระบุเลขหน้าที่ถูกต้อง")
                else:
                    zip_buffer = io.BytesIO()
                    preview_images = []

                    progress_bar = st.progress(0)
                    with zipfile.ZipFile(
                        zip_buffer, "a", zipfile.ZIP_DEFLATED, False
                    ) as zip_file:
                        for idx, page_num in enumerate(selected_pages):
                            page = doc.load_page(page_num)
                            zoom = dpi / 72
                            mat = fitz.Matrix(zoom, zoom)
                            pix = page.get_pixmap(matrix=mat)

                            img_bytes = pix.tobytes(
                                "png" if img_format == "PNG" else "jpeg"
                            )
                            ext = "png" if img_format == "PNG" else "jpg"
                            filename = f"page_{page_num + 1:03d}.{ext}"

                            zip_file.writestr(filename, img_bytes)

                            if idx < 3:
                                preview_images.append((filename, img_bytes))

                            progress_bar.progress((idx + 1) / len(selected_pages))

                    st.success("แปลงไฟล์เสร็จสมบูรณ์!")

                    if len(selected_pages) == 1:
                        fname, fbytes = preview_images[0]
                        st.download_button(
                            label=f"⬇️ ดาวน์โหลดรูปภาพ ({fname})",
                            data=fbytes,
                            file_name=fname,
                            mime=f"image/{'png' if img_format == 'PNG' else 'jpeg'}",
                        )
                    else:
                        st.download_button(
                            label=f"⬇️ ดาวน์โหลดไฟล์ ZIP ({len(selected_pages)} รูป)",
                            data=zip_buffer.getvalue(),
                            file_name="converted_images.zip",
                            mime="application/zip",
                        )

                    st.subheader("ตัวอย่างรูปภาพ (สูงสุด 3 หน้าแรก)")
                    for fname, fbytes in preview_images:
                        st.image(fbytes, caption=fname, use_container_width=True)

# ==========================================
# แท็บที่ 2: แปลง รูปภาพ เป็น PDF / Word (Typhoon OCR)
# ==========================================
with tab2:
    st.subheader("รวมรูปภาพเป็น PDF / Word")
    st.caption("อ่านภาษาไทยด้วย Typhoon OCR และเรียงหน้าตามชื่อไฟล์")

    saved_key = get_saved_api_key()
    base_url = "https://api.opentyphoon.ai/v1"

    if saved_key:
        api_key = saved_key
        with st.expander("⚙️ ตั้งค่าโมเดล Typhoon OCR", expanded=False):
            model_name = st.selectbox(
                "เลือกโมเดล", ["typhoon-ocr", "typhoon-ocr-v2"], index=0
            )
    else:
        with st.expander("⚙️ ตั้งค่า Typhoon OCR", expanded=True):
            api_key = st.text_input(
                "Typhoon API Key",
                value="",
                type="password",
            )
            model_name = st.selectbox(
                "เลือกโมเดล", ["typhoon-ocr", "typhoon-ocr-v2"], index=0
            )

    uploaded_images = st.file_uploader(
        "แตะเพื่อเลือกรูปภาพ (เลือกได้หลายรูป)",
        type=["png", "jpg", "jpeg", "webp"],
        accept_multiple_files=True,
        key=f"img_uploader_{st.session_state['img_uploader_key']}",
    )

    if uploaded_images:
        st.info(f"เลือกรูปภาพแล้วทั้งหมด: **{len(uploaded_images)}** ไฟล์")
        st.button(
            "🗑️ ยกเลิกการเลือกรูปภาพทั้งหมด",
            on_click=clear_uploaded_images,
        )

        sort_order = st.radio(
            "การเรียงลำดับหน้า",
            ["เรียงตามชื่อ (A → Z)", "เรียงย้อนกลับ (Z → A)"],
            horizontal=True,
        )

        reverse_flag = sort_order.startswith("เรียงย้อนกลับ")
        sorted_images = sorted(
            uploaded_images,
            key=lambda x: natural_sort_key(x.name),
            reverse=reverse_flag,
        )

        with st.expander("📋 ตรวจสอบลำดับหน้า", expanded=False):
            for idx, img_file in enumerate(sorted_images, start=1):
                st.write(f"**หน้า {idx}:** `{img_file.name}`")

        enable_ocr = st.checkbox(
            "🔍 เปิดใช้งาน Typhoon OCR ภาษาไทย (ค้นหาข้อความได้ + สร้างไฟล์ Word/TXT)",
            value=True,
        )

        output_base_name = st.text_input(
            "ตั้งชื่อไฟล์ผลลัพธ์", value="typhoon_thai_doc"
        )
        clean_base_name = re.sub(
            r"\.(pdf|docx|txt)$", "", output_base_name.strip(), flags=re.IGNORECASE
        )
        if not clean_base_name:
            clean_base_name = "typhoon_thai_doc"

        if st.button("🚀 เริ่มประมวลผลและสร้างไฟล์", type="primary"):
            if enable_ocr and not api_key:
                st.error(
                    "⚠️ กรุณากรอก Typhoon API Key ในเมนูตั้งค่าด้านบน"
                )
            else:
                thai_font = ensure_thai_font() if enable_ocr else None
                out_doc = fitz.open()
                progress_bar = st.progress(0)
                extracted_texts = []
                ocr_error_shown = False

                for idx, img_file in enumerate(sorted_images):
                    img_bytes = img_file.read()
                    ext = img_file.name.split(".")[-1].lower()
                    mime_type = (
                        "image/png"
                        if ext == "png"
                        else "image/webp" if ext == "webp" else "image/jpeg"
                    )

                    img_doc = fitz.open(stream=img_bytes, filetype=ext)
                    pdf_page_bytes = img_doc.convert_to_pdf()
                    page_doc = fitz.open("pdf", pdf_page_bytes)
                    page = page_doc[0]

                    if enable_ocr:
                        try:
                            raw_md = run_typhoon_ocr(
                                img_bytes, mime_type, api_key, base_url, model_name
                            )
                            clean_text = clean_markdown_to_plain_text(raw_md)
                            embed_hidden_thai_text(page, clean_text, thai_font)
                            extracted_texts.append((idx + 1, raw_md))
                        except Exception as e:
                            if not ocr_error_shown:
                                st.warning(
                                    f"⚠️ Typhoon OCR ขัดข้องในบางหน้า ({e}) ระบบจะบันทึกเป็นภาพปกติให้แทน"
                                )
                                ocr_error_shown = True

                    out_doc.insert_pdf(page_doc)
                    progress_bar.progress((idx + 1) / len(sorted_images))

                pdf_output_bytes = out_doc.tobytes(garbage=4, deflate=True)
                out_doc.close()

                st.success(
                    f"ประมวลผล **{clean_base_name}** ({len(sorted_images)} หน้า) เสร็จสมบูรณ์!"
                )

                if enable_ocr and extracted_texts:
                    docx_bytes = create_word_doc_bytes(extracted_texts)
                    full_text_export = [
                        f"--- หน้าที่ {page_num} ---\n{clean_markdown_to_plain_text(text)}"
                        for page_num, text in extracted_texts
                    ]
                    txt_bytes = "\n\n".join(full_text_export).encode("utf-8")

                    st.download_button(
                        label="📕 ดาวน์โหลดไฟล์ PDF (ค้นหาข้อความได้)",
                        data=pdf_output_bytes,
                        file_name=f"{clean_base_name}.pdf",
                        mime="application/pdf",
                    )
                    st.download_button(
                        label="📘 ดาวน์โหลดไฟล์ Word (.docx)",
                        data=docx_bytes,
                        file_name=f"{clean_base_name}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    )
                    st.download_button(
                        label="📄 ดาวน์โหลดไฟล์ Text (.txt)",
                        data=txt_bytes,
                        file_name=f"{clean_base_name}.txt",
                        mime="text/plain",
                    )

                    with st.expander(
                        "📝 ตรวจสอบข้อความภาษาไทยที่อ่านได้", expanded=True
                    ):
                        for page_num, text in extracted_texts:
                            st.markdown(f"**--- หน้าที่ {page_num} ---**")
                            st.markdown(text if text else "*(ไม่พบข้อความในหน้านี้)*")
                else:
                    st.download_button(
                        label=f"📕 ดาวน์โหลดไฟล์ PDF ({len(sorted_images)} หน้า)",
                        data=pdf_output_bytes,
                        file_name=f"{clean_base_name}.pdf",
                        mime="application/pdf",
                    )
