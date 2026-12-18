import base64
from concurrent.futures import ThreadPoolExecutor, as_completed
import hmac
import io
import os
import random
import re
import threading
import time
import zipfile
import pymupdf as fitz
from PIL import Image
from openai import OpenAI
from docx import Document
from docx.shared import Pt
import streamlit as st

st.set_page_config(
    page_title="จัดการ PDF และรูปภาพ",
    page_icon="📄",
    layout="centered",
    initial_sidebar_state="collapsed",
)

def get_secret_value(key_name, default=""):
    try:
        if key_name in st.secrets:
            return str(st.secrets[key_name]).strip()
    except Exception:
        pass
    return os.environ.get(key_name, default).strip()

APP_PASSWORD = get_secret_value("APP_PASSWORD", "")

if APP_PASSWORD:
    if "authenticated" not in st.session_state:
        st.session_state["authenticated"] = False

    if not st.session_state["authenticated"]:
        st.markdown(
            """
            <style>
            .block-container {
                padding-top: 2.5rem;
                max-width: 450px;
            }
            .stButton > button {
                width: 100%;
                min-height: 48px;
                border-radius: 10px;
                font-weight: 600;
            }
            </style>
            """,
            unsafe_allow_html=True,
        )
        st.title("🔒 เข้าสู่ระบบ")
        st.write("กรุณากรอกรหัสผ่านเพื่อใช้งานระบบจัดการเอกสาร")

        with st.form("login_form"):
            pwd_input = st.text_input("รหัสผ่าน", type="password")
            submitted = st.form_submit_button("🔓 เข้าใช้งาน", type="primary")
            if submitted:
                if hmac.compare_digest(pwd_input, APP_PASSWORD):
                    st.session_state["authenticated"] = True
                    st.rerun()
                else:
                    st.error("❌ รหัสผ่านไม่ถูกต้อง")
        st.stop()

st.markdown(
    """
    <style>
    .block-container {
        padding-top: 1.2rem;
        padding-bottom: 2rem;
        padding-left: 1rem;
        padding-right: 1rem;
        max-width: 720px;
    }
    .stButton > button, .stDownloadButton > button {
        width: 100%;
        min-height: 48px;
        border-radius: 10px;
        font-size: 16px;
        font-weight: 600;
        margin-top: 4px;
        margin-bottom: 4px;
    }
    .stTabs [data-baseweb="tab-list"] {
        gap: 6px;
    }
    .stTabs [data-baseweb="tab"] {
        flex: 1;
        justify-content: center;
        padding-top: 10px;
        padding-bottom: 10px;
        font-size: 15px;
        font-weight: 600;
    }
    h1 {
        font-size: 1.55rem !important;
        margin-bottom: 0.5rem !important;
    }
    h3 {
        font-size: 1.2rem !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

if "img_uploader_key" not in st.session_state:
    st.session_state["img_uploader_key"] = 0
if "pdf_to_img_result" not in st.session_state:
    st.session_state["pdf_to_img_result"] = None
if "img_to_pdf_result" not in st.session_state:
    st.session_state["img_to_pdf_result"] = None

def clear_uploaded_images():
    st.session_state["img_uploader_key"] += 1
    st.session_state["img_to_pdf_result"] = None

def sanitize_filename(name, default_name="document"):
    cleaned = re.sub(r'[\\/*?:"<>|]', "_", name.strip())
    return cleaned if cleaned else default_name

def make_mobile_download_link(file_bytes, filename, mime_type, label):
    b64 = base64.b64encode(file_bytes).decode("utf-8")
    size_mb = len(file_bytes) / (1024 * 1024)
    return (
        f'<a href="data:{mime_type};base64,{b64}" download="{filename}" '
        'style="display:block; width:100%; box-sizing:border-box; text-align:center; '
        'padding:12px 16px; margin:6px 0; background-color:#f0f2f6; color:#1f2937; '
        'border:1px solid #d1d5db; border-radius:10px; text-decoration:none; '
        f'font-weight:600; font-size:15px;">{label} ({size_mb:.2f} MB)</a>'
    )

SAVED_API_KEY = get_secret_value("TYPHOON_API_KEY", "")

if APP_PASSWORD:
    top_col1, top_col2 = st.columns([3, 1])
    with top_col1:
        st.title("📄 PDF ⇄ รูปภาพ")
    with top_col2:
        if st.button("🚪 ออก", help="ออกจากระบบ"):
            st.session_state["authenticated"] = False
            st.rerun()
else:
    st.title("📄 PDF ⇄ รูปภาพ (Cloud & Local)")

class RateLimiter:
    def __init__(self, max_per_minute=18):
        self.min_interval = 60.0 / max(1, max_per_minute)
        self.lock = threading.Lock()
        self.last_call = 0.0

    def wait(self):
        with self.lock:
            now = time.monotonic()
            elapsed = now - self.last_call
            if elapsed < self.min_interval:
                time.sleep(self.min_interval - elapsed)
            self.last_call = time.monotonic()

def parse_page_ranges(range_str, max_pages):
    pages = set()
    if not range_str.strip():
        return list(range(max_pages))
    for part in range_str.split(","):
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
    return [
        int(text) if text.isdigit() else text.lower()
        for text in re.split(r"(\d+)", filename)
    ]

def get_thai_font_path():
    candidates = [
        "Sarabun-Regular.ttf",
        "THSarabunNew.ttf",
        "/usr/share/fonts/truetype/tlwg/Sarabun-Regular.ttf",
        "/usr/share/fonts/truetype/tlwg/Garuda.ttf",
        "/usr/share/fonts/truetype/noto/NotoSansThai-Regular.ttf",
        r"C:\Windows\Fonts\tahoma.ttf",
        r"C:\Windows\Fonts\leelawui.ttf",
        "/System/Library/Fonts/Supplemental/Thonburi.ttc",
    ]
    for path in candidates:
        if os.path.exists(path):
            return path
    return None

def optimize_image_for_ocr(img_bytes, max_side=1600):
    img = Image.open(io.BytesIO(img_bytes))
    if img.mode in ("RGBA", "P"):
        bg = Image.new("RGB", img.size, (255, 255, 255))
        if img.mode == "P":
            img = img.convert("RGBA")
        bg.paste(img, mask=img.split()[3])
        img = bg
    elif img.mode != "RGB":
        img = img.convert("RGB")

    w, h = img.size
    if max(w, h) > max_side:
        scale = max_side / float(max(w, h))
        new_size = (int(w * scale), int(h * scale))
        img = img.resize(new_size, Image.Resampling.LANCZOS)

    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=85, optimize=True)
    return buf.getvalue()

def typhoon_ocr_worker(task_data):
    idx, filename, ocr_img_bytes, api_key, base_url, model_name, rate_limiter = task_data
    client = OpenAI(
        api_key=api_key if api_key else "ollama",
        base_url=base_url,
        timeout=120.0,
        max_retries=0,
    )
    b64_img = base64.b64encode(ocr_img_bytes).decode("utf-8")
    prompt_text = (
        "Extract all text from this document image accurately in reading order. "
        "Preserve Thai and English characters, numbers, and line breaks. "
        "Return only the extracted text without explanations or markdown code fences."
    )

    max_attempts = 6
    last_error = None

    for attempt in range(max_attempts):
        if rate_limiter is not None:
            rate_limiter.wait()

        try:
            response = client.chat.completions.create(
                model=model_name,
                messages=[
                    {
                        "role": "user",
                        "content": [
                            {"type": "text", "text": prompt_text},
                            {
                                "type": "image_url",
                                "image_url": {"url": f"data:image/jpeg;base64,{b64_img}"},
                            },
                        ],
                    }
                ],
                max_tokens=4096,
                temperature=0.0,
            )
            return idx, response.choices[0].message.content.strip(), None
        except Exception as e:
            last_error = e
            err_str = str(e)
            if any(code in err_str for code in ("429", "rate_limit", "502", "503", "504", "timeout")):
                wait_sec = min(65.0, (12.0 * (attempt + 1)) + random.uniform(1.0, 4.0))
                time.sleep(wait_sec)
            else:
                break

    return idx, "", f"หน้าที่ {idx + 1} ({filename}): {last_error}"

def create_word_document(extracted_texts):
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "TH Sarabun New"
    style.font.size = Pt(16)

    for idx, (page_num, text) in enumerate(extracted_texts):
        if idx > 0:
            doc.add_page_break()
        clean_text = text.strip() if text.strip() else "(ไม่พบข้อความในหน้านี้)"
        for line in clean_text.splitlines():
            doc.add_paragraph(line)

    docx_buffer = io.BytesIO()
    doc.save(docx_buffer)
    return docx_buffer.getvalue()

@st.fragment
def render_pdf_to_img_downloads(res1):
    st.success(f"แปลงไฟล์เสร็จสมบูรณ์! ({res1['count']} หน้า)")
    if res1["count"] == 1:
        fname, fbytes = res1["previews"][0]
        mime = f"image/{'png' if res1['img_format'] == 'PNG' else 'jpeg'}"
        st.download_button(
            label=f"⬇️ ดาวน์โหลดรูปภาพ ({fname})",
            data=fbytes,
            file_name=fname,
            mime=mime,
            key="dl_single_img",
        )
        if len(fbytes) <= 25 * 1024 * 1024:
            st.markdown(
                make_mobile_download_link(
                    fbytes, fname, mime, "📲 ดาวน์โหลดสำรอง (สำหรับมือถือ/In-App Browser)"
                ),
                unsafe_allow_html=True,
            )
    else:
        st.download_button(
            label=f"⬇️ ดาวน์โหลดทั้งหมดเป็น ZIP ({res1['count']} รูป)",
            data=res1["zip_bytes"],
            file_name="converted_images.zip",
            mime="application/zip",
            key="dl_zip_imgs",
        )
        if len(res1["zip_bytes"]) <= 25 * 1024 * 1024:
            st.markdown(
                make_mobile_download_link(
                    res1["zip_bytes"],
                    "converted_images.zip",
                    "application/zip",
                    "📲 ดาวน์โหลด ZIP สำรอง (สำหรับมือถือ/In-App Browser)",
                ),
                unsafe_allow_html=True,
            )

    with st.expander("🖼️ ดูตัวอย่างรูปภาพ (สูงสุด 3 หน้าแรก)", expanded=True):
        for fname, fbytes in res1["previews"]:
            st.image(fbytes, caption=fname, use_container_width=True)

@st.fragment
def render_img_to_pdf_downloads(res2):
    st.success(f"สร้างเอกสารเสร็จสมบูรณ์! ({res2['page_count']} หน้า)")
    st.markdown("#### ⬇️ ดาวน์โหลดไฟล์ผลลัพธ์")

    pdf_name = f"{res2['base_name']}.pdf"
    st.download_button(
        label=f"📕 ดาวน์โหลด PDF ({pdf_name})",
        data=res2["pdf_bytes"],
        file_name=pdf_name,
        mime="application/pdf",
        key="dl_ocr_pdf",
    )

    if res2["docx_bytes"] is not None:
        docx_name = f"{res2['base_name']}.docx"
        st.download_button(
            label=f"📘 ดาวน์โหลด Word ({docx_name})",
            data=res2["docx_bytes"],
            file_name=docx_name,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            key="dl_ocr_docx",
        )

    if res2["txt_bytes"] is not None:
        txt_name = f"{res2['base_name']}.txt"
        st.download_button(
            label=f"📄 ดาวน์โหลด Text ({txt_name})",
            data=res2["txt_bytes"],
            file_name=txt_name,
            mime="text/plain",
            key="dl_ocr_txt",
        )

    with st.expander("📲 ปุ่มดาวน์โหลดสำรอง (หากกดปุ่มด้านบนในมือถือแล้วไม่โหลด)"):
        st.caption("แนะนำให้เปิดผ่าน Safari หรือ Google Chrome โดยตรงหากเปิดจากลิงก์ใน LINE")
        if len(res2["pdf_bytes"]) <= 25 * 1024 * 1024:
            st.markdown(
                make_mobile_download_link(
                    res2["pdf_bytes"], pdf_name, "application/pdf", f"📕 โหลดสำรอง: {pdf_name}"
                ),
                unsafe_allow_html=True,
            )
        if res2["docx_bytes"] is not None and len(res2["docx_bytes"]) <= 25 * 1024 * 1024:
            st.markdown(
                make_mobile_download_link(
                    res2["docx_bytes"],
                    f"{res2['base_name']}.docx",
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    f"📘 โหลดสำรอง: {res2['base_name']}.docx",
                ),
                unsafe_allow_html=True,
            )
        if res2["txt_bytes"] is not None:
            st.markdown(
                make_mobile_download_link(
                    res2["txt_bytes"],
                    f"{res2['base_name']}.txt",
                    "text/plain",
                    f"📄 โหลดสำรอง: {res2['base_name']}.txt",
                ),
                unsafe_allow_html=True,
            )

    if res2["extracted_texts"]:
        with st.expander("📝 ตรวจสอบข้อความที่อ่านได้"):
            for page_num, text in res2["extracted_texts"]:
                st.markdown(f"**--- หน้าที่ {page_num} ---**")
                st.text(text if text else "(ไม่พบข้อความในหน้านี้)")

tab1, tab2 = st.tabs(["🖼️ PDF → รูปภาพ", "📑 รูปภาพ → PDF/Word"])

with tab1:
    st.subheader("แปลงไฟล์ PDF เป็นรูปภาพ")
    uploaded_pdf = st.file_uploader(
        "เลือกไฟล์ PDF (รองรับไฟล์ติดรหัสผ่าน)",
        type=["pdf"],
        key="pdf_uploader",
    )

    if uploaded_pdf is None:
        st.session_state["pdf_to_img_result"] = None
    else:
        pdf_bytes = uploaded_pdf.read()
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")

        is_unlocked = True
        if doc.needs_pass:
            is_unlocked = False
            st.warning("🔒 ไฟล์ PDF นี้ติดรหัสผ่าน")
            password = st.text_input("กรอกรหัสผ่านเพื่อปลดล็อก", type="password")
            if password:
                if doc.authenticate(password):
                    st.success("🔓 ปลดล็อกสำเร็จ!")
                    is_unlocked = True
                else:
                    st.error("❌ รหัสผ่านไม่ถูกต้อง")

        if is_unlocked:
            total_pages = len(doc)
            st.info(f"จำนวนหน้าทั้งหมด: **{total_pages}** หน้า")

            img_format = st.selectbox("รูปแบบไฟล์ภาพ", ["PNG", "JPG"])
            dpi = st.slider(
                "ความคมชัด (DPI)", min_value=72, max_value=300, value=150, step=24
            )
            page_option = st.radio(
                "เลือกหน้าที่ต้องการแปลง",
                ["แปลงทุกหน้า", "ระบุเลขหน้าเอง"],
                horizontal=True,
            )

            selected_pages = list(range(total_pages))
            if page_option == "ระบุเลขหน้าเอง":
                page_input = st.text_input(
                    "ระบุเลขหน้า (เช่น 1-3, 5, 8)",
                    value=f"1-{min(3, total_pages)}",
                )
                selected_pages = parse_page_ranges(page_input, total_pages)
                st.caption(f"หน้าที่เลือก: {[p + 1 for p in selected_pages]} (รวม {len(selected_pages)} หน้า)")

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
                            mat = fitz.Matrix(dpi / 72, dpi / 72)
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

                    st.session_state["pdf_to_img_result"] = {
                        "source_name": uploaded_pdf.name,
                        "count": len(selected_pages),
                        "img_format": img_format,
                        "zip_bytes": zip_buffer.getvalue(),
                        "previews": preview_images,
                    }

    res1 = st.session_state.get("pdf_to_img_result")
    if res1 is not None:
        render_pdf_to_img_downloads(res1)

with tab2:
    st.subheader("รวมรูปภาพเป็น PDF / Word")

    with st.expander("⚙️ ตั้งค่าโหมดการทำงาน (Cloud / Local)", expanded=True):
        ocr_engine_mode = st.radio(
            "เลือกรูปแบบการประมวลผล OCR",
            [
                "Local Ollama บนเครื่องนี้ (ออฟไลน์ 100% / ไม่จำกัดหน้า)",
                "Typhoon Cloud API (ออนไลน์)",
            ],
        )

        if ocr_engine_mode.startswith("Typhoon Cloud"):
            base_url = "https://api.opentyphoon.ai/v1"
            if SAVED_API_KEY:
                active_api_key = SAVED_API_KEY
            else:
                active_api_key = st.text_input(
                    "Typhoon API Key (รับฟรีที่ opentyphoon.ai)",
                    value="",
                    type="password",
                )
            model_name = st.selectbox("เลือกโมเดล OCR", ["typhoon-ocr", "typhoon-ocr-v2"])
            rpm_limit = st.slider(
                "โควตาความเร็วสูงสุด (หน้าต่อนาที / RPM)",
                min_value=5,
                max_value=60,
                value=18,
            )
            max_workers = st.slider(
                "จำนวนหน้าที่ส่งพร้อมกัน",
                min_value=1,
                max_value=5,
                value=3,
            )
            use_rate_limiter = True
        else:
            base_url = st.text_input(
                "Local Ollama Server URL", value="http://localhost:11434/v1"
            )
            active_api_key = "ollama"
            model_name = st.text_input(
                "ชื่อโมเดลใน Ollama", value="scb10x/typhoon-ocr1.5-3b"
            )
            rpm_limit = 999
            max_workers = st.slider(
                "จำนวนหน้าที่ประมวลผลพร้อมกัน",
                min_value=1,
                max_value=4,
                value=2,
            )
            use_rate_limiter = False

        fast_resize = st.checkbox(
            "⚡ บีบอัดขนาดภาพอัตโนมัติก่อนส่งอ่าน (ช่วยให้เร็วขึ้น)",
            value=True,
        )

    uploaded_images = st.file_uploader(
        "เลือกรูปภาพ (เลือกได้หลายไฟล์พร้อมกัน)",
        type=["png", "jpg", "jpeg", "webp"],
        accept_multiple_files=True,
        key=f"img_uploader_{st.session_state['img_uploader_key']}",
    )

    if uploaded_images:
        st.info(f"เลือกรูปภาพไว้ทั้งหมด: **{len(uploaded_images)}** ไฟล์")
        st.button(
            "🗑️ ยกเลิกการเลือกรูปภาพทั้งหมด",
            on_click=clear_uploaded_images,
            use_container_width=True,
        )

        sort_order = st.radio(
            "เรียงลำดับหน้า",
            ["ชื่อไฟล์ (1 → 9 / A → Z)", "ย้อนกลับ (9 → 1 / Z → A)"],
            horizontal=True,
        )

        reverse_flag = sort_order.startswith("ย้อนกลับ")
        sorted_images = sorted(
            uploaded_images,
            key=lambda x: natural_sort_key(x.name),
            reverse=reverse_flag,
        )

        with st.expander("📋 ตรวจสอบลำดับหน้า", expanded=False):
            for idx, img_file in enumerate(sorted_images, start=1):
                st.write(f"**หน้าที่ {idx}:** `{img_file.name}`")

        enable_ocr = st.checkbox(
            "🔍 อ่านข้อความไทย/อังกฤษด้วย Typhoon OCR", value=True
        )

        base_filename = st.text_input(
            "ตั้งชื่อไฟล์ผลลัพธ์ (ไม่ต้องใส่นามสกุล)", value="typhoon_thai_doc"
        )
        raw_clean = re.sub(r"\.(pdf|docx|txt)$", "", base_filename.strip(), flags=re.I)
        clean_base = sanitize_filename(raw_clean, "typhoon_thai_doc")

        if st.button("🚀 เริ่มแปลงไฟล์", type="primary"):
            if (
                enable_ocr
                and ocr_engine_mode.startswith("Typhoon Cloud")
                and not active_api_key.strip()
            ):
                st.error("⚠️ กรุณาตั้งค่า Typhoon API Key ก่อนเริ่มทำงาน")
            else:
                total_imgs = len(sorted_images)
                progress_bar = st.progress(0)
                status_text = st.empty()

                status_text.text("⏳ กำลังเตรียมไฟล์รูปภาพ...")
                raw_images_list = []
                ocr_tasks = []
                limiter = RateLimiter(max_per_minute=rpm_limit) if use_rate_limiter else None

                for idx, img_file in enumerate(sorted_images):
                    img_file.seek(0)
                    raw_bytes = img_file.read()
                    ext = img_file.name.split(".")[-1].lower()
                    raw_images_list.append((img_file.name, raw_bytes, ext))

                    if enable_ocr:
                        processed_bytes = (
                            optimize_image_for_ocr(raw_bytes)
                            if fast_resize
                            else raw_bytes
                        )
                        ocr_tasks.append(
                            (
                                idx,
                                img_file.name,
                                processed_bytes,
                                active_api_key.strip(),
                                base_url.strip(),
                                model_name.strip(),
                                limiter,
                            )
                        )

                ocr_results = [""] * total_imgs
                if enable_ocr and ocr_tasks:
                    completed_count = 0
                    status_text.text(f"⚡ กำลังอ่านข้อความ (0/{total_imgs} หน้า)...")
                    with ThreadPoolExecutor(max_workers=max_workers) as executor:
                        futures = [
                            executor.submit(typhoon_ocr_worker, task)
                            for task in ocr_tasks
                        ]
                        for future in as_completed(futures):
                            idx, text_out, err_msg = future.result()
                            ocr_results[idx] = text_out
                            if err_msg:
                                st.warning(f"⚠️ {err_msg}")
                            completed_count += 1
                            progress_bar.progress(
                                int((completed_count / total_imgs) * 85)
                            )
                            status_text.text(
                                f"⚡ อ่านข้อความเสร็จแล้ว {completed_count}/{total_imgs} หน้า..."
                            )

                status_text.text("📑 กำลังประกอบไฟล์ PDF และ Word...")
                out_doc = fitz.open()
                thai_font = get_thai_font_path()
                extracted_texts = []

                for idx, (fname, raw_bytes, ext) in enumerate(raw_images_list):
                    pdf_img_bytes = (
                        ocr_tasks[idx][2] if (enable_ocr and fast_resize) else raw_bytes
                    )
                    pdf_img_ext = "jpeg" if (enable_ocr and fast_resize) else ext

                    img_doc = fitz.open(stream=pdf_img_bytes, filetype=pdf_img_ext)
                    pdf_bytes = img_doc.convert_to_pdf()
                    page_doc = fitz.open("pdf", pdf_bytes)
                    page = page_doc[0]

                    if enable_ocr:
                        ocr_text = ocr_results[idx]
                        extracted_texts.append((idx + 1, ocr_text))
                        if ocr_text:
                            rect = fitz.Rect(
                                20, 20, page.rect.width - 20, page.rect.height - 20
                            )
                            if thai_font:
                                page.insert_textbox(
                                    rect,
                                    ocr_text,
                                    fontsize=10,
                                    fontname="ThaiFont",
                                    fontfile=thai_font,
                                    render_mode=3,
                                )
                            else:
                                page.insert_textbox(
                                    rect, ocr_text, fontsize=10, render_mode=3
                                )

                    out_doc.insert_pdf(page_doc)

                pdf_output_bytes = out_doc.tobytes(deflate=True)
                out_doc.close()

                docx_bytes = None
                txt_bytes = None
                if enable_ocr and extracted_texts:
                    docx_bytes = create_word_document(extracted_texts)
                    full_txt = "\n\n".join(
                        [f"=== หน้าที่ {p} ===\n{t}" for p, t in extracted_texts]
                    )
                    txt_bytes = full_txt.encode("utf-8-sig")

                progress_bar.progress(100)
                status_text.empty()

                st.session_state["img_to_pdf_result"] = {
                    "base_name": clean_base,
                    "page_count": total_imgs,
                    "pdf_bytes": pdf_output_bytes,
                    "docx_bytes": docx_bytes,
                    "txt_bytes": txt_bytes,
                    "extracted_texts": extracted_texts,
                }

    res2 = st.session_state.get("img_to_pdf_result")
    if res2 is not None:
        render_img_to_pdf_downloads(res2)
