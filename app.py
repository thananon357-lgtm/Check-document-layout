from docx import Document
import streamlit as st

# 1. ตั้งค่าหน้าเว็บแบบเต็มจอ (Wide Layout)
st.set_page_config(
    page_title="ระบบตรวจสอบรูปเล่มรายงาน", page_icon="📑", layout="wide"
)

# 2. ตกแต่งความสวยงามด้วย Custom CSS
st.markdown(
    """
    <style>
    /* ปรับฟอนต์และพื้นหลังหัวข้อหลัก */
    .main-header {
        background: linear-gradient(135deg, #1E3A8A 0%, #3B82F6 100%);
        padding: 2rem;
        border-radius: 15px;
        color: white;
        margin-bottom: 2rem;
        box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1);
    }
    .main-header h1 {
        color: white;
        margin: 0;
        font-size: 2.2rem;
    }
    .main-header p {
        color: #E0E7FF;
        margin-top: 0.5rem;
        font-size: 1.1rem;
    }
    /* ตกแต่งกล่องแสดงตัวเลขสถิติ */
    div[data-testid="stMetric"] {
        background-color: #F8FAFC;
        border: 1px solid #E2E8F0;
        padding: 15px 20px;
        border-radius: 12px;
        box-shadow: 0 1px 3px rgba(0,0,0,0.05);
    }
    /* ตกแต่งปุ่มกดหลัก */
    .stButton>button {
        border-radius: 10px;
        font-weight: bold;
        padding: 0.6rem 1.5rem;
        transition: all 0.2s;
    }
    </style>
""",
    unsafe_allow_html=True,
)

# 3. แถบเมนูตั้งค่าเกณฑ์ด้านซ้าย (Sidebar)
with st.sidebar:
    st.header("⚙️ ตั้งค่าเกณฑ์รูปเล่ม")
    st.caption("ปรับเปลี่ยนค่ามาตรฐานตามคู่มือของสถาบันคุณ")

    st.subheader("🔤 รูปแบบตัวอักษร")
    expected_font = st.selectbox(
        "ชื่อฟอนต์มาตรฐาน",
        [
            "TH SarabunPSK",
            "TH Sarabun New",
            "Angsana New",
            "Cordia New",
            "Times New Roman",
        ],
        index=0,
    )
    expected_size = st.number_input(
        "ขนาดตัวอักษรเนื้อหา (pt)",
        min_value=8.0,
        max_value=36.0,
        value=16.0,
        step=0.5,
    )

    st.divider()
    st.subheader("📏 ระยะขอบกระดาษ (ซม.)")
    col_m1, col_m2 = st.columns(2)
    with col_m1:
        req_top = st.number_input("ขอบบน", value=3.81, step=0.01)
        req_left = st.number_input("ขอบซ้าย", value=3.81, step=0.01)
    with col_m2:
        req_bottom = st.number_input("ขอบล่าง", value=2.54, step=0.01)
        req_right = st.number_input("ขอบขวา", value=2.54, step=0.01)

    st.divider()
    st.info("💡 **เกณฑ์มาตรฐานทั่วไป:**\nบน/ซ้าย 1.5 นิ้ว (3.81 ซม.)\nล่าง/ขวา 1 นิ้ว (2.54 ซม.)")

# 4. ส่วนหัวของเว็บไซต์ (Header Banner)
st.markdown(
    """
    <div class="main-header">
        <h1>📑 ระบบตรวจสอบรูปเล่มรายงานและวิทยานิพนธ์</h1>
        <p>ตรวจสอบระยะขอบกระดาษ รูปแบบฟอนต์ และขนาดตัวอักษรอัตโนมัติ รวดเร็ว แม่นยำ</p>
    </div>
""",
    unsafe_allow_html=True,
)


# ฟังก์ชันประมวลผลตรวจสอบเอกสาร
def check_report_formatting(
    file, font_name_req, font_size_req, top_r, bottom_r, left_r, right_r
):
    doc = Document(file)
    margin_errors = []
    font_errors = []
    total_paragraphs = 0

    # 1. ตรวจสอบระยะขอบกระดาษ
    for i, section in enumerate(doc.sections):
        top_cm = round(section.top_margin.cm, 2)
        bottom_cm = round(section.bottom_margin.cm, 2)
        left_cm = round(section.left_margin.cm, 2)
        right_cm = round(section.right_margin.cm, 2)

        if top_cm != round(top_r, 2) or left_cm != round(left_r, 2):
            margin_errors.append(
                f"**หน้าส่วนที่ {i+1}:** ระยะขอบบน ({top_cm} ซม.) หรือซ้าย"
                f" ({left_cm} ซม.) ไม่ตรงเกณฑ์ ({top_r} / {left_r} ซม.)"
            )
        if bottom_cm != round(bottom_r, 2) or right_cm != round(right_r, 2):
            margin_errors.append(
                f"**หน้าส่วนที่ {i+1}:** ระยะขอบล่าง ({bottom_cm} ซม.) หรือขวา"
                f" ({right_cm} ซม.) ไม่ตรงเกณฑ์ ({bottom_r} / {right_r} ซม.)"
            )

    # 2. ตรวจสอบฟอนต์และขนาดตัวอักษร
    for idx, para in enumerate(doc.paragraphs):
        if not para.text.strip():
            continue
        total_paragraphs += 1

        for run in para.runs:
            if not run.text.strip():
                continue

            font_name = run.font.name or (
                para.style.font.name if para.style.font else None
            )
            font_size = run.font.size.pt if run.font.size else None

            if font_name and font_name != font_name_req:
                font_errors.append({
                    "ย่อหน้าที่": idx + 1,
                    "ข้อความตัวอย่าง": (
                        para.text[:40] + "..."
                        if len(para.text) > 40
                        else para.text
                    ),
                    "ปัญหาที่พบ": (
                        f"ใช้ฟอนต์ '{font_name}' (ควรเป็น {font_name_req})"
                    ),
                })
                break

            if font_size and font_size != font_size_req:
                font_errors.append({
                    "ย่อหน้าที่": idx + 1,
                    "ข้อความตัวอย่าง": (
                        para.text[:40] + "..."
                        if len(para.text) > 40
                        else para.text
                    ),
                    "ปัญหาที่พบ": (
                        f"ขนาด {font_size} pt (ควรเป็น {font_size_req} pt)"
                    ),
                })
                break

    return margin_errors, font_errors, total_paragraphs


# 5. พื้นที่อัปโหลดไฟล์และแสดงผล
col_upload, col_info = st.columns([2, 1])

with col_upload:
    st.subheader("📤 อัปโหลดเอกสารของคุณ")
    uploaded_file = st.file_uploader(
        "ลากไฟล์มาวางที่นี่ หรือคลิก Browse files (รองรับเฉพาะ .docx)",
        type=["docx"],
    )

with col_info:
    st.subheader("📋 เกณฑ์ที่กำลังใช้งาน")
    st.markdown(f"""
    * **ฟอนต์:** `{expected_font}`
    * **ขนาดตัวอักษร:** `{expected_size} pt`
    * **ขอบบน / ซ้าย:** `{req_top} ซม.` / `{req_left} ซม.`
    * **ขอบล่าง / ขวา:** `{req_bottom} ซม.` / `{req_right} ซม.`
    """)

if uploaded_file is not None:
    st.write("")
    if st.button(
        "🔍 เริ่มตรวจสอบรูปเล่มทันที", type="primary", use_container_width=True
    ):
        with st.spinner("กำลังวิเคราะห์โครงสร้างและรูปแบบเอกสาร..."):
            margin_errs, font_errs, total_paras = check_report_formatting(
                uploaded_file,
                expected_font,
                expected_size,
                req_top,
                req_bottom,
                req_left,
                req_right,
            )

        total_errors = len(margin_errs) + len(font_errs)
        st.divider()
        st.subheader("📊 สรุปผลการตรวจสอบ")

        # แสดงการ์ดตัวเลขสรุป 3 ช่อง
        m1, m2, m3 = st.columns(3)
        m1.metric("จำนวนย่อหน้าที่ตรวจสอบ", f"{total_paras} ย่อหน้า")
        m2.metric("จุดที่พบข้อผิดพลาด", f"{total_errors} จุด")
        m3.metric(
            "สถานะรูปเล่ม",
            "✅ ผ่านเกณฑ์" if total_errors == 0 else "⚠️ ต้องแก้ไข",
        )

        st.write("")

        # แสดงรายละเอียดแยกตามแท็บ
        if total_errors == 0:
            st.success(
                "🎉 ยินดีด้วย! เอกสารของคุณถูกต้องตามเกณฑ์รูปเล่มทุกประการ"
            )
            st.balloons()
        else:
            tab1, tab2 = st.tabs([
                f"📏 ระยะขอบกระดาษ ({len(margin_errs)})",
                f"🔤 ฟอนต์และขนาดอักษร ({len(font_errs)})",
            ])

            with tab1:
                if not margin_errs:
                    st.success("✅ ระยะขอบกระดาษถูกต้องทุกหน้า")
                else:
                    for err in margin_errs:
                        st.error(err)

            with tab2:
                if not font_errs:
                    st.success("✅ ฟอนต์และขนาดตัวอักษรถูกต้องทุกย่อหน้า")
                else:
                    # แสดงรายการผิดพลาดเป็นตารางที่อ่านง่าย
                    st.dataframe(font_errs, use_container_width=True)