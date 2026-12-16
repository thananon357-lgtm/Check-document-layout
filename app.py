from docx import Document
import streamlit as st

# ตั้งค่าหน้าเว็บ
st.set_page_config(page_title="ระบบตรวจรูปเล่มรายงาน", page_icon="📄")
st.title("📄 ระบบตรวจสอบรูปเล่มรายงานอัตโนมัติ")
st.write(
    "อัปโหลดไฟล์รายงาน (.docx) เพื่อตรวจสอบระยะขอบกระดาษ ฟอนต์"
    " และขนาดตัวอักษร"
)

# สร้างปุ่มอัปโหลดไฟล์บนหน้าเว็บ
uploaded_file = st.file_uploader("เลือกไฟล์รายงาน Word (.docx)", type=["docx"])


def check_report_formatting(file):
    doc = Document(file)
    errors = []

    # 1. ตรวจสอบระยะขอบกระดาษ (บน/ซ้าย 3.81 cm, ล่าง/ขวา 2.54 cm)
    for i, section in enumerate(doc.sections):
        top_cm = round(section.top_margin.cm, 2)
        bottom_cm = round(section.bottom_margin.cm, 2)
        left_cm = round(section.left_margin.cm, 2)
        right_cm = round(section.right_margin.cm, 2)

        if top_cm != 3.81 or left_cm != 3.81:
            errors.append(
                f"หน้าส่วนที่ {i+1}: ระยะขอบบน ({top_cm} cm) หรือซ้าย ({left_cm}"
                " cm) ไม่ตรงเกณฑ์ 3.81 cm"
            )
        if bottom_cm != 2.54 or right_cm != 2.54:
            errors.append(
                f"หน้าส่วนที่ {i+1}: ระยะขอบล่าง ({bottom_cm} cm) หรือขวา"
                f" ({right_cm} cm) ไม่ตรงเกณฑ์ 2.54 cm"
            )

    # 2. ตรวจสอบฟอนต์และขนาดตัวอักษร (TH SarabunPSK ขนาด 16 pt)
    expected_font = "TH SarabunPSK"
    expected_size = 16.0

    for idx, para in enumerate(doc.paragraphs):
        if not para.text.strip():
            continue

        for run in para.runs:
            if not run.text.strip():
                continue

            font_name = run.font.name or (
                para.style.font.name if para.style.font else None
            )
            font_size = run.font.size.pt if run.font.size else None

            if font_name and font_name != expected_font:
                errors.append(
                    f"ย่อหน้าที่ {idx+1} ('{para.text[:25]}...'): ใช้ฟอนต์"
                    f" '{font_name}' (ควรเป็น {expected_font})"
                )
                break

            if font_size and font_size != expected_size:
                errors.append(
                    f"ย่อหน้าที่ {idx+1} ('{para.text[:25]}...'): ขนาดฟอนต์"
                    f" {font_size} pt (ควรเป็น {expected_size} pt)"
                )
                break

    return errors


# เมื่อผู้ใช้กดอัปโหลดไฟล์แล้ว ให้แสดงปุ่มกดตรวจ
if uploaded_file is not None:
    if st.button("🔍 เริ่มตรวจสอบรูปเล่ม", type="primary"):
        with st.spinner("กำลังตรวจสอบเอกสาร..."):
            results = check_report_formatting(uploaded_file)

        st.divider()
        if not results:
            st.success("✅ รูปเล่มถูกต้องตามเกณฑ์ทั้งหมด!")
            st.balloons()
        else:
            st.error(f"❌ พบข้อผิดพลาดทั้งหมด {len(results)} จุด:")
            for err in results:
                st.warning(f"• {err}")