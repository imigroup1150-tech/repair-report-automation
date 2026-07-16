import streamlit as st
import easyocr
import cv2
import numpy as np
from openpyxl import load_workbook
import os
import re
from datetime import datetime
import shutil

# ตั้งค่าหน้าเว็บ
st.set_page_config(page_title="ระบบแปลงใบรายงานตรวจซ่อม", layout="wide")
st.title("⚙️ ระบบแปลงใบรายงานตรวจซ่อมตู้จ่ายน้ำมันอัตโนมัติ")

# ---------------------------------------------------------
# ฟังก์ชันโหลด OCR
@st.cache_resource
def load_ocr_reader():
    return easyocr.Reader(['th', 'en'])
reader = load_ocr_reader()

# ---------------------------------------------------------
# ส่วนที่ 1: จัดการไฟล์ Excel ต้นฉบับ (Master Template)
st.header("1. ฐานข้อมูลไฟล์ต้นฉบับ (Master Template)")
TEMPLATE_FILE = "master_template.xlsx"

# ตรวจสอบว่ามีไฟล์ต้นฉบับในระบบหรือยัง
if os.path.exists(TEMPLATE_FILE):
    st.success("✅ มีไฟล์ Excel ต้นฉบับอยู่ในระบบแล้ว พร้อมใช้งาน!")
    if st.button("🗑️ ลบไฟล์ต้นฉบับเดิมเพื่ออัปโหลดใหม่"):
        os.remove(TEMPLATE_FILE)
        st.rerun()
else:
    st.warning("⚠️ ยังไม่มีไฟล์ Excel ต้นฉบับ กรุณาอัปโหลดก่อนเริ่มทำงาน")
    uploaded_template = st.file_uploader("อัปโหลดไฟล์ Excel ต้นฉบับ (.xlsx) ที่นี่", type=["xlsx"])
    if uploaded_template is not None:
        with open(TEMPLATE_FILE, "wb") as f:
            f.write(uploaded_template.getbuffer())
        st.success("บันทึกไฟล์ต้นฉบับสำเร็จ!")
        st.rerun()

st.divider()

# ---------------------------------------------------------
# ส่วนที่ 2: อัปโหลดและประมวลผลใบงาน
st.header("2. อัปโหลดใบรายงานหน้า 1 (เพื่อดึงข้อมูล)")

if os.path.exists(TEMPLATE_FILE):
    uploaded_report = st.file_uploader("อัปโหลดรูปภาพใบรายงาน (JPG, PNG)", type=["png", "jpg", "jpeg"])
    
    if uploaded_report is not None:
        col1, col2 = st.columns([1, 1])
        
        with col1:
            st.image(uploaded_report, caption="รูปภาพใบรายงานที่อัปโหลด", use_column_width=True)
            
        with col2:
            st.info("กำลังประมวลผล อ่านข้อความจากภาพ...")
            # แปลงภาพเพื่ออ่านข้อความ
            bytes_data = uploaded_report.getvalue()
            image = cv2.imdecode(np.frombuffer(bytes_data, np.uint8), cv2.IMREAD_COLOR)
            results = reader.readtext(image, detail=0)
            extracted_text = " ".join(results)
            
            # --- ระบบค้นหาคำศัพท์เบื้องต้น (Regex) ---
            # ดักจับเลขใบงาน (ตัวอย่าง: 2100 5678 หรือ 27000-46)
            job_no = re.search(r'(2\d{3}\s?\d{4}|27\d{3}-\d{2})', extracted_text)
            job_no_val = job_no.group(1) if job_no else "ไม่พบเลขใบงาน"
            
            # ดักจับชื่อสถานี (หาคำว่า สถานีบริการ แล้วเอาข้อความหลังจากนั้น)
            station = re.search(r'สถานีบริการ\s*([^\s]+(?: [^\s]+)?)', extracted_text)
            station_val = station.group(1) if station else "ไม่พบชื่อสถานี"
            
            # แสดงผลลัพธ์ที่ดึงมาได้
            st.write("### 📝 ข้อมูลที่ดึงได้เบื้องต้น")
            st.write(f"- **เลขที่ใบงาน:** {job_no_val}")
            st.write(f"- **สถานีบริการ:** {station_val}")
            st.write(f"- **ข้อความทั้งหมดที่ AI อ่านได้:**")
            with st.expander("ดูข้อความทั้งหมด"):
                st.write(extracted_text)
                
            # สร้างโฟลเดอร์ตามเดือนปี
            current_month_year = datetime.now().strftime("%m.%Y")
            report_folder = f"Report_{current_month_year}"
            os.makedirs(report_folder, exist_ok=True)
            
            if st.button("💾 ยืนยันและสร้างไฟล์ Excel สำเนา"):
                try:
                    # สร้างชื่อไฟล์ใหม่
                    new_filename = f"{job_no_val}_{station_val}.xlsx".replace(" ", "_").replace("/", "-")
                    new_filepath = os.path.join(report_folder, new_filename)
                    
                    # ทำสำเนาจาก Master Template
                    shutil.copy(TEMPLATE_FILE, new_filepath)
                    
                    # เปิดไฟล์สำเนาเพื่อเขียนข้อมูล (จำลองการเขียนลงช่อง A1, B1 ก่อน)
                    # *ตรงนี้เราจะมาปรับแก้ตำแหน่งเซลล์ (Cell) ที่ถูกต้องในภายหลัง*
                    wb = load_workbook(new_filepath)
                    ws = wb.active
                    ws['A1'] = f"เลขที่ใบงาน: {job_no_val}"
                    ws['A2'] = f"สถานีบริการ: {station_val}"
                    wb.save(new_filepath)
                    
                    st.success(f"✅ สำเร็จ! สร้างไฟล์สำเนาชื่อ **{new_filename}** ไว้ในโฟลเดอร์ **{report_folder}** แล้ว")
                    
                    # ปุ่มให้ดาวน์โหลดไฟล์กลับไปที่เครื่องของคุณ
                    with open(new_filepath, "rb") as file:
                        btn = st.download_button(
                            label="📥 ดาวน์โหลดไฟล์ Excel ที่แก้ไขแล้ว",
                            data=file,
                            file_name=new_filename,
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                except Exception as e:
                    st.error(f"เกิดข้อผิดพลาดในการสร้างไฟล์: {e}")
