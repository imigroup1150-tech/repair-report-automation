import streamlit as st
import cv2
import numpy as np
import easyocr
from openpyxl import load_workbook
from openpyxl.drawing.image import Image as OpenpyxlImage
import os
from PIL import Image

# ตั้งค่าหน้าเว็บแอปพลิเคชัน
st.set_page_config(page_title="IMI Repair Report Automation", layout="wide")
st.title("⚙️ ระบบแปลงใบรายงานตรวจซ่อมตู้จ่ายน้ำมันอัตโนมัติ")
st.write("อัปโหลดใบงานสแกนเพื่อดึงข้อมูลและรูปภาพเข้าสู่ไฟล์ Layout Excel ปลายทาง")

# โหลดตัวอ่านภาษาไทยและอังกฤษ (โหลดครั้งเดียวเก็บไว้ใน Cache)
@st.cache_resource
def load_ocr_reader():
    return easyocr.Reader(['th', 'en'])

reader = load_ocr_reader()

# ส่วนที่ 1: อัปโหลดไฟล์
st.subheader("1. อัปโหลดไฟล์เอกสารรายงานซ่อมและเทมเพลต")
col1, col2 = st.columns(2)
with col1:
    uploaded_report_p1 = st.file_uploader("อัปโหลดรายงาน หน้าที่ 1 (ข้อมูลข้อความ)", type=["png", "jpg", "jpeg"])
    uploaded_report_p2 = st.file_uploader("อัปโหลดรายงาน หน้าที่ 2 (ตารางรูปภาพก่อน-หลังซ่อม)", type=["png", "jpg", "jpeg"])
with col2:
    uploaded_template = st.file_uploader("อัปโหลดไฟล์ Excel Template (.xlsx)", type=["xlsx"])

# ฟังก์ชันตัดรูปภาพหน้า 2 ออกเป็น 16 ช่อง (8 แถว x 2 คอลัมน์)
def crop_report_images(image_bytes):
    nparr = np.frombuffer(image_bytes, np.uint8)
    img = cv2.imdecode(nparr, cv2.IMREAD_COLOR)
    h, w, _ = img.shape
    
    row_h = h // 8
    col_w = w // 2
    
    before_imgs = []
    after_imgs = []
    
    for i in range(8):
        # ฝั่งซ้าย: ภาพก่อนซ่อม
        y1, y2 = i * row_h, (i + 1) * row_h
        x1_b, x2_b = 0, col_w
        crop_b = img[y1:y2, x1_b:x2_b]
        before_imgs.append(crop_b)
        
        # ฝั่งขวา: ภาพหลังซ่อม
        x1_a, x2_a = col_w, w
        crop_a = img[y1:y2, x1_a:x2_a]
        after_imgs.append(crop_a)
        
    return before_imgs, after_imgs

# เริ่มการประมวลผลเมื่ออัปโหลดไฟล์ครบถ้วน
if uploaded_report_p1 and uploaded_template:
    st.divider()
    st.subheader("2. ตรวจสอบและแก้ไขข้อมูลที่ตรวจจับพบ (Data Preview)")
    
    # ดึงข้อมูลตัวอักษรจากหน้า 1
    file_bytes = uploaded_report_p1.read()
    nparr_p1 = np.frombuffer(file_bytes, np.uint8)
    img_p1 = cv2.imdecode(nparr_p1, cv2.IMREAD_COLOR)
    
    # ค้นหาข้อความทั้งหมดในภาพ
    ocr_results = reader.readtext(img_p1, detail=0)
    full_text = " ".join(ocr_results)
    
    # จำลองการค้นหาค่าด้วยกลไกค้นหาคำสำคัญอย่างง่าย (สามารถเปลี่ยนเป็นพิกัดกล่องข้อความจำเพาะได้)
    job_no = "NE1-80216"  # ค่าเริ่มต้นหากระบบตรวจจับพลาด
    cust_no = "210075946"
    
    for text in ocr_results:
        if "NE1-" in text or "NE" in text:
            job_no = text
        if "2100" in text:
            cust_no = text

    # สร้างฟอร์มให้ผู้ใช้ตรวจสอบและแก้ไขค่าได้สดๆ
    col_ed1, col_ed2 = st.columns(2)
    with col_ed1:
        fin_job_no = st.text_input("เลขที่งาน (Job No.)", value=job_no)
        fin_cust_name = st.text_input("ชื่อลูกค้า / สถานี", value="บจ.เวฟ แอนด์ วิน พาวเวอร์ เมืองขอนแก่น")
    with col_ed2:
        fin_cust_no = st.text_input("รหัสลูกค้า (Customer No.)", value=cust_no)
        fin_date = st.text_input("วันที่ปฏิบัติงาน", value="22/06/2569")

    # ประมวลผลรูปภาพหน้า 2 (ถ้ามีการอัปโหลดมาร่วมด้วย)
    cropped_before, cropped_after = [], []
    if uploaded_report_p2:
        p2_bytes = uploaded_report_p2.read()
        cropped_before, cropped_after = crop_report_images(p2_bytes)
        st.success(f"ตรวจพบรูปภาพพร้อมตัดแบ่งสำเร็จ: ภาพก่อนซ่อม {len(cropped_before)} ภาพ และภาพหลังซ่อม {len(cropped_after)} ภาพ")
    
    st.divider()
    st.subheader("3. ดำเนินการส่งออกข้อมูลเข้าสู่เลย์เอาต์")
    
    if st.button("🚀 ยืนยันข้อมูลและเขียนลงไฟล์ Excel ปลายทาง"):
        try:
            # โหลดเทมเพลต Excel
            wb = load_workbook(uploaded_template)
            ws = wb.active # ทำงานที่ Sheet แรก
            
            # การหยอดข้อความลงพิกัดเซลล์ (ตัวอย่างตำแหน่ง สามารถเปลี่ยนให้ตรงกับ Layout จริงได้)
            ws['B3'] = fin_job_no
            ws['B4'] = fin_cust_no
            ws['B5'] = fin_cust_name
            ws['F3'] = fin_date
            
            # ทำการบันทึกภาพลงในเครื่องชั่วคราวและฝังลงใน Excel
            if cropped_before and cropped_after:
                # ตัวอย่างพิกัดการวางรูปใน Excel: ก่อนซ่อมคอลัมน์ D, หลังซ่อมคอลัมน์ H เรียงลงมาตามแถว
                for idx in range(len(cropped_before)):
                    row_offset = 10 + (idx * 5) # ขยับลงมาทีละ 5 แถวต่อหนึ่งคู่รูปภาพ
                    
                    # บันทึกภาพก่อนซ่อม
                    b_path = f"temp_b_{idx}.jpg"
                    cv2.imwrite(b_path, cropped_before[idx])
                    img_b = OpenpyxlImage(b_path)
                    img_b.width, img_b.height = 180, 130 # ปรับขนาดให้พอดีช่อง
                    ws.add_image(img_b, f'D{row_offset}')
                    
                    # บันทึกภาพหลังซ่อม
                    a_path = f"temp_a_{idx}.jpg"
                    cv2.imwrite(a_path, cropped_after[idx])
                    img_a = OpenpyxlImage(a_path)
                    img_a.width, img_a.height = 180, 130
                    ws.add_image(img_a, f'H{row_offset}')
            
            # บันทึกไฟล์ผลลัพธ์ลงสู่หน่วยความจำชั่วคราวเพื่อส่งให้ผู้ใช้ดาวน์โหลด
            output_filename = f"Completed_{fin_job_no}.xlsx"
            wb.save(output_filename)
            
            # ทำปุ่มดาวน์โหลดไฟล์ที่สำเร็จแล้ว
            with open(output_filename, "rb") as file:
                st.download_button(
                    label="📥 ดาวน์โหลดไฟล์ Excel ที่เสร็จสมบูรณ์",
                    data=file,
                    file_name=output_filename,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            st.balloons()
            
            # ลบไฟล์ภาพชั่วคราวออกเพื่อประหยัดพื้นที่ระบบ
            for idx in range(len(cropped_before)):
                if os.path.exists(f"temp_b_{idx}.jpg"): os.remove(f"temp_b_{idx}.jpg")
                if os.path.exists(f"temp_a_{idx}.jpg"): os.remove(f"temp_a_{idx}.jpg")
            if os.path.exists(output_filename): os.remove(output_filename)
                
        except Exception as e:
            st.error(f"เกิดข้อผิดพลาดในการเขียนไฟล์ Excel: {str(e)}")
else:
    st.info("💡 คำแนะนำ: กรุณาอัปโหลดเอกสารหน้าข้อมูลและไฟล์เทมเพลต Excel ทางด้านบนเพื่อเริ่มต้นระบบการทำงานอัตโนมัติ")
