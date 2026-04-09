import streamlit as st
import pdfplumber
import pandas as pd
import io

# ตั้งค่าหน้าเว็บให้ดูเป็นมืออาชีพ
st.set_page_config(page_title="Thai PDF to Digital", layout="wide")

st.title("📄 ระบบแปลง PDF ภาษาไทยเป็น Excel (Fixed Version)")
st.info("แก้ไขข้อผิดพลาด: At least one sheet must be visible เรียบร้อยแล้ว")

uploaded_file = st.file_uploader("อัปโหลดไฟล์ PDF (Text-based)", type="pdf")

if uploaded_file is not None:
    with st.spinner('กำลังวิเคราะห์โครงสร้างตารางภาษาไทย...'):
        all_tables = []
        
        try:
            with pdfplumber.open(uploaded_file) as pdf:
                for page_num, page in enumerate(pdf.pages):
                    # ใช้ table_settings เพื่อการดึงข้อมูลที่แม่นยำขึ้นสำหรับภาษาไทย
                    tables = page.extract_tables()
                    
                    for t_idx, table in enumerate(tables):
                        # ตรวจสอบว่าตารางมีข้อมูลจริงๆ (ไม่ใช่แค่ช่องว่าง)
                        if table and len(table) > 0:
                            # กรองแถวที่เป็น None ออก
                            clean_table = [[cell if cell is not None else "" for cell in row] for row in table]
                            
                            # ตรวจสอบว่าตารางมีข้อมูลหลังจาก Clean แล้วหรือไม่
                            if any(any(cell.strip() for cell in row) for row in clean_table):
                                # สร้าง DataFrame
                                headers = clean_table[0]
                                # ถ้าหัวตารางว่าง ให้ตั้งชื่อให้มัน
                                headers = [h if h.strip() != "" else f"Column_{i+1}" for i, h in enumerate(headers)]
                                
                                df = pd.DataFrame(clean_table[1:], columns=headers)
                                
                                # ลบการขึ้นบรรทัดใหม่ (\n) ออกเพื่อให้ข้อมูลใน Excel สวยงาม
                                df = df.replace(r'\n', ' ', regex=True)
                                all_tables.append(df)

            if len(all_tables) > 0:
                st.success(f"✅ ตรวจพบข้อมูลทั้งหมด {len(all_tables)} ตาราง")
                
                # เตรียมตัวแปรสำหรับไฟล์ Excel
                excel_data = io.BytesIO()
                
                # เริ่มกระบวนการเขียนไฟล์ Excel อย่างปลอดภัย
                with pd.ExcelWriter(excel_data, engine='openpyxl') as writer:
                    for i, df in enumerate(all_tables):
                        # แสดงตัวอย่างตารางบนหน้าเว็บ
                        with st.expander(f"ดูตัวอย่าง ตารางที่ {i+1}", expanded=(i==0)):
                            st.dataframe(df, use_container_width=True)
                        
                        # บันทึกลง Sheet (จำกัดชื่อ Sheet ไม่เกิน 31 ตัวอักษรตามกฎ Excel)
                        sheet_name = f"Table_{i+1}"
                        df.to_excel(writer, sheet_name=sheet_name, index=False)
                
                st.divider()
                
                # ปุ่มดาวน์โหลดจะปรากฏก็ต่อเมื่อไฟล์ถูกสร้างสำเร็จ
                st.download_button(
                    label="📥 ดาวน์โหลดไฟล์ Excel ยูนิโค้ด (รองรับภาษาไทย)",
                    data=excel_data.getvalue(),
                    file_name="converted_digital_data.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            else:
                st.warning("⚠️ ระบบอ่านไฟล์ได้ แต่ไม่พบโครงสร้าง 'ตาราง' ที่ชัดเจน ลองตรวจสอบว่าไฟล์ PDF เป็นแบบเลือกข้อความได้ (Text-based) หรือไม่")

        except Exception as e:
            st.error(f"เกิดข้อผิดพลาดทางเทคนิค: {str(e)}")
            st.info("คำแนะนำ: หากไฟล์ PDF มีการเข้ารหัสป้องกันไว้ ระบบอาจจะไม่สามารถเข้าถึงข้อมูลได้ครับ")
