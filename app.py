import streamlit as st
import pdfplumber
import pandas as pd
import io

# ตั้งค่าหน้าเว็บ
st.set_page_config(page_title="Thai PDF to Excel Converter", layout="wide")

st.title("📄 ระบบแปลง PDF ภาษาไทยเป็น Excel (Text to Digital)")
st.write("เครื่องมือนี้ช่วยดึงข้อมูลจากไฟล์ PDF ที่เป็นข้อความ (Digital PDF) ให้ออกมาเป็นตาราง Excel พร้อมใช้งาน")

uploaded_file = st.file_uploader("ลากไฟล์ PDF มาวางที่นี่ หรือคลิกเพื่อเลือกไฟล์", type="pdf")

if uploaded_file is not None:
    with st.spinner('กำลังประมวลผลเอกสารภาษาไทย...'):
        all_tables = []
        try:
            with pdfplumber.open(uploaded_file) as pdf:
                for i, page in enumerate(pdf.pages):
                    # ดึงข้อมูลตารางโดยเน้นการจัดการช่องว่าง (ดีต่อภาษาไทย)
                    tables = page.extract_tables()
                    for table in tables:
                        # กรองเอาเฉพาะตารางที่มีข้อมูล
                        if any(cell for row in table for cell in row if cell):
                            df = pd.DataFrame(table[1:], columns=table[0])
                            # ทำความสะอาดข้อมูลเบื้องต้น: ลบการขึ้นบรรทัดใหม่ในเซลล์
                            df = df.replace('\n', ' ', regex=True)
                            all_tables.append(df)
            
            if all_tables:
                st.success(f"✅ ดึงข้อมูลสำเร็จ! พบทั้งหมด {len(all_tables)} ตาราง")
                
                # แสดงตัวอย่างตารางและเตรียมไฟล์ดาวน์โหลด
                output = io.BytesIO()
                with pd.ExcelWriter(output, engine='openpyxl') as writer:
                    for idx, df in enumerate(all_tables):
                        st.subheader(f"ตารางที่ {idx + 1}")
                        st.dataframe(df, use_container_width=True)
                        df.to_excel(writer, sheet_name=f"Sheet_{idx+1}", index=False)
                
                output.seek(0)
                st.divider()
                st.download_button(
                    label="📥 ดาวน์โหลดไฟล์ Excel ทั้งหมด (.xlsx)",
                    data=output,
                    file_name="converted_data.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            else:
                st.warning("⚠️ ไม่พบโครงสร้างตารางในไฟล์นี้ หากเป็นไฟล์จากการสแกน (รูปภาพ) ระบบจะยังไม่รองรับในเวอร์ชันเริ่มต้นนี้ครับ")
        except Exception as e:
            st.error(f"เกิดข้อผิดพลาดในการอ่านไฟล์: {e}")