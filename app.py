import streamlit as st
import pandas as pd
from docx import Document
from io import BytesIO

st.set_page_config(page_title="Thống kê vận hành hồ chứa", layout="wide")
st.title("📊 THỐNG KÊ VẬN HÀNH HỒ CHỨA")

if "data" not in st.session_state:
    st.session_state.data = []

# ===== THÔNG SỐ CỐ ĐỊNH =====
st.subheader("1️⃣ Thông số cố định")
c1, c2, c3, c4 = st.columns(4)
MNDBT = c1.number_input("MNDBT (m)", value=0.0)
MNDGC = c2.number_input("MNDGC – Lũ thiết kế (m)", value=0.0)
MNC = c3.number_input("Mực nước chết (m)", value=0.0)
spillway = c4.number_input("Cao trình ngưỡng tràn (m)", value=0.0)

# ===== MỰC NƯỚC CAO NHẤT =====
st.subheader("2️⃣ Mực nước cao nhất (tối đa 6 ngày)")
max_list = []
for i in range(6):
    d = st.text_input(f"Ngày {i+1}", key=f"d{i}")
    l = st.text_input(f"Mực nước (m) {i+1}", key=f"l{i}")
    if d and l:
        max_list.append(f"{d} - {l}")
max_text = "; ".join(max_list)

# ===== QUAN TRẮC =====
st.subheader("3️⃣ Số liệu quan trắc")
c1, c2, c3 = st.columns(3)
obs_date = c1.text_input("Ngày quan trắc")
obs_7 = c2.number_input("Mực nước 07:00", value=0.0)
obs_13 = c3.number_input("Mực nước 13:00", value=0.0)

if st.button("➕ Thêm dữ liệu"):
    for time, level in [("07:00", obs_7), ("13:00", obs_13)]:
        status = "Đúng quy trình vận hành" if level < spillway else "Sai quy trình vận hành"
        st.session_state.data.append([
            obs_date, time, level, max_text,
            MNDBT, MNDGC, MNC, spillway, status
        ])

# ===== BẢNG =====
columns = [
    "Ngày quan trắc", "Giờ", "Mực nước QT (m)",
    "Mực nước cao nhất",
    "MNDBT", "MNDGC", "MNC", "Ngưỡng tràn",
    "Đánh giá"
]
df = pd.DataFrame(st.session_state.data, columns=columns)

def color_status(row):
    return ["color: green" if row["Đánh giá"].startswith("Đúng") else "color: red"] * len(row)

if not df.empty:
    st.dataframe(df.style.apply(color_status, axis=1), use_container_width=True)

# ===== XUẤT WORD =====
st.subheader("4️⃣ Xuất báo cáo Word")
if st.button("📄 Xuất Word"):
    if df.empty:
        st.warning("Chưa có dữ liệu")
    else:
        doc = Document()
        doc.add_heading("BẢNG THỐNG KÊ VẬN HÀNH HỒ CHỨA", level=1)
        table = doc.add_table(rows=1, cols=len(columns))
        table.style = "Table Grid"

        for i, col in enumerate(columns):
            table.rows[0].cells[i].text = col

        for _, row in df.iterrows():
            cells = table.add_row().cells
            for i, val in enumerate(row):
                cells[i].text = str(val)

        buffer = BytesIO()
        doc.save(buffer)

        st.download_button(
            "⬇️ Tải file Word",
            buffer.getvalue(),
            "Thong_ke_van_hanh_ho_chua.docx",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
