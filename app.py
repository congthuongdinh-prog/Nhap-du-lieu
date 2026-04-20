"""
Ứng dụng nhập liệu Streamlit — ghi dữ liệu vào file Excel.
"""

from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st

# File Excel lưu cùng thư mục với app
EXCEL_PATH = Path(__file__).resolve().parent / "du_lieu_nhap.xlsx"
COLUMNS = ["Họ tên", "Email", "Số điện thoại", "Ghi chú", "Thời gian nhập"]


def load_df() -> pd.DataFrame:
    if EXCEL_PATH.exists():
        return pd.read_excel(EXCEL_PATH, engine="openpyxl")
    return pd.DataFrame(columns=COLUMNS)


def append_row(ho_ten: str, email: str, sdt: str, ghi_chu: str) -> None:
    df = load_df()
    for col in COLUMNS:
        if col not in df.columns:
            df[col] = None
    df = df.reindex(columns=COLUMNS)
    new = pd.DataFrame(
        [
            {
                "Họ tên": ho_ten.strip(),
                "Email": email.strip(),
                "Số điện thoại": sdt.strip(),
                "Ghi chú": ghi_chu.strip(),
                "Thời gian nhập": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }
        ]
    )
    df = pd.concat([df, new], ignore_index=True)
    df.to_excel(EXCEL_PATH, index=False, engine="openpyxl")


st.set_page_config(page_title="Nhập liệu → Excel", page_icon="📊", layout="centered")

st.title("📊 Nhập liệu vào Excel")
st.caption(f"Dữ liệu được lưu tại: `{EXCEL_PATH.name}`")

with st.form("form_nhap", clear_on_submit=True):
    st.subheader("Thông tin mới")
    ho_ten = st.text_input("Họ tên", placeholder="Nguyễn Văn A")
    email = st.text_input("Email", placeholder="email@example.com")
    sdt = st.text_input("Số điện thoại", placeholder="0901234567")
    ghi_chu = st.text_area("Ghi chú", placeholder="Ghi chú thêm (tuỳ chọn)", height=100)
    submitted = st.form_submit_button("Lưu vào Excel", type="primary")

if submitted:
    if not ho_ten.strip():
        st.error("Vui lòng nhập họ tên.")
    else:
        try:
            append_row(ho_ten, email, sdt, ghi_chu)
            st.success("Đã lưu dòng mới vào file Excel.")
        except Exception as e:
            st.error(f"Không ghi được file: {e}")

st.divider()
st.subheader("Dữ liệu hiện có")
df_show = load_df()
if df_show.empty:
    st.info("Chưa có dòng nào. Hãy nhập form phía trên.")
else:
    st.dataframe(df_show, use_container_width=True, hide_index=True)
