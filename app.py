import streamlit as st
import pandas as pd
import os
import re
from datetime import datetime
from io import BytesIO

# ===========================================================
# 🧠 Convert header "10/26-11/01" → "YYYY-MM" (start month)
# ===========================================================
def parse_header_to_yearmonth(header_str):
    """Chuyển header dạng '10/26-11/01' hoặc '12/30-01/05' sang 'YYYY-MM' (theo tháng bắt đầu)."""
    if pd.isna(header_str):
        return None
    s = str(header_str).strip()

    # Nếu đã là YYYY-MM hoặc YYYYMM
    if re.match(r"^\d{4}[-/]?(0[1-9]|1[0-2])$", s):
        s = re.sub(r"[-/]", "", s)
        return f"{s[:4]}-{s[4:6]}"

    # Tách phần start (trước dấu '-')
    parts = re.split(r"[-–]", s)
    start_str = parts[0].strip()

    # Parse start date mm/dd
    m_start = re.match(r"(?P<m>\d{1,2})[\/\-](?P<d>\d{1,2})", start_str)
    if not m_start:
        return None
    start_month = int(m_start.group("m"))

    # Xác định năm thông minh
    year_now = datetime.now().year
    if datetime.now().month - start_month > 6:
        year = year_now + 1
    elif start_month - datetime.now().month > 6:
        year = year_now - 1
    else:
        year = year_now

    return f"{year}-{start_month:02d}"


# ===========================================================
# 🔠 Helper: đổi ký tự cột sang index
# ===========================================================
def col_letter_to_index(letter):
    letter = letter.upper().strip()
    idx = 0
    for ch in letter:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


# ===========================================================
# ⚙️ Convert weekly → monthly summary
# ===========================================================
def convert_and_sum_monthly(df, header_row, col_start, col_end):
    df = pd.read_excel(df, header=header_row - 1, dtype=object)

    # Xác định vùng tuần
    start_idx = col_letter_to_index(col_start)
    end_idx = col_letter_to_index(col_end)
    total_cols = len(df.columns)
    if start_idx < 0 or start_idx >= total_cols:
        raise ValueError("Start column out of range.")
    if end_idx < start_idx:
        raise ValueError("End column must be >= start column.")
    if end_idx >= total_cols:
        end_idx = total_cols - 1

    # --- Convert header tuần → YYYY-MM ---
    original_cols = df.columns.tolist()
    new_columns = list(original_cols)
    for idx in range(start_idx, end_idx + 1):
        new_columns[idx] = parse_header_to_yearmonth(original_cols[idx])
    df.columns = new_columns

    # --- Numeric vùng tuần ---
    weekly_numeric = df.iloc[:, start_idx:end_idx + 1].apply(pd.to_numeric, errors="coerce").fillna(0)

    # --- Gom nhóm tháng theo vị trí thực tế ---
    month_pos_groups = {}
    for abs_idx in range(start_idx, end_idx + 1):
        month_key = df.columns[abs_idx]
        if month_key is None:
            continue
        month_pos_groups.setdefault(month_key, []).append(abs_idx)

    # --- Tính SUM từng tháng theo hàng ---
    monthly_df = pd.DataFrame(index=df.index)

    def month_sort_key(m):
        try:
            return pd.to_datetime(m, format="%Y-%m")
        except:
            return pd.Timestamp.max

    month_keys_sorted = sorted(month_pos_groups.keys(), key=month_sort_key)

    for month_key in month_keys_sorted:
        positions = month_pos_groups[month_key]
        rel_positions = [p - start_idx for p in positions]
        monthly_df[month_key] = weekly_numeric.iloc[:, rel_positions].sum(axis=1)

    # --- Move các cột tháng ra cuối ---
    before_df = df.iloc[:, :start_idx].reset_index(drop=True)
    after_df = df.iloc[:, end_idx + 1:].reset_index(drop=True)
    monthly_df = monthly_df.reset_index(drop=True)
    df_final = pd.concat([before_df, after_df, monthly_df], axis=1)

    return df_final


# ===========================================================
# 🌐 Streamlit App
# ===========================================================
st.set_page_config(page_title="Weekly → Monthly Summary", layout="centered")

st.title("📆 Weekly → Monthly Summary Converter")
st.caption("Convert weekly headers to YYYY-MM, sum by month, and move columns to end.")

uploaded_file = st.file_uploader("📤 Upload your Excel file", type=["xlsx", "xls"])

col1, col2, col3 = st.columns(3)
with col1:
    header_row = st.number_input("Header row (e.g. 2)", min_value=1, value=2)
with col2:
    col_start = st.text_input("Start column (e.g. P)", value="P").strip().upper()
with col3:
    col_end = st.text_input("End column (e.g. BE)", value="BE").strip().upper()

if uploaded_file:
    st.success("✅ File uploaded successfully!")

    if st.button("🚀 Convert → Monthly Summary"):
        try:
            df_result = convert_and_sum_monthly(uploaded_file, header_row, col_start, col_end)
            today_str = datetime.now().strftime("%Y%m%d")

            output = BytesIO()
            df_result.to_excel(output, index=False, sheet_name="Monthly_Summary")
            output.seek(0)

            st.success(f"✅ Successfully created {today_str}.xlsx")

            st.download_button(
                label=f"⬇️ Download {today_str}.xlsx",
                data=output,
                file_name=f"{today_str}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

            st.dataframe(df_result.head(20))

        except Exception as e:
            st.error(f"❌ Error: {e}")
else:
    st.info("📎 Please upload an Excel file to begin.")
