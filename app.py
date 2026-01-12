import streamlit as st
import pandas as pd
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from io import BytesIO

st.title("WeChat Investor Database - v0.2")

# File uploaders
uid_file = st.file_uploader("上传 UID 对应文件 (UID map.xlsx)", type=["xlsx"])
data_file = st.file_uploader("上传 Citco 原始数据 (Market Value Statement)", type=["xlsx"])

st.divider()

# Load UID mapping
uid_map = {}
if uid_file is not None:
    uid_df = pd.read_excel(uid_file)
    # Filter out entries marked as "removed" in column C (Unnamed: 2)
    if "Unnamed: 2" in uid_df.columns:
        uid_df = uid_df[uid_df["Unnamed: 2"] != "removed"]
    # Create mapping: Name -> UID
    uid_map = dict(zip(uid_df.iloc[:, 0], uid_df.iloc[:, 1]))

# Tabs
tab1, tab2 = st.tabs(["净值报告", "认购记录"])

with tab1:
    col1, col2 = st.columns(2)
    with col1:
        last_month_date = st.date_input("期初日期 (YYYY/MM/DD):")
    with col2:
        this_month_date = st.date_input("期末日期 (YYYY/MM/DD):")

    # Button to confirm dates and generate report
    generate_report = st.button("生成净值报告", type="primary")

    if generate_report:
        if data_file is None:
            st.error("请先上传 Citco 原始数据文件。")
        elif not uid_map:
            st.error("请先上传 UID 对应文件。")
        else:
            raw_data = pd.read_excel(data_file)

            # Process NAV statement data
            nav_data = []
            for _, row in raw_data.iterrows():
                name = row["IA_NAME"]
                user_id = uid_map.get(name)
                if user_id is None:
                    continue

                # Handle zero NAV values
                nav_from = row["NAV_NET_VALUE_FROM"]
                if nav_from == 0:
                    nav_from = 1000

                nav_to = row["NAV_NET_VALUE_TO"]
                performance = (nav_to / nav_from - 1) * 100

                nav_data.append({
                    "Name": name,
                    "UserId": user_id,
                    "Class": row["SPC_DESC"],
                    "Product": row["SSS_DESC"],
                    "期初Date": last_month_date,
                    "期初净值": nav_from,
                    "期末Date": this_month_date,
                    "期末净值": nav_to,
                    "期间业绩表现": f"{performance:.2f}%",
                    "单位数": row["HLD_SHR_BAL_TO"],
                    "单位净值": nav_to,
                    "投资价值": row["HLD_NET_MRKT_VALUE_TO"],
                })

            if nav_data:
                nav_df = pd.DataFrame(nav_data)
                st.dataframe(nav_df, height=400)

                # Create Excel with multi-level headers
                wb = Workbook()
                ws = wb.active

                # Write headers (matching exact format)
                ws.append([
                    "Name", "UserId", "Class", "Product",
                    "期初单位净值", "", "期末单位净值", "",
                    "期间业绩表现", "单位数", "单位净值", "投资价值"
                ])
                ws.append([
                    "", "", "", "",
                    "Date", "净值", "Date", "净值",
                    "", "", "", ""
                ])

                # Write data rows
                for r in dataframe_to_rows(nav_df, index=False, header=False):
                    ws.append(r)

                # Auto-adjust column widths
                for col in ws.columns:
                    max_len = 0
                    col_letter = col[0].column_letter
                    for cell in col:
                        try:
                            cell_len = len(str(cell.value)) if cell.value else 0
                            if cell_len > max_len:
                                max_len = cell_len
                        except:
                            pass
                    ws.column_dimensions[col_letter].width = max_len + 2

                # Save to buffer
                buffer = BytesIO()
                wb.save(buffer)
                buffer.seek(0)

                st.download_button(
                    label="下载净值报告",
                    data=buffer,
                    file_name="nav_statement_data.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            else:
                st.warning("没有匹配的数据，请检查 UID 映射文件。")

with tab2:
    if data_file is not None and uid_map:
        raw_data = pd.read_excel(data_file)

        # Create combined key for grouping
        raw_data["name_class"] = raw_data["IA_NAME"].astype(str) + "&" + raw_data["SPC_DESC"].astype(str)

        # Calculate net amounts per name_class
        grouped = raw_data.groupby("name_class").agg({
            "NET_AMT_IN": "sum",
            "NET_AMT_OUT": "sum"
        }).reset_index()
        grouped["Net Amount"] = grouped["NET_AMT_IN"] + grouped["NET_AMT_OUT"]

        # Split name_class back into Name and Class (use n=1 to limit to exactly 2 parts)
        split_result = grouped["name_class"].str.split("&", n=1, expand=True)
        grouped["Name"] = split_result[0]
        grouped["Class"] = split_result[1]
        grouped["UID"] = grouped["Name"].map(uid_map)

        # Filter out entries without UID mapping
        sub_df = grouped[grouped["UID"].notna()][["Name", "Class", "UID", "Net Amount"]]

        st.dataframe(sub_df, height=600)
    elif data_file is None:
        st.info("请上传 Citco 原始数据文件。")
    elif not uid_map:
        st.info("请上传 UID 对应文件。")
