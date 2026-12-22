# pages/3_Excel日期处理.py
import traceback
from io import BytesIO
from datetime import datetime

import pandas as pd
import streamlit as st

from common import setup_page, show_sidebar_logs, log, progress_iter, process_date_range

setup_page()
show_sidebar_logs()

st.subheader("Excel日期处理")

uploaded_file2 = st.file_uploader("上传Excel文件", type=["xlsx", "xls"], key="date_excel")
year = st.number_input("年份（用于补全）", value=datetime.now().year, key="date_year")
date_col = st.text_input("日期列名", value="日期", key="date_col")

if uploaded_file2:
    try:
        df2 = pd.read_excel(uploaded_file2)
        st.write("原始数据预览", df2.head())

        if st.button("处理日期", key="date_btn"):
            try:
                start_times, end_times, originals = [], [], []
                for d in progress_iter(list(df2[date_col]), text="日期处理中"):
                    orig, start, end = process_date_range(d, int(year))
                    originals.append(orig)
                    start_times.append(start)
                    end_times.append(end)

                df2_result = df2.copy()
                insert_at = df2_result.columns.get_loc(date_col) + 1
                df2_result.insert(insert_at, '开始时间', start_times)
                df2_result.insert(insert_at + 1, '结束时间', end_times)

                st.write("处理结果预览", df2_result.head())

                towrite2 = BytesIO()
                df2_result.to_excel(towrite2, index=False)
                towrite2.seek(0)

                st.download_button(
                    "下载日期处理结果Excel",
                    data=towrite2.getvalue(),
                    file_name="日期处理结果.xlsx",
                    key="date_dl"
                )
                st.success("日期处理完成")
            except Exception as e:
                log(f"日期处理失败: {e}\n{traceback.format_exc()}", level="error")
                st.error("日期处理出错，详情见日志")
    except Exception as e:
        log(f"读取上传文件失败: {e}", level="error")
        st.error("无法读取上传的 Excel 文件")