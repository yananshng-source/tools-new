# pages/1_网页表格抓取.py
import streamlit as st
from datetime import datetime

from common import setup_page, show_sidebar_logs, log, scrape_table

setup_page()
show_sidebar_logs()

st.subheader("网页表格抓取（手动填充版）🔥")
st.markdown("支持：复杂网页抓取 + 多表合并 + 手动填充")

if "recent_logs" not in st.session_state:
    st.session_state.recent_logs = []

urls_text = st.text_area(
    "输入网页URL列表（每行一个）",
    height=160,
    placeholder="https://xxx\nhttps://xxx",
    key="tab1_urls"
)

manual_cols_input = st.text_input(
    "手动填充列（选填）",
    placeholder="例如: 省份,批次,科类（支持中文逗号）",
    key="tab1_fill"
)

with st.expander("🔧 高级选项", expanded=False):
    debug_mode = st.checkbox("显示日志", value=True, key="tab1_debug")

if st.button("🚀 开始抓取", type="primary", key="tab1_run"):
    url_list = [u.strip() for u in urls_text.splitlines() if u.strip()]
    if not url_list:
        st.warning("⚠️ 请先输入URL")
        st.stop()

    import re
    if manual_cols_input:
        fill_cols = re.split(r"[,\，]", manual_cols_input)
        fill_cols = [c.strip() for c in fill_cols if c.strip()] or None
    else:
        fill_cols = None

    if fill_cols:
        st.info(f"🧠 当前填充列: {fill_cols}")
    else:
        st.info("🧠 未设置填充列（将不进行填充）")

    status_placeholder = st.empty()
    progress_bar = st.progress(0)
    status_placeholder.info(f"🔄 正在抓取 {len(url_list)} 个网页...")

    def progress_callback(i, total):
        progress_bar.progress(i / total)

    with st.spinner("抓取中，请稍候..."):
        output = scrape_table(url_list, fill_cols=fill_cols, progress_callback=progress_callback)

    if output:
        status_placeholder.success("✅ 抓取完成！")
        total_size = len(output.getvalue()) / 1024
        st.success(f"**抓取结果**\n- 文件大小: {total_size:.1f} KB\n- 已合并所有表格 ✅\n- 已处理复杂结构 ✅")
        st.download_button(
            "📥 下载Excel",
            data=output.getvalue(),
            file_name=f"网页抓取_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
            type="primary",
            key="tab1_dl"
        )
    else:
        status_placeholder.error("❌ 未抓取到表格数据")

if debug_mode:
    with st.expander("📋 处理日志", expanded=False):
        for log_entry in st.session_state.recent_logs[-50:]:
            st.text(log_entry)