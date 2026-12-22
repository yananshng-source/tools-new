# pages/2_网页图片下载.py
import os
import tempfile
import streamlit as st

from common import setup_page, show_sidebar_logs, log, download_images_from_urls, create_zip_download

setup_page()
show_sidebar_logs()

st.subheader("网页图片下载")
st.markdown("同时抓取多个链接的图片，适用于招生快讯类图片类的录取数据")

urls_text2 = st.text_area("输入网页URL列表（每行一个）", height=160, key="img_urls")

st.info(f"当前工作目录: `{os.getcwd()}`")
st.info(f"临时文件目录: `{tempfile.gettempdir()}`")

col1, col2 = st.columns([1, 3])
with col1:
    if st.button("下载图片", key="img_download"):
        url_list = [u.strip() for u in urls_text2.splitlines() if u.strip()]
        if not url_list:
            st.warning("请先输入有效URL列表")
        else:
            try:
                output_dir, files, errors = download_images_from_urls(url_list)
                st.success(f"✅ 完成！共下载 {len(files)} 张图片")
                st.success(f"📁 保存到: `{output_dir}`")

                if files:
                    st.subheader("📄 下载的文件列表:")
                    zip_buffer = create_zip_download(files)
                    st.download_button(
                        label="📦 下载所有图片(ZIP)",
                        data=zip_buffer.getvalue(),
                        file_name="downloaded_images.zip",
                        mime="application/zip",
                        key="img_zip_dl"
                    )
                    for i, file_path in enumerate(files, 1):
                        file_name = os.path.basename(file_path)
                        file_size = os.path.getsize(file_path) if os.path.exists(file_path) else 0
                        c1, c2 = st.columns([3, 1])
                        with c1:
                            st.write(f"{i}. **{file_name}** ({file_size} bytes)")
                        with c2:
                            with open(file_path, 'rb') as f:
                                st.download_button(
                                    f"下载{i}",
                                    f.read(),
                                    file_name=file_name,
                                    key=f"single_{i}"
                                )
                        try:
                            st.image(file_path, caption=file_name, width=300)
                        except Exception as e:
                            st.write(f"预览失败: {e}")

                if errors:
                    st.warning(f"有 {len(errors)} 个错误:")
                    for error in errors[-5:]:
                        st.error(error)

            except Exception as e:
                log(f"下载图片失败: {e}", level="error")
                st.error(f"下载图片出错: {e}")