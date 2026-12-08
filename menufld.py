import os
import html
import base64
import subprocess
import urllib.parse
from datetime import datetime, timezone, timedelta
import streamlit as st

@st.cache_data(ttl=600)
def get_github_commit_time(filepath):
    """取得檔案最後一次推送至 GitHub 或本機修改的台灣時間"""
    if not os.path.exists(filepath):
        return ""
    try:
        cmd = ["git", "log", "-1", "--format=%ct", "--", filepath]
        timestamp_str = subprocess.check_output(cmd, stderr=subprocess.DEVNULL).decode("utf-8").strip()
        if timestamp_str:
            tw_tz = timezone(timedelta(hours=8))
            dt = datetime.fromtimestamp(int(timestamp_str), tz=tw_tz)
            return dt.strftime("%Y/%m/%d %H:%M")
    except Exception:
        pass
    try:
        mtime = os.path.getmtime(filepath)
        tw_tz = timezone(timedelta(hours=8))
        dt = datetime.fromtimestamp(mtime, tz=tw_tz)
        return dt.strftime("%Y/%m/%d %H:%M")
    except Exception:
        return ""

def show_folder(folder_name):
    """顯示指定資料夾內的 TXT、PDF、MP4、DOCX 檔案並支援開啟檢視"""
    # 頂部返回主選單按鈕
    col1, col2 = st.columns([1, 3])
    with col1:
        if st.button("⬅️ 返回主選單", use_container_width=True):
            st.session_state.fld_selected_file = None
            st.session_state.target_folder = ""
            st.query_params.clear()
            st.session_state.current_page = 'Main'
            st.rerun()

    st.write("---")

    if not folder_name:
        st.warning("未接收到資料夾參數，請從主選單重新進入。")
        return

    st.subheader(f"📁 資料夾內容：{folder_name} , 請點選檔案")

    if not os.path.exists(folder_name) or not os.path.isdir(folder_name):
        st.error(f"找不到資料夾「{folder_name}」，請確認資料夾是否存在於主目錄下。")
        return

    # 篩選資料夾中的 .txt, .pdf, .mp4, .docx 檔案並排序
    valid_exts = ('.txt', '.pdf', '.mp4', '.docx')
    files = sorted([
        f for f in os.listdir(folder_name)
        if os.path.isfile(os.path.join(folder_name, f)) and f.lower().endswith(valid_exts)
    ])

    if not files:
        st.info(f"資料夾「{folder_name}」中沒有 TXT、PDF、MP4 或 DOCX 檔案。")
    else:
        # 檔名與日期呈現之屬性與 menu.py 相同
        html_content = "<div style='line-height: 1.5; font-family: sans-serif; font-size: 18px; word-break: break-all;'>"
        link_style = "color: #1a73e8; text-decoration: underline; font-weight: bold;"
        encoded_folder = urllib.parse.quote(folder_name)

        is_first_line = True
        for fname in files:
            fpath = os.path.join(folder_name, fname)
            f_lower = fname.lower()
            commit_time = get_github_commit_time(fpath)
            time_badge = f"<span style='color: #d93025; font-size: 15px; margin-left: 14px; font-weight: bold;'>({commit_time})</span>" if commit_time else ""

            if f_lower.endswith('.txt'):
                icon = "📝"
            elif f_lower.endswith('.pdf'):
                icon = "📄"
            elif f_lower.endswith('.docx'):
                icon = "📘"
            else:
                icon = "🎬"

            top_margin = 0 if is_first_line else 12
            is_first_line = False
            line_style = f"margin-left: 50px; margin-top: {top_margin}px; margin-bottom: 0px; padding: 0px; display: block;"

            encoded_fname = urllib.parse.quote(fname)
            safe_fname = html.escape(fname)
            html_content += f"<span style='{line_style}'><a href='?open_folder={encoded_folder}&fld_file={encoded_fname}' target='_self' style='{link_style}'>{icon} {safe_fname}</a>{time_badge}</span>"

        html_content += "</div>"
        st.markdown(html_content, unsafe_allow_html=True)

    # 檔案檢視與播放區塊
    selected_file = st.session_state.get("fld_selected_file", None)

    if selected_file:
        full_path = os.path.join(folder_name, selected_file)
        st.write("---")

        h_col1, h_col2 = st.columns([3, 1])
        with h_col1:
            st.subheader(f"開啟檔案：{selected_file}")
        with h_col2:
            if st.button("✖️ 關閉檢視", key="fld_close_view", use_container_width=True):
                st.session_state.fld_selected_file = None
                st.query_params.clear()
                st.rerun()

        if not os.path.exists(full_path):
            st.error(f"找不到檔案：{full_path}")
        else:
            f_lower = selected_file.lower()

            # A. 播放 MP4
            if f_lower.endswith('.mp4'):
                st.video(full_path)

            # B. 檢視 TXT
            elif f_lower.endswith('.txt'):
                with open(full_path, "rb") as f:
                    txt_bytes = f.read()
                try:
                    txt_content = txt_bytes.decode("utf-8-sig")
                except UnicodeDecodeError:
                    try:
                        txt_content = txt_bytes.decode("cp950")
                    except Exception:
                        txt_content = txt_bytes.decode("utf-8", errors="replace")

                st.download_button(
                    label="📥 下載此 TXT 檔案",
                    data=txt_bytes,
                    file_name=selected_file,
                    mime="text/plain",
                    key="fld_dl_txt"
                )
                if txt_content.strip() == "":
                    st.info("（此檔案目前為空白內容）")
                else:
                    st.code(txt_content, language="text", wrap_lines=True)

            # C. 檢視 PDF
            elif f_lower.endswith('.pdf'):
                with open(full_path, "rb") as f:
                    pdf_bytes = f.read()

                if 'fld_pdf_zoom' not in st.session_state:
                    st.session_state.fld_pdf_zoom = 100

                ctrl_col1, ctrl_col2, ctrl_col3, ctrl_col4 = st.columns([2, 1, 1, 1])
                with ctrl_col1:
                    st.download_button(
                        label="📥 下載此 PDF 檔案",
                        data=pdf_bytes,
                        file_name=selected_file,
                        mime="application/pdf",
                        use_container_width=True,
                        key="fld_dl_pdf"
                    )
                with ctrl_col2:
                    if st.button("🔍 放大 PDF", key="fld_pdf_zoom_in", use_container_width=True):
                        st.session_state.fld_pdf_zoom = min(st.session_state.fld_pdf_zoom + 25, 300)
                        st.rerun()
                with ctrl_col3:
                    if st.button("🔎 縮小 PDF", key="fld_pdf_zoom_out", use_container_width=True):
                        st.session_state.fld_pdf_zoom = max(st.session_state.fld_pdf_zoom - 25, 50)
                        st.rerun()
                with ctrl_col4:
                    if st.button("100% 原始", key="fld_pdf_zoom_reset", use_container_width=True):
                        st.session_state.fld_pdf_zoom = 100
                        st.rerun()

                try:
                    import fitz
                    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
                    st.caption(f"共 {len(doc)} 頁｜目前縮放比例：**{st.session_state.fld_pdf_zoom}%**")
                    target_width = int(700 * (st.session_state.fld_pdf_zoom / 100))
                    html_images = "<div style='overflow-x: auto; border: 1px solid #ddd; padding: 10px; background-color: #f9f9f9;'>"
                    for page_num in range(len(doc)):
                        page = doc.load_page(page_num)
                        pix = page.get_pixmap(matrix=fitz.Matrix(3.0, 3.0))
                        img_b64 = base64.b64encode(pix.tobytes("png")).decode("utf-8")
                        html_images += f"<img src='data:image/png;base64,{img_b64}' style='width: {target_width}px; max-width: none; display: block; margin-bottom: 12px;' />"
                    html_images += "</div>"
                    st.markdown(html_images, unsafe_allow_html=True)
                except Exception as e:
                    st.warning(f"無法直接預覽畫面，請點擊上方下載按鈕檢視。（原因：{e}）")

            # D. 檢視 DOCX (無需安裝 Office，支援文字、圖片與表格)
            elif f_lower.endswith('.docx'):
                with open(full_path, "rb") as f:
                    docx_bytes = f.read()

                st.download_button(
                    label="📥 下載此 Word (.docx) 檔案",
                    data=docx_bytes,
                    file_name=selected_file,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    key="fld_dl_docx"
                )

                try:
                    import io
                    import zipfile
                    import pandas as pd
                    from docx import Document
                    doc = Document(io.BytesIO(docx_bytes))
                    has_content = False

                    # 1. 讀取所有段落文字
                    paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
                    if paragraphs:
                        st.markdown((chr(10) * 2).join(paragraphs))
                        has_content = True

                    # 2. 讀取文件內嵌圖片
                    with zipfile.ZipFile(io.BytesIO(docx_bytes)) as z:
                        media_files = sorted([
                            name for name in z.namelist()
                            if name.startswith("word/media/") and name.lower().endswith(('.png', '.jpg', '.jpeg', '.gif', '.bmp', '.webp'))
                        ])
                        if media_files:
                            for media in media_files:
                                st.image(z.read(media), use_container_width=True)
                            has_content = True

                    # 3. 讀取文件內含表格
                    if doc.tables:
                        st.write("---")
                        st.caption("📊 文件內含表格內容：")
                        for table in doc.tables:
                            table_data = [[cell.text.strip() for cell in row.cells] for row in table.rows]
                            if len(table_data) > 1:
                                st.dataframe(pd.DataFrame(table_data[1:], columns=table_data[0]), use_container_width=True)
                            elif table_data:
                                st.dataframe(pd.DataFrame(table_data), use_container_width=True)
                        has_content = True

                    if not has_content:
                        st.info("（此文件目前無可預覽之文字、圖片或表格內容）")
                except Exception as e:
                    st.warning(f"無法直接預覽 Word 內容，請點擊上方下載按鈕檢視。（原因：{e}）")
