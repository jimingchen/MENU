import os
import base64
import subprocess
from datetime import datetime, timezone, timedelta
import streamlit as st

# 頁面基本設定
st.set_page_config(page_title="資料夾檔案檢視", layout="centered", initial_sidebar_state="collapsed")
st.markdown("<style>[data-testid='stSidebarNav'] {display: none;}</style>", unsafe_allow_html=True)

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

# 初始化縮放狀態
if 'zoom_level' not in st.session_state:
    st.session_state.zoom_level = 100

# ==========================================
# 1. 頂部 4 個指定按鈕：放大、縮小、恢復預設、返回主選單
# ==========================================
btn_col1, btn_col2, btn_col3, btn_col4 = st.columns(4)
with btn_col1:
    if st.button("➕ 畫面放大", use_container_width=True):
        st.session_state.zoom_level = min(st.session_state.zoom_level + 15, 200)
        st.rerun()
with btn_col2:
    if st.button("➖ 畫面縮小", use_container_width=True):
        st.session_state.zoom_level = max(st.session_state.zoom_level - 15, 70)
        st.rerun()
with btn_col3:
    if st.button("🔄 恢復預設", use_container_width=True):
        st.session_state.zoom_level = 100
        st.rerun()
with btn_col4:
    if st.button("⬅️ 返回主選單", use_container_width=True):
        st.session_state.fld_selected_file = None
        st.session_state.current_page = 'Main'
        st.switch_page("MENU.PY")

# 套用畫面縮放樣式
st.markdown(f"""
    <style>
    .block-container, div[data-testid="stVerticalBlock"] {{
        zoom: {st.session_state.zoom_level}%;
        -moz-transform: scale({st.session_state.zoom_level / 100});
        -moz-transform-origin: top center;
    }}
    </style>
""", unsafe_allow_html=True)

st.write("---")

# ==========================================
# 2. 取得傳入的資料夾名稱並列出檔案
# ==========================================
folder_name = st.session_state.get("target_folder", "")

if not folder_name:
    st.warning("未接收到資料夾參數，請從主選單重新進入。")
    st.stop()

st.subheader(f"📁 資料夾內容：{folder_name}")

if not os.path.exists(folder_name) or not os.path.isdir(folder_name):
    st.error(f"找不到資料夾「{folder_name}」，請確認資料夾是否存在於主目錄下。")
    st.stop()

# 篩選資料夾中的 .txt, .pdf, .mp4 檔案並排序
valid_exts = ('.txt', '.pdf', '.mp4')
files = sorted([
    f for f in os.listdir(folder_name)
    if os.path.isfile(os.path.join(folder_name, f)) and f.lower().endswith(valid_exts)
])

if not files:
    st.info(f"資料夾「{folder_name}」中沒有 TXT、PDF 或 MP4 檔案。")
else:
    for fname in files:
        fpath = os.path.join(folder_name, fname)
        f_lower = fname.lower()
        commit_time = get_github_commit_time(fpath)
        time_str = f"  ({commit_time})" if commit_time else ""

        if f_lower.endswith('.txt'):
            icon = "📝"
        elif f_lower.endswith('.pdf'):
            icon = "📄"
        else:
            icon = "🎬"

        if st.button(f"{icon} {fname}{time_str}", key=f"btn_{fname}", use_container_width=True):
            st.session_state.fld_selected_file = fname
            st.rerun()

# ==========================================
# 3. 檔案檢視與播放區塊
# ==========================================
selected_file = st.session_state.get("fld_selected_file", None)

if selected_file:
    full_path = os.path.join(folder_name, selected_file)
    st.write("---")
    
    h_col1, h_col2 = st.columns([3, 1])
    with h_col1:
        st.subheader(f"開啟檔案：{selected_file}")
    with h_col2:
        if st.button("✖️ 關閉檢視", use_container_width=True):
            st.session_state.fld_selected_file = None
            st.rerun()

    if not os.path.exists(full_path):
        st.error(f"找不到檔案：{full_path}")
    else:
        f_lower = selected_file.lower()

        # --- A. 播放 MP4 ---
        if f_lower.endswith('.mp4'):
            st.video(full_path)

        # --- B. 檢視 TXT ---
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
                mime="text/plain"
            )
            if txt_content.strip() == "":
                st.info("（此檔案目前為空白內容）")
            else:
                st.code(txt_content, language="text", wrap_lines=True)

        # --- C. 檢視 PDF ---
        elif f_lower.endswith('.pdf'):
            with open(full_path, "rb") as f:
                pdf_bytes = f.read()

            if 'fld_pdf_zoom' not in st.session_state:
                st.session_state.fld_pdf_zoom = 100

            ctrl_col1, ctrl_col2, ctrl_col3, ctrl_col4 = st.columns([2, 1, 1, 1])
            with ctrl_col1:
                st.download_button(label="📥 下載此 PDF 檔案", data=pdf_bytes, file_name=selected_file, mime="application/pdf", use_container_width=True)
            with ctrl_col2:
                if st.button("🔍 放大 PDF", use_container_width=True):
                    st.session_state.fld_pdf_zoom = min(st.session_state.fld_pdf_zoom + 25, 300)
                    st.rerun()
            with ctrl_col3:
                if st.button("🔎 縮小 PDF", use_container_width=True):
                    st.session_state.fld_pdf_zoom = max(st.session_state.fld_pdf_zoom - 25, 50)
                    st.rerun()
            with ctrl_col4:
                if st.button("100% 原始", use_container_width=True):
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