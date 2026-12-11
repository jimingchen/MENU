import os
import io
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

def render_docx_to_html(docx_bytes):
    """將 DOCX 依原始圖文順序轉換為保留顏色、粗體、大小、超連結、所有底色與 RWD 自適應的 HTML"""
    from docx import Document
    from docx.oxml.text.paragraph import CT_P
    from docx.oxml.table import CT_Tbl
    from docx.table import Table
    from docx.text.paragraph import Paragraph
    from docx.text.run import Run
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    doc = Document(io.BytesIO(docx_bytes))
    html_parts = [
        "<div style='background-color: #ffffff; color: #000000; padding: 16px; "
        "border: 1px solid #e0e0e0; border-radius: 8px; overflow-x: auto; "
        "font-family: \"Microsoft JhengHei\", \"PingFang TC\", sans-serif;'>"
    ]
    has_content = False
    rendered_rids = set()

    highlight_map = {
        "YELLOW": "#ffff00", "GREEN": "#00ff00", "CYAN": "#00ffff",
        "MAGENTA": "#ff00ff", "BLUE": "#0000ff", "RED": "#ff0000",
        "DARK_BLUE": "#000080", "DARK_CYAN": "#008080", "DARK_GREEN": "#008000",
        "DARK_MAGENTA": "#800080", "DARK_RED": "#800000", "DARK_YELLOW": "#808000",
        "GRAY_25": "#c0c0c0", "GRAY_50": "#808080", "BLACK": "#000000"
    }

    def get_shading_color(element):
        """擷取 XML 元素上的底色網底 (<w:shd w:fill="...">)，支援淺藍等自訂背景色"""
        if element is None:
            return None
        for child in element:
            if child.tag.endswith('}shd') or child.tag == 'shd':
                for attr_k, attr_v in child.attrib.items():
                    if attr_k.endswith('}fill') or attr_k == 'fill':
                        val = attr_v.strip().lstrip('#')
                        if val and val.lower() not in ('auto', 'none', 'clear'):
                            return f"#{val}"
        return None

    def extract_images_from_element(elem, align_css):
        """從任意 XML 元素（包含段落、超連結、文字框、VML 舊版圖片）擷取所有圖片"""
        nonlocal has_content
        img_html = ""
        for node in elem.iter():
            tag_name = node.tag.split('}')[-1] if '}' in node.tag else node.tag
            if tag_name in ('blip', 'imagedata'):
                rid = None
                for attr_k, attr_v in node.attrib.items():
                    if attr_k.endswith('}embed') or attr_k.endswith('}id') or attr_k in ('r:embed', 'r:id'):
                        rid = attr_v
                        break
                if rid and rid in doc.part.related_parts:
                    img_part = doc.part.related_parts[rid]
                    if getattr(img_part, 'content_type', '').startswith('image/'):
                        rendered_rids.add(rid)
                        img_b64 = base64.b64encode(img_part.blob).decode("utf-8")
                        content_type = img_part.content_type or "image/png"
                        img_html += (
                            f"<div style='margin: 12px 0; text-align: {align_css};'>"
                            f"<img src='data:{content_type};base64,{img_b64}' "
                            f"style='max-width: 100%; height: auto; border-radius: 4px;' />"
                            f"</div>"
                        )
                        has_content = True
        return img_html

    def format_run_html(run, default_link=False):
        """格式化單一文字區塊的樣式（顏色、大小、粗體、斜體、底線、螢光底色與網底背景色）"""
        nonlocal has_content
        if not run.text:
            return ""
        styles = []
        if run.font.color and run.font.color.rgb:
            styles.append(f"color: #{run.font.color.rgb};")
        elif default_link:
            styles.append("color: #0563C1;")

        if run.font.size:
            styles.append(f"font-size: {run.font.size.pt}pt;")
        else:
            styles.append("font-size: 12pt;")

        if run.bold:
            styles.append("font-weight: bold;")
        if run.italic:
            styles.append("font-style: italic;")

        if run.underline or default_link:
            styles.append("text-decoration: underline;")

        # 同時支援 Word 螢光筆 (highlight) 與 字元底色網底 (w:shd，如淺藍底色)
        bg_applied = False
        if run.font.highlight_color:
            hl_name = str(run.font.highlight_color).split('.')[-1].split(' ')[0]
            if hl_name in highlight_map:
                styles.append(f"background-color: {highlight_map[hl_name]}; padding: 1px 2px;")
                bg_applied = True
        if not bg_applied:
            shd_color = get_shading_color(run._element.rPr)
            if shd_color:
                styles.append(f"background-color: {shd_color}; padding: 1px 2px;")

        escaped = html.escape(run.text).replace("  ", "&nbsp;&nbsp;").replace("\n", "<br>")
        style_str = " ".join(styles)
        has_content = True
        return f"<span style='{style_str}'>{escaped}</span>"

    def parse_paragraph(para):
        nonlocal has_content
        align_css = "left"
        if para.alignment == WD_ALIGN_PARAGRAPH.CENTER:
            align_css = "center"
        elif para.alignment == WD_ALIGN_PARAGRAPH.RIGHT:
            align_css = "right"
        elif para.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
            align_css = "justify"

        p_inner_html = ""
        p_inner_html += extract_images_from_element(para._element, align_css)

        # 依序遍歷段落底層 XML 子元素，同時處理一般文字 (<w:r>) 與 超連結 (<w:hyperlink>)
        for child in para._element:
            tag_name = child.tag.split('}')[-1] if '}' in child.tag else child.tag
            if tag_name == 'r':
                run = Run(child, para)
                p_inner_html += format_run_html(run)
            elif tag_name == 'hyperlink':
                rid = None
                anchor = None
                for attr_k, attr_v in child.attrib.items():
                    if attr_k.endswith('}id') or attr_k == 'r:id':
                        rid = attr_v
                    elif attr_k.endswith('}anchor') or attr_k == 'anchor':
                        anchor = attr_v
                url = ""
                if rid and rid in doc.part.rels:
                    url = doc.part.rels[rid].target_ref
                elif anchor:
                    url = f"#{anchor}"

                link_inner = ""
                for sub_node in child:
                    sub_tag = sub_node.tag.split('}')[-1] if '}' in sub_node.tag else sub_node.tag
                    if sub_tag == 'r':
                        run = Run(sub_node, para)
                        link_inner += format_run_html(run, default_link=True)

                if not link_inner:
                    raw_text = "".join(node.text for node in child.iter() if node.text)
                    if raw_text:
                        escaped_text = html.escape(raw_text).replace("  ", "&nbsp;&nbsp;")
                        link_inner = f"<span style='color: #0563C1; text-decoration: underline; font-size: 12pt;'>{escaped_text}</span>"
                        has_content = True

                if link_inner:
                    if url:
                        safe_url = html.escape(url, quote=True)
                        p_inner_html += f"<a href='{safe_url}' target='_blank' rel='noopener noreferrer' style='text-decoration: underline;'>{link_inner}</a>"
                    else:
                        p_inner_html += link_inner

        if not p_inner_html and para.text.strip():
            escaped = html.escape(para.text).replace("  ", "&nbsp;&nbsp;")
            p_inner_html += f"<span style='font-size: 12pt;'>{escaped}</span>"
            has_content = True

        # 檢查整個段落是否套用底色網底 (w:pPr/w:shd)
        para_shd = get_shading_color(para._element.pPr)
        para_bg_css = f"background-color: {para_shd}; padding: 2px 4px; border-radius: 3px;" if para_shd else ""

        if p_inner_html:
            return f"<div style='text-align: {align_css}; line-height: 1.6; margin-bottom: 8px; word-wrap: break-word; {para_bg_css}'>{p_inner_html}</div>"
        else:
            return "<div style='height: 12px;'></div>"

    for child in doc.element.body.iterchildren():
        if isinstance(child, CT_P):
            para = Paragraph(child, doc)
            html_parts.append(parse_paragraph(para))

        elif isinstance(child, CT_Tbl):
            table = Table(child, doc)
            tbl_html = "<div style='overflow-x: auto; margin: 12px 0;'><table style='width: 100%; border-collapse: collapse; border: 1px solid #ccc;'>"
            for r_idx, row in enumerate(table.rows):
                tbl_html += "<tr>"
                for cell in row.cells:
                    cell_shd = get_shading_color(cell._tc.tcPr)
                    if cell_shd:
                        bg_color = cell_shd
                    else:
                        bg_color = "#f2f4f8" if r_idx == 0 else "#ffffff"
                    cell_content = "".join([parse_paragraph(p) for p in cell.paragraphs])
                    tbl_html += f"<td style='border: 1px solid #ccc; padding: 8px; background-color: {bg_color}; vertical-align: top;'>{cell_content}</td>"
                tbl_html += "</tr>"
            tbl_html += "</table></div>"
            html_parts.append(tbl_html)
            has_content = True

    for rid, part in doc.part.related_parts.items():
        if rid not in rendered_rids and getattr(part, 'content_type', '').startswith('image/'):
            img_b64 = base64.b64encode(part.blob).decode("utf-8")
            content_type = part.content_type or "image/png"
            html_parts.append(
                f"<div style='margin: 12px 0; text-align: center;'>"
                f"<img src='data:{content_type};base64,{img_b64}' "
                f"style='max-width: 100%; height: auto; border-radius: 4px;' />"
                f"</div>"
            )
            has_content = True

    html_parts.append("</div>")
    return "".join(html_parts), has_content


def show_folder(folder_name):
    """顯示指定資料夾內的 TXT、PDF、MP4、DOCX 檔案並支援開啟檢視"""
    # 針對新版與舊版 Streamlit DOM 結構徹底消除頂部(A區)與區塊間(B區)空白
    st.markdown("""
        <style>
        /* 隱藏頂部工具列與 header 佔位空間 */
        header[data-testid="stHeader"],
        div[data-testid="stToolbar"],
        div[data-testid="stDecoration"],
        #MainMenu {
            display: none !important;
            height: 0 !important;
        }
        /* 消除 A 區：涵蓋新版 stMainBlockContainer 與舊版 .block-container */
        .main .block-container,
        div[data-testid="stMainBlockContainer"],
        section[data-testid="stMain"] > div {
            padding-top: 0.3rem !important;
            margin-top: 0 !important;
        }
        /* 消除 B 區：壓縮垂直區塊 gap 與 stMarkdown / element-container 預設邊距 */
        div[data-testid="stVerticalBlock"] {
            gap: 0.25rem !important;
        }
        div[data-testid="stElementContainer"],
        div.element-container {
            margin-top: 0 !important;
            margin-bottom: 0 !important;
            padding-top: 0 !important;
            padding-bottom: 0 !important;
        }
        div[data-testid="stMarkdownContainer"] > p {
            margin-bottom: 0.2rem !important;
        }
        </style>
    """, unsafe_allow_html=True)

    col1, col2 = st.columns([1, 3])
    with col1:
        if st.button("⬅️ 返回主選單", use_container_width=True):
            st.session_state.fld_selected_file = None
            st.session_state.target_folder = ""
            st.query_params.clear()
            st.session_state.current_page = 'Main'
            st.rerun()

    st.markdown("<hr style='margin: 4px 0 6px 0; border: none; border-top: 1px solid #e0e0e0;'>", unsafe_allow_html=True)

    if not folder_name:
        st.warning("未接收到資料夾參數，請從主選單重新進入。")
        return

    st.markdown(
        f"<h3 style='margin: 0 0 8px 0; padding: 0; font-size: 1.5rem; line-height: 1.3;'>📁 資料夾內容：{html.escape(folder_name)} , 請點選檔案</h3>",
        unsafe_allow_html=True
    )

    if not os.path.exists(folder_name) or not os.path.isdir(folder_name):
        st.error(f"找不到資料夾「{folder_name}」，請確認資料夾是否存在於主目錄下。")
        return

    valid_exts = ('.txt', '.pdf', '.mp4', '.docx')
    files = sorted([
        f for f in os.listdir(folder_name)
        if os.path.isfile(os.path.join(folder_name, f)) and f.lower().endswith(valid_exts)
    ])

    if not files:
        st.info(f"資料夾「{folder_name}」中沒有 TXT、PDF、MP4 或 DOCX 檔案。")
    else:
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

    selected_file = st.session_state.get("fld_selected_file", None)

    if selected_file:
        full_path = os.path.join(folder_name, selected_file)
        st.markdown("<hr style='margin: 10px 0; border: none; border-top: 1px solid #e0e0e0;'>", unsafe_allow_html=True)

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

            # D. 檢視 DOCX (完整保留原檔圖文順序、文字顏色、粗體、大小、超連結與所有底色)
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
                    rendered_html, has_content = render_docx_to_html(docx_bytes)
                    if has_content:
                        st.markdown(rendered_html, unsafe_allow_html=True)
                    else:
                        st.info("（此文件目前無可預覽之文字、圖片或表格內容）")
                except Exception as e:
                    st.warning(f"無法直接預覽 Word 內容，請點擊上方下載按鈕檢視。（原因：{e}）")
