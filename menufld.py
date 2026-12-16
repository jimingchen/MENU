import os
import io
import html
import base64
import subprocess
import urllib.parse
from datetime import datetime, timezone, timedelta
import streamlit as st

import re
import json
import urllib.request

@st.cache_data(ttl=600)
def get_folder_commit_times(folder_name):
    """一次取得整個資料夾內所有檔案在 GitHub 上的真實最後更新/建立時間（台灣時間）"""
    tw_tz = timezone(timedelta(hours=8))
    clean_folder = folder_name.replace("\\", "/").strip("/")
    file_times = {}

    # 1. 優先向 GitHub API 批次查詢該資料夾的 Commit 紀錄
    try:
        remote_url = subprocess.check_output(
            ["git", "config", "--get", "remote.origin.url"],
            stderr=subprocess.DEVNULL
        ).decode("utf-8").strip()

        # 支援 https://github.com 或 git@github.com:owner/repo.git
        match = re.search(r"github\.com[:/]([^/]+)/([^/]+?)(?:\.git)?$", remote_url)
        if match:
            owner, repo = match.group(1), match.group(2)
            encoded_folder = urllib.parse.quote(clean_folder)
            # 修正為正確的 https://github.com 端點
            api_url = f"https://github.com{owner}/{repo}/commits?path={encoded_folder}&per_page=100"

            req = urllib.request.Request(
                api_url,
                headers={
                    "User-Agent": "Streamlit-App",
                    "Accept": "application/vnd.github.v3+json"
                }
            )
            # 若為私人倉庫 (Private Repo)，自動讀取 Streamlit Secrets 中的 GITHUB_TOKEN
            try:
                if "GITHUB_TOKEN" in st.secrets:
                    req.add_header("Authorization", f"token {st.secrets['GITHUB_TOKEN']}")
            except Exception:
                pass

            with urllib.request.urlopen(req, timeout=8) as response:
                commits = json.loads(response.read().decode("utf-8"))
                if isinstance(commits, list):
                    # 逐一比對最近 30 筆 Commit 修改了哪些檔案，找出每個檔案最新的提交時間
                    for item in commits[:30]:
                        sha = item.get("sha")
                        iso_str = item.get("commit", {}).get("committer", {}).get("date")
                        if not sha or not iso_str:
                            continue

                        dt_utc = datetime.fromisoformat(iso_str.replace("Z", "+00:00"))
                        formatted_time = dt_utc.astimezone(tw_tz).strftime("%Y/%m/%d %H:%M")

                        commit_url = f"https://github.com{owner}/{repo}/commits/{sha}"
                        c_req = urllib.request.Request(
                            commit_url,
                            headers={
                                "User-Agent": "Streamlit-App",
                                "Accept": "application/vnd.github.v3+json"
                            }
                        )
                        try:
                            if "GITHUB_TOKEN" in st.secrets:
                                c_req.add_header("Authorization", f"token {st.secrets['GITHUB_TOKEN']}")
                        except Exception:
                            pass

                        with urllib.request.urlopen(c_req, timeout=5) as c_resp:
                            c_data = json.loads(c_resp.read().decode("utf-8"))
                            for f_info in c_data.get("files", []):
                                f_path = f_info.get("filename", "")
                                if f_path.startswith(f"{clean_folder}/"):
                                    fname = os.path.basename(f_path)
                                    # 因 commits 由新到舊排序，第一次遇到的即為該檔案最新時間
                                    if fname not in file_times:
                                        file_times[fname] = formatted_time
    except Exception:
        pass

    return file_times


@st.cache_data(ttl=600)
def get_single_file_commit_time(filepath):
    """針對不在最近 30 筆批次紀錄內的舊檔案，單獨查詢其真實 GitHub Commit 時間"""
    tw_tz = timezone(timedelta(hours=8))
    clean_path = filepath.replace("\\", "/").lstrip("./")

    try:
        remote_url = subprocess.check_output(
            ["git", "config", "--get", "remote.origin.url"],
            stderr=subprocess.DEVNULL
        ).decode("utf-8").strip()

        match = re.search(r"github\.com[:/]([^/]+)/([^/]+?)(?:\.git)?$", remote_url)
        if match:
            owner, repo = match.group(1), match.group(2)
            encoded_path = urllib.parse.quote(clean_path)
            api_url = f"https://github.com{owner}/{repo}/commits?path={encoded_path}&per_page=1"

            req = urllib.request.Request(
                api_url,
                headers={
                    "User-Agent": "Streamlit-App",
                    "Accept": "application/vnd.github.v3+json"
                }
            )
            try:
                if "GITHUB_TOKEN" in st.secrets:
                    req.add_header("Authorization", f"token {st.secrets['GITHUB_TOKEN']}")
            except Exception:
                pass

            with urllib.request.urlopen(req, timeout=5) as response:
                data = json.loads(response.read().decode("utf-8"))
                if data and isinstance(data, list):
                    iso_str = data[0]["commit"]["committer"]["date"]
                    dt_utc = datetime.fromisoformat(iso_str.replace("Z", "+00:00"))
                    return dt_utc.astimezone(tw_tz).strftime("%Y/%m/%d %H:%M")
    except Exception:
        pass

    # 備援：嘗試本機 git log
    try:
        cmd = ["git", "log", "-1", "--format=%ct", "--", filepath]
        timestamp_str = subprocess.check_output(cmd, stderr=subprocess.DEVNULL).decode("utf-8").strip()
        if timestamp_str:
            return datetime.fromtimestamp(int(timestamp_str), tz=tw_tz).strftime("%Y/%m/%d %H:%M")
    except Exception:
        pass

    # 最後備援：本機檔案修改時間
    try:
        if os.path.exists(filepath):
            return datetime.fromtimestamp(os.path.getmtime(filepath), tz=tw_tz).strftime("%Y/%m/%d %H:%M")
    except Exception:
        pass
    return ""

def render_docx_to_html(docx_bytes):
    """將 DOCX 依原始圖文順序轉換為保留顏色、粗體、大小、超連結、所有底色、精準行距與 RWD 自適應的 HTML"""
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

    # 涵蓋 Word 所有標準螢光筆色票（包含 CYAN 青/淺藍、TURQUOISE 藍綠等）
    highlight_map = {
        "YELLOW": "#ffff00", "7": "#ffff00",
        "GREEN": "#00ff00", "4": "#00ff00",
        "CYAN": "#00ffff", "TURQUOISE": "#00ffff", "3": "#00ffff",
        "MAGENTA": "#ff00ff", "PINK": "#ff00ff", "5": "#ff00ff",
        "BLUE": "#0000ff", "2": "#0000ff",
        "RED": "#ff0000", "6": "#ff0000",
        "DARK_BLUE": "#000080", "DARKBLUE": "#000080", "9": "#000080",
        "DARK_CYAN": "#008080", "DARKCYAN": "#008080", "TEAL": "#008080", "10": "#008080",
        "DARK_GREEN": "#008000", "DARKGREEN": "#008000", "11": "#008000",
        "DARK_MAGENTA": "#800080", "DARKMAGENTA": "#800080", "VIOLET": "#800080", "12": "#800080",
        "DARK_RED": "#800000", "DARKRED": "#800000", "13": "#800000",
        "DARK_YELLOW": "#808000", "DARKYELLOW": "#808000", "14": "#808000",
        "GRAY_50": "#808080", "GRAY50": "#808080", "DARKGRAY": "#808080", "15": "#808080",
        "GRAY_25": "#c0c0c0", "GRAY25": "#c0c0c0", "LIGHTGRAY": "#c0c0c0", "16": "#c0c0c0",
        "BLACK": "#000000", "1": "#000000"
    }

    # 主題色與基礎預設色票對照（處理 w:themeFill 或未帶 # 的色碼）
    theme_fill_map = {
        "accent1": "#d9e1f2",
        "accent2": "#fce4d6",
        "accent3": "#ededed",
        "accent4": "#fff2cc",
        "accent5": "#d9e1f2",
        "accent6": "#e2efda",
        "background1": "#ffffff",
        "background2": "#f2f2f2",
        "light1": "#ffffff",
        "light2": "#f2f2f2",
    }

    def resolve_hex_color(raw_val):
        if not raw_val:
            return None
        v = raw_val.strip().lstrip('#')
        if not v or v.lower() in ('auto', 'none', 'clear', 'transparent'):
            return None
        if len(v) == 6 and all(c in '0123456789abcdefABCDEF' for c in v):
            return f"#{v}"
        return None

    def get_shading_color(element):
        """全面擷取底色：包含 w:shd (fill / color / themeFill) 與樣式表繼承底色"""
        if element is None:
            return None
        for node in element.iter():
            tag_name = node.tag.split('}')[-1] if '}' in node.tag else node.tag
            if tag_name == 'shd':
                fill_val = None
                color_val = None
                theme_val = None
                val_type = None
                for attr_k, attr_v in node.attrib.items():
                    k_short = attr_k.split('}')[-1]
                    if k_short == 'fill':
                        fill_val = attr_v
                    elif k_short == 'color':
                        color_val = attr_v
                    elif k_short == 'themeFill':
                        theme_val = attr_v
                    elif k_short == 'val':
                        val_type = attr_v

                hex_fill = resolve_hex_color(fill_val)
                if hex_fill:
                    return hex_fill
                if theme_val and theme_val in theme_fill_map:
                    return theme_fill_map[theme_val]
                if val_type and val_type not in ('clear', 'nil', 'none'):
                    hex_col = resolve_hex_color(color_val)
                    if hex_col:
                        return hex_col
        return None

    def get_highlight_css(run):
        """從 python-docx 與底層 XML <w:highlight w:val="..."> 雙重擷取螢光筆顏色"""
        try:
            if run.font.highlight_color:
                hl_name = str(run.font.highlight_color).split('.')[-1].split(' ')[0].upper()
                if hl_name in highlight_map:
                    return highlight_map[hl_name]
        except Exception:
            pass

        rPr = run._element.rPr
        if rPr is not None:
            for node in rPr.iter():
                tag_name = node.tag.split('}')[-1] if '}' in node.tag else node.tag
                if tag_name == 'highlight':
                    for attr_k, attr_v in node.attrib.items():
                        if attr_k.endswith('}val') or attr_k == 'val':
                            key = attr_v.strip().upper().replace('-', '_')
                            if key in highlight_map:
                                return highlight_map[key]
                            hex_hl = resolve_hex_color(attr_v)
                            if hex_hl:
                                return hex_hl
        return None

    def get_style_bg(style_obj):
        """從套用的 Word 樣式 (Character Style / Paragraph Style) 追溯底色"""
        visited = set()
        curr = style_obj
        while curr is not None and id(curr) not in visited:
            visited.add(id(curr))
            try:
                elem = curr._element
                shd = get_shading_color(elem)
                if shd:
                    return shd
                for node in elem.iter():
                    tag_name = node.tag.split('}')[-1] if '}' in node.tag else node.tag
                    if tag_name == 'highlight':
                        for attr_k, attr_v in node.attrib.items():
                            if attr_k.endswith('}val') or attr_k == 'val':
                                key = attr_v.strip().upper().replace('-', '_')
                                if key in highlight_map:
                                    return highlight_map[key]
                curr = getattr(curr, 'base_style', None)
            except Exception:
                break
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
                            f"<div style='margin: 8px 0; text-align: {align_css};'>"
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

        # 依序檢查：(1) 螢光筆 highlight (2) 字元網底 w:shd (3) 字元樣式繼承底色
        bg_color = get_highlight_css(run)
        if not bg_color:
            bg_color = get_shading_color(run._element.rPr)
        if not bg_color:
            bg_color = get_style_bg(run.style)

        if bg_color:
            styles.append(f"background-color: {bg_color}; padding: 1px 2px;")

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

        # 檢查整個段落是否套用底色網底 (w:pPr/w:shd) 或段落樣式底色
        para_shd = get_shading_color(para._element.pPr) or get_style_bg(para.style)
        para_bg_css = f"background-color: {para_shd}; padding: 1px 4px; border-radius: 3px;" if para_shd else ""

        # 完全依 Word 原檔段落控制垂直間距，不再強制每段額外增加 margin-bottom: 8px
        margin_top_css = "0px"
        margin_bottom_css = "0px"
        try:
            if para.paragraph_format.space_before is not None:
                margin_top_css = f"{para.paragraph_format.space_before.pt}pt"
            if para.paragraph_format.space_after is not None:
                margin_bottom_css = f"{para.paragraph_format.space_after.pt}pt"
        except Exception:
            pass

        if p_inner_html:
            return (
                f"<div style='text-align: {align_css}; line-height: 1.4; "
                f"margin-top: {margin_top_css}; margin-bottom: {margin_bottom_css}; "
                f"word-wrap: break-word; {para_bg_css}'>{p_inner_html}</div>"
            )
        else:
            # 只有當 Word 原檔真的有按 Enter 產生空白段落時，才渲染對應的空白行
            return (
                f"<div style='height: 1.2em; line-height: 1.2; "
                f"margin-top: {margin_top_css}; margin-bottom: {margin_bottom_css};'></div>"
            )

    for child in doc.element.body.iterchildren():
        if isinstance(child, CT_P):
            para = Paragraph(child, doc)
            html_parts.append(parse_paragraph(para))

        elif isinstance(child, CT_Tbl):
            table = Table(child, doc)
            tbl_html = "<div style='overflow-x: auto; margin: 8px 0;'><table style='width: 100%; border-collapse: collapse; border: 1px solid #ccc;'>"
            for r_idx, row in enumerate(table.rows):
                tbl_html += "<tr>"
                for cell in row.cells:
                    cell_shd = get_shading_color(cell._tc.tcPr)
                    if cell_shd:
                        bg_color = cell_shd
                    else:
                        bg_color = "#f2f4f8" if r_idx == 0 else "#ffffff"
                    cell_content = "".join([parse_paragraph(p) for p in cell.paragraphs])
                    tbl_html += f"<td style='border: 1px solid #ccc; padding: 6px 8px; background-color: {bg_color}; vertical-align: top;'>{cell_content}</td>"
                tbl_html += "</tr>"
            tbl_html += "</table></div>"
            html_parts.append(tbl_html)
            has_content = True

    for rid, part in doc.part.related_parts.items():
        if rid not in rendered_rids and getattr(part, 'content_type', '').startswith('image/'):
            img_b64 = base64.b64encode(part.blob).decode("utf-8")
            content_type = part.content_type or "image/png"
            html_parts.append(
                f"<div style='margin: 8px 0; text-align: center;'>"
                f"<img src='data:{content_type};base64,{img_b64}' "
                f"style='max-width: 100%; height: auto; border-radius: 4px;' />"
                f"</div>"
            )
            has_content = True

    html_parts.append("</div>")
    return "".join(html_parts), has_content

# def show_folder(folder_name=""):
def show_folder(key, folder_name):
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

# 組合標題字串，例如：X3 大項 , 資料夾內容：FLDC , 請點選檔案
    key_prefix = f"{html.escape(str(key))} 大項 , " if key else ""
    st.markdown(
        f"📁 {key_prefix}資料夾內容：{html.escape(folder_name)} , 請點選檔案",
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

            # D. 檢視 DOCX (完整保留原檔圖文順序、文字顏色、粗體、大小、超連結、所有底色與精準行距)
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
