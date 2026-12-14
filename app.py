import streamlit as st
import fitz  # PyMuPDF
import docx
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
import io
import re

st.set_page_config(
    page_title="備課魔法師 - 校內試卷套版工具",
    page_icon="✨",
    layout="centered"
)

# 湖水藍綠淡雅漸層與單頁步驟卡片樣式
st.markdown("""
<style>
.hero-banner {
    background: linear-gradient(135deg, #e0f7fa 0%, #e0f2f1 100%);
    padding: 1.15rem 1.4rem;
    border-radius: 12px;
    border-left: 6px solid #0097a7;
    margin-bottom: 1.4rem;
}
.hero-title {
    margin: 0 0 0.4rem 0;
    color: #006064;
    font-size: clamp(1.15rem, 2.3vw, 1.5rem);
    font-weight: 700;
    line-height: 1.3;
    white-space: nowrap;
}
.hero-desc {
    margin: 0;
    color: #004d40;
    font-size: 0.92rem;
}
.step-header {
    display: flex;
    align-items: center;
    gap: 0.6rem;
    margin: 0.2rem 0 0.6rem 0;
}
.step-badge {
    background: linear-gradient(135deg, #0097a7 0%, #00897b 100%);
    color: #ffffff;
    font-size: 0.85rem;
    font-weight: 700;
    padding: 0.22rem 0.7rem;
    border-radius: 999px;
    white-space: nowrap;
}
.step-title {
    color: #006064;
    font-size: 1.2rem;
    font-weight: 700;
    margin: 0;
}
.flow-arrow {
    text-align: center;
    font-size: 1.35rem;
    color: #00897b;
    margin: 0.6rem 0;
    font-weight: 700;
}
.footer-credit {
    text-align: center;
    color: #78909c;
    font-size: 0.85rem;
    margin-top: 2rem;
    padding-top: 1rem;
    border-top: 1px solid #e0f2f1;
}
</style>
""", unsafe_allow_html=True)

# ==========================================
# Word 排版與 XML 輔助函式
# ==========================================
def set_run_font(run, font_name, font_size_pt, bold=False):
    """設定中英文字型與大小，確保在 Word 中正確顯示中文字體"""
    run.font.name = font_name
    run.font.size = Pt(font_size_pt)
    run.bold = bold
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), font_name)

def set_section_columns(section, num_cols, sep=True):
    """設定該節的欄數（單欄或雙欄）與中間分隔線"""
    sectPr = section._sectPr
    cols = sectPr.find(qn('w:cols'))
    if cols is None:
        cols = OxmlElement('w:cols')
        sectPr.append(cols)
    cols.set(qn('w:num'), str(num_cols))
    cols.set(qn('w:space'), '425')
    if num_cols > 1 and sep:
        cols.set(qn('w:sep'), '1')
    elif qn('w:sep') in cols.attrib:
        del cols.attrib[qn('w:sep')]

def set_table_borders(table, border_style="none"):
    """設定表格框線（none 為無框線，single 為細實線）"""
    tblPr = table._tbl.tblPr
    old_borders = tblPr.find(qn('w:tblBorders'))
    if old_borders is not None:
        tblPr.remove(old_borders)
    borders = OxmlElement('w:tblBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), border_style)
        if border_style == "single":
            border.set(qn('w:sz'), '4')
            border.set(qn('w:space'), '0')
            border.set(qn('w:color'), '000000')
        borders.append(border)
    tblPr.append(borders)

# ==========================================
# 階段一：解析題庫文字檔 & 產出可編輯初稿 Word
# ==========================================
def parse_markdown(md_text):
    """解析 Markdown/TXT，抓取每題標題、內容、選項與解答"""
    pages = re.split(r'【第 \d+ 頁】', md_text)
    questions = []
    for page in pages:
        match = re.search(r'(標題：.*?【解答[：:]\s*.*?】)', page, re.DOTALL)
        if match:
            questions.append(match.group(1).strip())
    return questions

def create_draft_word(questions, ordered_pdf_files, crop_margins):
    """產出供教師檢查與修改的初稿 Word 檔"""
    doc = docx.Document()
    p_tip = doc.add_paragraph()
    r_tip = p_tip.add_run(
        "※ 編輯說明：您可自由修改題目文字、刪減整題或替換圖片；"
        "請保留每題開頭的「【第 X 題】」與「【解答：X】」標籤，以便在步驟二自動套用校內格式。"
    )
    set_run_font(r_tip, "微軟正黑體", 10, bold=True)

    opened_docs = []
    all_pages = []
    try:
        for pdf_file in ordered_pdf_files:
            pdf_doc = fitz.open(stream=pdf_file.getvalue(), filetype="pdf")
            opened_docs.append(pdf_doc)
            for page in pdf_doc:
                all_pages.append(page)

        for i, q_text in enumerate(questions):
            p_head = doc.add_paragraph()
            set_run_font(p_head.add_run(f"【第 {i + 1} 題】"), "微軟正黑體", 12, bold=True)

            for line in q_text.split('\n'):
                if line.strip():
                    p_line = doc.add_paragraph()
                    set_run_font(p_line.add_run(line.strip()), "標楷體", 11)

            if i < len(all_pages):
                page = all_pages[i]
                rect = page.rect
                left = rect.width * (crop_margins['left'] / 100.0)
                top = rect.height * (crop_margins['top'] / 100.0)
                right = rect.width * (crop_margins['right'] / 100.0)
                bottom = rect.height * (crop_margins['bottom'] / 100.0)

                if left < right and top < bottom:
                    clip_rect = fitz.Rect(left, top, right, bottom)
                    pix = page.get_pixmap(clip=clip_rect, dpi=200)
                    img_stream = io.BytesIO(pix.tobytes("png"))
                    doc.add_picture(img_stream, width=Inches(3.2))

            doc.add_paragraph("-" * 45)
    finally:
        for d in opened_docs:
            d.close()

    return doc

# ==========================================
# 階段二：讀取「修改後的初稿 Word」並注入校內母片
# ==========================================
def parse_draft_docx(docx_bytes):
    """從教師修改後的初稿 Word 中，重新解析題目文字、解答與圖片（支援刪題與換圖）"""
    doc = docx.Document(io.BytesIO(docx_bytes))
    questions = []
    current_q = None

    for p in doc.paragraphs:
        raw_text = p.text.strip()

        if re.match(r'^【第\s*\d+\s*題】', raw_text):
            if current_q is not None:
                questions.append(current_q)
            current_q = {
                "title": "",
                "stem_lines": [],
                "options": [],
                "answer": "",
                "images": []
            }
            continue

        if current_q is None:
            continue

        # 擷取該段落中所有內嵌圖片（包含老師手動替換的新圖片）
        r_ids = p._element.xpath('.//*[local-name()="blip"]/@*[local-name()="embed"]')
        for r_id in r_ids:
            if r_id in doc.part.related_parts:
                current_q["images"].append(doc.part.related_parts[r_id].blob)

        if not raw_text or re.match(r'^[-─=]{5,}$', raw_text):
            continue

        ans_match = re.search(r'【解答[：:]\s*([^】]+)】', raw_text)
        if ans_match:
            current_q["answer"] = ans_match.group(1).strip()
            raw_text = re.sub(r'【解答[：:]\s*[^】]+】', '', raw_text).strip()
            if not raw_text:
                continue

        if raw_text.startswith("標題：") or raw_text.startswith("標題:"):
            current_q["title"] = re.sub(r'^標題[：:]\s*', '', raw_text).strip()
        elif re.match(r'^[\(（][A-Da-d][\)）]', raw_text):
            current_q["options"].append(raw_text)
        else:
            cleaned = re.sub(r'^內容[：:]\s*', '', raw_text).strip()
            if cleaned:
                current_q["stem_lines"].append(cleaned)

    if current_q is not None:
        questions.append(current_q)

    return questions

def build_formatted_exam(questions, template_bytes, options):
    """將解析後的題目接續寫入校內空白母片，並於文末附上解答統整表"""
    doc = docx.Document(io.BytesIO(template_bytes))

    # 依老師勾選決定是否覆蓋欄數（採連續分節，避免動到校內考卷抬頭）
    if options['col_mode'] == "雙欄":
        new_sec = doc.add_section(WD_SECTION.CONTINUOUS)
        set_section_columns(new_sec, 2, sep=True)
    elif options['col_mode'] == "單欄":
        new_sec = doc.add_section(WD_SECTION.CONTINUOUS)
        set_section_columns(new_sec, 1, sep=False)

    for i, q in enumerate(questions):
        q_num = i + 1
        stem_body = "\n".join(q["stem_lines"])
        prefix = f"(  ) {q_num}. "
        if options['show_title'] and q['title']:
            stem_full = f"{prefix}【{q['title']}】{stem_body}"
        else:
            stem_full = f"{prefix}{stem_body}"

        has_img = len(q["images"]) > 0

        if options['layout_mode'] == "左文右圖" and has_img:
            tbl = doc.add_table(rows=1, cols=2)
            set_table_borders(tbl, "none")
            cell_text = tbl.cell(0, 0)
            cell_img = tbl.cell(0, 1)

            p_stem = cell_text.paragraphs[0]
            p_stem.paragraph_format.space_after = Pt(4)
            p_stem.paragraph_format.keep_with_next = True
            set_run_font(p_stem.add_run(stem_full), options['font_name'], options['font_size'])

            for opt in q['options']:
                p_opt = cell_text.add_paragraph()
                p_opt.paragraph_format.left_indent = Inches(0.25)
                p_opt.paragraph_format.space_after = Pt(2)
                set_run_font(p_opt.add_run(opt), options['font_name'], options['font_size'])

            if options['show_inline_answer'] and q['answer']:
                p_ans = cell_text.add_paragraph()
                set_run_font(p_ans.add_run(f"【解答：{q['answer']}】"), options['font_name'], options['font_size'], bold=True)

            for idx_img, img_bytes in enumerate(q["images"]):
                p_img = cell_img.paragraphs[0] if idx_img == 0 else cell_img.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.add_run().add_picture(io.BytesIO(img_bytes), width=Inches(options['img_width']))

            p_spacer = doc.add_paragraph()
            p_spacer.paragraph_format.space_after = Pt(6)
        else:
            p_stem = doc.add_paragraph()
            p_stem.paragraph_format.space_before = Pt(4)
            p_stem.paragraph_format.space_after = Pt(4)
            p_stem.paragraph_format.keep_with_next = True
            set_run_font(p_stem.add_run(stem_full), options['font_name'], options['font_size'])

            for opt in q['options']:
                p_opt = doc.add_paragraph()
                p_opt.paragraph_format.left_indent = Inches(0.3)
                p_opt.paragraph_format.space_after = Pt(2)
                if has_img:
                    p_opt.paragraph_format.keep_with_next = True
                set_run_font(p_opt.add_run(opt), options['font_name'], options['font_size'])

            for img_bytes in q["images"]:
                p_img = doc.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.paragraph_format.space_before = Pt(4)
                p_img.paragraph_format.space_after = Pt(8)
                p_img.add_run().add_picture(io.BytesIO(img_bytes), width=Inches(options['img_width']))

            if options['show_inline_answer'] and q['answer']:
                p_ans = doc.add_paragraph()
                p_ans.paragraph_format.space_after = Pt(8)
                set_run_font(p_ans.add_run(f"【解答：{q['answer']}】"), options['font_name'], options['font_size'], bold=True)

    # 文末自動換頁並切回單欄，附上「參考解答統整表」
    ans_sec = doc.add_section(WD_SECTION.NEW_PAGE)
    set_section_columns(ans_sec, 1, sep=False)

    p_ans_title = doc.add_paragraph()
    p_ans_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ans_title.paragraph_format.space_after = Pt(12)
    set_run_font(p_ans_title.add_run("【參考解答統整表】"), options['font_name'], options['font_size'] + 3, bold=True)

    cols_per_row = 5
    ans_table = doc.add_table(rows=0, cols=cols_per_row + 1)
    set_table_borders(ans_table, "single")

    for start_idx in range(0, len(questions), cols_per_row):
        chunk = questions[start_idx : start_idx + cols_per_row]
        row_num = ans_table.add_row().cells
        row_val = ans_table.add_row().cells

        p_l1 = row_num[0].paragraphs[0]
        p_l1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_run_font(p_l1.add_run("題號"), options['font_name'], options['font_size'], bold=True)

        p_l2 = row_val[0].paragraphs[0]
        p_l2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_run_font(p_l2.add_run("解答"), options['font_name'], options['font_size'], bold=True)

        for offset, q_item in enumerate(chunk):
            c_idx = offset + 1
            p_n = row_num[c_idx].paragraphs[0]
            p_n.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_run_font(p_n.add_run(str(start_idx + offset + 1)), options['font_name'], options['font_size'], bold=True)

            p_v = row_val[c_idx].paragraphs[0]
            p_v.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_run_font(p_v.add_run(q_item['answer'] or "—"), options['font_name'], options['font_size'])

    return doc

# ==========================================
# 主畫面（單頁由上而下兩步驟呈現）
# ==========================================
st.markdown("""
<div class="hero-banner">
    <div class="hero-title">✨ 備課魔法師｜校內試卷兩階段套版工具</div>
    <p class="hero-desc">步驟一先產出可編輯初稿供微調，往下滑至步驟二套入校內空白考卷母片，一鍵產出正式試卷與文末解答表。</p>
</div>
""", unsafe_allow_html=True)

# ------------------------------------------
# 步驟一卡片：產出初稿 Word
# ------------------------------------------
with st.container(border=True):
    st.markdown("""
    <div class="step-header">
        <span class="step-badge">STEP 1</span>
        <span class="step-title">產出可編輯試題初稿</span>
    </div>
    """, unsafe_allow_html=True)
    st.caption("上傳題庫文字檔與含圖 PDF，先產出一份方便修改題目、刪題或替換圖片的初稿 Word 檔。（若已有修改好的初稿，可直接往下滑至 STEP 2）")

    c1, c2 = st.columns(2)
    with c1:
        uploaded_md = st.file_uploader("1. 上傳題庫文字檔 (TXT/MD)", type=['txt', 'md'], key="md_up")
    with c2:
        uploaded_pdfs = st.file_uploader(
            "2. 上傳含圖測驗卷 (可多選 PDF)",
            type=['pdf'],
            accept_multiple_files=True,
            key="pdf_up"
        )

    ordered_pdfs = []
    if uploaded_pdfs:
        file_map = {getattr(f, "file_id", f"{f.name}_{f.size}"): f for f in uploaded_pdfs}
        current_ids = list(file_map.keys())
        if "pdf_order" not in st.session_state:
            st.session_state.pdf_order = current_ids
        else:
            synced = [fid for fid in st.session_state.pdf_order if fid in file_map]
            for fid in current_ids:
                if fid not in synced:
                    synced.append(fid)
            st.session_state.pdf_order = synced

        st.markdown("**📑 PDF 處理順序（由上往下依序裁切）**")
        total_pages = 0
        for idx, fid in enumerate(st.session_state.pdf_order):
            f = file_map[fid]
            ordered_pdfs.append(f)
            with fitz.open(stream=f.getvalue(), filetype="pdf") as tmp_doc:
                page_count = len(tmp_doc)
                total_pages += page_count

            cn, cu, cd = st.columns([6, 1, 1])
            with cn:
                st.markdown(f"**{idx + 1}.** `{f.name}`（共 {page_count} 頁）")
            with cu:
                if st.button("⬆️", key=f"up_{fid}", disabled=(idx == 0)):
                    st.session_state.pdf_order[idx], st.session_state.pdf_order[idx - 1] = (
                        st.session_state.pdf_order[idx - 1], st.session_state.pdf_order[idx]
                    )
                    st.rerun()
            with cd:
                if st.button("⬇️", key=f"down_{fid}", disabled=(idx == len(st.session_state.pdf_order) - 1)):
                    st.session_state.pdf_order[idx], st.session_state.pdf_order[idx + 1] = (
                        st.session_state.pdf_order[idx + 1], st.session_state.pdf_order[idx]
                    )
                    st.rerun()
        st.caption(f"共 {len(ordered_pdfs)} 個 PDF 檔案，合計 **{total_pages}** 頁。")

    with st.expander("✂️ 圖片裁切邊界微調（預設上方起點 0%）", expanded=False):
        cl, cr = st.columns(2)
        with cl:
            crop_left = st.slider("⬅️ 左側起點 (%)", 0, 100, 48)
            crop_top = st.slider("⬆️ 上方起點 (%)", 0, 100, 0)
        with cr:
            crop_right = st.slider("➡️ 右側終點 (%)", 0, 100, 100)
            crop_bottom = st.slider("⬇️ 下方終點 (%)", 0, 100, 95)

    if uploaded_md and ordered_pdfs:
        if st.button("🚀 產出可編輯初稿 Word", use_container_width=True):
            if crop_left >= crop_right or crop_top >= crop_bottom:
                st.error("裁切範圍有誤：起點百分比必須小於終點百分比！")
            else:
                with st.spinner("正在解析題目與裁切圖片..."):
                    try:
                        md_text = uploaded_md.getvalue().decode("utf-8")
                        questions = parse_markdown(md_text)
                        if not questions:
                            st.warning("未偵測到符合格式的題目，請確認文字檔包含「標題：...【解答：X】」。")
                        else:
                            crop_margins = {
                                'left': crop_left, 'top': crop_top,
                                'right': crop_right, 'bottom': crop_bottom
                            }
                            draft_doc = create_draft_word(questions, ordered_pdfs, crop_margins)
                            buf = io.BytesIO()
                            draft_doc.save(buf)
                            st.session_state.draft_docx_bytes = buf.getvalue()
                            st.session_state.draft_q_count = len(questions)
                    except Exception as e:
                        st.error(f"產出初稿時發生錯誤：{e}")

    if "draft_docx_bytes" in st.session_state:
        st.success(f"✅ 初稿已備妥（共 {st.session_state.draft_q_count} 題）！可下載微調，或直接往下滑至 STEP 2 套用校內母片。")
        st.download_button(
            label="📥 下載試題初稿 Word (.docx)",
            data=st.session_state.draft_docx_bytes,
            file_name="備課魔法師_試題初稿.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True
        )

st.markdown('<div class="flow-arrow">⬇️ 接著套用校內考卷格式 ⬇️</div>', unsafe_allow_html=True)

# ------------------------------------------
# 步驟二卡片：套用校內考卷母片
# ------------------------------------------
with st.container(border=True):
    st.markdown("""
    <div class="step-header">
        <span class="step-badge">STEP 2</span>
        <span class="step-title">套用校內考卷母片，產出正式試卷</span>
    </div>
    """, unsafe_allow_html=True)
    st.caption("選擇題目來源並上傳清空舊題目的校內空白母片，系統將自動編號、加上作答括號，並在文末統整解答。")

    source_options = ["上傳修改後的試題初稿 Word (.docx)"]
    if "draft_docx_bytes" in st.session_state:
        source_options.append("直接沿用上方 STEP 1 產出的初稿（未修改）")

    draft_source = st.radio("選擇題目來源", source_options, horizontal=True)

    draft_bytes_for_step2 = None
    if draft_source == source_options[0]:
        uploaded_draft = st.file_uploader("1. 上傳試題初稿 Word (.docx)", type=['docx'], key="draft_up")
        if uploaded_draft:
            draft_bytes_for_step2 = uploaded_draft.getvalue()
    else:
        draft_bytes_for_step2 = st.session_state.get("draft_docx_bytes")
        st.info(f"已自動載入 STEP 1 產出的初稿（共 {st.session_state.get('draft_q_count', 0)} 題）。")

    uploaded_template = st.file_uploader(
        "2. 上傳校內空白考卷母片 (.docx)（請先清空舊題目，保留校名抬頭、紙張與頁碼設定）",
        type=['docx'],
        key="tpl_up"
    )

    st.divider()
    st.markdown("**⚙️ 校內格式覆蓋微調面板**")
    p1, p2 = st.columns(2)
    with p1:
        col_mode = st.radio(
            "頁面欄數設定",
            ["維持母片原設定", "雙欄", "單欄"],
            index=0,
            horizontal=True
        )
        layout_mode = st.radio(
            "圖文排列模式",
            ["上文下圖（圖片置中）", "左文右圖（無框線表格）"],
            index=0
        )
        layout_key = "左文右圖" if "左文右圖" in layout_mode else "上文下圖"

    with p2:
        font_name = st.selectbox("考卷字型", ["標楷體", "新細明體", "微軟正黑體"], index=0)
        font_size = st.selectbox("字體大小 (pt)", [10, 10.5, 11, 12, 13, 14], index=2)
        default_img_w = 2.6 if col_mode == "雙欄" else 3.0
        img_width = st.slider("圖片顯示寬度 (英吋)", 1.5, 5.0, default_img_w, step=0.1)

    chk1, chk2 = st.columns(2)
    with chk1:
        show_title = st.checkbox("保留每題小標題（如【心臟腔室】）", value=False)
    with chk2:
        show_inline_answer = st.checkbox("題目下方也保留【解答】（文末一律會附解答總表）", value=False)

    if draft_bytes_for_step2 and uploaded_template:
        if st.button("🏫 套用校內母片並產出正式試卷", use_container_width=True):
            with st.spinner("正在讀取初稿題目與圖片，並注入校內格式母片..."):
                try:
                    parsed_qs = parse_draft_docx(draft_bytes_for_step2)
                    if not parsed_qs:
                        st.error("初稿 Word 中未偵測到「【第 X 題】」標記，請確認是否保留題號標籤。")
                    else:
                        fmt_options = {
                            'col_mode': col_mode,
                            'layout_mode': layout_key,
                            'font_name': font_name,
                            'font_size': font_size,
                            'img_width': img_width,
                            'show_title': show_title,
                            'show_inline_answer': show_inline_answer
                        }
                        final_doc = build_formatted_exam(parsed_qs, uploaded_template.getvalue(), fmt_options)
                        out_io = io.BytesIO()
                        final_doc.save(out_io)
                        out_io.seek(0)

                        st.success(f"✅ 正式試卷產出完成！共重排 {len(parsed_qs)} 題，並已於最後一頁附上參考解答統整表。")
                        st.download_button(
                            label="📥 下載校內格式正式試卷 (.docx)",
                            data=out_io,
                            file_name="校內格式_正式試卷.docx",
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            use_container_width=True
                        )
                except Exception as e:
                    st.error(f"套版過程中發生錯誤：{e}")

st.markdown('<div class="footer-credit">備課魔法師｜校內試卷套版工具（青影版）</div>', unsafe_allow_html=True)
