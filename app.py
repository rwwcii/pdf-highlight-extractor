import streamlit as st
import fitz
import tempfile
import os
from io import BytesIO
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn
st.set_page_config(
    page_title="PDF重点内容提取工具",
    layout="wide"
)
def set_run_font(run, font_name="宋体", font_size=11, bold=False):
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    run.font.size = Pt(font_size)
    run.bold = bold
def extract_yellow_text(pdf_path, yellow_threshold=0.72, expand=0):
    doc = fitz.open(pdf_path)
    results = []
    for page_num, page in enumerate(doc, start=1):
        words = page.get_text("words")
        selected_words = []
        # 1. PDF 自带高亮批注
        for annot in page.annots() or []:
            if annot.type[0] == 8:
                rect = fitz.Rect(annot.rect)
                rect.x0 -= expand
                rect.y0 -= expand
                rect.x1 += expand
                rect.y1 += expand
                for w in words:
                    word_rect = fitz.Rect(w[:4])
                    center = fitz.Point(
                        (word_rect[0] + word_rect[2]) / 2,
                        (word_rect[1] + word_rect[3]) / 2
                    )

                    if rect.contains(center):
                        selected_words.append((w[5], w[6], w[7], w[4]))
        # 2. Word 黄色底色导出的 PDF
        drawings = page.get_drawings()
        for d in drawings:
            fill = d.get("fill")
            if not fill:
                continue
            r, g, b = fill[:3]
            if r > yellow_threshold and g > yellow_threshold and b < 0.7:
                rect = fitz.Rect(d["rect"])
                rect.x0 -= expand
                rect.y0 -= expand
                rect.x1 += expand
                rect.y1 += expand
                for w in words:
                    word_rect = fitz.Rect(w[:4])
                    center = fitz.Point(
                        (word_rect[0] + word_rect[2]) / 2,
                        (word_rect[1] + word_rect[3]) / 2
                    )
                    if rect.contains(center):
                        selected_words.append((w[5], w[6], w[7], w[4]))
        if not selected_words:
            continue
        selected_words = list(dict.fromkeys(selected_words))
        selected_words.sort(key=lambda x: (x[0], x[1], x[2]))
        lines = []
        current_line = []
        current_line_no = None
        for block_no, line_no, word_no, word_text in selected_words:
            if current_line_no is None:
                current_line_no = (block_no, line_no)
            if (block_no, line_no) != current_line_no:
                lines.append("".join(current_line))
                current_line = []
                current_line_no = (block_no, line_no)
            current_line.append(word_text)
        if current_line:
            lines.append("".join(current_line))
        cleaned_lines = []
        for line in lines:
            line = line.strip()
            if not line:
                continue
            duplicated = False
            for existing in cleaned_lines:
                if line == existing or line in existing:
                    duplicated = True
                    break
            if not duplicated:
                cleaned_lines.append(line)
        if cleaned_lines:
            results.append({
                "page": page_num,
                "lines": cleaned_lines
            })
    doc.close()
    return results
def make_txt(results):
    content = ""
    for item in results:
        content += f"\n===== Page {item['page']} =====\n\n"
        for line in item["lines"]:
            content += line + "\n\n"
    return content
def make_docx(results):
    docx_file = Document()
    style = docx_file.styles["Normal"]
    style.font.name = "宋体"
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")
    style.font.size = Pt(11)
    title = docx_file.add_paragraph()
    run = title.add_run("PDF重点内容提取工具")
    set_run_font(run, "黑体", 16, True)
    for item in results:
        page_title = docx_file.add_paragraph()
        run = page_title.add_run(f"Page {item['page']}")
        set_run_font(run, "黑体", 14, True)
        for line in item["lines"]:
            p = docx_file.add_paragraph()
            run = p.add_run(line)
            set_run_font(run, "宋体", 11, False)
    buffer = BytesIO()
    docx_file.save(buffer)
    buffer.seek(0)
    return buffer
st.title("PDF重点内容提取工具")
st.write("上传PDF，系统会识别黄色底色区域，并导出其中的文字。")
uploaded_file = st.file_uploader(
    "上传 PDF 文件",
    type=["pdf"]
)
col1, col2 = st.columns(2)
if uploaded_file is not None:
    with tempfile.NamedTemporaryFile(delete=False, suffix=".pdf") as tmp:
        tmp.write(uploaded_file.read())
        tmp_path = tmp.name
    if st.button("开始提取"):
        with st.spinner("正在提取重点内容..."):
            results = extract_yellow_text(
                tmp_path,
                yellow_threshold=0.72,
                expand=0
            )
        try:
            results = extract_yellow_text(
                tmp_path,
                yellow_threshold=0.72,
                expand=0
            )
        finally:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
        if not results:
            st.error("没有提取到黄色底色区域。")
        else:
            st.success(f"提取完成，共检测到 {len(results)} 页包含重点内容。")
            txt_content = make_txt(results)
            docx_buffer = make_docx(results)
            st.subheader("提取结果预览")
            for item in results:
                with st.expander(f"Page {item['page']}", expanded=False):
                    for line in item["lines"]:
                        st.write(line)
            st.download_button(
                label="下载 TXT 文件",
                data=txt_content.encode("utf-8"),
                file_name="重点内容提取.txt",
                mime="text/plain"
            )
            st.download_button(
                label="下载 Word 文件",
                data=docx_buffer,
                file_name="重点内容提取.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )