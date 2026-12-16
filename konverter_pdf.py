#!/usr/bin/env python3
"""
Aplikasi Web Streamlit: Konverter PDF Rapi (PDF -> Word / Excel / PowerPoint)
Mengubah file PDF menjadi dokumen .docx, .xlsx, atau .pptx yang bersih dan mudah diedit.
"""

import io
import zipfile
from pathlib import Path
import streamlit as st


def bersihkan_sel(teks) -> str:
    if teks is None:
        return ""
    baris = [b.strip() for b in str(teks).splitlines() if b.strip()]
    return " ".join(baris)


def konversi_ke_word(pdf_bytes: bytes, log_fn) -> bytes:
    import pdfplumber
    import docx
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml import OxmlElement, parse_xml
    from docx.oxml.ns import nsdecls, qn
    from docx.shared import Inches, Pt, RGBColor

    def style_tabel_word(table, col_count: int) -> None:
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        tblPr = table._tbl.tblPr
        borders = parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="single" w:sz="6" w:space="0" w:color="374151"/>'
            '<w:left w:val="single" w:sz="6" w:space="0" w:color="374151"/>'
            '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="374151"/>'
            '<w:right w:val="single" w:sz="6" w:space="0" w:color="374151"/>'
            '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="9CA3AF"/>'
            '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="9CA3AF"/>'
            "</w:tblBorders>"
        )
        tblPr.append(borders)
        col_w = Inches(6.27 / max(1, col_count))
        for r_idx, row in enumerate(table.rows):
            trPr = row._tr.get_or_add_trPr()
            trPr.append(OxmlElement("w:cantSplit"))
            if r_idx == 0:
                trPr.append(OxmlElement("w:tblHeader"))
            for cell in row.cells:
                cell.width = col_w
                tcPr = cell._tc.get_or_add_tcPr()
                tcMar = OxmlElement("w:tcMar")
                for side, val in (("top", 60), ("bottom", 60), ("left", 90), ("right", 90)):
                    node = OxmlElement(f"w:{side}")
                    node.set(qn("w:w"), str(val))
                    node.set(qn("w:type"), "dxa")
                    tcMar.append(node)
                tcPr.append(tcMar)
                if r_idx == 0:
                    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="1E3A5F"/>'))
                elif r_idx % 2 == 0:
                    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="F4F7FA"/>'))

                for p in cell.paragraphs:
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                    p.paragraph_format.line_spacing = 1.1
                    for run in p.runs:
                        run.font.name = "Calibri"
                        run.font.size = Pt(10)
                        if r_idx == 0:
                            run.bold = True
                            run.font.color.rgb = RGBColor(255, 255, 255)
                        else:
                            run.font.color.rgb = RGBColor(31, 41, 51)

    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Inches(8.27)
    sec.page_height = Inches(11.69)
    sec.top_margin = Inches(0.85)
    sec.bottom_margin = Inches(0.85)
    sec.left_margin = Inches(1.0)
    sec.right_margin = Inches(1.0)

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        total = len(pdf.pages)
        for idx, page in enumerate(pdf.pages, start=1):
            log_fn(f"Memproses halaman {idx}/{total} ke Word...")
            tables = page.find_tables()
            table_bboxes = [t.bbox for t in tables]

            def luar_tabel(obj):
                x0 = obj.get("x0", 0)
                top = obj.get("top", 0)
                for bx0, btop, bx1, bbottom in table_bboxes:
                    if bx0 - 2 <= x0 <= bx1 + 2 and btop - 2 <= top <= bbottom + 2:
                        return False
                return True

            teks_halaman = page.filter(luar_tabel).extract_text() or ""
            for baris in teks_halaman.splitlines():
                baris = baris.strip()
                if not baris:
                    continue
                p = doc.add_paragraph()
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(5)
                p.paragraph_format.line_spacing = 1.15
                run = p.add_run(baris)
                run.font.name = "Calibri"
                is_heading = baris.isupper() and len(baris) <= 90
                run.font.size = Pt(12 if is_heading else 11)
                run.bold = is_heading
                run.font.color.rgb = RGBColor(30, 58, 95) if is_heading else RGBColor(17, 24, 39)

            for t_obj in tables:
                raw_rows = t_obj.extract()
                if not raw_rows:
                    continue
                max_cols = max(len(r) for r in raw_rows)
                if max_cols == 0:
                    continue
                wd_table = doc.add_table(rows=len(raw_rows), cols=max_cols)
                for r_i, r_data in enumerate(raw_rows):
                    for c_i in range(max_cols):
                        val = bersihkan_sel(r_data[c_i]) if c_i < len(r_data) else ""
                        wd_table.rows[r_i].cells[c_i].text = val
                style_tabel_word(wd_table, max_cols)
                sp = doc.add_paragraph()
                sp.paragraph_format.space_before = Pt(0)
                sp.paragraph_format.space_after = Pt(6)

            if idx < total:
                doc.add_page_break()

    out_buf = io.BytesIO()
    doc.save(out_buf)
    return out_buf.getvalue()


def konversi_ke_excel(pdf_bytes: bytes, satu_sheet: bool, log_fn) -> bytes:
    import pdfplumber
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    header_fill = PatternFill("solid", fgColor="1E3A5F")
    alt_fill = PatternFill("solid", fgColor="F4F7FA")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="1F2933")
    thin = Side(style="thin", color="9CA3AF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def rapikan_sheet(ws) -> None:
        for col in ws.columns:
            col_idx = col[0].column
            max_len = 10
            for cell in col:
                val = str(cell.value or "")
                max_len = max(max_len, min(48, len(val) + 3))
            ws.column_dimensions[get_column_letter(col_idx)].width = max_len

    ws_gabung = wb.create_sheet("Semua_Halaman") if satu_sheet else None
    baris_gabung = 1

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        total = len(pdf.pages)
        for idx, page in enumerate(pdf.pages, start=1):
            log_fn(f"Memproses halaman {idx}/{total} ke Excel...")
            tables = page.extract_tables() or []

            if satu_sheet:
                ws = ws_gabung
            else:
                ws = wb.create_sheet(f"Halaman_{idx}")
                baris_gabung = 1

            if tables:
                for t_rows in tables:
                    for r_i, row_vals in enumerate(t_rows):
                        for c_i, val in enumerate(row_vals, start=1):
                            cell = ws.cell(row=baris_gabung, column=c_i, value=bersihkan_sel(val))
                            cell.border = border
                            cell.alignment = Alignment(vertical="center", wrap_text=True)
                            if r_i == 0:
                                cell.fill = header_fill
                                cell.font = header_font
                            else:
                                cell.font = body_font
                                if r_i % 2 == 0:
                                    cell.fill = alt_fill
                        baris_gabung += 1
                    baris_gabung += 1
            else:
                teks = page.extract_text() or ""
                for line in teks.splitlines():
                    line = line.strip()
                    if line:
                        cell = ws.cell(row=baris_gabung, column=1, value=line)
                        cell.font = body_font
                        baris_gabung += 1
                if satu_sheet:
                    baris_gabung += 1

            if not satu_sheet:
                rapikan_sheet(ws)

    if satu_sheet and ws_gabung is not None:
        rapikan_sheet(ws_gabung)

    out_buf = io.BytesIO()
    wb.save(out_buf)
    return out_buf.getvalue()


def konversi_ke_ppt(pdf_bytes: bytes, mode_gambar_hd: bool, log_fn) -> bytes:
    import pdfplumber
    import pypdfium2 as pdfium
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.util import Inches, Pt

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    if mode_gambar_hd:
        pdf = pdfium.PdfDocument(pdf_bytes)
        total = len(pdf)
        for idx, page in enumerate(pdf, start=1):
            log_fn(f"Merender halaman {idx}/{total} ke slide HD...")
            slide = prs.slides.add_slide(blank_layout)
            pil_img = page.render(scale=2).to_pil()
            buf = io.BytesIO()
            pil_img.save(buf, format="PNG")
            buf.seek(0)

            w, h = pil_img.size
            rasio_img = w / h
            rasio_slide = 13.333 / 7.5
            if rasio_img > rasio_slide:
                lebar = Inches(12.8)
                tinggi = Inches(12.8 / rasio_img)
            else:
                tinggi = Inches(7.1)
                lebar = Inches(7.1 * rasio_img)
            kiri = (prs.slide_width - lebar) / 2
            atas = (prs.slide_height - tinggi) / 2
            slide.shapes.add_picture(buf, kiri, atas, width=lebar, height=tinggi)
        pdf.close()
    else:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            total = len(pdf.pages)
            for idx, page in enumerate(pdf.pages, start=1):
                log_fn(f"Memproses halaman {idx}/{total} ke PowerPoint...")
                slide = prs.slides.add_slide(blank_layout)
                tables = page.extract_tables() or []
                teks = (page.extract_text() or "").splitlines()

                judul = teks[0].strip() if teks else f"Halaman {idx}"
                tb_title = slide.shapes.add_textbox(Inches(0.6), Inches(0.35), Inches(12.1), Inches(0.65))
                tf_title = tb_title.text_frame
                tf_title.word_wrap = True
                p_t = tf_title.paragraphs[0]
                p_t.text = judul[:110]
                p_t.font.name = "Calibri"
                p_t.font.size = Pt(22)
                p_t.font.bold = True
                p_t.font.color.rgb = RGBColor(30, 58, 95)

                posisi_y = 1.15
                if tables:
                    t_rows = tables[0]
                    n_rows = min(len(t_rows), 14)
                    n_cols = max(len(r) for r in t_rows[:n_rows])
                    if n_rows > 0 and n_cols > 0:
                        tbl_shape = slide.shapes.add_table(
                            n_rows, n_cols, Inches(0.6), Inches(posisi_y), Inches(12.1), Inches(0.42 * n_rows)
                        )
                        tbl = tbl_shape.table
                        for r_i in range(n_rows):
                            for c_i in range(n_cols):
                                cell = tbl.cell(r_i, c_i)
                                cell.text = bersihkan_sel(t_rows[r_i][c_i]) if c_i < len(t_rows[r_i]) else ""
                                if r_i == 0:
                                    cell.fill.solid()
                                    cell.fill.fore_color.rgb = RGBColor(30, 58, 95)
                                for p in cell.text_frame.paragraphs:
                                    for run in p.runs:
                                        run.font.name = "Calibri"
                                        run.font.size = Pt(11)
                                        if r_i == 0:
                                            run.font.bold = True
                                            run.font.color.rgb = RGBColor(255, 255, 255)
                                        else:
                                            run.font.color.rgb = RGBColor(31, 41, 51)
                else:
                    isi = [b.strip() for b in teks[1:] if b.strip()]
                    tb_body = slide.shapes.add_textbox(Inches(0.6), Inches(posisi_y), Inches(12.1), Inches(5.8))
                    tf_body = tb_body.text_frame
                    tf_body.word_wrap = True
                    for i, line in enumerate(isi[:18]):
                        p = tf_body.paragraphs[0] if i == 0 else tf_body.add_paragraph()
                        p.text = line
                        p.space_after = Pt(6)
                        p.font.name = "Calibri"
                        p.font.size = Pt(14)
                        p.font.color.rgb = RGBColor(31, 41, 51)

    out_buf = io.BytesIO()
    prs.save(out_buf)
    return out_buf.getvalue()


def main() -> None:
    st.set_page_config(page_title="Konverter PDF Rapi", page_icon="📄", layout="centered")

    st.title("Konverter PDF ke Word, Excel, dan PowerPoint")
    st.caption("Menghasilkan dokumen yang rapi, terstruktur, dan siap diedit.")

    # 1. Pilih file PDF
    uploaded_files = st.file_uploader(
        "1. Pilih File PDF (bisa lebih dari satu)",
        type=["pdf"],
        accept_multiple_files=True,
    )

    # 2. Pilih format tujuan
    format_pilihan = st.radio(
        "2. Pilih Format Tujuan",
        options=["docx", "xlsx", "pptx"],
        format_func=lambda x: {
            "docx": "Word (.docx)",
            "xlsx": "Excel (.xlsx)",
            "pptx": "PowerPoint (.pptx)",
        }[x],
        horizontal=True,
    )

    # 3. Opsi tambahan
    with st.expander("3. Opsi Kerapian", expanded=True):
        satu_sheet = st.checkbox(
            "Excel: Gabungkan semua halaman ke dalam 1 sheet",
            value=False,
            disabled=(format_pilihan != "xlsx"),
        )
        ppt_hd = st.checkbox(
            "PowerPoint: Render halaman sebagai gambar HD (cocok untuk PDF hasil scan)",
            value=False,
            disabled=(format_pilihan != "pptx"),
        )

    mime_map = {
        "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    }

    if st.button("Mulai Konversi", type="primary", use_container_width=True):
        if not uploaded_files:
            st.warning("Silakan unggah minimal satu file PDF terlebih dahulu.")
            return

        hasil_files: list[tuple[str, bytes]] = []
        with st.status("Memproses konversi...", expanded=True) as status:
            try:
                for up_file in uploaded_files:
                    stem = Path(up_file.name).stem
                    out_name = f"{stem}_rapi.{format_pilihan}"
                    st.write(f"Memulai: **{up_file.name}** -> `{out_name}`")
                    pdf_bytes = up_file.read()

                    if format_pilihan == "docx":
                        out_bytes = konversi_ke_word(pdf_bytes, st.write)
                    elif format_pilihan == "xlsx":
                        out_bytes = konversi_ke_excel(pdf_bytes, satu_sheet, st.write)
                    else:
                        out_bytes = konversi_ke_ppt(pdf_bytes, ppt_hd, st.write)

                    hasil_files.append((out_name, out_bytes))
                    st.write(f"Selesai: `{out_name}`")

                status.update(label="Konversi selesai!", state="complete", expanded=False)
            except Exception as err:
                status.update(label="Konversi gagal", state="error", expanded=True)
                st.error(f"Terjadi kesalahan: {err}")
                return

        # Simpan hasil ke session_state agar tombol download tidak hilang saat diklik
        st.session_state["hasil_konversi"] = hasil_files
        st.session_state["format_hasil"] = format_pilihan

    # Tampilkan tombol unduh jika hasil tersedia
    if "hasil_konversi" in st.session_state and st.session_state["hasil_konversi"]:
        hasil_files = st.session_state["hasil_konversi"]
        fmt = st.session_state["format_hasil"]
        st.success(f"{len(hasil_files)} file berhasil dikonversi ke format `.{fmt}`!")

        if len(hasil_files) == 1:
            nama_file, data_bytes = hasil_files[0]
            st.download_button(
                label=f"Unduh {nama_file}",
                data=data_bytes,
                file_name=nama_file,
                mime=mime_map[fmt],
                type="primary",
                use_container_width=True,
            )
        else:
            zip_buf = io.BytesIO()
            with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                for nama_file, data_bytes in hasil_files:
                    zf.writestr(nama_file, data_bytes)
            st.download_button(
                label=f"Unduh Semua ({len(hasil_files)} file .zip)",
                data=zip_buf.getvalue(),
                file_name=f"hasil_konversi_{fmt}.zip",
                mime="application/zip",
                type="primary",
                use_container_width=True,
            )


if __name__ == "__main__":
    main()