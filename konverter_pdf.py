#!/usr/bin/env python3
"""
Aplikasi Desktop Konverter PDF Rapi (PDF -> Word / Excel / PowerPoint)
Mengubah file PDF menjadi dokumen .docx, .xlsx, atau .pptx yang bersih dan mudah diedit.

Dependensi (instal sekali lewat CMD/Terminal):
    python -m pip install pdfplumber python-docx openpyxl python-pptx pypdfium2 pillow

Jalankan aplikasi:
    python konverter_pdf.py
"""

import io
import os
import subprocess
import sys
import threading
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk


REQUIRED_PACKAGES = [
    ("pdfplumber", "pdfplumber"),
    ("docx", "python-docx"),
    ("openpyxl", "openpyxl"),
    ("pptx", "python-pptx"),
    ("pypdfium2", "pypdfium2"),
    ("PIL", "pillow"),
]


def cek_dependensi() -> list[str]:
    kurang = []
    for mod_name, pip_name in REQUIRED_PACKAGES:
        try:
            __import__(mod_name)
        except ImportError:
            kurang.append(pip_name)
    return kurang


def bersihkan_sel(teks) -> str:
    if teks is None:
        return ""
    baris = [b.strip() for b in str(teks).splitlines() if b.strip()]
    return " ".join(baris)


def konversi_ke_word(pdf_path: Path, out_path: Path, log_fn) -> None:
    import pdfplumber
    import docx
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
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

    with pdfplumber.open(str(pdf_path)) as pdf:
        total = len(pdf.pages)
        for idx, page in enumerate(pdf.pages, start=1):
            log_fn(f"Memproses halaman {idx}/{total} ke Word...")
            tables = page.find_tables()
            table_bboxes = [t.bbox for t in tables]

            # Ambil teks di luar area tabel agar tidak ganda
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

    doc.save(str(out_path))


def konversi_ke_excel(pdf_path: Path, out_path: Path, satu_sheet: bool, log_fn) -> None:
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

    with pdfplumber.open(str(pdf_path)) as pdf:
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

    wb.save(str(out_path))


def konversi_ke_ppt(pdf_path: Path, out_path: Path, mode_gambar_hd: bool, log_fn) -> None:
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
        pdf = pdfium.PdfDocument(str(pdf_path))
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
        with pdfplumber.open(str(pdf_path)) as pdf:
            total = len(pdf.pages)
            for idx, page in enumerate(pdf.pages, start=1):
                log_fn(f"Memproses halaman {idx}/{total} ke PowerPoint...")
                slide = prs.slides.add_slide(blank_layout)
                tables = page.extract_tables() or []
                teks = (page.extract_text() or "").splitlines()

                # Header slide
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

    prs.save(str(out_path))


class AppKonverterPDF:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Konverter PDF Rapi (Word / Excel / PowerPoint)")
        self.root.geometry("620x460")
        self.root.resizable(False, False)

        self.file_paths: list[Path] = []
        self.format_var = tk.StringVar(value="docx")
        self.satu_sheet_var = tk.BooleanVar(value=False)
        self.ppt_hd_var = tk.BooleanVar(value=False)
        self.last_output_dir: Path | None = None

        self._bangun_ui()

    def _bangun_ui(self) -> None:
        frame = ttk.Frame(self.root, padding=18)
        frame.pack(fill="both", expand=True)

        ttk.Label(
            frame,
            text="Konverter PDF ke Word, Excel, dan PowerPoint",
            font=("Segoe UI", 13, "bold"),
        ).pack(anchor="w")
        ttk.Label(
            frame,
            text="Menghasilkan dokumen yang rapi, terstruktur, dan siap diedit.",
            font=("Segoe UI", 9),
        ).pack(anchor="w", pady=(2, 12))

        # Pilih file
        file_box = ttk.LabelFrame(frame, text="1. Pilih File PDF (bisa lebih dari satu)", padding=10)
        file_box.pack(fill="x", pady=(0, 10))

        self.lbl_file = ttk.Label(file_box, text="Belum ada file dipilih", foreground="#4B5563")
        self.lbl_file.pack(side="left", fill="x", expand=True)
        ttk.Button(file_box, text="Pilih PDF...", command=self.pilih_file).pack(side="right")

        # Pilih format
        fmt_box = ttk.LabelFrame(frame, text="2. Pilih Format Tujuan", padding=10)
        fmt_box.pack(fill="x", pady=(0, 10))

        row_fmt = ttk.Frame(fmt_box)
        row_fmt.pack(fill="x")
        ttk.Radiobutton(row_fmt, text="Word (.docx)", variable=self.format_var, value="docx").pack(
            side="left", padx=(0, 18)
        )
        ttk.Radiobutton(row_fmt, text="Excel (.xlsx)", variable=self.format_var, value="xlsx").pack(
            side="left", padx=(0, 18)
        )
        ttk.Radiobutton(row_fmt, text="PowerPoint (.pptx)", variable=self.format_var, value="pptx").pack(
            side="left"
        )

        # Opsi tambahan
        opt_box = ttk.LabelFrame(frame, text="3. Opsi Kerapian", padding=10)
        opt_box.pack(fill="x", pady=(0, 12))
        ttk.Checkbutton(
            opt_box,
            text="Excel: Gabungkan semua halaman ke dalam 1 sheet",
            variable=self.satu_sheet_var,
        ).pack(anchor="w")
        ttk.Checkbutton(
            opt_box,
            text="PowerPoint: Render halaman sebagai gambar HD (cocok untuk PDF hasil scan)",
            variable=self.ppt_hd_var,
        ).pack(anchor="w", pady=(4, 0))

        # Tombol aksi
        btn_row = ttk.Frame(frame)
        btn_row.pack(fill="x", pady=(0, 10))
        self.btn_konversi = ttk.Button(btn_row, text="Mulai Konversi", command=self.mulai_konversi)
        self.btn_konversi.pack(side="left")
        self.btn_folder = ttk.Button(
            btn_row, text="Buka Folder Hasil", command=self.buka_folder, state="disabled"
        )
        self.btn_folder.pack(side="right")

        # Progress & log
        self.progress = ttk.Progressbar(frame, mode="indeterminate")
        self.progress.pack(fill="x", pady=(0, 8))

        self.txt_log = tk.Text(frame, height=6, state="disabled", font=("Consolas", 9))
        self.txt_log.pack(fill="both", expand=True)

    def tambah_log(self, pesan: str) -> None:
        def _tulis():
            self.txt_log.configure(state="normal")
            self.txt_log.insert("end", pesan + "\n")
            self.txt_log.see("end")
            self.txt_log.configure(state="disabled")

        self.root.after(0, _tulis)

    def pilih_file(self) -> None:
        paths = filedialog.askopenfilenames(
            title="Pilih File PDF",
            filetypes=[("File PDF", "*.pdf")],
        )
        if paths:
            self.file_paths = [Path(p) for p in paths]
            if len(self.file_paths) == 1:
                self.lbl_file.config(text=self.file_paths[0].name, foreground="#111827")
            else:
                self.lbl_file.config(text=f"{len(self.file_paths)} file PDF dipilih", foreground="#111827")

    def buka_folder(self) -> None:
        if self.last_output_dir and self.last_output_dir.exists():
            if sys.platform.startswith("win"):
                os.startfile(str(self.last_output_dir))
            elif sys.platform == "darwin":
                subprocess.run(["open", str(self.last_output_dir)], check=False)
            else:
                subprocess.run(["xdg-open", str(self.last_output_dir)], check=False)

    def mulai_konversi(self) -> None:
        kurang = cek_dependensi()
        if kurang:
            cmd = f"python -m pip install {' '.join(kurang)}"
            messagebox.showerror(
                "Pustaka Belum Lengkap",
                f"Pustaka berikut belum terpasang:\n{', '.join(kurang)}\n\n"
                f"Jalankan perintah ini di CMD/Terminal:\n{cmd}",
            )
            return

        if not self.file_paths:
            messagebox.showwarning("Belum Ada File", "Silakan pilih minimal satu file PDF terlebih dahulu.")
            return

        self.btn_konversi.config(state="disabled")
        self.btn_folder.config(state="disabled")
        self.progress.start(12)
        threading.Thread(target=self._proses_worker, daemon=True).start()

    def _proses_worker(self) -> None:
        fmt = self.format_var.get()
        berhasil = 0
        try:
            for pdf_path in self.file_paths:
                out_path = pdf_path.with_name(f"{pdf_path.stem}_rapi.{fmt}")
                self.tambah_log(f"Memulai: {pdf_path.name} -> {out_path.name}")
                if fmt == "docx":
                    konversi_ke_word(pdf_path, out_path, self.tambah_log)
                elif fmt == "xlsx":
                    konversi_ke_excel(pdf_path, out_path, self.satu_sheet_var.get(), self.tambah_log)
                else:
                    konversi_ke_ppt(pdf_path, out_path, self.ppt_hd_var.get(), self.tambah_log)
                self.last_output_dir = out_path.parent
                self.tambah_log(f"Selesai: {out_path}")
                berhasil += 1

            self.root.after(
                0,
                lambda: messagebox.showinfo(
                    "Konversi Selesai",
                    f"{berhasil} file berhasil dikonversi ke format .{fmt}!",
                ),
            )
        except Exception as err:
            self.tambah_log(f"ERROR: {err}")
            self.root.after(0, lambda: messagebox.showerror("Gagal", f"Terjadi kesalahan:\n{err}"))
        finally:
            self.root.after(0, self._selesai_ui)

    def _selesai_ui(self) -> None:
        self.progress.stop()
        self.btn_konversi.config(state="normal")
        if self.last_output_dir:
            self.btn_folder.config(state="normal")


def main() -> None:
    root = tk.Tk()
    AppKonverterPDF(root)
    root.mainloop()


if __name__ == "__main__":
    main()