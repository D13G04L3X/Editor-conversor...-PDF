import os
import shutil
import subprocess
import tempfile
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

# -------- Optional imports --------
try:
    import fitz  # PyMuPDF
except Exception:
    fitz = None

try:
    from pypdf import PdfReader, PdfWriter
except Exception:
    try:
        from PyPDF2 import PdfReader, PdfWriter
    except Exception:
        PdfReader = PdfWriter = None

try:
    from PIL import Image
except Exception:
    Image = None

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
except Exception:
    Workbook = None

try:
    from pdf2docx import Converter
except Exception:
    Converter = None

try:
    from pptx import Presentation
except Exception:
    Presentation = None

try:
    from weasyprint import HTML
except Exception:
    HTML = None

try:
    import pytesseract
except Exception:
    pytesseract = None

try:
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.lib.pagesizes import letter
except Exception:
    SimpleDocTemplate = Paragraph = Spacer = getSampleStyleSheet = letter = None


class PDFToolkitApp:
    OPERATIONS = [
        "Unir PDF",
        "Dividir PDF",
        "Comprimir PDF",
        "PDF a Word",
        "PDF a PowerPoint",
        "PDF a Excel",
        "Word a PDF",
        "PowerPoint a PDF",
        "Excel a PDF",
        "Editar PDF",
        "PDF a JPG",
        "JPG a PDF",
        "Firmar PDF",
        "Marca de agua",
        "Rotar PDF",
        "HTML a PDF",
        "Desbloquear PDF",
        "Proteger PDF",
        "Ordenar PDF",
        "PDF a PDF/A",
        "Reparar PDF",
        "Números de página",
        "Escanea a PDF",
        "OCR PDF",
        "Comparar PDF",
    ]

    def __init__(self, root):
        self.root = root
        self.root.title("Kit Profesional de PDFs y Office")
        self.root.geometry("740x430")
        self.root.resizable(False, False)

        self.main_file = None
        self.files = []
        self.output_dir = r"C:\Archivos convertidos"

        self.main = tk.Frame(root, padx=16, pady=16)
        self.main.pack(fill="both", expand=True)

        title = tk.Label(
            self.main,
            text="Convertidor y gestor profesional de archivos",
            font=("Arial", 15, "bold")
        )
        title.pack(pady=(0, 8))

        top = tk.Frame(self.main)
        top.pack(fill="x", pady=5)

        tk.Label(top, text="Operación:").grid(row=0, column=0, sticky="w")
        self.operation_var = tk.StringVar(value=self.OPERATIONS[0])
        self.operation_combo = ttk.Combobox(
            top,
            textvariable=self.operation_var,
            values=self.OPERATIONS,
            state="readonly",
            width=30
        )
        self.operation_combo.grid(row=0, column=1, padx=8, pady=4, sticky="w")
        self.operation_combo.bind("<<ComboboxSelected>>", self.on_operation_change)

        self.select_button = tk.Button(
            top,
            text="Seleccionar archivo",
            command=self.select_input_files,
            width=22
        )
        self.select_button.grid(row=0, column=2, padx=8, pady=4)

        self.output_button = tk.Button(
            top,
            text="Cambiar salida",
            command=self.change_output_dir,
            width=16
        )
        self.output_button.grid(row=0, column=3, padx=8, pady=4)

        self.file_label = tk.Label(
            self.main,
            text="Ningún archivo seleccionado",
            wraplength=680,
            justify="left"
        )
        self.file_label.pack(fill="x", pady=(14, 8))

        out_frame = tk.Frame(self.main)
        out_frame.pack(fill="x", pady=4)
        tk.Label(out_frame, text="Salida configurada:").grid(row=0, column=0, sticky="w")
        self.output_label = tk.Label(out_frame, text=self.output_dir, wraplength=560, justify="left")
        self.output_label.grid(row=0, column=1, sticky="w", padx=8)

        self.param_frame = tk.LabelFrame(self.main, text="Parámetros de la operación", padx=12, pady=12)
        self.param_frame.pack(fill="x", pady=12)

        self.param_entry = None
        self.param_label = tk.Label(self.param_frame, text="La mayoría de opciones usan diálogos al ejecutar.")
        self.param_label.pack(anchor="w")

        self.run_button = tk.Button(
            self.main,
            text="Ejecutar",
            command=self.execute_operation,
            bg="#4CAF50",
            fg="white",
            width=24,
            height=2
        )
        self.run_button.pack(pady=14)

        self.status_var = tk.StringVar(value="Listo.")
        self.status = tk.Label(self.main, textvariable=self.status_var, anchor="w", justify="left")
        self.status.pack(fill="x", pady=(8, 0))

        self.on_operation_change()

    # ---------------- UI helpers ----------------
    def set_status(self, text):
        self.status_var.set(text)
        self.root.update_idletasks()

    def change_output_dir(self):
        folder = filedialog.askdirectory(title="Selecciona carpeta de salida")
        if folder:
            self.output_dir = folder
            self.output_label.config(text=self.output_dir)

    def clear_param_frame(self):
        for w in self.param_frame.winfo_children():
            w.destroy()
        self.param_entry = None

    def on_operation_change(self, event=None):
        op = self.operation_var.get()
        self.clear_param_frame()

        if op in ("Marca de agua", "Firmar PDF", "Editar PDF"):
            tk.Label(self.param_frame, text="Texto:").grid(row=0, column=0, sticky="w")
            self.param_entry = tk.Entry(self.param_frame, width=50)
            self.param_entry.grid(row=0, column=1, padx=8, pady=3, sticky="w")

        elif op == "Rotar PDF":
            tk.Label(self.param_frame, text="Ángulo (90, 180, 270):").grid(row=0, column=0, sticky="w")
            self.param_entry = tk.Entry(self.param_frame, width=20)
            self.param_entry.insert(0, "90")
            self.param_entry.grid(row=0, column=1, padx=8, pady=3, sticky="w")

        elif op == "Ordenar PDF":
            tk.Label(self.param_frame, text="Orden de páginas (ej: 3,1,2):").grid(row=0, column=0, sticky="w")
            self.param_entry = tk.Entry(self.param_frame, width=30)
            self.param_entry.grid(row=0, column=1, padx=8, pady=3, sticky="w")

        elif op in ("Proteger PDF", "Desbloquear PDF"):
            tk.Label(self.param_frame, text="Contraseña:").grid(row=0, column=0, sticky="w")
            self.param_entry = tk.Entry(self.param_frame, show="*", width=30)
            self.param_entry.grid(row=0, column=1, padx=8, pady=3, sticky="w")

        elif op == "HTML a PDF":
            tk.Label(self.param_frame, text="Selecciona un archivo HTML con el botón 'Seleccionar archivo'.").pack(anchor="w")

        elif op == "Comparar PDF":
            tk.Label(self.param_frame, text="Selecciona exactamente 2 PDF.").pack(anchor="w")

        elif op == "Escanea a PDF":
            tk.Label(self.param_frame, text="Selecciona una o varias imágenes JPG/PNG/TIFF.").pack(anchor="w")

        elif op == "JPG a PDF":
            tk.Label(self.param_frame, text="Selecciona una o varias imágenes JPG/PNG/TIFF.").pack(anchor="w")

        elif op == "Unir PDF":
            tk.Label(self.param_frame, text="Selecciona varios PDF en el orden deseado.").pack(anchor="w")

        elif op == "PDF a Word":
            tk.Label(self.param_frame, text="Requiere pdf2docx para mejor conversión.").pack(anchor="w")

        elif op == "PDF a PowerPoint":
            tk.Label(self.param_frame, text="Cada página se convierte en una diapositiva con imagen.").pack(anchor="w")

        elif op == "PDF a Excel":
            tk.Label(self.param_frame, text="Se exporta el texto de cada página a Excel.").pack(anchor="w")

        elif op in ("Word a PDF", "PowerPoint a PDF", "Excel a PDF", "PDF a PDF/A"):
            tk.Label(self.param_frame, text="Estas opciones pueden requerir LibreOffice o Ghostscript.").pack(anchor="w")

        else:
            tk.Label(self.param_frame, text="No se requieren parámetros extra.").pack(anchor="w")

    def select_input_files(self):
        op = self.operation_var.get()

        if op == "Unir PDF":
            files = filedialog.askopenfilenames(
                title="Selecciona los PDF a unir",
                filetypes=[("PDF", "*.pdf")]
            )
            self.files = list(files)
            self.main_file = self.files[0] if self.files else None

        elif op == "Comparar PDF":
            files = filedialog.askopenfilenames(
                title="Selecciona 2 PDF para comparar",
                filetypes=[("PDF", "*.pdf")]
            )
            self.files = list(files)
            self.main_file = self.files[0] if self.files else None

        elif op in ("JPG a PDF", "Escanea a PDF"):
            files = filedialog.askopenfilenames(
                title="Selecciona imágenes",
                filetypes=[
                    ("Imágenes", "*.jpg *.jpeg *.png *.tif *.tiff"),
                    ("Todos", "*.*")
                ]
            )
            self.files = list(files)
            self.main_file = self.files[0] if self.files else None

        elif op == "HTML a PDF":
            file = filedialog.askopenfilename(
                title="Selecciona archivo HTML",
                filetypes=[("HTML", "*.html *.htm"), ("Todos", "*.*")]
            )
            self.main_file = file if file else None
            self.files = [file] if file else []

        elif op in ("Word a PDF", "PowerPoint a PDF", "Excel a PDF"):
            file = filedialog.askopenfilename(
                title="Selecciona el archivo de entrada",
                filetypes=[("Documentos", "*.docx *.pptx *.xlsx"), ("Todos", "*.*")]
            )
            self.main_file = file if file else None
            self.files = [file] if file else []

        else:
            file = filedialog.askopenfilename(
                title="Selecciona el archivo de entrada",
                filetypes=[
                    ("Archivos compatibles", "*.pdf *.docx *.pptx *.xlsx *.html *.htm *.jpg *.jpeg *.png *.tif *.tiff"),
                    ("Todos", "*.*")
                ]
            )
            self.main_file = file if file else None
            self.files = [file] if file else []

        self.refresh_file_label()

    def refresh_file_label(self):
        if not self.files:
            self.file_label.config(text="Ningún archivo seleccionado")
            return

        if len(self.files) == 1:
            self.file_label.config(text=f"Archivo seleccionado: {os.path.basename(self.files[0])}")
        else:
            text = "Archivos seleccionados:\n" + "\n".join(f"• {os.path.basename(f)}" for f in self.files)
            self.file_label.config(text=text)

    # ---------------- Generic helpers ----------------
    def ensure_outdir(self):
        os.makedirs(self.output_dir, exist_ok=True)
        return self.output_dir

    def base_name(self, path):
        return os.path.splitext(os.path.basename(path))[0]

    def soffice_available(self):
        return shutil.which("soffice") or shutil.which("libreoffice")

    def render_pdf_pages(self, pdf_path, zoom=2):
        if fitz is None:
            raise RuntimeError("PyMuPDF (fitz) no está instalado.")
        doc = fitz.open(pdf_path)
        try:
            for i in range(doc.page_count):
                page = doc.load_page(i)
                mat = fitz.Matrix(zoom, zoom)
                pix = page.get_pixmap(matrix=mat, alpha=False)
                yield i + 1, pix
        finally:
            doc.close()

    def ask_text(self, title, prompt, default=""):
        return simpledialog.askstring(title, prompt, initialvalue=default)

    def run_soffice_convert(self, input_path, outdir, target_ext):
        exe = shutil.which("soffice") or shutil.which("libreoffice")
        if not exe:
            raise RuntimeError("No se encontró LibreOffice (soffice/libreoffice) en el sistema.")
        cmd = [exe, "--headless", "--convert-to", target_ext, "--outdir", outdir, input_path]
        subprocess.run(cmd, check=True, capture_output=True, text=True)

    # ---------------- Operations ----------------
    def op_merge_pdf(self):
        if not self.files or len(self.files) < 2:
            raise RuntimeError("Debes seleccionar al menos dos PDF.")
        if PdfWriter is None or PdfReader is None:
            raise RuntimeError("No está instalada una librería PDF compatible (pypdf/PyPDF2).")

        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, "pdf_unido.pdf")

        writer = PdfWriter()
        for f in self.files:
            reader = PdfReader(f)
            for page in reader.pages:
                writer.add_page(page)

        with open(output_path, "wb") as out:
            writer.write(out)
        return output_path

    def op_split_pdf(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un PDF.")
        if PdfWriter is None or PdfReader is None:
            raise RuntimeError("No está instalada una librería PDF compatible (pypdf/PyPDF2).")

        outdir = self.ensure_outdir()
        reader = PdfReader(self.main_file)
        base = self.base_name(self.main_file)

        created = []
        for i, page in enumerate(reader.pages, start=1):
            writer = PdfWriter()
            writer.add_page(page)
            out_path = os.path.join(outdir, f"{base}_pagina_{i}.pdf")
            with open(out_path, "wb") as out:
                writer.write(out)
            created.append(out_path)
        return created[-1] if created else None

    def op_compress_pdf(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un PDF.")
        if fitz is None:
            raise RuntimeError("PyMuPDF (fitz) no está instalado.")

        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, f"{self.base_name(self.main_file)}_comprimido.pdf")

        doc = fitz.open(self.main_file)
        try:
            doc.save(output_path, garbage=4, deflate=True, clean=True, pretty=False)
        finally:
            doc.close()
        return output_path

    def op_pdf_to_word(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un PDF.")
        if Converter is None:
            raise RuntimeError("Instala pdf2docx para esta conversión.")

        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, f"{self.base_name(self.main_file)}.docx")
        cv = Converter(self.main_file)
        try:
            cv.convert(output_path, start=0, end=None)
        finally:
            cv.close()
        return output_path

    def op_pdf_to_ppt(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un PDF.")
        if Presentation is None:
            raise RuntimeError("Instala python-pptx para esta conversión.")
        if fitz is None:
            raise RuntimeError("PyMuPDF (fitz) no está instalado.")

        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, f"{self.base_name(self.main_file)}.pptx")

        prs = Presentation()
        blank = prs.slide_layouts[6]

        with tempfile.TemporaryDirectory() as tmp:
            for page_num, pix in self.render_pdf_pages(self.main_file, zoom=2):
                img_path = os.path.join(tmp, f"page_{page_num}.png")
                pix.save(img_path)

                slide = prs.slides.add_slide(blank)
                slide.shapes.add_picture(img_path, 0, 0, width=prs.slide_width, height=prs.slide_height)

        prs.save(output_path)
        return output_path

    def op_pdf_to_excel(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un PDF.")
        if Workbook is None:
            raise RuntimeError("Instala openpyxl para esta conversión.")
        if fitz is None:
            raise RuntimeError("PyMuPDF (fitz) no está instalado.")

        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, f"{self.base_name(self.main_file)}.xlsx")

        wb = Workbook()
        ws = wb.active
        ws.title = "Contenido PDF"
        ws.append(["Página", "Texto extraído"])
        ws["A1"].font = Font(bold=True)
        ws["B1"].font = Font(bold=True)

        doc = fitz.open(self.main_file)
        try:
            for i in range(doc.page_count):
                page = doc.load_page(i)
                text = page.get_text("text").strip()
                if not text:
                    text = "[Sin texto extraíble en esta página]"
                ws.append([i + 1, text])
                ws.cell(row=ws.max_row, column=2).alignment = Alignment(wrap_text=True, vertical="top")
        finally:
            doc.close()

        ws.column_dimensions["A"].width = 12
        ws.column_dimensions["B"].width = 110
        wb.save(output_path)
        return output_path

    def op_word_to_pdf(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un archivo Word.")
        outdir = self.ensure_outdir()

        if self.soffice_available():
            self.run_soffice_convert(self.main_file, outdir, "pdf")
            expected = os.path.join(outdir, f"{self.base_name(self.main_file)}.pdf")
            return expected if os.path.exists(expected) else outdir

        raise RuntimeError("Necesitas LibreOffice instalado para convertir Word a PDF.")

    def op_ppt_to_pdf(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un archivo PowerPoint.")
        outdir = self.ensure_outdir()

        if self.soffice_available():
            self.run_soffice_convert(self.main_file, outdir, "pdf")
            expected = os.path.join(outdir, f"{self.base_name(self.main_file)}.pdf")
            return expected if os.path.exists(expected) else outdir

        raise RuntimeError("Necesitas LibreOffice instalado para convertir PowerPoint a PDF.")

    def op_excel_to_pdf(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un archivo Excel.")
        outdir = self.ensure_outdir()

        if self.soffice_available():
            self.run_soffice_convert(self.main_file, outdir, "pdf")
            expected = os.path.join(outdir, f"{self.base_name(self.main_file)}.pdf")
            return expected if os.path.exists(expected) else outdir

        raise RuntimeError("Necesitas LibreOffice instalado para convertir Excel a PDF.")

    def op_edit_pdf(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un PDF.")
        if fitz is None:
            raise RuntimeError("PyMuPDF (fitz) no está instalado.")

        text = self.param_entry.get().strip() if self.param_entry else ""
        if not text:
            text = self.ask_text("Editar PDF", "Texto a insertar:")
        if not text:
            raise RuntimeError("No se indicó texto para editar el PDF.")

        page_num = simpledialog.askinteger(
            "Editar PDF",
            "Página destino (1 = primera, 0 = todas):",
            initialvalue=1,
            minvalue=0
        )
        if page_num is None:
            raise RuntimeError("Operación cancelada.")

        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, f"{self.base_name(self.main_file)}_editado.pdf")

        doc = fitz.open(self.main_file)
        try:
            pages = range(doc.page_count) if page_num == 0 else [page_num - 1]
            for idx in pages:
                if idx < 0 or idx >= doc.page_count:
                    continue
                page = doc.load_page(idx)
                rect = page.rect
                page.insert_text(
                    (40, rect.height - 50),
                    text,
                    fontsize=12,
                    fontname="helv",
                    fill=(0, 0, 0)
                )
            doc.save(output_path, garbage=4, deflate=True)
        finally:
            doc.close()
        return output_path

    def op_pdf_to_jpg(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un PDF.")
        if fitz is None:
            raise RuntimeError("PyMuPDF (fitz) no está instalado.")

        outdir = self.ensure_outdir()
        base = self.base_name(self.main_file)
        folder = os.path.join(outdir, f"{base}_jpg")
        os.makedirs(folder, exist_ok=True)

        doc = fitz.open(self.main_file)
        try:
            for i in range(doc.page_count):
                page = doc.load_page(i)
                pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
                out_path = os.path.join(folder, f"{base}_pagina_{i+1}.jpg")
                pix.save(out_path)
        finally:
            doc.close()

        return folder

    def op_jpg_to_pdf(self):
        if not self.files:
            raise RuntimeError("Debes seleccionar una o varias imágenes.")
        if Image is None:
            raise RuntimeError("Pillow no está instalada.")

        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, "imagenes_a_pdf.pdf")

        images = []
        for f in self.files:
            img = Image.open(f).convert("RGB")
            images.append(img)

        first = images[0]
        rest = images[1:]
        first.save(output_path, save_all=True, append_images=rest)
        return output_path

    def op_sign_pdf(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un PDF.")
        if fitz is None:
            raise RuntimeError("PyMuPDF (fitz) no está instalado.")

        signature = self.param_entry.get().strip() if self.param_entry else ""
        if not signature:
            signature = self.ask_text("Firmar PDF", "Texto de firma:")
        if not signature:
            raise RuntimeError("No se indicó firma.")

        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, f"{self.base_name(self.main_file)}_firmado.pdf")

        doc = fitz.open(self.main_file)
        try:
            page = doc.load_page(doc.page_count - 1)
            rect = page.rect
            page.insert_text(
                (rect.width - 180, rect.height - 50),
                signature,
                fontsize=12,
                fontname="helv",
                fill=(0, 0, 0)
            )
            doc.save(output_path, garbage=4, deflate=True)
        finally:
            doc.close()
        return output_path

    def op_watermark(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un PDF.")
        if fitz is None:
            raise RuntimeError("PyMuPDF (fitz) no está instalado.")

        watermark = self.param_entry.get().strip() if self.param_entry else ""
        if not watermark:
            watermark = self.ask_text("Marca de agua", "Texto de marca de agua:")
        if not watermark:
            raise RuntimeError("No se indicó marca de agua.")

        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, f"{self.base_name(self.main_file)}_marca_agua.pdf")

        doc = fitz.open(self.main_file)
        try:
            for i in range(doc.page_count):
                page = doc.load_page(i)
                rect = page.rect
                page.insert_text(
                    (rect.width / 4, rect.height / 2),
                    watermark,
                    fontsize=28,
                    fontname="helv",
                    rotate=45,
                    fill=(0.6, 0.6, 0.6)
                )
            doc.save(output_path, garbage=4, deflate=True)
        finally:
            doc.close()
        return output_path

    def op_rotate_pdf(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un PDF.")
        if PdfWriter is None or PdfReader is None:
            raise RuntimeError("No está instalada una librería PDF compatible (pypdf/PyPDF2).")

        angle_str = self.param_entry.get().strip() if self.param_entry else ""
        if not angle_str:
            angle_str = self.ask_text("Rotar PDF", "Ángulo (90, 180, 270):", "90")
        try:
            angle = int(angle_str)
        except Exception:
            raise RuntimeError("Ángulo inválido.")

        if angle not in (90, 180, 270):
            raise RuntimeError("El ángulo debe ser 90, 180 o 270.")

        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, f"{self.base_name(self.main_file)}_rotado.pdf")

        reader = PdfReader(self.main_file)
        writer = PdfWriter()
        for page in reader.pages:
            page.rotate(angle)
            writer.add_page(page)

        with open(output_path, "wb") as out:
            writer.write(out)
        return output_path

    def op_html_to_pdf(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un archivo HTML.")
        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, f"{self.base_name(self.main_file)}.pdf")

        if HTML is not None:
            HTML(filename=self.main_file).write_pdf(output_path)
            return output_path

        if self.soffice_available():
            self.run_soffice_convert(self.main_file, outdir, "pdf")
            expected = os.path.join(outdir, f"{self.base_name(self.main_file)}.pdf")
            return expected if os.path.exists(expected) else outdir

        raise RuntimeError("Instala WeasyPrint o LibreOffice para convertir HTML a PDF.")

    def op_unlock_pdf(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un PDF.")
        if PdfWriter is None or PdfReader is None:
            raise RuntimeError("No está instalada una librería PDF compatible (pypdf/PyPDF2).")

        password = self.param_entry.get().strip() if self.param_entry else ""
        if not password:
            password = self.ask_text("Desbloquear PDF", "Contraseña del PDF:")
        if not password:
            raise RuntimeError("No se indicó contraseña.")

        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, f"{self.base_name(self.main_file)}_desbloqueado.pdf")

        reader = PdfReader(self.main_file)
        if reader.is_encrypted:
            result = reader.decrypt(password)
            if result == 0:
                raise RuntimeError("La contraseña no es correcta.")

        writer = PdfWriter()
        for page in reader.pages:
            writer.add_page(page)

        with open(output_path, "wb") as out:
            writer.write(out)
        return output_path

    def op_protect_pdf(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un PDF.")
        if PdfWriter is None or PdfReader is None:
            raise RuntimeError("No está instalada una librería PDF compatible (pypdf/PyPDF2).")

        password = self.param_entry.get().strip() if self.param_entry else ""
        if not password:
            password = self.ask_text("Proteger PDF", "Define la contraseña:")
        if not password:
            raise RuntimeError("No se indicó contraseña.")

        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, f"{self.base_name(self.main_file)}_protegido.pdf")

        reader = PdfReader(self.main_file)
        writer = PdfWriter()
        for page in reader.pages:
            writer.add_page(page)

        writer.encrypt(password)
        with open(output_path, "wb") as out:
            writer.write(out)
        return output_path

    def op_reorder_pdf(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un PDF.")
        if PdfWriter is None or PdfReader is None:
            raise RuntimeError("No está instalada una librería PDF compatible (pypdf/PyPDF2).")

        order_str = self.param_entry.get().strip() if self.param_entry else ""
        if not order_str:
            order_str = self.ask_text("Ordenar PDF", "Orden de páginas (ej: 3,1,2):")
        if not order_str:
            raise RuntimeError("No se indicó orden.")

        reader = PdfReader(self.main_file)
        total = len(reader.pages)
        try:
            order = [int(x.strip()) - 1 for x in order_str.split(",") if x.strip()]
        except Exception:
            raise RuntimeError("Orden inválido.")

        if sorted(order) != list(range(total)):
            raise RuntimeError(f"El orden debe incluir exactamente las páginas 1 a {total} sin repetir.")

        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, f"{self.base_name(self.main_file)}_ordenado.pdf")

        writer = PdfWriter()
        for idx in order:
            writer.add_page(reader.pages[idx])

        with open(output_path, "wb") as out:
            writer.write(out)
        return output_path

    def op_pdfa(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un PDF.")

        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, f"{self.base_name(self.main_file)}_PDF_A.pdf")

        gs = shutil.which("gswin64c") or shutil.which("gs")
        if not gs:
            raise RuntimeError("Para PDF/A necesitas Ghostscript instalado.")

        # Best-effort PDF/A conversion
        cmd = [
            gs,
            "-dPDFA=2",
            "-dBATCH",
            "-dNOPAUSE",
            "-dNOOUTERSAVE",
            "-sProcessColorModel=DeviceRGB",
            "-sDEVICE=pdfwrite",
            "-dPDFACompatibilityPolicy=1",
            f"-sOutputFile={output_path}",
            self.main_file,
        ]
        subprocess.run(cmd, check=True, capture_output=True, text=True)
        return output_path

    def op_repair_pdf(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un PDF.")
        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, f"{self.base_name(self.main_file)}_reparado.pdf")

        if fitz is not None:
            doc = fitz.open(self.main_file)
            try:
                doc.save(output_path, garbage=4, deflate=True)
            finally:
                doc.close()
            return output_path

        if PdfWriter is None or PdfReader is None:
            raise RuntimeError("No hay librería disponible para reparar el PDF.")

        reader = PdfReader(self.main_file)
        writer = PdfWriter()
        for page in reader.pages:
            writer.add_page(page)
        with open(output_path, "wb") as out:
            writer.write(out)
        return output_path

    def op_page_numbers(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un PDF.")
        if fitz is None:
            raise RuntimeError("PyMuPDF (fitz) no está instalado.")

        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, f"{self.base_name(self.main_file)}_numerado.pdf")

        doc = fitz.open(self.main_file)
        try:
            for i in range(doc.page_count):
                page = doc.load_page(i)
                rect = page.rect
                num = f"{i+1}"
                page.insert_text(
                    (rect.width / 2 - 10, rect.height - 25),
                    num,
                    fontsize=10,
                    fontname="helv",
                    fill=(0, 0, 0)
                )
            doc.save(output_path, garbage=4, deflate=True)
        finally:
            doc.close()
        return output_path

    def op_scan_to_pdf(self):
        if not self.files:
            raise RuntimeError("Debes seleccionar una o varias imágenes.")
        if Image is None:
            raise RuntimeError("Pillow no está instalada.")

        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, "escaneo_a_pdf.pdf")

        images = []
        for f in self.files:
            img = Image.open(f).convert("RGB")
            images.append(img)

        images[0].save(output_path, save_all=True, append_images=images[1:])
        return output_path

    def op_ocr_pdf(self):
        if not self.main_file:
            raise RuntimeError("Debes seleccionar un PDF.")
        outdir = self.ensure_outdir()
        output_path = os.path.join(outdir, f"{self.base_name(self.main_file)}_ocr.pdf")

        if shutil.which("ocrmypdf"):
            cmd = ["ocrmypdf", "--force-ocr", self.main_file, output_path]
            subprocess.run(cmd, check=True, capture_output=True, text=True)
            return output_path

        raise RuntimeError("Para OCR PDF instala ocrmypdf y Tesseract.")

    def op_compare_pdf(self):
        if not self.files or len(self.files) != 2:
            raise RuntimeError("Debes seleccionar exactamente 2 PDF para comparar.")
        if fitz is None:
            raise RuntimeError("PyMuPDF (fitz) no está instalado.")

        pdf1, pdf2 = self.files
        outdir = self.ensure_outdir()
        report_path = os.path.join(outdir, "comparacion_pdfs.pdf")

        def extract_pages_text(path):
            doc = fitz.open(path)
            data = []
            try:
                for i in range(doc.page_count):
                    txt = doc.load_page(i).get_text("text").strip()
                    data.append(txt)
            finally:
                doc.close()
            return data

        p1 = extract_pages_text(pdf1)
        p2 = extract_pages_text(pdf2)

        lines = []
        lines.append(f"PDF 1: {os.path.basename(pdf1)}")
        lines.append(f"PDF 2: {os.path.basename(pdf2)}")
        lines.append(f"Páginas PDF 1: {len(p1)}")
        lines.append(f"Páginas PDF 2: {len(p2)}")
        lines.append("")

        max_pages = max(len(p1), len(p2))
        for i in range(max_pages):
            t1 = p1[i] if i < len(p1) else "[No existe]"
            t2 = p2[i] if i < len(p2) else "[No existe]"
            if t1 != t2:
                lines.append(f"--- Diferencia en página {i+1} ---")
                lines.append("PDF 1:")
                lines.append(t1[:2000] if t1 else "[Vacío]")
                lines.append("PDF 2:")
                lines.append(t2[:2000] if t2 else "[Vacío]")
                lines.append("")

        if SimpleDocTemplate and Paragraph and Spacer and getSampleStyleSheet and letter:
            styles = getSampleStyleSheet()
            doc = SimpleDocTemplate(report_path, pagesize=letter)
            story = []
            for line in lines:
                story.append(Paragraph((line or "&nbsp;").replace("\n", "<br/>"), styles["Normal"]))
                story.append(Spacer(1, 6))
            doc.build(story)
        else:
            report_path = os.path.join(outdir, "comparacion_pdfs.txt")
            with open(report_path, "w", encoding="utf-8") as f:
                f.write("\n".join(lines))

        return report_path

    # ---------------- Dispatcher ----------------
    def execute_operation(self):
        op = self.operation_var.get()

        try:
            self.set_status("Procesando...")
            self.run_button.config(state=tk.DISABLED)

            if op == "Unir PDF":
                result = self.op_merge_pdf()
            elif op == "Dividir PDF":
                result = self.op_split_pdf()
            elif op == "Comprimir PDF":
                result = self.op_compress_pdf()
            elif op == "PDF a Word":
                result = self.op_pdf_to_word()
            elif op == "PDF a PowerPoint":
                result = self.op_pdf_to_ppt()
            elif op == "PDF a Excel":
                result = self.op_pdf_to_excel()
            elif op == "Word a PDF":
                result = self.op_word_to_pdf()
            elif op == "PowerPoint a PDF":
                result = self.op_ppt_to_pdf()
            elif op == "Excel a PDF":
                result = self.op_excel_to_pdf()
            elif op == "Editar PDF":
                result = self.op_edit_pdf()
            elif op == "PDF a JPG":
                result = self.op_pdf_to_jpg()
            elif op == "JPG a PDF":
                result = self.op_jpg_to_pdf()
            elif op == "Firmar PDF":
                result = self.op_sign_pdf()
            elif op == "Marca de agua":
                result = self.op_watermark()
            elif op == "Rotar PDF":
                result = self.op_rotate_pdf()
            elif op == "HTML a PDF":
                result = self.op_html_to_pdf()
            elif op == "Desbloquear PDF":
                result = self.op_unlock_pdf()
            elif op == "Proteger PDF":
                result = self.op_protect_pdf()
            elif op == "Ordenar PDF":
                result = self.op_reorder_pdf()
            elif op == "PDF a PDF/A":
                result = self.op_pdfa()
            elif op == "Reparar PDF":
                result = self.op_repair_pdf()
            elif op == "Números de página":
                result = self.op_page_numbers()
            elif op == "Escanea a PDF":
                result = self.op_scan_to_pdf()
            elif op == "OCR PDF":
                result = self.op_ocr_pdf()
            elif op == "Comparar PDF":
                result = self.op_compare_pdf()
            else:
                raise RuntimeError("Operación no reconocida.")

            if isinstance(result, list):
                msg = f"Operación completada.\nSe generaron {len(result)} archivos en:\n{self.output_dir}"
            else:
                msg = f"Operación completada.\nResultado:\n{result}"

            self.set_status("Listo.")
            messagebox.showinfo("Éxito", msg)

        except Exception as e:
            self.set_status("Error.")
            messagebox.showerror("Error", str(e))

        finally:
            self.run_button.config(state=tk.NORMAL)


if __name__ == "__main__":
    root = tk.Tk()
    app = PDFToolkitApp(root)
    root.mainloop()