"""
Document Converter Pro
======================
Aplikasi konversi dokumen berbasis PyQt6 dengan Modern Flat Design.
Mendukung: Word ↔ PDF, PPT ↔ PDF

Engine: 100% Python murni — TIDAK memerlukan Microsoft Office maupun WPS Office.

Dependensi konversi:
  Word → PDF  : docx2pdf  (fallback: python-docx + reportlab)
  PDF → Word  : pdf2docx
  PPT → PDF   : python-pptx + reportlab  (render tiap slide ke PDF)
  PDF → PPT   : PyMuPDF (fitz) + python-pptx

Author  : Tauffan Abdi
Version : 2.0.0  (WPS-compatible, Office-free)
"""

import sys
import os
import io
from pathlib import Path

from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QPushButton, QProgressBar, QFileDialog, QFrame,
    QComboBox, QMessageBox,
)
from PyQt6.QtCore import Qt, QThread, pyqtSignal
from PyQt6.QtGui import QDragEnterEvent, QDropEvent


# ─────────────────────────────────────────────────────────
#  Utility: resource_path untuk PyInstaller compatibility
# ─────────────────────────────────────────────────────────

def resource_path(relative_path: str) -> str:
    """Dapatkan path absolut ke resource — bekerja untuk dev & PyInstaller."""
    try:
        base_path = sys._MEIPASS          # PyInstaller temp folder
    except AttributeError:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)


# ─────────────────────────────────────────────────────────
#  THEME & STYLE CONSTANTS
# ─────────────────────────────────────────────────────────

COLORS = {
    "bg_dark":       "#0F1117",
    "bg_card":       "#1A1D27",
    "bg_hover":      "#22263A",
    "accent":        "#4F8EF7",
    "accent_light":  "#6FA8FF",
    "accent_glow":   "#2A4A8A",
    "success":       "#2ECC71",
    "error":         "#E74C3C",
    "text_primary":  "#EAEAEA",
    "text_secondary":"#8892A4",
    "text_muted":    "#3D4455",
    "border":        "#252A3A",
    "border_focus":  "#4F8EF7",
}

STYLESHEET = f"""
QMainWindow, QWidget {{
    background-color: {COLORS['bg_dark']};
    color: {COLORS['text_primary']};
    font-family: 'Segoe UI', 'SF Pro Display', sans-serif;
}}
QLabel#title {{
    font-size: 26px;
    font-weight: 700;
    color: {COLORS['text_primary']};
    letter-spacing: 1px;
}}
QLabel#subtitle {{
    font-size: 13px;
    color: {COLORS['text_secondary']};
    letter-spacing: 0.5px;
}}
QLabel#credit {{
    font-size: 11px;
    color: {COLORS['text_muted']};
    letter-spacing: 2px;
}}
QPushButton#btn_primary {{
    background-color: {COLORS['accent']};
    color: white;
    border: none;
    border-radius: 10px;
    padding: 12px 28px;
    font-size: 13px;
    font-weight: 600;
    letter-spacing: 0.5px;
}}
QPushButton#btn_primary:hover  {{ background-color: {COLORS['accent_light']}; }}
QPushButton#btn_primary:pressed {{ background-color: {COLORS['accent_glow']}; }}
QPushButton#btn_primary:disabled {{
    background-color: {COLORS['text_muted']};
    color: {COLORS['text_secondary']};
}}
QPushButton#btn_secondary {{
    background-color: transparent;
    color: {COLORS['text_secondary']};
    border: 1.5px solid {COLORS['border']};
    border-radius: 10px;
    padding: 11px 22px;
    font-size: 12px;
    font-weight: 500;
}}
QPushButton#btn_secondary:hover {{
    border-color: {COLORS['accent']};
    color: {COLORS['accent']};
    background-color: {COLORS['bg_hover']};
}}
QComboBox {{
    background-color: {COLORS['bg_card']};
    color: {COLORS['text_primary']};
    border: 1.5px solid {COLORS['border']};
    border-radius: 10px;
    padding: 10px 16px;
    font-size: 13px;
    min-width: 220px;
}}
QComboBox:focus {{ border-color: {COLORS['border_focus']}; }}
QComboBox::drop-down {{ border: none; width: 30px; }}
QComboBox::down-arrow {{
    image: none;
    border-left: 5px solid transparent;
    border-right: 5px solid transparent;
    border-top: 6px solid {COLORS['text_secondary']};
    margin-right: 8px;
}}
QComboBox QAbstractItemView {{
    background-color: {COLORS['bg_card']};
    color: {COLORS['text_primary']};
    selection-background-color: {COLORS['accent']};
    border: 1px solid {COLORS['border']};
    border-radius: 8px;
    padding: 4px;
}}
QProgressBar {{
    background-color: {COLORS['bg_hover']};
    border: none;
    border-radius: 6px;
    height: 10px;
    color: transparent;
}}
QProgressBar::chunk {{
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
        stop:0 {COLORS['accent']}, stop:1 {COLORS['accent_light']});
    border-radius: 6px;
}}
QFrame#card {{
    background-color: {COLORS['bg_card']};
    border-radius: 16px;
    border: 1.5px solid {COLORS['border']};
}}
QFrame#drop_zone {{
    background-color: {COLORS['bg_card']};
    border-radius: 20px;
    border: 2px dashed {COLORS['border']};
}}
"""


# ─────────────────────────────────────────────────────────
#  WORKER THREAD
#  Semua konversi menggunakan library Python murni.
#  TIDAK ada comtypes / COM / Microsoft Office / WPS Office.
# ─────────────────────────────────────────────────────────

class ConversionWorker(QThread):
    """
    Thread konversi background — UI tetap responsif.

    Mode yang didukung:
      word2pdf  — python-docx + reportlab  (fallback: docx2pdf)
      pdf2word  — pdf2docx
      ppt2pdf   — python-pptx + reportlab
      pdf2ppt   — PyMuPDF + python-pptx
    """

    progress   = pyqtSignal(int)   # 0-100
    status_msg = pyqtSignal(str)   # teks status di UI
    finished   = pyqtSignal(str)   # path file output
    error      = pyqtSignal(str)   # pesan error

    def __init__(self, filepath: str, mode: str):
        super().__init__()
        self.filepath = filepath
        self.mode     = mode

    def run(self):
        try:
            src     = Path(self.filepath)
            out_dir = src.parent
            dispatch = {
                "word2pdf": self._word_to_pdf,
                "pdf2word": self._pdf_to_word,
                "ppt2pdf":  self._ppt_to_pdf,
                "pdf2ppt":  self._pdf_to_ppt,
            }
            handler = dispatch.get(self.mode)
            if handler:
                handler(src, out_dir)
            else:
                self.error.emit("Mode konversi tidak dikenal.")
        except PermissionError:
            self.error.emit(
                "Akses file ditolak.\n"
                "Pastikan file tidak sedang dibuka oleh program lain (WPS, browser, dsb)."
            )
        except ImportError as exc:
            pkg = str(exc).split("'")[1] if "'" in str(exc) else str(exc)
            self.error.emit(
                f"Library Python belum terinstall:\n  {exc}\n\n"
                f"Jalankan di terminal:\n  pip install {pkg}"
            )
        except Exception as exc:
            self.error.emit(f"Error tidak terduga:\n{type(exc).__name__}: {exc}")

    # ════════════════════════════════════════════════════
    #  1. Word → PDF
    #     Engine 1: docx2pdf
    #     Engine 2: python-docx + reportlab  (pure offline fallback)
    # ════════════════════════════════════════════════════
    def _word_to_pdf(self, src: Path, out_dir: Path):
        self.status_msg.emit("Memulai konversi Word → PDF…")
        self.progress.emit(10)
        output = out_dir / (src.stem + ".pdf")
        err1 = None

        # ── Engine 1: docx2pdf ───────────────────────────
        try:
            self.status_msg.emit("Engine 1: docx2pdf…")
            self.progress.emit(25)
            from docx2pdf import convert
            convert(str(src), str(output))
            if output.exists() and output.stat().st_size > 100:
                self.progress.emit(100)
                self.finished.emit(str(output))
                return
        except Exception as e:
            err1 = e
            self.status_msg.emit(f"docx2pdf gagal, beralih ke engine offline…")

        # ── Engine 2: python-docx + reportlab ────────────
        try:
            self.status_msg.emit("Engine 2: reportlab (offline, tidak butuh Office)…")
            self.progress.emit(40)
            self._word_to_pdf_reportlab(src, output)
            self.progress.emit(100)
            self.finished.emit(str(output))
        except Exception as e2:
            raise RuntimeError(
                "Semua engine Word→PDF gagal.\n\n"
                f"• docx2pdf  : {err1}\n"
                f"• reportlab : {e2}\n\n"
                "Pastikan sudah install:\n"
                "  pip install docx2pdf pdf2docx reportlab python-docx"
            )

    def _word_to_pdf_reportlab(self, src: Path, output: Path):
        """Konversi DOCX ke PDF via python-docx + reportlab (tanpa Office)."""
        import html as html_mod
        from docx import Document as DocxDoc
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.units import cm
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer

        doc = DocxDoc(str(src))
        pdf = SimpleDocTemplate(
            str(output), pagesize=A4,
            leftMargin=2.5*cm, rightMargin=2.5*cm,
            topMargin=2.5*cm,  bottomMargin=2.5*cm,
        )
        styles  = getSampleStyleSheet()
        normal  = ParagraphStyle("N2", parent=styles["Normal"],   fontSize=11, leading=16)
        h1      = ParagraphStyle("H1x", parent=styles["Heading1"], fontSize=16, leading=22)
        h2      = ParagraphStyle("H2x", parent=styles["Heading2"], fontSize=13, leading=18)
        story   = []

        for para in doc.paragraphs:
            text = para.text.strip()
            if not text:
                story.append(Spacer(1, 0.3*cm))
                continue

            safe = html_mod.escape(text)
            sname = para.style.name if para.style else ""

            if "Heading 1" in sname:
                story.append(Paragraph(safe, h1))
            elif "Heading 2" in sname:
                story.append(Paragraph(safe, h2))
            else:
                bold   = any(r.bold   for r in para.runs if r.bold   is not None)
                italic = any(r.italic for r in para.runs if r.italic is not None)
                if bold and italic:
                    safe = f"<b><i>{safe}</i></b>"
                elif bold:
                    safe = f"<b>{safe}</b>"
                elif italic:
                    safe = f"<i>{safe}</i>"
                story.append(Paragraph(safe, normal))

            story.append(Spacer(1, 0.15*cm))

        pdf.build(story)

    # ════════════════════════════════════════════════════
    #  2. PDF → Word
    #     Engine: pdf2docx (100% Python, tidak butuh Office)
    # ════════════════════════════════════════════════════
    def _pdf_to_word(self, src: Path, out_dir: Path):
        self.status_msg.emit("Memulai konversi PDF → Word…")
        self.progress.emit(10)
        from pdf2docx import Converter

        output = out_dir / (src.stem + ".docx")
        self.progress.emit(20)
        self.status_msg.emit("Menganalisis struktur PDF…")
        cv = Converter(str(src))
        self.progress.emit(40)
        self.status_msg.emit("Mengkonversi isi halaman…")
        cv.convert(str(output), start=0, end=None)
        cv.close()
        self.progress.emit(100)
        self.finished.emit(str(output))

    # ════════════════════════════════════════════════════
    #  3. PPT → PDF
    #     Engine: python-pptx (baca slide) + reportlab (tulis PDF)
    #     Teks & gambar di-render ulang — TANPA Office COM
    # ════════════════════════════════════════════════════
    def _ppt_to_pdf(self, src: Path, out_dir: Path):
        self.status_msg.emit("Memulai konversi PPT → PDF…")
        self.progress.emit(10)
        output = out_dir / (src.stem + ".pdf")

        try:
            self._ppt_to_pdf_engine(src, output)
            self.progress.emit(100)
            self.finished.emit(str(output))
        except Exception as exc:
            raise RuntimeError(
                f"Konversi PPT → PDF gagal:\n{exc}\n\n"
                "Pastikan sudah install:\n"
                "  pip install python-pptx reportlab PyMuPDF"
            )

    def _ppt_to_pdf_engine(self, src: Path, output: Path):
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE_TYPE
        from reportlab.lib.pagesizes import landscape, A4
        from reportlab.pdfgen import canvas as rl_canvas
        from reportlab.lib.utils import ImageReader
        from reportlab.lib import colors as rl_colors

        EMU_PER_INCH = 914400
        PAGE_W, PAGE_H = landscape(A4)

        prs    = Presentation(str(src))
        sw_in  = prs.slide_width  / EMU_PER_INCH
        sh_in  = prs.slide_height / EMU_PER_INCH
        scale  = min(PAGE_W / (sw_in * 72), PAGE_H / (sh_in * 72))
        eff_w  = sw_in * 72 * scale
        eff_h  = sh_in * 72 * scale
        ox     = (PAGE_W - eff_w) / 2
        oy     = (PAGE_H - eff_h) / 2
        total  = len(prs.slides)

        c = rl_canvas.Canvas(str(output), pagesize=(PAGE_W, PAGE_H))

        for idx, slide in enumerate(prs.slides):
            self.status_msg.emit(f"Render slide {idx+1}/{total}…")
            self.progress.emit(int(15 + (idx / total) * 80))

            # Background putih
            c.setFillColor(rl_colors.white)
            c.rect(ox, oy, eff_w, eff_h, fill=1, stroke=0)

            for shape in slide.shapes:
                # Koordinat shape → point, flip Y axis
                sx = ox + (shape.left   / EMU_PER_INCH * 72 * scale)
                sw = shape.width        / EMU_PER_INCH * 72 * scale
                sh = shape.height       / EMU_PER_INCH * 72 * scale
                sy = oy + eff_h - (shape.top / EMU_PER_INCH * 72 * scale) - sh

                # ── Gambar ────────────────────────────────
                if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    try:
                        img_reader = ImageReader(io.BytesIO(shape.image.blob))
                        c.drawImage(img_reader, sx, sy, sw, sh,
                                    preserveAspectRatio=True, mask="auto")
                    except Exception:
                        pass

                # ── Teks ──────────────────────────────────
                elif shape.has_text_frame:
                    y_cur = sy + sh
                    for para in shape.text_frame.paragraphs:
                        line = para.text.strip()
                        if not line:
                            y_cur -= 4
                            continue

                        fsize = 12
                        bold  = False
                        for run in para.runs:
                            if run.font.size:
                                fsize = max(6, int(run.font.size / 12700 * scale))
                            if run.font.bold:
                                bold = True
                            break

                        c.setFont("Helvetica-Bold" if bold else "Helvetica", fsize)
                        c.setFillColor(rl_colors.black)
                        y_cur -= fsize + 2
                        if y_cur < oy:
                            break

                        max_ch  = max(1, int(sw / (fsize * 0.55)))
                        display = line[:max_ch] + ("…" if len(line) > max_ch else "")
                        try:
                            c.drawString(sx + 2, y_cur, display)
                        except Exception:
                            pass

            c.showPage()

        c.save()

    # ════════════════════════════════════════════════════
    #  4. PDF → PPT
    #     Engine: PyMuPDF (render halaman → PNG) + python-pptx
    # ════════════════════════════════════════════════════
    def _pdf_to_ppt(self, src: Path, out_dir: Path):
        self.status_msg.emit("Memulai konversi PDF → PPT…")
        self.progress.emit(10)

        try:
            import fitz
        except ImportError:
            raise ImportError("PyMuPDF belum terinstall.\nJalankan: pip install PyMuPDF")
        try:
            from pptx import Presentation
            from pptx.util import Inches
        except ImportError:
            raise ImportError("python-pptx belum terinstall.\nJalankan: pip install python-pptx")

        output = out_dir / (src.stem + ".pptx")
        doc    = fitz.open(str(src))
        total  = len(doc)

        prs = Presentation()
        prs.slide_width  = Inches(13.33)
        prs.slide_height = Inches(7.5)
        blank = prs.slide_layouts[6]

        for i, page in enumerate(doc):
            self.status_msg.emit(f"Mengkonversi halaman {i+1}/{total}…")
            self.progress.emit(int(15 + (i / total) * 80))
            pix    = page.get_pixmap(dpi=150)
            img_io = io.BytesIO(pix.tobytes("png"))
            slide  = prs.slides.add_slide(blank)
            slide.shapes.add_picture(img_io, 0, 0,
                                     prs.slide_width, prs.slide_height)

        doc.close()
        prs.save(str(output))
        self.progress.emit(100)
        self.finished.emit(str(output))


# ─────────────────────────────────────────────────────────
#  DROP ZONE WIDGET
# ─────────────────────────────────────────────────────────

class DropZone(QFrame):
    """Area drag-and-drop dengan visual feedback."""

    file_dropped = pyqtSignal(str)
    VALID_EXT    = {".pdf", ".docx", ".doc", ".pptx", ".ppt"}

    def __init__(self):
        super().__init__()
        self.setObjectName("drop_zone")
        self.setAcceptDrops(True)
        self.setMinimumHeight(270)
        self._build_ui()

    def _build_ui(self):
        layout = QVBoxLayout(self)
        layout.setAlignment(Qt.AlignmentFlag.AlignCenter)
        layout.setSpacing(14)

        self.icon_lbl = QLabel("⬆")
        self.icon_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.icon_lbl.setStyleSheet(
            f"font-size: 52px; color: {COLORS['text_muted']};"
        )
        self.main_lbl = QLabel("Seret & Lepas file di sini")
        self.main_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.main_lbl.setStyleSheet(
            f"font-size: 17px; font-weight: 600; color: {COLORS['text_secondary']};"
        )
        self.sub_lbl = QLabel("Mendukung: .docx  ·  .pdf  ·  .pptx  ·  .ppt")
        self.sub_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.sub_lbl.setStyleSheet(
            f"font-size: 12px; color: {COLORS['text_muted']}; letter-spacing: 1px;"
        )
        self.file_lbl = QLabel("")
        self.file_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.file_lbl.setWordWrap(True)
        self.file_lbl.setStyleSheet(
            f"font-size: 13px; color: {COLORS['accent']}; font-weight: 600; padding: 0 20px;"
        )
        layout.addWidget(self.icon_lbl)
        layout.addWidget(self.main_lbl)
        layout.addWidget(self.sub_lbl)
        layout.addWidget(self.file_lbl)

    def set_file(self, path: str):
        self.file_lbl.setText(f"📄  {Path(path).name}")
        self.icon_lbl.setText("✓")
        self.icon_lbl.setStyleSheet(f"font-size: 48px; color: {COLORS['success']};")
        self.main_lbl.setText("File siap untuk dikonversi")
        self.sub_lbl.setText("Pilih mode konversi lalu klik Konversi")

    def reset(self):
        self.icon_lbl.setText("⬆")
        self.icon_lbl.setStyleSheet(f"font-size: 52px; color: {COLORS['text_muted']};")
        self.main_lbl.setText("Seret & Lepas file di sini")
        self.sub_lbl.setText("Mendukung: .docx  ·  .pdf  ·  .pptx  ·  .ppt")
        self.file_lbl.setText("")

    def dragEnterEvent(self, event: QDragEnterEvent):
        if event.mimeData().hasUrls():
            urls = event.mimeData().urls()
            if urls and Path(urls[0].toLocalFile()).suffix.lower() in self.VALID_EXT:
                event.acceptProposedAction()
                self._highlight(True)

    def dragLeaveEvent(self, _):
        self._highlight(False)

    def dropEvent(self, event: QDropEvent):
        self._highlight(False)
        urls = event.mimeData().urls()
        if urls:
            path = urls[0].toLocalFile()
            if Path(path).suffix.lower() in self.VALID_EXT:
                self.file_dropped.emit(path)

    def _highlight(self, on: bool):
        self.setStyleSheet(f"""
            QFrame#drop_zone {{
                background-color: {COLORS['accent_glow'] if on else COLORS['bg_card']};
                border-radius: 20px;
                border: 2px dashed {COLORS['accent'] if on else COLORS['border']};
            }}
        """ if on else "")


# ─────────────────────────────────────────────────────────
#  MAIN WINDOW
# ─────────────────────────────────────────────────────────

class MainWindow(QMainWindow):

    def __init__(self):
        super().__init__()
        self.current_file: str | None = None
        self.worker: ConversionWorker | None = None

        self.setWindowTitle("Document Converter Pro  —  v2.0")
        self.setMinimumSize(760, 600)
        self.resize(820, 640)
        self._center_window()
        self._build_ui()

    def _center_window(self):
        geo = QApplication.primaryScreen().availableGeometry()
        self.move((geo.width() - self.width()) // 2,
                  (geo.height() - self.height()) // 2)

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        root = QVBoxLayout(central)
        root.setContentsMargins(32, 28, 32, 24)
        root.setSpacing(18)

        # ── Header ────────────────────────────────────────
        hdr = QHBoxLayout()
        col = QVBoxLayout()
        col.setSpacing(4)
        title    = QLabel("Document Converter")
        title.setObjectName("title")
        subtitle = QLabel("Word · PDF · PowerPoint  —  100% Python, tanpa Microsoft Office")
        subtitle.setObjectName("subtitle")
        col.addWidget(title)
        col.addWidget(subtitle)
        hdr.addLayout(col)
        hdr.addStretch()
        badge = QLabel(" v2.0 WPS-Ready ")
        badge.setStyleSheet(f"""
            background-color: {COLORS['accent_glow']};
            color: {COLORS['accent_light']};
            border-radius: 6px; padding: 4px 10px;
            font-size: 11px; font-weight: 600;
        """)
        hdr.addWidget(badge)
        root.addLayout(hdr)

        # ── Drop Zone ─────────────────────────────────────
        self.drop_zone = DropZone()
        self.drop_zone.file_dropped.connect(self._on_file_received)
        root.addWidget(self.drop_zone)

        # ── Controls Card ─────────────────────────────────
        card = QFrame()
        card.setObjectName("card")
        card_lay = QHBoxLayout(card)
        card_lay.setContentsMargins(20, 14, 20, 14)
        card_lay.setSpacing(12)

        lbl = QLabel("Mode:")
        lbl.setStyleSheet(f"color: {COLORS['text_secondary']}; font-size: 13px;")

        self.combo_mode = QComboBox()
        self.combo_mode.addItems([
            "Word → PDF",
            "PDF → Word",
            "PPT → PDF",
            "PDF → PPT",
        ])
        self.combo_mode.currentIndexChanged.connect(self._on_mode_changed)

        self.btn_open = QPushButton("  Buka File")
        self.btn_open.setObjectName("btn_secondary")
        self.btn_open.setFixedHeight(44)
        self.btn_open.clicked.connect(self._open_file_dialog)

        self.btn_convert = QPushButton("  Konversi  →")
        self.btn_convert.setObjectName("btn_primary")
        self.btn_convert.setFixedHeight(44)
        self.btn_convert.setEnabled(False)
        self.btn_convert.clicked.connect(self._start_conversion)

        card_lay.addWidget(lbl)
        card_lay.addWidget(self.combo_mode)
        card_lay.addStretch()
        card_lay.addWidget(self.btn_open)
        card_lay.addWidget(self.btn_convert)
        root.addWidget(card)

        # ── Progress Card ─────────────────────────────────
        prog_frame = QFrame()
        prog_frame.setObjectName("card")
        prog_lay = QVBoxLayout(prog_frame)
        prog_lay.setContentsMargins(20, 12, 20, 12)
        prog_lay.setSpacing(8)

        self.status_label = QLabel("Siap untuk mengkonversi…")
        self.status_label.setStyleSheet(
            f"font-size: 12px; color: {COLORS['text_secondary']};"
        )
        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.setFixedHeight(10)

        prog_lay.addWidget(self.status_label)
        prog_lay.addWidget(self.progress_bar)
        root.addWidget(prog_frame)

        # ── Credit / Watermark ────────────────────────────
        credit_row = QHBoxLayout()
        credit_row.addStretch()
        credit = QLabel("© Tauffan Abdi")
        credit.setObjectName("credit")
        credit.setAlignment(Qt.AlignmentFlag.AlignCenter)
        credit_row.addWidget(credit)
        credit_row.addStretch()
        root.addLayout(credit_row)

    # ── File handling ─────────────────────────────────────
    def _on_file_received(self, path: str):
        self.current_file = path
        self.drop_zone.set_file(path)
        self._auto_select_mode(path)
        self.btn_convert.setEnabled(True)
        self.status_label.setText(f"File dipilih: {Path(path).name}")

    def _auto_select_mode(self, path: str):
        ext = Path(path).suffix.lower()
        if ext in {".docx", ".doc"}:
            self.combo_mode.setCurrentIndex(0)
        elif ext == ".pdf":
            self.combo_mode.setCurrentIndex(1)
        elif ext in {".pptx", ".ppt"}:
            self.combo_mode.setCurrentIndex(2)

    def _on_mode_changed(self, idx: int):
        if not self.current_file:
            hints = ["Pilih file .docx / .doc",
                     "Pilih file .pdf",
                     "Pilih file .pptx / .ppt",
                     "Pilih file .pdf"]
            self.status_label.setText(hints[idx])

    def _open_file_dialog(self):
        filters = [
            "Word Files (*.docx *.doc)",
            "PDF Files (*.pdf)",
            "PowerPoint Files (*.pptx *.ppt)",
            "PDF Files (*.pdf)",
        ]
        path, _ = QFileDialog.getOpenFileName(
            self, "Pilih File", "", filters[self.combo_mode.currentIndex()]
        )
        if path:
            self._on_file_received(path)

    # ── Conversion ────────────────────────────────────────
    def _start_conversion(self):
        if not self.current_file:
            return

        modes = ["word2pdf", "pdf2word", "ppt2pdf", "pdf2ppt"]
        mode  = modes[self.combo_mode.currentIndex()]
        ext   = Path(self.current_file).suffix.lower()
        valid = {
            "word2pdf": {".docx", ".doc"},
            "pdf2word": {".pdf"},
            "ppt2pdf":  {".pptx", ".ppt"},
            "pdf2ppt":  {".pdf"},
        }
        if ext not in valid[mode]:
            self._show_error(
                "Format Tidak Sesuai",
                f"Mode '{self.combo_mode.currentText()}' tidak mendukung file '{ext}'.\n"
                f"Gunakan file: {', '.join(valid[mode])}"
            )
            return

        self._set_busy(True)
        self.progress_bar.setValue(0)

        self.worker = ConversionWorker(self.current_file, mode)
        self.worker.progress.connect(self.progress_bar.setValue)
        self.worker.status_msg.connect(self.status_label.setText)
        self.worker.finished.connect(self._on_success)
        self.worker.error.connect(self._on_error)
        self.worker.start()

    def _on_success(self, output_path: str):
        self._set_busy(False)
        self.status_label.setText(f"✓  Selesai! Disimpan: {Path(output_path).name}")
        self.progress_bar.setValue(100)
        msg = QMessageBox(self)
        msg.setWindowTitle("Konversi Berhasil ✓")
        msg.setText("<b>File berhasil dikonversi!</b>")
        msg.setInformativeText(f"Disimpan di:\n{output_path}")
        msg.setStandardButtons(
            QMessageBox.StandardButton.Open | QMessageBox.StandardButton.Ok
        )
        msg.setDefaultButton(QMessageBox.StandardButton.Ok)
        if msg.exec() == QMessageBox.StandardButton.Open:
            os.startfile(str(Path(output_path).parent))

    def _on_error(self, message: str):
        self._set_busy(False)
        self.status_label.setText("✗  Konversi gagal — lihat pesan error.")
        self.progress_bar.setValue(0)
        self._show_error("Konversi Gagal", message)

    def _set_busy(self, busy: bool):
        self.btn_convert.setEnabled(not busy)
        self.btn_open.setEnabled(not busy)
        self.combo_mode.setEnabled(not busy)

    def _show_error(self, title: str, text: str):
        msg = QMessageBox(self)
        msg.setWindowTitle(title)
        msg.setText(text)
        msg.setIcon(QMessageBox.Icon.Warning)
        msg.exec()


# ─────────────────────────────────────────────────────────
#  ENTRY POINT
# ─────────────────────────────────────────────────────────

def main():
    app = QApplication(sys.argv)
    app.setStyleSheet(STYLESHEET)
    app.setApplicationName("Document Converter Pro")
    app.setApplicationVersion("2.0.0")
    app.setAttribute(Qt.ApplicationAttribute.AA_UseHighDpiPixmaps)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
