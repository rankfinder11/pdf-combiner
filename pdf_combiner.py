#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF Combiner — รวม/แปลงไฟล์เอกสารหลายไฟล์ให้เป็น PDF ไฟล์เดียว
รองรับ: รูปภาพ (JPG/PNG/...), PDF, Word (.docx/.doc),
        Excel (.xlsx/.xls), PowerPoint (.pptx/.ppt), ข้อความ (.txt)

วิธีรวม:
  - รูปภาพ และ PDF  -> รวมได้ทันที (ใช้ PyMuPDF ในตัว ไม่ต้องลงโปรแกรมอื่น)
  - Word/Excel/PPT  -> แปลงเป็น PDF ก่อน โดยใช้ตัวใดตัวหนึ่งที่มีในเครื่อง:
        1) LibreOffice (soffice)  ← แนะนำ ฟรี ใช้ได้ทุกระบบ
        2) Microsoft Office (Word/Excel/PowerPoint) บน Windows ผ่าน COM

ติดตั้ง:  pip install PyMuPDF PyQt6
(ถ้าต้องแปลง Word/Excel แนะนำให้ลง LibreOffice เพิ่ม — ดู README)

รัน:      python pdf_combiner.py
"""

import sys
import os
import shutil
import tempfile
import subprocess

try:
    import fitz  # PyMuPDF
except ImportError:
    print("ต้องติดตั้ง PyMuPDF ก่อน:  pip install PyMuPDF")
    sys.exit(1)

try:
    from PyQt6.QtWidgets import (
        QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
        QListWidget, QListWidgetItem, QPushButton, QLabel, QFileDialog,
        QMessageBox, QProgressBar, QAbstractItemView,
    )
    from PyQt6.QtGui import QIcon
    from PyQt6.QtCore import Qt, QThread, pyqtSignal
except ImportError:
    print("ต้องติดตั้ง PyQt6 ก่อน:  pip install PyQt6")
    sys.exit(1)


IMAGE_EXT = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff", ".webp"}
OFFICE_EXT = {".docx", ".doc", ".xlsx", ".xls", ".pptx", ".ppt", ".odt",
              ".ods", ".odp", ".rtf", ".txt"}
PDF_EXT = {".pdf"}
SUPPORTED = IMAGE_EXT | OFFICE_EXT | PDF_EXT


# ----------------------------------------------------------------------------
# หา LibreOffice ในเครื่อง
# ----------------------------------------------------------------------------
def find_soffice():
    # 1) อยู่ใน PATH
    for name in ("soffice", "soffice.exe", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    # 2) ตำแหน่งติดตั้งมาตรฐาน
    candidates = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/usr/bin/soffice",
        "/usr/bin/libreoffice",
        "/opt/libreoffice/program/soffice",
    ]
    for c in candidates:
        if os.path.isfile(c):
            return c
    return None


# ----------------------------------------------------------------------------
# แปลงไฟล์ Office -> PDF (คืน path ของ PDF ชั่วคราว)
# ----------------------------------------------------------------------------
def office_to_pdf(path, out_dir, soffice):
    """ลอง LibreOffice ก่อน ถ้าไม่มีค่อยลอง MS Office (Windows)"""
    if soffice:
        try:
            subprocess.run(
                [soffice, "--headless", "--convert-to", "pdf",
                 "--outdir", out_dir, path],
                check=True, timeout=180,
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            )
            out = os.path.join(out_dir,
                               os.path.splitext(os.path.basename(path))[0] + ".pdf")
            if os.path.isfile(out):
                return out
        except Exception:
            pass
    # MS Office ผ่าน COM (เฉพาะ Windows ที่ลง Office)
    if sys.platform.startswith("win"):
        try:
            return _ms_office_to_pdf(path, out_dir)
        except Exception:
            pass
    return None


def _ms_office_to_pdf(path, out_dir):
    import win32com.client  # ต้อง pip install pywin32
    ext = os.path.splitext(path)[1].lower()
    out = os.path.join(out_dir,
                       os.path.splitext(os.path.basename(path))[0] + ".pdf")
    path = os.path.abspath(path)
    out = os.path.abspath(out)
    if ext in (".doc", ".docx", ".rtf", ".odt", ".txt"):
        app = win32com.client.Dispatch("Word.Application")
        app.Visible = False
        doc = app.Documents.Open(path)
        doc.SaveAs(out, FileFormat=17)  # 17 = PDF
        doc.Close(False)
        app.Quit()
    elif ext in (".xls", ".xlsx", ".ods"):
        app = win32com.client.Dispatch("Excel.Application")
        app.Visible = False
        wb = app.Workbooks.Open(path)
        wb.ExportAsFixedFormat(0, out)  # 0 = xlTypePDF
        wb.Close(False)
        app.Quit()
    elif ext in (".ppt", ".pptx", ".odp"):
        app = win32com.client.Dispatch("PowerPoint.Application")
        pres = app.Presentations.Open(path, WithWindow=False)
        pres.SaveAs(out, 32)  # 32 = PDF
        pres.Close()
        app.Quit()
    return out if os.path.isfile(out) else None


# ----------------------------------------------------------------------------
# Thread ทำงานรวมไฟล์ (ไม่ให้ UI ค้าง)
# ----------------------------------------------------------------------------
class CombineWorker(QThread):
    progress = pyqtSignal(int, str)      # เปอร์เซ็นต์, ข้อความ
    finished_ok = pyqtSignal(str)        # path ผลลัพธ์
    failed = pyqtSignal(str)             # ข้อความ error

    def __init__(self, files, out_path):
        super().__init__()
        self.files = files
        self.out_path = out_path
        self.soffice = find_soffice()

    def run(self):
        out_doc = fitz.open()
        tmp = tempfile.mkdtemp(prefix="pdfcombine_")
        skipped = []
        total = len(self.files)
        try:
            for i, path in enumerate(self.files):
                name = os.path.basename(path)
                self.progress.emit(int(i / total * 100), f"กำลังเพิ่ม: {name}")
                ext = os.path.splitext(path)[1].lower()
                try:
                    if ext in PDF_EXT:
                        with fitz.open(path) as src:
                            out_doc.insert_pdf(src)
                    elif ext in IMAGE_EXT:
                        self._add_image(out_doc, path)
                    elif ext in OFFICE_EXT:
                        pdf = office_to_pdf(path, tmp, self.soffice)
                        if pdf:
                            with fitz.open(pdf) as src:
                                out_doc.insert_pdf(src)
                        else:
                            skipped.append(name + " (แปลงไม่ได้ — ไม่พบ LibreOffice/Office)")
                    else:
                        skipped.append(name + " (ชนิดไฟล์ไม่รองรับ)")
                except Exception as e:
                    skipped.append(f"{name} ({e})")

            if out_doc.page_count == 0:
                self.failed.emit("ไม่มีหน้าใดถูกเพิ่มเลย — ตรวจสอบไฟล์ต้นทาง\n\n"
                                 + "\n".join(skipped))
                return

            self.progress.emit(98, "กำลังบันทึกไฟล์ PDF…")
            out_doc.save(self.out_path, garbage=4, deflate=True)
            out_doc.close()

            msg = self.out_path
            if skipped:
                msg += "\n\n⚠ ข้ามไฟล์เหล่านี้:\n" + "\n".join("• " + s for s in skipped)
            self.finished_ok.emit(msg)
        except Exception as e:
            self.failed.emit(str(e))
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def _add_image(self, out_doc, path):
        img = fitz.open(path)
        pdfbytes = img.convert_to_pdf()
        img.close()
        imgpdf = fitz.open("pdf", pdfbytes)
        out_doc.insert_pdf(imgpdf)
        imgpdf.close()


# ----------------------------------------------------------------------------
# หน้าต่างหลัก
# ----------------------------------------------------------------------------
class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("PDF Combiner — รวมไฟล์เป็น PDF")
        self.resize(720, 560)
        self.worker = None

        root = QWidget()
        self.setCentralWidget(root)
        v = QVBoxLayout(root)

        hint = QLabel("เพิ่มไฟล์ (รูป / Word / Excel / PowerPoint / PDF) "
                      "แล้วจัดลำดับ จากนั้นกด ‘รวมเป็น PDF’\n"
                      "ลำดับในรายการ = ลำดับหน้าในไฟล์ PDF ที่ได้")
        hint.setStyleSheet("color:#444;")
        v.addWidget(hint)

        self.list = QListWidget()
        self.list.setSelectionMode(
            QAbstractItemView.SelectionMode.ExtendedSelection)
        self.list.setDragDropMode(
            QAbstractItemView.DragDropMode.InternalMove)  # ลากจัดลำดับได้
        v.addWidget(self.list, 1)

        # แถวปุ่มจัดการรายการ
        row = QHBoxLayout()
        b_add = QPushButton("➕ เพิ่มไฟล์")
        b_add.clicked.connect(self.add_files)
        b_up = QPushButton("⬆ เลื่อนขึ้น")
        b_up.clicked.connect(lambda: self.move(-1))
        b_down = QPushButton("⬇ เลื่อนลง")
        b_down.clicked.connect(lambda: self.move(1))
        b_del = QPushButton("🗑 ลบที่เลือก")
        b_del.clicked.connect(self.remove_selected)
        b_clear = QPushButton("ล้างทั้งหมด")
        b_clear.clicked.connect(self.list.clear)
        for b in (b_add, b_up, b_down, b_del, b_clear):
            row.addWidget(b)
        v.addLayout(row)

        # สถานะ + ปุ่มรวม
        self.progress = QProgressBar()
        self.progress.setValue(0)
        v.addWidget(self.progress)
        self.status = QLabel(self._backend_status())
        self.status.setStyleSheet("color:#555;")
        v.addWidget(self.status)

        self.b_combine = QPushButton("📄  รวมเป็น PDF")
        self.b_combine.setMinimumHeight(44)
        self.b_combine.setStyleSheet(
            "font-size:16px;font-weight:bold;background:#2d7d46;color:white;")
        self.b_combine.clicked.connect(self.combine)
        v.addWidget(self.b_combine)

        self.setAcceptDrops(True)  # ลากไฟล์มาวางได้

    # ---- backend ----
    def _backend_status(self):
        s = find_soffice()
        if s:
            return f"✓ พร้อมแปลง Word/Excel/PPT (พบ LibreOffice: {s})"
        if sys.platform.startswith("win"):
            return ("ℹ รูปภาพและ PDF รวมได้เลย — สำหรับ Word/Excel จะใช้ "
                    "Microsoft Office ในเครื่อง (ถ้ามี) หรือแนะนำให้ลง LibreOffice")
        return ("ℹ รูปภาพและ PDF รวมได้เลย — สำหรับ Word/Excel ต้องลง "
                "LibreOffice ก่อน (ดู README)")

    # ---- drag & drop ----
    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        for url in e.mimeData().urls():
            p = url.toLocalFile()
            if os.path.isfile(p):
                self._add_one(p)

    # ---- จัดการรายการ ----
    def add_files(self):
        files, _ = QFileDialog.getOpenFileNames(
            self, "เลือกไฟล์", "",
            "ไฟล์ที่รองรับ (*.pdf *.jpg *.jpeg *.png *.bmp *.gif *.tif *.tiff "
            "*.webp *.docx *.doc *.xlsx *.xls *.pptx *.ppt *.odt *.ods *.odp "
            "*.rtf *.txt);;ทุกไฟล์ (*.*)")
        for f in files:
            self._add_one(f)

    def _add_one(self, path):
        ext = os.path.splitext(path)[1].lower()
        it = QListWidgetItem(os.path.basename(path))
        it.setData(Qt.ItemDataRole.UserRole, path)
        it.setToolTip(path)
        if ext not in SUPPORTED:
            it.setText("⚠ " + it.text() + "  (ไม่รองรับ)")
        self.list.addItem(it)

    def move(self, delta):
        row = self.list.currentRow()
        if row < 0:
            return
        new = row + delta
        if 0 <= new < self.list.count():
            it = self.list.takeItem(row)
            self.list.insertItem(new, it)
            self.list.setCurrentRow(new)

    def remove_selected(self):
        for it in self.list.selectedItems():
            self.list.takeItem(self.list.row(it))

    # ---- รวมไฟล์ ----
    def combine(self):
        files = []
        for i in range(self.list.count()):
            p = self.list.item(i).data(Qt.ItemDataRole.UserRole)
            if p and os.path.splitext(p)[1].lower() in SUPPORTED:
                files.append(p)
        if not files:
            QMessageBox.warning(self, "ยังไม่มีไฟล์", "กรุณาเพิ่มไฟล์ที่รองรับก่อน")
            return
        out, _ = QFileDialog.getSaveFileName(
            self, "บันทึก PDF ที่รวมแล้ว", "รวมเอกสาร.pdf", "PDF (*.pdf)")
        if not out:
            return
        if not out.lower().endswith(".pdf"):
            out += ".pdf"

        self.b_combine.setEnabled(False)
        self.progress.setValue(0)
        self.worker = CombineWorker(files, out)
        self.worker.progress.connect(self._on_progress)
        self.worker.finished_ok.connect(self._on_done)
        self.worker.failed.connect(self._on_fail)
        self.worker.start()

    def _on_progress(self, pct, msg):
        self.progress.setValue(pct)
        self.status.setText(msg)

    def _on_done(self, msg):
        self.progress.setValue(100)
        self.b_combine.setEnabled(True)
        self.status.setText("✓ เสร็จแล้ว")
        parts = msg.split("\n\n", 1)
        path = parts[0]
        extra = ("\n\n" + parts[1]) if len(parts) > 1 else ""
        QMessageBox.information(self, "สำเร็จ",
                                f"บันทึกไฟล์แล้ว:\n{path}{extra}")

    def _on_fail(self, msg):
        self.b_combine.setEnabled(True)
        self.progress.setValue(0)
        self.status.setText("✗ ล้มเหลว")
        QMessageBox.critical(self, "รวมไม่สำเร็จ", msg)


def main():
    app = QApplication(sys.argv)
    win = MainWindow()
    win.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
