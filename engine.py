import os
import subprocess
import shutil
import tempfile
from PIL import Image
from svglib.svglib import svg2rlg
from reportlab.graphics import renderPM
from docx import Document
from docx.shared import Inches
import fitz  # PyMuPDF
import comtypes.client
import config

IMAGE_EXTS = {".jpg", ".jpeg", ".jfif", ".png", ".webp", ".bmp", ".gif", ".ico", ".svg"}
DOC_EXTS = {".pdf", ".docx", ".doc", ".txt", ".rtf", ".xlsx", ".xls", ".pptx", ".ppt"}

class ConverterEngine:
    def _run_silent(self, cmd):
        startupinfo = subprocess.STARTUPINFO()
        startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        process = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, startupinfo=startupinfo, text=True)
        return process.returncode == 0, process.stderr

    def convert_image(self, input_path, output_path):
        ext_in = os.path.splitext(input_path)[1].lower()
        ext_out = os.path.splitext(output_path)[1].lower()

        # إذا كان الإدخال مستنداً وتم اختياره من قسم الصور
        if ext_in in DOC_EXTS:
            return self.convert_document(input_path, output_path)

        try:
            if ext_out == ".svg":
                return False, "التحويل إلى صيغة SVG غير مدعوم."

            temp_png = None
            if ext_in == ".svg":
                temp_png = os.path.join(tempfile.gettempdir(), "uc_temp_svg.png")
                drawing = svg2rlg(input_path)
                renderPM.drawToFile(drawing, temp_png, fmt="PNG")
                input_path = temp_png

            # حالة خاصة: تحويل صورة إلى مستند Word (.docx)
            if ext_out == ".docx":
                doc = Document()
                doc.add_picture(input_path, width=Inches(6.0))
                doc.save(output_path)
                if temp_png and os.path.exists(temp_png):
                    os.remove(temp_png)
                return True, "تم إدراج الصورة داخل ملف Word بنجاح"

            # التحويل إلى صيغة صورة أخرى أو PDF
            with Image.open(input_path) as img:
                if ext_out in [".jpg", ".jpeg", ".bmp", ".pdf"] and img.mode in ("RGBA", "P"):
                    img = img.convert("RGB")
                img.save(output_path)

            if temp_png and os.path.exists(temp_png):
                os.remove(temp_png)
            return True, "تم التحويل بنجاح"
        except Exception as e:
            return False, str(e)

    def _pdf_to_images(self, pdf_path, output_path):
        """تحويل صفحات PDF إلى صور PNG أو JPG"""
        try:
            doc = fitz.open(pdf_path)
            ext_out = os.path.splitext(output_path)[1].lstrip(".").lower()
            if ext_out == "jpg":
                ext_out = "jpeg"

            if len(doc) == 1:
                pix = doc[0].get_pixmap(dpi=200)
                pix.save(output_path)
                doc.close()
                return True, "تم تحويل صفحة PDF إلى صورة بنجاح"
            else:
                # إنشاء مجلد لحفظ جميع الصفحات كصور مرقمة
                out_folder = os.path.splitext(output_path)[0] + "_pages"
                os.makedirs(out_folder, exist_ok=True)
                for i, page in enumerate(doc):
                    pix = page.get_pixmap(dpi=200)
                    page_file = os.path.join(out_folder, f"page_{i+1}.{ext_out if ext_out != 'jpeg' else 'jpg'}")
                    pix.save(page_file)
                doc.close()
                return True, f"تم استخراج {len(doc)} صفحات كصور في المجلد:\n{out_folder}"
        except Exception as e:
            return False, f"خطأ أثناء تحويل PDF إلى صور: {e}"

    def _office_convert(self, abs_in, abs_out):
        """التحويل بين صيغ الأوفيس و PDF باستخدام Microsoft Office"""
        ext_in = os.path.splitext(abs_in)[1].lower()
        ext_out = os.path.splitext(abs_out)[1].lower()

        word_formats = {".pdf": 17, ".docx": 16, ".doc": 0, ".rtf": 6, ".txt": 2}
        excel_formats = {".pdf": 0, ".xlsx": 51}
        ppt_formats = {".pdf": 32, ".pptx": 24}

        comtypes.CoInitialize()
        try:
            # 1. ملفات Word و PDF و TXT و RTF
            if ext_in in [".doc", ".docx", ".rtf", ".txt", ".pdf"] and ext_out in word_formats:
                word = comtypes.client.CreateObject("Word.Application")
                word.Visible = False
                word.DisplayAlerts = 0
                doc = word.Documents.Open(abs_in)
                doc.SaveAs(abs_out, FileFormat=word_formats[ext_out])
                doc.Close()
                word.Quit()
                return True, "تم التحويل عبر Microsoft Word بنجاح"

            # 2. ملفات Excel
            elif ext_in in [".xls", ".xlsx"] and ext_out in excel_formats:
                excel = comtypes.client.CreateObject("Excel.Application")
                excel.Visible = False
                wb = excel.Workbooks.Open(abs_in)
                if ext_out == ".pdf":
                    wb.ExportAsFixedFormat(0, abs_out)
                else:
                    wb.SaveAs(abs_out, FileFormat=excel_formats[ext_out])
                wb.Close(False)
                excel.Quit()
                return True, "تم التحويل عبر Microsoft Excel بنجاح"

            # 3. ملفات PowerPoint
            elif ext_in in [".ppt", ".pptx"] and ext_out in ppt_formats:
                ppt = comtypes.client.CreateObject("PowerPoint.Application")
                pres = ppt.Presentations.Open(abs_in, WithWindow=False)
                pres.SaveAs(abs_out, ppt_formats[ext_out])
                pres.Close()
                ppt.Quit()
                return True, "تم التحويل عبر Microsoft PowerPoint بنجاح"

            return False, "غير مدعوم"
        finally:
            comtypes.CoUninitialize()

    def convert_document(self, input_path, output_path):
        ext_in = os.path.splitext(input_path)[1].lower()
        ext_out = os.path.splitext(output_path)[1].lower()
        abs_in = os.path.abspath(input_path)
        abs_out = os.path.abspath(output_path)

        # 1. إذا كان الإدخال صورة -> نمررها لمحول الصور
        if ext_in in IMAGE_EXTS:
            return self.convert_image(input_path, output_path)

        # 2. إذا كان التحويل من أي مستند إلى صورة (PNG أو JPG)
        if ext_out in [".png", ".jpg", ".jpeg"]:
            if ext_in == ".pdf":
                return self._pdf_to_images(abs_in, abs_out)
            else:
                # نحول المستند (Word/Excel/PPT) إلى PDF مؤقت أولاً ثم إلى صور
                temp_pdf = os.path.join(tempfile.gettempdir(), "uc_temp_doc.pdf")
                ok, msg = self._office_convert(abs_in, temp_pdf)
                if ok and os.path.exists(temp_pdf):
                    res = self._pdf_to_images(temp_pdf, abs_out)
                    os.remove(temp_pdf)
                    return res
                return False, "فشل تحويل المستند إلى PDF مؤقت لاستخراج الصور."

        # 3. التحويل المباشر بين صيغ المستندات عبر Microsoft Office
        try:
            ok, msg = self._office_convert(abs_in, abs_out)
            if ok:
                return True, msg
        except Exception:
            pass

        # 4. الخيار الاحتياطي (LibreOffice) إن وجد
        if os.path.exists(config.SOFFICE_PATH):
            target_ext = ext_out.lstrip(".")
            out_dir = os.path.dirname(abs_out)
            return self._run_silent([config.SOFFICE_PATH, "--headless", "--convert-to", target_ext, abs_in, "--outdir", out_dir])

        return False, "تعذر التحويل: تأكد من تثبيت Microsoft Office أو LibreOffice."

    def convert_media(self, input_path, output_path):
        if not os.path.exists(config.FFMPEG_PATH):
            return False, f"لم يتم العثور على FFmpeg في:\n{config.FFMPEG_PATH}"
        return self._run_silent([config.FFMPEG_PATH, "-y", "-i", input_path, output_path])

    def convert_archive(self, input_path, output_path):
        if not os.path.exists(config.SEVEN_ZIP_PATH):
            return False, f"لم يتم العثور على 7z في:\n{config.SEVEN_ZIP_PATH}"
        
        temp_dir = tempfile.mkdtemp(prefix="uc_arc_")
        try:
            ok, err = self._run_silent([config.SEVEN_ZIP_PATH, "x", input_path, f"-o{temp_dir}", "-y"])
            if not ok:
                return False, f"خطأ في فك الضغط: {err}"
            ok, err = self._run_silent([config.SEVEN_ZIP_PATH, "a", output_path, os.path.join(temp_dir, "*")])
            return ok, err
        finally:
            shutil.rmtree(temp_dir, ignore_errors=True)

    def convert_ebook(self, input_path, output_path):
        if not os.path.exists(config.CALIBRE_PATH):
            return False, "يرجى تثبيت برنامج Calibre على القرص C لتفعيل تحويل الكتب الإلكترونية."
        return self._run_silent([config.CALIBRE_PATH, input_path, output_path])