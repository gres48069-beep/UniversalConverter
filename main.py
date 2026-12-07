import os
import threading
import customtkinter as ctk
from tkinter import filedialog, messagebox
import arabic_reshaper
from bidi.algorithm import get_display
import config
from engine import ConverterEngine

ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

def ar(text):
    """تصحيح اتجاه الحروف العربية في واجهة Tkinter"""
    reshaped = arabic_reshaper.reshape(text)
    return get_display(reshaped)

class UniversalConverterApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Universal Converter - المحول الشامل")
        self.geometry("560x420")
        self.resizable(False, False)
        
        self.engine = ConverterEngine()
        self.selected_file = ""
        self._setup_ui()

    def _setup_ui(self):
        ctk.CTkLabel(self, text=ar("أداة تحويل الملفات الشاملة"), font=("Segoe UI", 24, "bold")).pack(pady=(25, 15))

        self.btn_select = ctk.CTkButton(self, text=ar("اختر الملف المراد تحويله"), command=self.select_file, width=230, height=40, font=("Segoe UI", 14))
        self.btn_select.pack(pady=5)

        self.lbl_file = ctk.CTkLabel(self, text=ar("لم يتم اختيار ملف بعد"), text_color="gray", font=("Segoe UI", 13))
        self.lbl_file.pack(pady=5)

        frame = ctk.CTkFrame(self)
        frame.pack(pady=20, padx=30, fill="x")

        self.categories_map = {ar(k): k for k in config.SUPPORTED_FORMATS.keys()}
        display_cats = list(self.categories_map.keys())

        self.combo_cat = ctk.CTkComboBox(frame, values=display_cats, command=self.update_formats, width=230, font=("Segoe UI", 13))
        self.combo_cat.pack(side="left", padx=15, pady=15)

        first_real_cat = self.categories_map[display_cats[0]]
        self.combo_ext = ctk.CTkComboBox(frame, values=config.SUPPORTED_FORMATS[first_real_cat], width=160, font=("Segoe UI", 13))
        self.combo_ext.pack(side="right", padx=15, pady=15)

        self.btn_convert = ctk.CTkButton(
            self, text=ar("بدء التحويل"), command=self.start_conversion,
            fg_color="#28a745", hover_color="#218838", width=230, height=42, font=("Segoe UI", 15, "bold")
        )
        self.btn_convert.pack(pady=10)

        self.lbl_status = ctk.CTkLabel(self, text="", font=("Segoe UI", 13))
        self.lbl_status.pack(pady=5)

    def update_formats(self, display_choice):
        real_cat = self.categories_map[display_choice]
        formats = config.SUPPORTED_FORMATS[real_cat]
        self.combo_ext.configure(values=formats)
        self.combo_ext.set(formats[0])

    def _auto_detect_category(self, ext):
        ext = ext.lstrip(".").lower()
        for real_cat, exts in config.SUPPORTED_FORMATS.items():
            if ext in exts or (ext == "rar" and "المضغوطة" in real_cat) or (ext == "jpeg" and "الصور" in real_cat):
                disp_cat = ar(real_cat)
                self.combo_cat.set(disp_cat)
                self.update_formats(disp_cat)
                break

    def select_file(self):
        path = filedialog.askopenfilename()
        if path:
            self.selected_file = path
            self.lbl_file.configure(text=os.path.basename(path), text_color="white")
            self.lbl_status.configure(text="")
            _, ext = os.path.splitext(path)
            self._auto_detect_category(ext)

    def start_conversion(self):
        if not self.selected_file:
            messagebox.showwarning("تنبيه", "الرجاء اختيار ملف أولاً!")
            return
        
        self.btn_convert.configure(state="disabled")
        self.lbl_status.configure(text=ar("جاري التحويل... يرجى الانتظار"), text_color="#ffc107")
        threading.Thread(target=self._worker, daemon=True).start()

    def _worker(self):
        real_cat = self.categories_map[self.combo_cat.get()]
        ext = self.combo_ext.get()
        base, _ = os.path.splitext(self.selected_file)
        output_path = f"{base}_converted.{ext}"

        if "الصور" in real_cat:
            ok, msg = self.engine.convert_image(self.selected_file, output_path)
        elif "الصوت" in real_cat or "الفيديو" in real_cat:
            ok, msg = self.engine.convert_media(self.selected_file, output_path)
        elif "المضغوطة" in real_cat:
            ok, msg = self.engine.convert_archive(self.selected_file, output_path)
        elif "المستندات" in real_cat:
            ok, msg = self.engine.convert_document(self.selected_file, output_path)
        elif "الكتب" in real_cat:
            ok, msg = self.engine.convert_ebook(self.selected_file, output_path)
        else:
            ok, msg = False, "فئة غير معروفة"

        self.after(0, self._finish, ok, output_path, msg)

    def _finish(self, ok, output_path, msg):
        self.btn_convert.configure(state="normal")
        if ok:
            self.lbl_status.configure(text=ar("تم التحويل بنجاح!"), text_color="#28a745")
            messagebox.showinfo("نجاح", f"تم حفظ الملف في:\n{output_path}")
        else:
            self.lbl_status.configure(text=ar("فشلت العملية"), text_color="#dc3545")
            messagebox.showerror("خطأ", msg)

if __name__ == "__main__":
    app = UniversalConverterApp()
    app.mainloop()