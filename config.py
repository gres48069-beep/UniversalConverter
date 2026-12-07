import os
import sys

def get_base_path():
    if getattr(sys, 'frozen', False):
        return sys._MEIPASS
    return os.path.dirname(os.path.abspath(__file__))

BASE_DIR = get_base_path()
BIN_DIR = os.path.join(BASE_DIR, "bin")

FFMPEG_PATH = os.path.join(BIN_DIR, "ffmpeg.exe")
SEVEN_ZIP_PATH = os.path.join(BIN_DIR, "7z.exe")

SOFFICE_PATH = r"C:\Program Files\LibreOffice\program\soffice.exe"
CALIBRE_PATH = r"C:\Program Files\Calibre2\ebook-convert.exe"

SUPPORTED_FORMATS = {
    # أضفنا pdf و docx لقائمة التحويل من الصور
    "الصور (Images)": ["jpg", "png", "webp", "pdf", "docx", "gif", "bmp", "ico"],
    "الصوت (Audio)": ["mp3", "wav", "aac", "ogg", "flac", "m4a"],
    "الفيديو (Video)": ["mp4", "avi", "mov", "mkv", "wmv", "flv"],
    "الملفات المضغوطة (Archives)": ["zip", "7z", "tar"],
    # أضفنا png و jpg لقائمة التحويل من المستندات
    "المستندات (Documents)": ["pdf", "docx", "doc", "txt", "rtf", "xlsx", "pptx", "png", "jpg"],
    "الكتب الإلكترونية (E-Books)": ["epub", "mobi", "azw3", "pdf"]
}