import os
import sys
import time
import struct
import queue
import ctypes
import subprocess
import threading
import tkinter as tk
from tkinter import messagebox, filedialog
import customtkinter as ctk
import re

# -------------------------------------------------------------
# الإعدادات العامة للمظهر (Dark & Light Mode Palettes)
# -------------------------------------------------------------
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

# لوحات الألوان العصرية (الوضع النهاري ، الوضع الليلي)
COLOR_BG_APP = ("#f1f5f9", "#0b0f19")          # خلفية التطبيق الرئيسية
COLOR_SIDEBAR = ("#ffffff", "#111827")         # الشريط الجانبي
COLOR_BG_CARD = ("#ffffff", "#151e32")         # البطاقات الرئيسية
COLOR_BG_LIGHT = ("#f8fafc", "#1c2742")        # البطاقات الداخلية
COLOR_BG_HOVER = ("#e2e8f0", "#263554")        # حالة التحويم
COLOR_BORDER = ("#e2e8f0", "#253352")          # حدود دقيقة عصرية
COLOR_ACCENT_BLUE = ("#0284c7", "#38bdf8")     # أزرق سماوي متوهج
COLOR_ACCENT_BTN = "#0ea5e9"
COLOR_ACCENT_HOVER = "#0284c7"
COLOR_INDIGO = "#6366f1"                       # نيلي عصري
COLOR_GREEN = "#10b981"                        # زمردي
COLOR_GREEN_HOVER = "#059669"
COLOR_ROSE = "#f43f5e"                         # وردي قرمزي
COLOR_ROSE_HOVER = "#e11d48"
COLOR_AMBER = "#f59e0b"                        # عنبري
COLOR_TEXT_MAIN = ("#0f172a", "#f8fafc")       # داكن / أبيض
COLOR_TEXT_MUTED = ("#64748b", "#94a3b8")      # رمادي هادئ
COLOR_FOOTER = ("#f8fafc", "#0e1525")          # تذييل ناعم
COLOR_LOG_BOX = ("#f8fafc", "#070b14")         # صندوق السجل الجنائي
COLOR_WARN_BG = ("#fef2f2", "#3b0a14")         # خلفية التنبيه
COLOR_WARN_BORDER = ("#fca5a5", "#9f1239")     # إطار التنبيه
COLOR_WARN_TITLE = ("#991b1b", "#fda4af")      # عنوان التنبيه
COLOR_WARN_TEXT = ("#b91c1c", "#fecdd3")       # نص التنبيه
COLOR_SELECTED_BG = ("#eff6ff", "#172a4a")     # بطاقة محددة
COLOR_SELECTED_BORDER = ("#0ea5e9", "#38bdf8") # إطار بطاقة محددة

# -------------------------------------------------------------
# قاموس بصمات الملفات الشامل (Magic Signatures)
# -------------------------------------------------------------
ALL_EXTENSIONS = {
    # الصور (Images)
    "JPG / JPEG": {
        "cat": "الصور",
        "ext": "jpg",
        "alt_exts": ["jpg", "jpeg"],
        "type": "footer",
        "header": b"\xFF\xD8\xFF",
        "footer": b"\xFF\xD9",
        "max_size": 40 * 1024 * 1024
    },
    "PNG Image": {
        "cat": "الصور",
        "ext": "png",
        "alt_exts": ["png"],
        "type": "footer",
        "header": b"\x89PNG\r\n\x1a\n",
        "footer": b"\x49\x45\x4E\x44\xAE\x42\x60\x82",
        "max_size": 40 * 1024 * 1024
    },
    "GIF Image": {
        "cat": "الصور",
        "ext": "gif",
        "alt_exts": ["gif"],
        "type": "footer",
        "header": b"GIF8",
        "footer": b"\x00\x3B",
        "max_size": 30 * 1024 * 1024
    },
    "BMP Image": {
        "cat": "الصور",
        "ext": "bmp",
        "alt_exts": ["bmp"],
        "type": "bmp",
        "header": b"BM",
        "footer": None,
        "max_size": 50 * 1024 * 1024
    },
    "WEBP Image": {
        "cat": "الصور",
        "ext": "webp",
        "alt_exts": ["webp"],
        "type": "riff",
        "header": b"RIFF",
        "sub_check": (8, b"WEBP"),
        "footer": None,
        "max_size": 40 * 1024 * 1024
    },
    # المستندات والأوفيس (Office & Documents)
    "جداول إكسل (xlsx, xls)": {
        "cat": "المستندات والأوفيس",
        "ext": "xlsx",
        "alt_exts": ["xlsx", "xls", "xlsm", "xlsb"],
        "type": "office_excel",
        "header": b"PK\x03\x04",
        "max_size": 250 * 1024 * 1024
    },
    "مستندات وورد (docx, doc)": {
        "cat": "المستندات والأوفيس",
        "ext": "docx",
        "alt_exts": ["docx", "doc"],
        "type": "office_word",
        "header": b"PK\x03\x04",
        "max_size": 250 * 1024 * 1024
    },
    "عروض باوربوينت (pptx, ppt)": {
        "cat": "المستندات والأوفيس",
        "ext": "pptx",
        "alt_exts": ["pptx", "ppt"],
        "type": "office_ppt",
        "header": b"PK\x03\x04",
        "max_size": 300 * 1024 * 1024
    },
    "مستندات PDF": {
        "cat": "المستندات والأوفيس",
        "ext": "pdf",
        "alt_exts": ["pdf"],
        "type": "footer",
        "header": b"%PDF",
        "footer": b"%%EOF",
        "max_size": 100 * 1024 * 1024
    },
    "أرشيف ZIP": {
        "cat": "المستندات والأوفيس",
        "ext": "zip",
        "alt_exts": ["zip"],
        "type": "zip",
        "header": b"PK\x03\x04",
        "max_size": 500 * 1024 * 1024
    },
    "أرشيف RAR": {
        "cat": "المستندات والأوفيس",
        "ext": "rar",
        "alt_exts": ["rar"],
        "type": "rar",
        "header": b"Rar!\x1a\x07",
        "footer": None,
        "max_size": 300 * 1024 * 1024
    },
    "أرشيف 7-Zip": {
        "cat": "المستندات والأوفيس",
        "ext": "7z",
        "alt_exts": ["7z"],
        "type": "7z",
        "header": b"7z\xbc\xaf\x27\x1c",
        "footer": None,
        "max_size": 300 * 1024 * 1024
    },
    # الفيديو والصوت (Video & Audio)
    "MP4 Video": {
        "cat": "الفيديو والصوت",
        "ext": "mp4",
        "alt_exts": ["mp4", "m4v"],
        "type": "mp4",
        "header": b"ftyp",
        "footer": None,
        "max_size": 2048 * 1024 * 1024
    },
    "MKV Video": {
        "cat": "الفيديو والصوت",
        "ext": "mkv",
        "alt_exts": ["mkv"],
        "type": "mkv",
        "header": b"\x1A\x45\xDF\xA3",
        "footer": None,
        "max_size": 2048 * 1024 * 1024
    },
    "AVI Video": {
        "cat": "الفيديو والصوت",
        "ext": "avi",
        "alt_exts": ["avi"],
        "type": "riff",
        "header": b"RIFF",
        "sub_check": (8, b"AVI "),
        "footer": None,
        "max_size": 2048 * 1024 * 1024
    },
    "MP3 Audio": {
        "cat": "الفيديو والصوت",
        "ext": "mp3",
        "alt_exts": ["mp3"],
        "type": "mp3",
        "header": b"ID3",
        "footer": None,
        "max_size": 80 * 1024 * 1024
    },
    "WAV Audio": {
        "cat": "الفيديو والصوت",
        "ext": "wav",
        "alt_exts": ["wav"],
        "type": "riff",
        "header": b"RIFF",
        "sub_check": (8, b"WAVE"),
        "footer": None,
        "max_size": 250 * 1024 * 1024
    }
}

def get_resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_path, relative_path)

def is_admin():
    try:
        return ctypes.windll.shell32.IsUserAnAdmin()
    except Exception:
        return False

def get_available_drives():
    drives = []
    bitmask = ctypes.windll.kernel32.GetLogicalDrives()
    for letter in range(65, 91):  # A-Z
        if bitmask & (1 << (letter - 65)):
            drive_str = f"{chr(letter)}:"
            drives.append(drive_str)
    return drives

def get_drive_total_size(drive_letter):
    try:
        free_bytes = ctypes.c_ulonglong()
        total_bytes = ctypes.c_ulonglong()
        total_free = ctypes.c_ulonglong()
        clean = drive_letter.replace('\\', '').replace('/', '')
        if not clean.endswith(':'):
            clean += ':'
        root = f"{clean}\\"
        ret = ctypes.windll.kernel32.GetDiskFreeSpaceExW(
            root, ctypes.byref(free_bytes), ctypes.byref(total_bytes), ctypes.byref(total_free)
        )
        return total_bytes.value if ret else 0
    except Exception:
        return 0

def format_bytes_human(size_bytes):
    if size_bytes <= 0:
        return "0 B"
    if size_bytes < 1024:
        return f"{size_bytes} B"
    if size_bytes < 1024 * 1024:
        return f"{size_bytes / 1024:.1f} KB"
    if size_bytes < 1024 * 1024 * 1024:
        return f"{size_bytes / (1024 * 1024):.1f} MB"
    return f"{size_bytes / (1024 * 1024 * 1024):.1f} GB"

def get_drive_details():
    """جلب تفاصيل كافة وحدات التخزين لعرضها في بطاقات تفاعلية حديثة."""
    details = []
    try:
        ctypes.windll.kernel32.SetErrorMode(0x0001)
    except Exception:
        pass
    for d in get_available_drives():
        root = f"{d}\\"
        try:
            dtype = ctypes.windll.kernel32.GetDriveTypeW(root)
        except Exception:
            dtype = 3

        type_map = {
            2: ("USB / خارجي", "USB"),
            3: ("قرص محلي", "DISK"),
            4: ("قرص شبكي", "NET"),
            5: ("محرك أقراص", "DVD"),
        }
        type_text, type_badge = type_map.get(dtype, ("وحدة تخزين", "DRV"))

        vol_name = ctypes.create_unicode_buffer(260)
        fs_name = ctypes.create_unicode_buffer(260)
        serial = ctypes.c_ulong()
        max_len = ctypes.c_ulong()
        flags = ctypes.c_ulong()
        label = ""
        fs = "RAW"
        try:
            ok = ctypes.windll.kernel32.GetVolumeInformationW(
                root, vol_name, 260, ctypes.byref(serial),
                ctypes.byref(max_len), ctypes.byref(flags), fs_name, 260
            )
            if ok:
                label = vol_name.value.strip()
                fs = fs_name.value.strip().upper() or "RAW"
        except Exception:
            pass

        if not label:
            label = "قرص النظام" if d.upper().startswith("C") else type_text

        free_b = ctypes.c_ulonglong(0)
        total_b = ctypes.c_ulonglong(0)
        total_free_b = ctypes.c_ulonglong(0)
        try:
            ok_sz = ctypes.windll.kernel32.GetDiskFreeSpaceExW(
                root, ctypes.byref(free_b), ctypes.byref(total_b), ctypes.byref(total_free_b)
            )
            tot = total_b.value if ok_sz else 0
            fre = free_b.value if ok_sz else 0
        except Exception:
            tot, fre = 0, 0

        used = max(0, tot - fre)
        ratio = (used / tot) if tot > 0 else 0.0
        details.append({
            "letter": d,
            "label": label,
            "fs": fs,
            "type_code": dtype,
            "type_text": type_text,
            "type_badge": type_badge,
            "total_bytes": tot,
            "free_bytes": fre,
            "used_bytes": used,
            "used_ratio": ratio,
            "is_system": d.upper().startswith("C")
        })
    return details

def stream_file_from_disk(disk, abs_start_offset, file_size, out_path):
    sec_aligned = (abs_start_offset // 512) * 512
    disk.seek(sec_aligned)
    offset_in_first_sec = abs_start_offset - sec_aligned
    written = 0
    with open(out_path, "wb") as out_f:
        first_read = min(1024 * 1024, file_size + offset_in_first_sec)
        aligned_read = ((first_read + 511) // 512) * 512
        chunk = disk.read(aligned_read)
        if not chunk:
            return 0
        actual = chunk[offset_in_first_sec:offset_in_first_sec + file_size]
        out_f.write(actual)
        written += len(actual)
        while written < file_size:
            to_read = min(1024 * 1024, file_size - written)
            aligned_to_read = ((to_read + 511) // 512) * 512
            chunk = disk.read(aligned_to_read)
            if not chunk:
                break
            actual = chunk[:file_size - written]
            out_f.write(actual)
            written += len(actual)
    return written

def parse_mp4_size(disk, start_offset, max_size=2048*1024*1024):
    try:
        valid_boxes = {b'ftyp', b'moov', b'mdat', b'free', b'skip', b'meta', b'wide', b'uuid', b'sidx', b'moof'}
        total_size = 0
        has_ftyp = False
        has_media = False
        curr_offset = start_offset

        while total_size < max_size:
            sec_aligned = (curr_offset // 512) * 512
            disk.seek(sec_aligned)
            head_discard = curr_offset - sec_aligned
            probe = disk.read(1024)
            hdr = probe[head_discard:head_discard + 16]
            if len(hdr) < 8:
                break
            bsize = int.from_bytes(hdr[0:4], 'big')
            btype = hdr[4:8]
            if btype not in valid_boxes and not all(32 <= b <= 126 for b in btype):
                break
            if btype == b'ftyp':
                has_ftyp = True
            elif btype in (b'mdat', b'moov', b'moof'):
                has_media = True

            if bsize == 1:
                if len(hdr) < 16:
                    break
                bsize = int.from_bytes(hdr[8:16], 'big')
            elif bsize == 0:
                break
            elif bsize < 8:
                break

            total_size += bsize
            curr_offset += bsize

        if has_ftyp and (has_media or total_size > 1024):
            return min(total_size, max_size)
    except Exception:
        pass
    return None

def parse_mkv_size(disk, start_offset, max_size=2048*1024*1024):
    try:
        sec = (start_offset // 512) * 512
        disk.seek(sec)
        probe = disk.read(64 * 1024)
        data = probe[start_offset - sec :]
        seg_idx = data.find(b"\x18\x53\x80\x67")
        if seg_idx != -1 and seg_idx + 12 <= len(data):
            vint_start = seg_idx + 4
            b0 = data[vint_start]
            mask = 0x80
            v_len = 0
            for i in range(1, 9):
                if b0 & mask:
                    v_len = i
                    break
                mask >>= 1
            if 1 <= v_len <= 8 and vint_start + v_len <= len(data):
                raw_val = b0 & (mask - 1)
                for i in range(1, v_len):
                    raw_val = (raw_val << 8) | data[vint_start + i]
                if raw_val > 0 and raw_val != (1 << (7 * v_len)) - 1:
                    total_sz = vint_start + v_len + raw_val
                    return min(total_sz, max_size)
        return min(50 * 1024 * 1024, max_size)
    except Exception:
        pass
    return None

def parse_mp3_size(disk, start_offset, max_size=80*1024*1024):
    try:
        sec_aligned = (start_offset // 512) * 512
        disk.seek(sec_aligned)
        head_discard = start_offset - sec_aligned
        first = disk.read(1024)
        data = first[head_discard:]
        tag_sz = 0
        if data[:3] == b'ID3' and len(data) >= 10:
            tag_sz = 10 + (((data[6] & 0x7F) << 21) | ((data[7] & 0x7F) << 14) | ((data[8] & 0x7F) << 7) | (data[9] & 0x7F))
            if len(data) > 5 and (data[5] & 0x10):
                tag_sz += 10

        curr = (tag_sz // 512) * 512
        disk.seek(sec_aligned + curr)
        read_so_far = curr
        sig_prefixes = (b'PK\x03\x04', b'%PDF', b'\xFF\xD8\xFF', b'\x89PNG', b'ID3', b'GIF8', b'BM')

        while read_so_far < max_size:
            block = disk.read(64 * 1024)
            if not block:
                break
            for sec_off in range(0, len(block), 512):
                s = block[sec_off:sec_off+512]
                if len(s) < 512:
                    break
                if any(s.startswith(sig) for sig in sig_prefixes) or (len(s) >= 8 and s[4:8] == b'ftyp'):
                    sz = read_so_far + sec_off
                    return max(sz, 1024)
                if s == b'\x00' * 512:
                    zero_check = block[sec_off:sec_off+2048]
                    if zero_check == b'\x00' * len(zero_check) and len(zero_check) >= 1024:
                        sz = read_so_far + sec_off
                        return max(sz, 1024)
            read_so_far += len(block)
        return min(read_so_far, max_size)
    except Exception:
        pass
    return None

def find_footer_size(disk, start_offset, footer_bytes, max_size, extra_bytes=0):
    try:
        sec_aligned = (start_offset // 512) * 512
        disk.seek(sec_aligned)
        head_discard = start_offset - sec_aligned
        read_so_far = 0
        buf = b""
        chunk_sz = 1024 * 1024
        while read_so_far < max_size:
            take = min(chunk_sz, max_size - read_so_far)
            c = disk.read(take)
            if not c:
                break
            buf += c
            read_so_far += len(c)
            search_data = buf[head_discard:]
            f_idx = search_data.find(footer_bytes)
            if f_idx != -1:
                return f_idx + len(footer_bytes) + extra_bytes
            if len(buf) > 2 * chunk_sz:
                buf = buf[-chunk_sz:]
                head_discard = 0
    except Exception:
        pass
    return None

def parse_zip_or_office_archive(disk, start_offset, max_size=300*1024*1024):
    """
    تحليل دقيق لحزم ZIP ومستندات Office OpenXML الحديثة (Excel, Word, PowerPoint)
    مع تحديد دقيق للبايت الأخير من سجل EOCD وتحديد الامتداد الدقيق (xlsx, docx, pptx, zip)
    """
    try:
        sec_aligned = (start_offset // 512) * 512
        disk.seek(sec_aligned)
        head_discard = start_offset - sec_aligned

        chunk_read = min(2 * 1024 * 1024, max_size)
        first_chunk = disk.read(chunk_read)
        data = first_chunk[head_discard:]
        if len(data) < 22 or data[:4] != b'PK\x03\x04':
            return None, None

        buf = data
        read_so_far = len(first_chunk)
        eocd_sig = b'PK\x05\x06'

        while True:
            idx = buf.rfind(eocd_sig)
            if idx != -1 and idx + 22 <= len(buf):
                cd_sz = struct.unpack('<I', buf[idx+12:idx+16])[0]
                cd_off = struct.unpack('<I', buf[idx+16:idx+20])[0]
                comment_len = struct.unpack('<H', buf[idx+20:idx+22])[0]
                total_sz = idx + 22 + comment_len

                if cd_off + 4 <= len(buf) and buf[cd_off:cd_off+4] == b'PK\x01\x02':
                    cd_data = buf[cd_off:min(len(buf), cd_off + cd_sz)]
                    ext = "zip"
                    if b'xl/' in cd_data or b'workbook' in cd_data:
                        ext = "xlsx"
                    elif b'word/' in cd_data or b'document' in cd_data:
                        ext = "docx"
                    elif b'ppt/' in cd_data or b'presentation' in cd_data:
                        ext = "pptx"
                    return ext, total_sz
                elif total_sz <= len(buf):
                    ext = "xlsx" if b'xl/' in buf[:idx] else "zip"
                    return ext, total_sz

            if read_so_far >= max_size:
                break
            chunk = disk.read(1024 * 1024)
            if not chunk:
                break
            read_so_far += len(chunk)
            buf += chunk
            if len(buf) > 40 * 1024 * 1024:
                buf = buf[-20 * 1024 * 1024:]
    except Exception:
        pass
    return None, None

def parse_ole2_office(disk, start_offset, max_size=100*1024*1024):
    """
    تحليل مستندات أوفيس الكلاسيكية OLE2 (xls, doc, ppt)
    """
    try:
        sec_aligned = (start_offset // 512) * 512
        disk.seek(sec_aligned)
        head_discard = start_offset - sec_aligned
        probe = disk.read(64 * 1024)
        data = probe[head_discard:]
        if len(data) < 512 or data[:8] != b'\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1':
            return None, None

        ext = "doc"
        if b"Workbook" in data or b"Book" in data or b"Microsoft Excel" in data:
            ext = "xls"
        elif b"WordDocument" in data or b"Microsoft Word" in data:
            ext = "doc"
        elif b"PowerPoint" in data or b"Current User" in data:
            ext = "ppt"

        return ext, min(10 * 1024 * 1024, max_size)
    except Exception:
        pass
    return None, None

# -------------------------------------------------------------
# محرك فحص الأمان والحماية
# -------------------------------------------------------------
class SecurityInspector:
    def __init__(self):
        self.mpcmd = r"C:\Program Files\Windows Defender\MpCmdRun.exe"
        self.has_defender = os.path.exists(self.mpcmd)

    def inspect_file(self, file_path, data_sample):
        if len(data_sample) >= 2 and data_sample[:2] == b"MZ":
            return True, "تم رصد ملف تنفيذي (PE/EXE) متنكر!"

        if self.has_defender and os.path.exists(file_path):
            try:
                si = subprocess.STARTUPINFO()
                si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
                si.wShowWindow = 0
                res = subprocess.run(
                    [self.mpcmd, "-Scan", "-ScanType", "3", "-File", file_path, "-DisableRemediation"],
                    capture_output=True,
                    startupinfo=si,
                    timeout=5
                )
                if res.returncode == 2:
                    return True, "اكتشف Windows Defender تهديداً أمنياً في هذا الملف!"
            except Exception:
                pass

        return False, "سليم"

# -------------------------------------------------------------
# مكونات الرسم المتجهية الحية (Canvas Vector Components)
# -------------------------------------------------------------
class BrandLogoCanvas(tk.Canvas):
    """شعار متجهي عصري للبرنامج مرسوم بدقة دون الاعتماد على خطوط الإيموجي"""
    def __init__(self, master, size=44):
        bg = "#111827" if ctk.get_appearance_mode().lower() == "dark" else "#ffffff"
        super().__init__(master, width=size, height=size, bg=bg, highlightthickness=0, bd=0)
        self.size = size
        self.draw()

    def update_theme(self):
        bg = "#111827" if ctk.get_appearance_mode().lower() == "dark" else "#ffffff"
        self.configure(bg=bg)
        self.draw()

    def draw(self):
        self.delete("all")
        s = self.size
        pad = 3
        # درع متدرج باللون السماوي النيلي
        self.create_oval(pad, pad, s - pad, s - pad, fill="#0ea5e9", outline="#38bdf8", width=2)
        self.create_oval(pad + 4, pad + 4, s - pad - 4, s - pad - 4, fill="#0284c7", outline="")
        # قوس الاسترجاع الداخلي
        self.create_arc(11, 11, s - 11, s - 11, start=40, extent=265, style=tk.ARC, outline="#ffffff", width=3)
        # نقطة المركز المتوهجة
        cx, cy = s // 2, s // 2
        self.create_oval(cx - 3, cy - 3, cx + 3, cy + 3, fill="#10b981", outline="#ffffff", width=1)


class ScanRingCanvas(tk.Canvas):
    """مؤشر حلقي دائري ديناميكي حي لعرض تقدم الفحص والنبض الحركي"""
    def __init__(self, master, size=136):
        self.size = size
        self.progress = 0.0
        self.indeterminate = False
        self.is_complete = False
        self.angle = 90
        self._anim_job = None
        bg = "#151e32" if ctk.get_appearance_mode().lower() == "dark" else "#ffffff"
        super().__init__(master, width=size, height=size, bg=bg, highlightthickness=0, bd=0)
        self.draw()

    def update_theme(self):
        bg = "#151e32" if ctk.get_appearance_mode().lower() == "dark" else "#ffffff"
        self.configure(bg=bg)
        self.draw()

    def set_indeterminate(self, active: bool):
        self.indeterminate = active
        if active:
            self.is_complete = False
            self._start_anim()
        else:
            self._stop_anim()
        self.draw()

    def set_progress(self, val: float, complete: bool = False):
        self.indeterminate = False
        self._stop_anim()
        self.progress = max(0.0, min(1.0, float(val)))
        self.is_complete = complete
        self.draw()

    def reset(self):
        self._stop_anim()
        self.indeterminate = False
        self.is_complete = False
        self.progress = 0.0
        self.draw()

    def _start_anim(self):
        if self._anim_job is None:
            self._tick()

    def _stop_anim(self):
        if self._anim_job is not None:
            try:
                self.after_cancel(self._anim_job)
            except Exception:
                pass
            self._anim_job = None

    def _tick(self):
        if not self.indeterminate:
            self._anim_job = None
            return
        self.angle = (self.angle - 12) % 360
        self.draw()
        self._anim_job = self.after(35, self._tick)

    def draw(self):
        self.delete("all")
        is_dark = ctk.get_appearance_mode().lower() == "dark"
        track_col = "#253352" if is_dark else "#e2e8f0"
        inner_col = "#101727" if is_dark else "#f8fafc"
        text_col = "#f8fafc" if is_dark else "#0f172a"
        sub_col = "#94a3b8" if is_dark else "#64748b"

        s = self.size
        pad = 12
        self.create_oval(pad, pad, s - pad, s - pad, outline=track_col, width=10)
        self.create_oval(pad + 8, pad + 8, s - pad - 8, s - pad - 8, fill=inner_col, outline="")

        if self.indeterminate:
            self.create_arc(
                pad, pad, s - pad, s - pad,
                start=self.angle, extent=95,
                style=tk.ARC, outline="#38bdf8", width=10
            )
            center_txt = "فحص"
            sub_txt = "قراءة الجداول"
        else:
            pct = int(round(self.progress * 100))
            arc_col = "#10b981" if self.is_complete else "#0ea5e9"
            if self.progress > 0:
                extent = -359.9 if self.progress >= 0.999 else -(self.progress * 360)
                self.create_arc(
                    pad, pad, s - pad, s - pad,
                    start=90, extent=extent,
                    style=tk.ARC, outline=arc_col, width=10
                )
            center_txt = f"{pct}%"
            sub_txt = "مكتمل" if self.is_complete else ("جاهز" if pct == 0 else "تقدم الفحص")

        cx, cy = s // 2, s // 2
        self.create_text(cx, cy - 8, text=center_txt, fill=text_col, font=("Segoe UI", 20, "bold"))
        self.create_text(cx, cy + 16, text=sub_txt, fill=sub_col, font=("Segoe UI", 10))


# -------------------------------------------------------------
# نافذة اختيار الامتدادات العصرية (CustomTkinter Dialog)
# -------------------------------------------------------------
class ModernExtensionDialog(ctk.CTkToplevel):
    def __init__(self, parent, selected_dict, on_apply=None):
        super().__init__(parent)
        self.title("تخصيص أنواع الملفات المستهدفة")
        self.geometry("620x600")
        self.resizable(False, False)
        self.configure(fg_color=COLOR_BG_APP)
        self.transient(parent)
        self.grab_set()

        self.selected_dict = selected_dict
        self.on_apply = on_apply
        self.check_vars = {}

        self.setup_ui()

    def setup_ui(self):
        hdr = ctk.CTkFrame(self, fg_color=COLOR_BG_CARD, corner_radius=14, border_width=1, border_color=COLOR_BORDER)
        hdr.pack(fill="x", padx=20, pady=(16, 10))

        ctk.CTkLabel(
            hdr,
            text="تخصيص الامتدادات والصيغ المطلوب استرجاعها",
            font=ctk.CTkFont(family="Segoe UI", size=16, weight="bold"),
            text_color=COLOR_TEXT_MAIN
        ).pack(side="right", padx=16, pady=12)

        btn_none = ctk.CTkButton(
            hdr, text="إلغاء الكل", width=90, height=30,
            corner_radius=8, fg_color=COLOR_BG_LIGHT, text_color=COLOR_TEXT_MAIN,
            hover_color=COLOR_BG_HOVER, border_width=1, border_color=COLOR_BORDER,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            command=self.deselect_all
        )
        btn_none.pack(side="left", padx=(14, 6), pady=12)

        btn_all = ctk.CTkButton(
            hdr, text="تحديد الكل", width=90, height=30,
            corner_radius=8, fg_color=COLOR_ACCENT_BTN, text_color="#ffffff",
            hover_color=COLOR_ACCENT_HOVER,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self.select_all
        )
        btn_all.pack(side="left", padx=6, pady=12)

        scroll_frame = ctk.CTkScrollableFrame(
            self, corner_radius=14, fg_color=COLOR_BG_CARD,
            border_width=1, border_color=COLOR_BORDER
        )
        scroll_frame.pack(fill="both", expand=True, padx=20, pady=6)

        categories = {}
        for name, info in ALL_EXTENSIONS.items():
            cat = info["cat"]
            categories.setdefault(cat, []).append(name)

        for cat, items in categories.items():
            cat_box = ctk.CTkFrame(scroll_frame, fg_color=COLOR_BG_LIGHT, corner_radius=10, border_width=1, border_color=COLOR_BORDER)
            cat_box.pack(fill="x", padx=8, pady=6)

            ctk.CTkLabel(
                cat_box, text=cat,
                font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
                text_color=COLOR_ACCENT_BLUE
            ).pack(anchor="e", pady=(8, 4), padx=14)

            grid_frame = ctk.CTkFrame(cat_box, fg_color="transparent")
            grid_frame.pack(fill="x", padx=10, pady=(0, 8))
            grid_frame.grid_columnconfigure(0, weight=1)
            grid_frame.grid_columnconfigure(1, weight=1)

            col = 0
            row = 0
            for itm in items:
                v = tk.BooleanVar(value=self.selected_dict.get(itm, True))
                self.check_vars[itm] = v
                chk = ctk.CTkCheckBox(
                    grid_frame, text=itm, variable=v,
                    font=ctk.CTkFont(family="Segoe UI", size=12),
                    corner_radius=6, fg_color=COLOR_ACCENT_BTN, hover_color=COLOR_ACCENT_HOVER,
                    text_color=COLOR_TEXT_MAIN
                )
                chk.grid(row=row, column=col, sticky="w", padx=12, pady=5)
                col += 1
                if col > 1:
                    col = 0
                    row += 1

        btn_apply = ctk.CTkButton(
            self, text="اعتماد وتطبيق الاختيارات", height=42, corner_radius=10,
            fg_color=COLOR_GREEN, hover_color=COLOR_GREEN_HOVER,
            text_color="#ffffff",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            command=self.apply
        )
        btn_apply.pack(fill="x", padx=20, pady=(8, 16))

    def select_all(self):
        for v in self.check_vars.values():
            v.set(True)

    def deselect_all(self):
        for v in self.check_vars.values():
            v.set(False)

    def apply(self):
        count = sum(1 for v in self.check_vars.values() if v.get())
        if count == 0:
            messagebox.showwarning("تنبيه", "يرجى تحديد امتداد واحد على الأقل للفحص!")
            return
        for k, v in self.check_vars.items():
            self.selected_dict[k] = v.get()
        if self.on_apply:
            self.on_apply()
        self.destroy()


# -------------------------------------------------------------
# التطبيق الرئيسي (تصميم 2026 تفاعلي وديناميكي)
# -------------------------------------------------------------
class ModernDataRecoveryApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Aref Data Recovery Pro Suite")
        self.geometry("1120x740")
        self.minsize(980, 680)
        self.configure(fg_color=COLOR_BG_APP)

        self.is_scanning = False
        self.is_wiping = False
        self.wipe_process = None
        self.scan_start_time = 0.0
        self.last_scanned_bytes = 0

        self.active_extensions = {k: True for k in ALL_EXTENSIONS.keys()}
        self.security = SecurityInspector()
        self.msg_queue = queue.Queue()

        self.drives_info = get_drive_details()
        non_sys = [d["letter"] for d in self.drives_info if not d["is_system"]]
        self.selected_drive = non_sys[-1] if non_sys else (self.drives_info[0]["letter"] if self.drives_info else "")
        self.selected_wipe_drive = non_sys[0] if non_sys else ""

        self.drive_cards_recovery = {}
        self.drive_cards_wipe = {}
        self.nav_buttons = {}
        self.pages = {}
        self.current_page = "recovery"

        self.recovered_items = []
        self.results_filter_cat = "الكل"
        self.preset_buttons = {}

        self.setup_icon()
        self.build_ui()
        self.poll_queue()

    def setup_icon(self):
        try:
            myappid = "aref.modern.recovery.suite.3.0"
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(myappid)
        except Exception:
            pass

        icon_path = get_resource_path("app_icon.ico")
        if os.path.exists(icon_path):
            try:
                self.iconbitmap(icon_path)
            except Exception:
                pass

    def build_ui(self):
        # الحاوية الرئيسية: شريط جانبي أيمن + مساحة عمل رئيسية على اليسار
        shell = ctk.CTkFrame(self, fg_color="transparent")
        shell.pack(fill="both", expand=True)

        # 1. الشريط الجانبي الأيمن (RTL Navigation Sidebar)
        self.sidebar = ctk.CTkFrame(
            shell, width=250, corner_radius=0,
            fg_color=COLOR_SIDEBAR, border_width=1, border_color=COLOR_BORDER
        )
        self.sidebar.pack(side="right", fill="y")
        self.sidebar.pack_propagate(False)
        self.build_sidebar()

        # 2. منطقة المحتوى الرئيسية
        self.workspace = ctk.CTkFrame(shell, fg_color="transparent")
        self.workspace.pack(side="left", fill="both", expand=True, padx=14, pady=10)

        # تنبيه الصلاحيات الإدارية إذا لزم الأمر
        if not is_admin():
            warn_card = ctk.CTkFrame(
                self.workspace, corner_radius=12, fg_color=COLOR_WARN_BG,
                border_width=1, border_color=COLOR_WARN_BORDER
            )
            warn_card.pack(fill="x", pady=(0, 12))
            ctk.CTkLabel(
                warn_card,
                text="تنبيه إداري: يُرجى تشغيل البرنامج كمسؤول للوصول المباشر إلى قطاعات القرص والمسح الآمن",
                text_color=COLOR_WARN_TITLE,
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                anchor="e"
            ).pack(fill="x", padx=16, pady=9)

        # صفحات التطبيق
        self.page_container = ctk.CTkFrame(self.workspace, fg_color="transparent")
        self.page_container.pack(fill="both", expand=True)

        self.pages["recovery"] = ctk.CTkFrame(self.page_container, fg_color="transparent")
        self.pages["results"] = ctk.CTkFrame(self.page_container, fg_color="transparent")
        self.pages["wipe"] = ctk.CTkFrame(self.page_container, fg_color="transparent")
        self.pages["logs"] = ctk.CTkFrame(self.page_container, fg_color="transparent")

        self.build_recover_tab(self.pages["recovery"])
        self.build_results_page(self.pages["results"])
        self.build_wipe_tab(self.pages["wipe"])
        self.build_logs_page(self.pages["logs"])

        self.switch_page("recovery")

    def build_sidebar(self):
        # رأس العلامة التجارية
        brand_box = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        brand_box.pack(fill="x", padx=16, pady=(20, 12))

        self.brand_logo = BrandLogoCanvas(brand_box, size=44)
        self.brand_logo.pack(side="right")

        title_col = ctk.CTkFrame(brand_box, fg_color="transparent")
        title_col.pack(side="right", padx=(0, 10))
        ctk.CTkLabel(
            title_col, text="Aref Recovery",
            font=ctk.CTkFont(family="Segoe UI", size=16, weight="bold"),
            text_color=COLOR_TEXT_MAIN
        ).pack(anchor="e")
        ctk.CTkLabel(
            title_col, text="PRO FORENSIC SUITE",
            font=ctk.CTkFont(family="Segoe UI", size=10, weight="bold"),
            text_color=COLOR_ACCENT_BLUE
        ).pack(anchor="e")

        # شارة حالة المسؤول
        admin_ok = is_admin()
        status_pill = ctk.CTkFrame(
            self.sidebar, corner_radius=20,
            fg_color=("#ecfdf5", "#064e3b") if admin_ok else ("#fffbeb", "#451a03"),
            border_width=1,
            border_color=("#a7f3d0", "#059669") if admin_ok else ("#fde68a", "#b45309")
        )
        status_pill.pack(fill="x", padx=16, pady=(0, 18))
        ctk.CTkLabel(
            status_pill,
            text="● صلاحيات المسؤول نشطة" if admin_ok else "● صلاحيات محدودة",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=("#047857", "#34d399") if admin_ok else ("#b45309", "#fbbf24")
        ).pack(pady=5)

        # قائمة التنقل الرئيسية
        ctk.CTkLabel(
            self.sidebar, text="القائمة الرئيسية",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=COLOR_TEXT_MUTED
        ).pack(anchor="e", padx=20, pady=(4, 6))

        nav_specs = [
            ("recovery", "استرجاع الملفات", "◈"),
            ("results", "النتائج المكتشفة", "▤"),
            ("wipe", "التهيئة الآمنة", "◆"),
            ("logs", "السجل الجنائي", "≡"),
        ]

        for key, label, icon in nav_specs:
            row_btn = ctk.CTkFrame(self.sidebar, fg_color="transparent", corner_radius=10, height=44)
            row_btn.pack(fill="x", padx=14, pady=3)
            row_btn.pack_propagate(False)

            indicator = ctk.CTkFrame(row_btn, width=4, height=22, corner_radius=2, fg_color="transparent")
            indicator.pack(side="right", padx=(0, 4), pady=10)

            btn = ctk.CTkButton(
                row_btn, text=f"{label}   {icon}", anchor="e",
                fg_color="transparent", hover_color=COLOR_BG_LIGHT,
                text_color=COLOR_TEXT_MAIN, height=40, corner_radius=10,
                font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
                command=lambda k=key: self.switch_page(k)
            )
            btn.pack(side="right", fill="both", expand=True)

            badge = None
            if key == "results":
                badge = ctk.CTkLabel(
                    row_btn, text="0", width=30, height=22, corner_radius=11,
                    fg_color=COLOR_BG_LIGHT, text_color=COLOR_ACCENT_BLUE,
                    font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold")
                )
                badge.pack(side="left", padx=8)
                self.lbl_results_badge = badge

            self.nav_buttons[key] = (row_btn, indicator, btn)

        # المسافة الفاصلة للأسفل
        spacer = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        spacer.pack(fill="both", expand=True)

        # بطاقة تبديل المظهر
        theme_card = ctk.CTkFrame(
            self.sidebar, corner_radius=12, fg_color=COLOR_BG_LIGHT,
            border_width=1, border_color=COLOR_BORDER
        )
        theme_card.pack(fill="x", padx=14, pady=(6, 10))

        self.switch_theme = ctk.CTkSwitch(
            theme_card,
            text="الوضع الليلي",
            command=self.toggle_theme,
            onvalue="dark",
            offvalue="light",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=COLOR_TEXT_MAIN,
            progress_color=COLOR_ACCENT_BTN
        )
        self.switch_theme.pack(padx=12, pady=10)
        self.switch_theme.select()

        # بطاقة المطور السفلية الأنيقة
        dev_card = ctk.CTkFrame(
            self.sidebar, corner_radius=12, fg_color=COLOR_FOOTER,
            border_width=1, border_color=COLOR_BORDER
        )
        dev_card.pack(fill="x", padx=14, pady=(0, 14))

        ctk.CTkLabel(
            dev_card, text="Aref Al-Marto",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=COLOR_ACCENT_BLUE
        ).pack(anchor="e", padx=12, pady=(8, 2))
        dev_sub = ctk.CTkFrame(dev_card, fg_color="transparent")
        dev_sub.pack(fill="x", padx=12, pady=(0, 8))
        ctk.CTkLabel(
            dev_sub, text="سوريا - حلب",
            font=ctk.CTkFont(family="Segoe UI", size=11),
            text_color=COLOR_TEXT_MUTED
        ).pack(side="right")
        ctk.CTkLabel(
            dev_sub, text="0932169632",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=COLOR_GREEN
        ).pack(side="left")

    def switch_page(self, page_key):
        self.current_page = page_key
        for k, frame in self.pages.items():
            if k == page_key:
                frame.pack(fill="both", expand=True)
            else:
                frame.pack_forget()

        for k, (row_box, ind, btn) in self.nav_buttons.items():
            if k == page_key:
                row_box.configure(fg_color=COLOR_SELECTED_BG)
                ind.configure(fg_color=COLOR_ACCENT_BTN)
                btn.configure(text_color=COLOR_ACCENT_BLUE)
            else:
                row_box.configure(fg_color="transparent")
                ind.configure(fg_color="transparent")
                btn.configure(text_color=COLOR_TEXT_MAIN)

        if page_key == "results":
            self.render_results_list()

    def toggle_theme(self):
        if self.switch_theme.get() == "dark":
            ctk.set_appearance_mode("dark")
            self.switch_theme.configure(text="الوضع الليلي")
        else:
            ctk.set_appearance_mode("light")
            self.switch_theme.configure(text="الوضع النهاري")
        self.after(30, self._sync_canvas_themes)

    def _sync_canvas_themes(self):
        if hasattr(self, "brand_logo"):
            self.brand_logo.update_theme()
        if hasattr(self, "scan_ring"):
            self.scan_ring.update_theme()

    def build_recover_tab(self, parent):
        # 1. بطاقة اختيار وحدة التخزين التفاعلية
        drive_section = ctk.CTkFrame(
            parent, corner_radius=14, fg_color=COLOR_BG_CARD,
            border_width=1, border_color=COLOR_BORDER
        )
        drive_section.pack(fill="x", pady=(0, 8))

        d_hdr = ctk.CTkFrame(drive_section, fg_color="transparent")
        d_hdr.pack(fill="x", padx=16, pady=(9, 4))

        ctk.CTkLabel(
            d_hdr, text="وحدات التخزين المتصلة",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            text_color=COLOR_TEXT_MAIN
        ).pack(side="right")

        btn_refresh = ctk.CTkButton(
            d_hdr, text="تحديث الأقراص ↻", width=125, height=28, corner_radius=8,
            fg_color=COLOR_BG_LIGHT, hover_color=COLOR_BG_HOVER,
            text_color=COLOR_ACCENT_BLUE, border_width=1, border_color=COLOR_BORDER,
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self.refresh_drives
        )
        btn_refresh.pack(side="left")

        self.drive_strip = ctk.CTkFrame(drive_section, height=82, fg_color="transparent")
        self.drive_strip.pack(fill="x", padx=12, pady=(0, 6))
        self.drive_strip.pack_propagate(False)
        self.render_drive_cards_recovery()

        # 2. بطاقة الإعدادات والامتدادات ومجلد الحفظ
        cfg_card = ctk.CTkFrame(
            parent, corner_radius=14, fg_color=COLOR_BG_CARD,
            border_width=1, border_color=COLOR_BORDER
        )
        cfg_card.pack(fill="x", pady=(0, 8))

        # صف مجلد الحفظ
        r_out = ctk.CTkFrame(cfg_card, fg_color="transparent")
        r_out.pack(fill="x", padx=16, pady=(10, 6))

        ctk.CTkLabel(
            r_out, text="مجلد الاسترجاع",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=COLOR_TEXT_MAIN
        ).pack(side="right", padx=(0, 8))

        self.entry_output = ctk.CTkEntry(
            r_out, corner_radius=9, height=33,
            fg_color=COLOR_BG_LIGHT, border_color=COLOR_BORDER,
            font=ctk.CTkFont(family="Segoe UI", size=12)
        )
        self.entry_output.pack(side="right", fill="x", expand=True, padx=8)
        default_dir = os.path.join(os.path.expanduser("~"), "Desktop", "Recovered_Files")
        self.entry_output.insert(0, default_dir)

        btn_open_dir = ctk.CTkButton(
            r_out, text="فتح المجلد", width=90, height=33, corner_radius=9,
            fg_color=COLOR_BG_LIGHT, hover_color=COLOR_BG_HOVER,
            text_color=COLOR_TEXT_MAIN, border_width=1, border_color=COLOR_BORDER,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            command=self.open_output_folder
        )
        btn_open_dir.pack(side="left", padx=(0, 6))

        btn_browse = ctk.CTkButton(
            r_out, text="استعراض", width=90, height=33, corner_radius=9,
            fg_color=COLOR_ACCENT_BTN, hover_color=COLOR_ACCENT_HOVER,
            text_color="#ffffff",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self.browse_output
        )
        btn_browse.pack(side="left", padx=(0, 6))

        # صف أزرار الفلترة السريعة + تخصيص الامتدادات
        r_ext = ctk.CTkFrame(cfg_card, fg_color="transparent")
        r_ext.pack(fill="x", padx=16, pady=(2, 6))

        ctk.CTkLabel(
            r_ext, text="أنواع الملفات",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=COLOR_TEXT_MAIN
        ).pack(side="right", padx=(0, 8))

        presets = [
            ("الكل", None),
            ("الصور", "الصور"),
            ("المستندات والأوفيس", "المستندات والأوفيس"),
            ("الفيديو والصوت", "الفيديو والصوت"),
        ]
        for label, cat_val in presets:
            pbtn = ctk.CTkButton(
                r_ext, text=label, height=28, corner_radius=14,
                fg_color=COLOR_ACCENT_BTN if cat_val is None else COLOR_BG_LIGHT,
                hover_color=COLOR_ACCENT_HOVER,
                text_color="#ffffff" if cat_val is None else COLOR_TEXT_MAIN,
                border_width=1, border_color=COLOR_BORDER,
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                command=lambda c=cat_val, l=label: self.apply_extension_preset(c, l)
            )
            pbtn.pack(side="right", padx=3)
            self.preset_buttons[label] = pbtn

        self.btn_select_ext = ctk.CTkButton(
            r_ext, text="تخصيص (17/17) ⚙", width=150, height=29, corner_radius=9,
            fg_color=COLOR_INDIGO, hover_color="#4f46e5",
            text_color="#ffffff",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self.open_ext_dialog
        )
        self.btn_select_ext.pack(side="left")

        # صف الحماية الأمنية المدمجة
        r_sec = ctk.CTkFrame(cfg_card, fg_color=COLOR_BG_LIGHT, corner_radius=10)
        r_sec.pack(fill="x", padx=16, pady=(2, 10))

        self.switch_scan = ctk.CTkSwitch(
            r_sec, text="فحص التهديدات والفيروسات بالذكاء الوقائي",
            corner_radius=10, progress_color=COLOR_GREEN,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=COLOR_TEXT_MAIN
        )
        self.switch_scan.pack(side="right", padx=14, pady=7)
        self.switch_scan.select()

        self.switch_quarantine = ctk.CTkSwitch(
            r_sec, text="عزل الملفات المشبوهة تلقائياً في الحجر",
            corner_radius=10, progress_color=COLOR_ROSE,
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=COLOR_TEXT_MAIN
        )
        self.switch_quarantine.pack(side="left", padx=14, pady=7)
        self.switch_quarantine.select()

        # 4. شريط أزرار التشغيل الرئيسية (يُثبّت في الأسفل أولاً لضمان عدم الاقتطاع أبداً)
        action_bar = ctk.CTkFrame(parent, fg_color="transparent")
        action_bar.pack(side="bottom", fill="x", pady=(6, 0))

        self.btn_start = ctk.CTkButton(
            action_bar, text="▶  بدء الفحص الذكي والاسترجاع", height=40, corner_radius=11,
            fg_color=COLOR_GREEN, hover_color=COLOR_GREEN_HOVER,
            text_color="#ffffff",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            command=self.start_recovery
        )
        self.btn_start.pack(side="right", fill="x", expand=True, padx=(6, 0))

        self.btn_stop = ctk.CTkButton(
            action_bar, text="■  إيقاف الفحص", width=170, height=40, corner_radius=11,
            fg_color=COLOR_ROSE, hover_color=COLOR_ROSE_HOVER, state="disabled",
            text_color="#ffffff",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            command=self.stop_recovery
        )
        self.btn_stop.pack(side="left", padx=(0, 6))

        # 3. لوحة القياس الحي والنشاط المباشر (Telemetry Hero + Live Feed)
        hero = ctk.CTkFrame(parent, fg_color="transparent")
        hero.pack(fill="both", expand=True)

        # البطاقة اليمنى: الحلقة الديناميكية ومؤشرات السرعة والمرحلة
        telemetry_card = ctk.CTkFrame(
            hero, width=285, corner_radius=14, fg_color=COLOR_BG_CARD,
            border_width=1, border_color=COLOR_BORDER
        )
        telemetry_card.pack(side="right", fill="y", padx=(10, 0))
        telemetry_card.pack_propagate(False)

        self.lbl_phase_badge = ctk.CTkLabel(
            telemetry_card, text="جاهز للفحص الذكي",
            corner_radius=12, height=26,
            fg_color=COLOR_BG_LIGHT, text_color=COLOR_ACCENT_BLUE,
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold")
        )
        self.lbl_phase_badge.pack(pady=(12, 4), padx=16)

        self.scan_ring = ScanRingCanvas(telemetry_card, size=124)
        self.scan_ring.pack(pady=4)

        self.progress_bar = ctk.CTkProgressBar(
            telemetry_card, corner_radius=6, height=8,
            progress_color=COLOR_ACCENT_BTN, fg_color=COLOR_BG_LIGHT
        )
        self.progress_bar.pack(fill="x", padx=20, pady=(6, 6))
        self.progress_bar.set(0)

        stats_row = ctk.CTkFrame(telemetry_card, fg_color=COLOR_BG_LIGHT, corner_radius=10)
        stats_row.pack(fill="x", padx=16, pady=(2, 10))

        self.lbl_speed = ctk.CTkLabel(
            stats_row, text="السرعة: 0.0 م.ب/ث",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=COLOR_TEXT_MUTED
        )
        self.lbl_speed.pack(side="right", padx=10, pady=6)

        self.lbl_timer = ctk.CTkLabel(
            stats_row, text="الوقت: 00:00",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=COLOR_TEXT_MUTED
        )
        self.lbl_timer.pack(side="left", padx=10, pady=6)

        # الجهة اليسرى: بطاقات الأرقام الحية + أحدث الملفات المكتشفة
        right_col = ctk.CTkFrame(hero, fg_color="transparent")
        right_col.pack(side="left", fill="both", expand=True)

        kpi_row = ctk.CTkFrame(right_col, fg_color="transparent")
        kpi_row.pack(fill="x", pady=(0, 8))
        kpi_row.grid_columnconfigure((0, 1, 2), weight=1, uniform="kpi")

        self.card_thr = self.create_metric_card(kpi_row, "تهديدات محظورة", "0", COLOR_ROSE, col=0)
        self.card_rec = self.create_metric_card(kpi_row, "الملفات المكتشفة", "0", COLOR_GREEN, col=1)
        self.card_mb = self.create_metric_card(kpi_row, "البيانات المفحوصة", "0 MB", COLOR_ACCENT_BLUE, col=2)

        feed_card = ctk.CTkFrame(
            right_col, corner_radius=14, fg_color=COLOR_BG_CARD,
            border_width=1, border_color=COLOR_BORDER
        )
        feed_card.pack(fill="both", expand=True)

        feed_hdr = ctk.CTkFrame(feed_card, fg_color="transparent")
        feed_hdr.pack(fill="x", padx=14, pady=(8, 2))

        ctk.CTkLabel(
            feed_hdr, text="النشاط المباشر وأحدث الملفات المكتشفة",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=COLOR_TEXT_MAIN
        ).pack(side="right")

        ctk.CTkButton(
            feed_hdr, text="عرض كافة النتائج ←", width=130, height=26, corner_radius=8,
            fg_color="transparent", hover_color=COLOR_BG_LIGHT,
            text_color=COLOR_ACCENT_BLUE,
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            command=lambda: self.switch_page("results")
        ).pack(side="left")

        self.recent_feed_frame = ctk.CTkScrollableFrame(feed_card, fg_color="transparent")
        self.recent_feed_frame.pack(fill="both", expand=True, padx=10, pady=(0, 6))

        self.lbl_empty_feed = ctk.CTkLabel(
            self.recent_feed_frame,
            text="اختر وحدة التخزين واضغط على بدء الفحص لعرض الملفات المكتشفة هنا لحظة بلحظة",
            font=ctk.CTkFont(family="Segoe UI", size=12),
            text_color=COLOR_TEXT_MUTED
        )
        self.lbl_empty_feed.pack(pady=30)

    def create_metric_card(self, parent, title, val, color, col=0):
        card = ctk.CTkFrame(
            parent, corner_radius=12, fg_color=COLOR_BG_CARD,
            border_width=1, border_color=COLOR_BORDER
        )
        card.grid(row=0, column=col, sticky="ew", padx=4)

        top_bar = ctk.CTkFrame(card, height=4, corner_radius=2, fg_color=color)
        top_bar.pack(fill="x", padx=14, pady=(9, 3))

        ctk.CTkLabel(
            card, text=title,
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=COLOR_TEXT_MUTED
        ).pack(pady=(2, 0))

        lbl_v = ctk.CTkLabel(
            card, text=val,
            font=ctk.CTkFont(family="Segoe UI", size=21, weight="bold"),
            text_color=color
        )
        lbl_v.pack(pady=(0, 9))
        return lbl_v

    def render_drive_cards_recovery(self):
        for w in self.drive_strip.winfo_children():
            w.destroy()
        self.drive_cards_recovery.clear()

        for d in self.drives_info[:5]:
            letter = d["letter"]
            is_sel = (letter == self.selected_drive)
            card = ctk.CTkFrame(
                self.drive_strip, width=192, height=76, corner_radius=12,
                fg_color=COLOR_SELECTED_BG if is_sel else COLOR_BG_LIGHT,
                border_width=2 if is_sel else 1,
                border_color=COLOR_SELECTED_BORDER if is_sel else COLOR_BORDER,
                cursor="hand2"
            )
            card.pack(side="right", padx=5, pady=2)
            card.pack_propagate(False)

            top = ctk.CTkFrame(card, fg_color="transparent")
            top.pack(fill="x", padx=10, pady=(8, 2))

            badge_col = COLOR_INDIGO if d["type_code"] == 2 else COLOR_ACCENT_BTN
            ctk.CTkLabel(
                top, text=letter, width=34, height=22, corner_radius=6,
                fg_color=badge_col, text_color="#ffffff",
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold")
            ).pack(side="right")

            ctk.CTkLabel(
                top, text=f"{d['fs']} • {d['type_badge']}",
                font=ctk.CTkFont(family="Segoe UI", size=10, weight="bold"),
                text_color=COLOR_TEXT_MUTED
            ).pack(side="left")

            lbl_name = ctk.CTkLabel(
                card, text=f"{d['label'][:15]}  ({format_bytes_human(d['total_bytes'])})",
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                text_color=COLOR_TEXT_MAIN, anchor="e"
            )
            lbl_name.pack(fill="x", padx=10, pady=(2, 4))

            bar = ctk.CTkProgressBar(card, height=5, corner_radius=3, progress_color=badge_col)
            bar.pack(fill="x", padx=10, pady=(0, 6))
            bar.set(d["used_ratio"])

            for widget in (card, top, lbl_name, bar):
                widget.bind("<Button-1>", lambda _e, drv=letter: self.select_recovery_drive(drv))

            self.drive_cards_recovery[letter] = card

    def select_recovery_drive(self, drive_letter):
        if self.is_scanning:
            return
        self.selected_drive = drive_letter
        for ltr, card in self.drive_cards_recovery.items():
            is_sel = (ltr == drive_letter)
            card.configure(
                fg_color=COLOR_SELECTED_BG if is_sel else COLOR_BG_LIGHT,
                border_width=2 if is_sel else 1,
                border_color=COLOR_SELECTED_BORDER if is_sel else COLOR_BORDER
            )

    def apply_extension_preset(self, cat_val, active_label):
        for k, info in ALL_EXTENSIONS.items():
            self.active_extensions[k] = True if cat_val is None else (info["cat"] == cat_val)

        for lbl, btn in self.preset_buttons.items():
            if lbl == active_label:
                btn.configure(fg_color=COLOR_ACCENT_BTN, text_color="#ffffff")
            else:
                btn.configure(fg_color=COLOR_BG_LIGHT, text_color=COLOR_TEXT_MAIN)
        self.update_ext_button_count()

    def update_ext_button_count(self):
        active_cnt = sum(1 for v in self.active_extensions.values() if v)
        total_cnt = len(self.active_extensions)
        self.btn_select_ext.configure(text=f"تخصيص ({active_cnt}/{total_cnt}) ⚙")

    def open_output_folder(self):
        path = self.entry_output.get().strip()
        if path:
            os.makedirs(path, exist_ok=True)
            try:
                os.startfile(path)
            except Exception:
                pass

    def build_results_page(self, parent):
        top_card = ctk.CTkFrame(
            parent, corner_radius=14, fg_color=COLOR_BG_CARD,
            border_width=1, border_color=COLOR_BORDER
        )
        top_card.pack(fill="x", pady=(0, 8))

        r1 = ctk.CTkFrame(top_card, fg_color="transparent")
        r1.pack(fill="x", padx=16, pady=(10, 6))

        ctk.CTkLabel(
            r1, text="مستكشف الملفات المكتشفة والاسترجاع الانتقائي",
            font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"),
            text_color=COLOR_TEXT_MAIN
        ).pack(side="right")

        ctk.CTkButton(
            r1, text="فتح مجلد النتائج", width=125, height=32, corner_radius=9,
            fg_color=COLOR_ACCENT_BTN, hover_color=COLOR_ACCENT_HOVER, text_color="#ffffff",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self.open_output_folder
        ).pack(side="left")

        self.entry_search_res = ctk.CTkEntry(
            r1, width=200, height=32, corner_radius=9, justify="right",
            fg_color=COLOR_BG_LIGHT, border_color=COLOR_BORDER
        )
        self.entry_search_res.pack(side="left", padx=(10, 6))
        self.entry_search_res.bind("<KeyRelease>", lambda _e: self.render_results_list())

        ctk.CTkLabel(
            r1, text="بحث",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=COLOR_TEXT_MUTED
        ).pack(side="left", padx=(4, 2))

        r2 = ctk.CTkFrame(top_card, fg_color="transparent")
        r2.pack(fill="x", padx=16, pady=(0, 8))

        self.res_filter_btns = {}
        cats = ["الكل", "الصور", "المستندات والأوفيس", "الفيديو والصوت", "حجر أمني"]
        for c in cats:
            b = ctk.CTkButton(
                r2, text=c, height=28, corner_radius=14,
                fg_color=COLOR_ACCENT_BTN if c == "الكل" else COLOR_BG_LIGHT,
                hover_color=COLOR_ACCENT_HOVER,
                text_color="#ffffff" if c == "الكل" else COLOR_TEXT_MAIN,
                border_width=1, border_color=COLOR_BORDER,
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                command=lambda cat=c: self.set_results_filter(cat)
            )
            b.pack(side="right", padx=4)
            self.res_filter_btns[c] = b

        # شريط التحديد والاسترجاع الانتقائي
        r3 = ctk.CTkFrame(top_card, fg_color=COLOR_BG_LIGHT, corner_radius=10)
        r3.pack(fill="x", padx=16, pady=(0, 10))

        ctk.CTkButton(
            r3, text="تحديد الكل", width=95, height=30, corner_radius=8,
            fg_color=COLOR_BG_CARD, hover_color=COLOR_BG_HOVER,
            text_color=COLOR_ACCENT_BLUE, border_width=1, border_color=COLOR_BORDER,
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            command=self.select_all_results
        ).pack(side="right", padx=(10, 6), pady=7)

        ctk.CTkButton(
            r3, text="إلغاء التحديد", width=95, height=30, corner_radius=8,
            fg_color=COLOR_BG_CARD, hover_color=COLOR_BG_HOVER,
            text_color=COLOR_TEXT_MUTED, border_width=1, border_color=COLOR_BORDER,
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            command=self.deselect_all_results
        ).pack(side="right", padx=4, pady=7)

        self.lbl_sel_summary = ctk.CTkLabel(
            r3, text="المحدد: 0 ملف (0 B)",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=COLOR_TEXT_MAIN
        )
        self.lbl_sel_summary.pack(side="right", padx=14, pady=7)

        self.btn_recover_selected = ctk.CTkButton(
            r3, text="استرجاع الملفات المحددة (0)", width=210, height=34, corner_radius=9,
            fg_color=COLOR_GREEN, hover_color=COLOR_GREEN_HOVER,
            text_color="#ffffff", state="disabled",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            command=self.start_selective_recovery
        )
        self.btn_recover_selected.pack(side="left", padx=10, pady=6)

        self.results_scroll = ctk.CTkScrollableFrame(
            parent, corner_radius=14, fg_color=COLOR_BG_CARD,
            border_width=1, border_color=COLOR_BORDER
        )
        self.results_scroll.pack(fill="both", expand=True)

    def set_results_filter(self, cat):
        self.results_filter_cat = cat
        for c, b in self.res_filter_btns.items():
            if c == cat:
                b.configure(fg_color=COLOR_ACCENT_BTN, text_color="#ffffff")
            else:
                b.configure(fg_color=COLOR_BG_LIGHT, text_color=COLOR_TEXT_MAIN)
        self.render_results_list()

    def _get_filtered_items(self):
        query = self.entry_search_res.get().strip().lower() if hasattr(self, "entry_search_res") else ""
        filtered = []
        for itm in reversed(self.recovered_items):
            if self.results_filter_cat != "الكل" and itm["cat"] != self.results_filter_cat:
                continue
            if query and query not in itm["name"].lower():
                continue
            filtered.append(itm)
        return filtered

    def select_all_results(self):
        for itm in self._get_filtered_items():
            itm["selected"] = True
        self.render_results_list()
        self.update_selection_summary()

    def deselect_all_results(self):
        for itm in self.recovered_items:
            itm["selected"] = False
        self.render_results_list()
        self.update_selection_summary()

    def toggle_item_selected(self, itm, var):
        itm["selected"] = bool(var.get())
        self.update_selection_summary()

    def update_selection_summary(self):
        sel_items = [i for i in self.recovered_items if i.get("selected")]
        cnt = len(sel_items)
        tot_sz = sum(i.get("size", 0) for i in sel_items)
        if hasattr(self, "lbl_sel_summary"):
            self.lbl_sel_summary.configure(text=f"المحدد: {cnt} ملف ({format_bytes_human(tot_sz)})")
        if hasattr(self, "btn_recover_selected"):
            can_run = cnt > 0 and not self.is_scanning and not getattr(self, "is_extracting", False)
            self.btn_recover_selected.configure(
                text=f"استرجاع الملفات المحددة ({cnt})",
                state="normal" if can_run else "disabled"
            )

    def _ext_category_and_color(self, filename, is_threat=False):
        if is_threat:
            return "حجر أمني", COLOR_ROSE
        ext = os.path.splitext(filename)[1].lstrip(".").lower()
        if ext in ("jpg", "jpeg", "png", "gif", "bmp", "webp"):
            return "الصور", "#8b5cf6"
        if ext in ("mp4", "mkv", "avi", "mp3", "wav"):
            return "الفيديو والصوت", "#0ea5e9"
        return "المستندات والأوفيس", "#10b981"

    def render_results_list(self):
        for w in self.results_scroll.winfo_children():
            w.destroy()

        filtered = self._get_filtered_items()
        if not filtered:
            ctk.CTkLabel(
                self.results_scroll,
                text="لا توجد ملفات مطابقة للعرض حالياً",
                font=ctk.CTkFont(family="Segoe UI", size=13),
                text_color=COLOR_TEXT_MUTED
            ).pack(pady=60)
            self.update_selection_summary()
            return

        for itm in filtered[:200]:
            row = ctk.CTkFrame(
                self.results_scroll, corner_radius=10, fg_color=COLOR_BG_LIGHT,
                border_width=1, border_color=COLOR_BORDER, height=48
            )
            row.pack(fill="x", padx=8, pady=4)
            row.pack_propagate(False)

            var = tk.BooleanVar(value=bool(itm.get("selected", False)))
            chk = ctk.CTkCheckBox(
                row, text="", variable=var, width=26, checkbox_width=20, checkbox_height=20,
                corner_radius=5, fg_color=COLOR_GREEN, hover_color=COLOR_GREEN_HOVER,
                command=lambda item=itm, v=var: self.toggle_item_selected(item, v)
            )
            chk.pack(side="right", padx=(4, 10))

            ext_txt = os.path.splitext(itm["name"])[1].lstrip(".").upper()[:5] or "FILE"
            ctk.CTkLabel(
                row, text=ext_txt, width=52, height=26, corner_radius=7,
                fg_color=itm["color"], text_color="#ffffff",
                font=ctk.CTkFont(family="Segoe UI", size=10, weight="bold")
            ).pack(side="right", padx=(6, 6))

            ctk.CTkLabel(
                row, text=itm["name"], anchor="e",
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
                text_color=COLOR_TEXT_MAIN
            ).pack(side="right", fill="x", expand=True, padx=6)

            has_file = bool(itm.get("path") and os.path.exists(itm["path"]))
            ctk.CTkButton(
                row, text="عرض بالمجلد", width=92, height=28, corner_radius=7,
                fg_color=COLOR_BG_CARD, hover_color=COLOR_BG_HOVER,
                text_color=COLOR_ACCENT_BLUE if has_file else COLOR_TEXT_MUTED,
                border_width=1, border_color=COLOR_BORDER,
                state="normal" if has_file else "disabled",
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                command=lambda p=itm.get("path", ""): self.reveal_file_in_explorer(p)
            ).pack(side="left", padx=(10, 6))

            status_txt = itm.get("status") or itm["source"]
            status_col = COLOR_GREEN if itm.get("status") == "✓ مسترجع" else (
                COLOR_ROSE if itm.get("is_threat") else COLOR_TEXT_MUTED
            )
            ctk.CTkLabel(
                row, text=status_txt, width=82, height=22, corner_radius=6,
                fg_color=COLOR_BG_CARD, text_color=status_col,
                font=ctk.CTkFont(family="Segoe UI", size=10, weight="bold")
            ).pack(side="left", padx=6)

            ctk.CTkLabel(
                row, text=format_bytes_human(itm["size"]), width=76,
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                text_color=COLOR_TEXT_MAIN
            ).pack(side="left", padx=6)

        self.update_selection_summary()

    def start_selective_recovery(self):
        if self.is_scanning or getattr(self, "is_extracting", False):
            return
        selected_items = [i for i in self.recovered_items if i.get("selected")]
        if not selected_items:
            messagebox.showwarning("تنبيه", "يرجى تحديد ملف واحد على الأقل للاسترجاع.")
            return

        output_dir = self.entry_output.get().strip()
        if not output_dir:
            messagebox.showerror("خطأ", "يرجى تحديد مجلد حفظ الملفات.")
            return

        drive = selected_items[0].get("raw_device", "").replace("\\\\.\\", "")
        if drive and output_dir.upper().startswith(drive.upper()):
            messagebox.showwarning(
                "تحذير أمان القرص",
                "لا تقم بحفظ الملفات المسترجعة على نفس القرص المفحوص لتفادي تدمير البيانات المحذوفة!"
            )
            return

        os.makedirs(output_dir, exist_ok=True)
        if self.switch_quarantine.get():
            os.makedirs(os.path.join(output_dir, "Quarantine_Threats"), exist_ok=True)

        self.is_extracting = True
        self.btn_recover_selected.configure(state="disabled", text="جاري الاسترجاع...")
        self.btn_start.configure(state="disabled")
        self.set_scan_phase("جاري استرجاع الملفات المحددة", True)

        thread = threading.Thread(
            target=self.run_selective_recovery_worker,
            args=(selected_items, output_dir),
            daemon=True
        )
        thread.start()

    def run_selective_recovery_worker(self, selected_items, output_dir):
        os.makedirs(output_dir, exist_ok=True)
        recovered_ok = 0
        threat_count = 0
        scan_threats = (self.switch_scan.get() == 1)
        quarantine_threats = (self.switch_quarantine.get() == 1)
        total = len(selected_items)

        self.log(f"📦 بدء استرجاع {total} ملف محدد إلى المجلد: {output_dir}")

        # فتح كل جهاز مرة واحدة أو حسب الحاجة
        opened_disks = {}
        try:
            for idx, itm in enumerate(selected_items, 1):
                raw_dev = itm["raw_device"]
                if raw_dev not in opened_disks:
                    opened_disks[raw_dev] = open(raw_dev, "rb")
                disk = opened_disks[raw_dev]

                clean_name = itm["name"]
                base_n, ext_n = os.path.splitext(clean_name)
                cand_name = clean_name
                k = 1
                while os.path.exists(os.path.join(output_dir, cand_name)):
                    cand_name = f"{base_n}_{k}{ext_n}"
                    k += 1

                out_file_path = os.path.join(output_dir, cand_name)
                written = stream_file_from_disk(disk, itm["offset"], itm["size"], out_file_path)

                if written > 0:
                    is_threat = False
                    threat_reason = ""
                    if scan_threats:
                        with open(out_file_path, "rb") as rf:
                            sample_bytes = rf.read(64 * 1024)
                        is_threat, threat_reason = self.security.inspect_file(out_file_path, sample_bytes)

                    if is_threat:
                        threat_count += 1
                        self.ui_call(self.card_thr.configure, text=str(threat_count))
                        self.log(f"⚠️ تحذير أمني: رصد تهديد في ({cand_name})! السبب: {threat_reason}")
                        if quarantine_threats:
                            q_dir = os.path.join(output_dir, "Quarantine_Threats")
                            os.makedirs(q_dir, exist_ok=True)
                            q_path = os.path.join(q_dir, f"QUARANTINED_{cand_name}.danger")
                            try:
                                os.replace(out_file_path, q_path)
                            except Exception:
                                pass
                            itm["path"] = q_path
                            itm["status"] = "حجر أمني"
                            itm["cat"] = "حجر أمني"
                            itm["color"] = COLOR_ROSE
                            itm["is_threat"] = True
                            itm["selected"] = False
                            self.log(f"🔒 تم عزل الملف في الحجر: {cand_name}")
                            self.ui_call(self.progress_bar.set, idx / total)
                            continue

                    recovered_ok += 1
                    itm["path"] = out_file_path
                    itm["status"] = "✓ مسترجع"
                    itm["selected"] = False
                    self.log(f"✓ تم استرجاع [{itm['source']}]: {cand_name} ({format_bytes_human(written)})")
                else:
                    itm["status"] = "فشل"
                    self.log(f"❌ تعذر استرجاع: {clean_name}")

                self.ui_call(self.progress_bar.set, idx / total)
        except PermissionError:
            self.log("❌ تم رفض الوصول المباشر للقرص. يجب تشغيل البرنامج كمسؤول!")
        except Exception as e:
            self.log(f"❌ خطأ أثناء الاسترجاع الانتقائي: {e}")
        finally:
            for d in opened_disks.values():
                try:
                    d.close()
                except Exception:
                    pass

        self.ui_call(self.finish_selective_recovery, recovered_ok, threat_count, output_dir)

    def finish_selective_recovery(self, recovered_ok, threat_count, output_dir):
        self.is_extracting = False
        self.scan_ring.set_progress(1.0, complete=True)
        self.lbl_phase_badge.configure(text="اكتمل استرجاع الملفات المحددة")
        self.btn_start.configure(state="normal")
        self.render_results_list()
        self.update_selection_summary()
        self.log(f"--- انتهى الاسترجاع الانتقائي | المسترجعة: {recovered_ok} | المحظورة: {threat_count} ---")
        messagebox.showinfo(
            "اكتمل الاسترجاع",
            f"تم استرجاع {recovered_ok} ملف بنجاح إلى:\n{output_dir}\n\nالتهديدات المحجوبة: {threat_count}"
        )

    def reveal_file_in_explorer(self, file_path):
        try:
            if os.path.exists(file_path):
                subprocess.Popen(["explorer", "/select,", os.path.normpath(file_path)])
            else:
                self.open_output_folder()
        except Exception:
            pass

    def build_logs_page(self, parent):
        hdr = ctk.CTkFrame(
            parent, corner_radius=14, fg_color=COLOR_BG_CARD,
            border_width=1, border_color=COLOR_BORDER
        )
        hdr.pack(fill="x", pady=(0, 10))

        ctk.CTkLabel(
            hdr, text="سجل العمليات الجنائية المفصل",
            font=ctk.CTkFont(family="Segoe UI", size=15, weight="bold"),
            text_color=COLOR_TEXT_MAIN
        ).pack(side="right", padx=16, pady=12)

        ctk.CTkButton(
            hdr, text="مسح السجل", width=100, height=30, corner_radius=8,
            fg_color=COLOR_BG_LIGHT, hover_color=COLOR_BG_HOVER,
            text_color=COLOR_TEXT_MAIN, border_width=1, border_color=COLOR_BORDER,
            command=lambda: self.log_textbox.delete("1.0", "end")
        ).pack(side="left", padx=14, pady=12)

        self.log_textbox = ctk.CTkTextbox(
            parent, corner_radius=14, fg_color=COLOR_LOG_BOX, text_color=COLOR_TEXT_MAIN,
            border_width=1, border_color=COLOR_BORDER,
            font=ctk.CTkFont(family="Consolas", size=12)
        )
        self.log_textbox.pack(fill="both", expand=True)

    def build_wipe_tab(self, parent):
        warn_box = ctk.CTkFrame(
            parent, corner_radius=14, fg_color=COLOR_WARN_BG,
            border_width=1, border_color=COLOR_WARN_BORDER
        )
        warn_box.pack(fill="x", pady=(0, 10))

        ctk.CTkLabel(
            warn_box, text="تحذير حاسم: التهيئة الآمنة والتطهير النهائي للبيانات",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            text_color=COLOR_WARN_TITLE, anchor="e"
        ).pack(fill="x", padx=18, pady=(10, 2))

        ctk.CTkLabel(
            warn_box,
            text="تقوم هذه الأداة بالكتابة فوق كافة قطاعات وحدة التخزين بأصفار كاملة أو بيانات عشوائية\nبحيث يستحيل استرجاع أي ملف نهائياً بواسطة أي برنامج",
            font=ctk.CTkFont(family="Segoe UI", size=12), text_color=COLOR_WARN_TEXT,
            anchor="e", justify="right"
        ).pack(fill="x", padx=18, pady=(0, 10))

        card_wipe = ctk.CTkFrame(
            parent, corner_radius=14, fg_color=COLOR_BG_CARD,
            border_width=1, border_color=COLOR_BORDER
        )
        card_wipe.pack(fill="x", pady=(0, 10))

        w_hdr = ctk.CTkFrame(card_wipe, fg_color="transparent")
        w_hdr.pack(fill="x", padx=16, pady=(10, 4))

        ctk.CTkLabel(
            w_hdr, text="اختر القرص المراد مسحه نهائياً (قرص النظام محمي تلقائياً)",
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"),
            text_color=COLOR_TEXT_MAIN
        ).pack(side="right")

        self.wipe_drive_strip = ctk.CTkFrame(card_wipe, height=86, fg_color="transparent")
        self.wipe_drive_strip.pack(fill="x", padx=12, pady=(0, 6))
        self.wipe_drive_strip.pack_propagate(False)
        self.render_drive_cards_wipe()

        w_row2 = ctk.CTkFrame(card_wipe, fg_color=COLOR_BG_LIGHT, corner_radius=10)
        w_row2.pack(fill="x", padx=16, pady=(2, 8))

        ctk.CTkLabel(
            w_row2, text="أسلوب التدمير",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=COLOR_TEXT_MAIN
        ).pack(side="right", padx=14, pady=9)

        self.wipe_method = tk.StringVar(value="zero")
        ctk.CTkRadioButton(
            w_row2, text="تصفير كامل (Zero-Fill) - سريع",
            variable=self.wipe_method, value="zero",
            font=ctk.CTkFont(family="Segoe UI", size=12), text_color=COLOR_TEXT_MAIN
        ).pack(side="right", padx=14, pady=9)

        ctk.CTkRadioButton(
            w_row2, text="بيانات عشوائية ثم أصفار (DoD Sanitize) - جنائي",
            variable=self.wipe_method, value="random",
            font=ctk.CTkFont(family="Segoe UI", size=12), text_color=COLOR_TEXT_MAIN
        ).pack(side="right", padx=14, pady=9)

        w_row3 = ctk.CTkFrame(card_wipe, fg_color="transparent")
        w_row3.pack(fill="x", padx=16, pady=(2, 10))

        ctk.CTkLabel(
            w_row3, text="للتأكيد النهائي اكتب حرف القرص المراد تدميره (مثلاً F)",
            font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold"),
            text_color=COLOR_ROSE
        ).pack(side="right", padx=(0, 10))

        self.entry_confirm_drive = ctk.CTkEntry(
            w_row3, width=90, height=32, corner_radius=8,
            fg_color=COLOR_BG_LIGHT, border_color=COLOR_BORDER,
            font=ctk.CTkFont(family="Segoe UI", size=13, weight="bold"), justify="center"
        )
        self.entry_confirm_drive.pack(side="right")

        f_wbtns = ctk.CTkFrame(parent, fg_color="transparent")
        f_wbtns.pack(side="bottom", fill="x", pady=(6, 0))

        self.btn_start_wipe = ctk.CTkButton(
            f_wbtns, text="بدء التهيئة الآمنة والمسح النهائي", height=40, corner_radius=11,
            fg_color=COLOR_ROSE, hover_color=COLOR_ROSE_HOVER, text_color="#ffffff",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            command=self.start_secure_wipe
        )
        self.btn_start_wipe.pack(side="right", fill="x", expand=True, padx=(6, 0))

        self.btn_stop_wipe = ctk.CTkButton(
            f_wbtns, text="■  إلغاء المسح", width=170, height=40, corner_radius=11,
            fg_color=COLOR_ACCENT_BTN, hover_color=COLOR_ACCENT_HOVER,
            text_color="#ffffff", text_color_disabled="#94a3b8", state="disabled",
            font=ctk.CTkFont(family="Segoe UI", size=14, weight="bold"),
            command=self.stop_secure_wipe
        )
        self.btn_stop_wipe.pack(side="left", padx=(0, 6))

        self.wipe_progress = ctk.CTkProgressBar(
            parent, corner_radius=6, height=10,
            progress_color=COLOR_ROSE, fg_color=COLOR_BG_CARD
        )
        self.wipe_progress.pack(fill="x", pady=(0, 8))
        self.wipe_progress.set(0)

        self.wipe_log_box = ctk.CTkTextbox(
            parent, corner_radius=12, fg_color=COLOR_LOG_BOX, text_color=COLOR_TEXT_MAIN,
            border_width=1, border_color=COLOR_BORDER,
            font=ctk.CTkFont(family="Consolas", size=11)
        )
        self.wipe_log_box.pack(fill="both", expand=True)

    def render_drive_cards_wipe(self):
        for w in self.wipe_drive_strip.winfo_children():
            w.destroy()
        self.drive_cards_wipe.clear()

        candidates = [d for d in self.drives_info if not d["is_system"]]
        if not candidates:
            ctk.CTkLabel(
                self.wipe_drive_strip,
                text="لا توجد أقراص ثانوية متاحة للمسح حالياً",
                font=ctk.CTkFont(family="Segoe UI", size=12),
                text_color=COLOR_TEXT_MUTED
            ).pack(pady=24, padx=20)
            return

        for d in candidates:
            letter = d["letter"]
            is_sel = (letter == self.selected_wipe_drive)
            card = ctk.CTkFrame(
                self.wipe_drive_strip, width=200, height=78, corner_radius=12,
                fg_color=("#fff1f2", "#3a1520") if is_sel else COLOR_BG_LIGHT,
                border_width=2 if is_sel else 1,
                border_color=COLOR_ROSE if is_sel else COLOR_BORDER,
                cursor="hand2"
            )
            card.pack(side="right", padx=5, pady=4)
            card.pack_propagate(False)

            top = ctk.CTkFrame(card, fg_color="transparent")
            top.pack(fill="x", padx=10, pady=(8, 2))

            ctk.CTkLabel(
                top, text=letter, width=34, height=22, corner_radius=6,
                fg_color=COLOR_ROSE, text_color="#ffffff",
                font=ctk.CTkFont(family="Segoe UI", size=12, weight="bold")
            ).pack(side="right")

            ctk.CTkLabel(
                top, text=f"{d['fs']} • {d['type_badge']}",
                font=ctk.CTkFont(family="Segoe UI", size=10, weight="bold"),
                text_color=COLOR_TEXT_MUTED
            ).pack(side="left")

            lbl_n = ctk.CTkLabel(
                card, text=f"{d['label'][:15]}  ({format_bytes_human(d['total_bytes'])})",
                font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
                text_color=COLOR_TEXT_MAIN, anchor="e"
            )
            lbl_n.pack(fill="x", padx=10, pady=(4, 6))

            for w in (card, top, lbl_n):
                w.bind("<Button-1>", lambda _e, drv=letter: self.select_wipe_drive(drv))

            self.drive_cards_wipe[letter] = card

    def select_wipe_drive(self, drive_letter):
        if self.is_wiping:
            return
        self.selected_wipe_drive = drive_letter
        for ltr, card in self.drive_cards_wipe.items():
            is_sel = (ltr == drive_letter)
            card.configure(
                fg_color=("#fff1f2", "#3a1520") if is_sel else COLOR_BG_LIGHT,
                border_width=2 if is_sel else 1,
                border_color=COLOR_ROSE if is_sel else COLOR_BORDER
            )

    def open_ext_dialog(self):
        ModernExtensionDialog(self, self.active_extensions, on_apply=self.update_ext_button_count)

    def refresh_drives(self):
        self.drives_info = get_drive_details()
        non_sys = [d["letter"] for d in self.drives_info if not d["is_system"]]
        all_letters = [d["letter"] for d in self.drives_info]
        if self.selected_drive not in all_letters:
            self.selected_drive = non_sys[-1] if non_sys else (all_letters[0] if all_letters else "")
        if self.selected_wipe_drive not in non_sys:
            self.selected_wipe_drive = non_sys[0] if non_sys else ""
        self.render_drive_cards_recovery()
        self.render_drive_cards_wipe()

    def browse_output(self):
        folder = filedialog.askdirectory(title="اختر مجلد الحفظ")
        if folder:
            self.entry_output.delete(0, "end")
            self.entry_output.insert(0, folder)

    def poll_queue(self):
        try:
            while True:
                item = self.msg_queue.get_nowait()
                mtype, val = item
                if mtype == 'log':
                    try:
                        self.log_textbox.insert("end", val + "\n")
                        self.log_textbox.see("end")
                    except Exception:
                        pass
                elif mtype == 'log_wipe':
                    try:
                        self.wipe_log_box.insert("end", val + "\n")
                        self.wipe_log_box.see("end")
                    except Exception:
                        pass
                elif mtype == 'call':
                    fn, args, kwargs = val
                    try:
                        fn(*args, **kwargs)
                    except Exception:
                        pass
        except queue.Empty:
            pass
        if self.is_scanning and self.scan_start_time > 0:
            elapsed = int(time.time() - self.scan_start_time)
            mins, secs = divmod(elapsed, 60)
            self.lbl_timer.configure(text=f"الوقت: {mins:02d}:{secs:02d}")
        self.after(50, self.poll_queue)

    def ui_call(self, fn, *args, **kwargs):
        self.msg_queue.put(('call', (fn, args, kwargs)))

    def log(self, text):
        self.msg_queue.put(('log', text))

    def log_wipe(self, text):
        self.msg_queue.put(('log_wipe', text))

    def set_scan_phase(self, text, indeterminate=False):
        self.lbl_phase_badge.configure(text=text)
        self.scan_ring.set_indeterminate(indeterminate)

    def update_scan_telemetry(self, scanned_bytes, total_bytes):
        mb_scanned = scanned_bytes // (1024 * 1024)
        self.card_mb.configure(text=f"{mb_scanned:,} MB")
        elapsed = max(0.2, time.time() - self.scan_start_time)
        speed = (scanned_bytes / (1024 * 1024)) / elapsed
        self.lbl_speed.configure(text=f"السرعة: {speed:.1f} م.ب/ث")
        if total_bytes > 0:
            prog = min(1.0, scanned_bytes / total_bytes)
            self.progress_bar.set(prog)
            self.scan_ring.set_progress(prog, complete=False)

    def on_file_found(self, name, raw_device, offset, size_bytes, source_tag, is_threat=False):
        cat, color = self._ext_category_and_color(name, is_threat=is_threat)
        itm = {
            "name": name,
            "raw_device": raw_device,
            "offset": offset,
            "size": size_bytes,
            "source": source_tag,
            "status": source_tag,
            "path": "",
            "cat": cat,
            "color": color,
            "is_threat": is_threat,
            "selected": False
        }
        self.recovered_items.append(itm)
        if hasattr(self, "lbl_results_badge"):
            self.lbl_results_badge.configure(text=str(len(self.recovered_items)))

        # تحديث شريط أحدث الملفات الحية على الصفحة الرئيسية
        if hasattr(self, "lbl_empty_feed") and self.lbl_empty_feed.winfo_exists():
            self.lbl_empty_feed.destroy()

        children = self.recent_feed_frame.winfo_children()
        if len(children) >= 6:
            children[0].destroy()

        row = ctk.CTkFrame(
            self.recent_feed_frame, corner_radius=9, fg_color=COLOR_BG_LIGHT,
            border_width=1, border_color=COLOR_BORDER, height=38
        )
        row.pack(fill="x", pady=3)
        row.pack_propagate(False)

        ext_txt = os.path.splitext(name)[1].lstrip(".").upper()[:5] or "FILE"
        ctk.CTkLabel(
            row, text=ext_txt, width=48, height=22, corner_radius=6,
            fg_color=color, text_color="#ffffff",
            font=ctk.CTkFont(family="Segoe UI", size=9, weight="bold")
        ).pack(side="right", padx=(6, 10))

        ctk.CTkLabel(
            row, text=name, anchor="e",
            font=ctk.CTkFont(family="Segoe UI", size=11, weight="bold"),
            text_color=COLOR_TEXT_MAIN
        ).pack(side="right", fill="x", expand=True, padx=4)

        status_col = COLOR_ROSE if is_threat else COLOR_ACCENT_BLUE
        status_txt = "معزول" if is_threat else source_tag
        ctk.CTkLabel(
            row, text=status_txt, width=62, height=20, corner_radius=6,
            fg_color=COLOR_BG_CARD, text_color=status_col,
            font=ctk.CTkFont(family="Segoe UI", size=10, weight="bold")
        ).pack(side="left", padx=(8, 4))

        ctk.CTkLabel(
            row, text=format_bytes_human(size_bytes), width=68,
            font=ctk.CTkFont(family="Segoe UI", size=10, weight="bold"),
            text_color=COLOR_TEXT_MUTED
        ).pack(side="left", padx=4)

    def on_file_recovered(self, name, path, size_bytes, source_tag, is_threat=False):
        self.on_file_found(name, "", 0, size_bytes, source_tag, is_threat=is_threat)
        if self.recovered_items:
            self.recovered_items[-1]["path"] = path
            self.recovered_items[-1]["status"] = "حجر أمني" if is_threat else "✓ مسترجع"

    def start_recovery(self):
        if getattr(self, "is_extracting", False):
            messagebox.showwarning("تنبيه", "عملية استرجاع الملفات المحددة قيد التنفيذ حالياً.")
            return
        drive = self.selected_drive
        output_dir = self.entry_output.get().strip()

        if not drive:
            messagebox.showerror("خطأ", "يرجى تحديد محرك الأقراص.")
            return

        if output_dir.upper().startswith(drive.upper()):
            messagebox.showwarning(
                "تحذير أمان القرص",
                "لا تقم بحفظ الملفات المسترجعة على نفس القرص المفحوص لتفادي تدمير البيانات المحذوفة!"
            )
            return

        chosen_sigs = {k: v for k, v in ALL_EXTENSIONS.items() if self.active_extensions.get(k, True)}
        if not chosen_sigs:
            messagebox.showwarning("تنبيه", "لم تقم باختيار أي امتداد للاسترجاع!")
            return

        self.is_scanning = True
        self.scan_start_time = time.time()
        self.recovered_items = []
        self.lbl_results_badge.configure(text="0")
        self.update_selection_summary()

        for w in self.recent_feed_frame.winfo_children():
            w.destroy()

        self.btn_start.configure(state="disabled")
        self.btn_stop.configure(state="normal")
        self.progress_bar.configure(mode="indeterminate")
        self.progress_bar.start()
        self.set_scan_phase("المرحلة 1: تحليل جداول الملفات", True)

        self.card_mb.configure(text="0 MB")
        self.card_rec.configure(text="0")
        self.card_thr.configure(text="0")
        self.lbl_speed.configure(text="السرعة: -- م.ب/ث")
        self.lbl_timer.configure(text="الوقت: 00:00")

        thread = threading.Thread(
            target=self.run_recovery_worker,
            args=(drive, output_dir, chosen_sigs),
            daemon=True
        )
        thread.start()

    def stop_recovery(self):
        self.is_scanning = False
        self.log("جاري طلب إيقاف الفحص...")

    def run_recovery_worker(self, drive_letter, output_dir, signatures):
        raw_device = f"\\\\.\\{drive_letter}"
        self.log(f"⚡ بدء الفحص الذكي الشامل لوحدة التخزين {raw_device}...")
        self.log(f"عدد الامتدادات النشطة: {len(signatures)} نوع ملف.")

        active_ext_set = set()
        for sig in signatures.values():
            active_ext_set.add(sig["ext"].lower())
            for alt in sig.get("alt_exts", []):
                active_ext_set.add(alt.lower())
        total_drive_bytes = get_drive_total_size(drive_letter)
        if total_drive_bytes > 0:
            total_gb = total_drive_bytes / (1024 * 1024 * 1024)
            self.log(f"سعة وحدة التخزين: {total_gb:.2f} جيجابايت ({total_drive_bytes // (1024*1024):,} ميغابايت).")

        recovered_count = 0
        threat_count = 0
        recovered_ranges = []
        seen_names = set()

        scan_threats = (self.switch_scan.get() == 1)
        quarantine_threats = (self.switch_quarantine.get() == 1)

        # =========================================================
        # المرحلة 1: فحص جداول نظام الملفات (FAT32 / exFAT)
        # =========================================================
        self.log("🔍 [المرحلة 1]: فحص سجلات وجداول نظام الملفات لاسترجاع الملفات المحذوفة حديثاً بأسمائها الأصلية...")
        try:
            with open(raw_device, "rb") as disk:
                boot = disk.read(512)
                
                # فحص نظام FAT32
                is_fat32 = (boot[82:90] == b'FAT32   ' or (len(boot) >= 512 and boot[510:512] == b'\x55\xaa' and boot[11:13] != b'\x00\x00' and boot[16] in (1, 2)))
                if is_fat32:
                    bytes_per_sec = struct.unpack('<H', boot[11:13])[0]
                    sec_per_clus = boot[13]
                    reserved_sec = struct.unpack('<H', boot[14:16])[0]
                    num_fats = boot[16]
                    sec_per_fat = struct.unpack('<I', boot[36:40])[0]
                    root_cluster = struct.unpack('<I', boot[44:48])[0]

                    if bytes_per_sec > 0 and sec_per_clus > 0 and sec_per_fat > 0:
                        cluster_size = sec_per_clus * bytes_per_sec
                        data_start = (reserved_sec + num_fats * sec_per_fat) * bytes_per_sec
                        
                        clusters_to_visit = [root_cluster]
                        visited_clusters = set()

                        while clusters_to_visit and self.is_scanning:
                            curr_clus = clusters_to_visit.pop(0)
                            if curr_clus in visited_clusters or curr_clus < 2:
                                continue
                            visited_clusters.add(curr_clus)

                            clus_off = data_start + (curr_clus - 2) * cluster_size
                            disk.seek(clus_off)
                            dir_chunk = disk.read(cluster_size)
                            if not dir_chunk:
                                continue

                            lfn_parts = []
                            for i in range(0, len(dir_chunk), 32):
                                if not self.is_scanning:
                                    break
                                entry = dir_chunk[i:i+32]
                                if entry[0] == 0:
                                    break
                                attr = entry[11]
                                if attr == 0x0F:  # Long File Name (LFN)
                                    chars = entry[1:11] + entry[14:26] + entry[28:32]
                                    txt = ""
                                    for c in range(0, len(chars), 2):
                                        val = struct.unpack("<H", chars[c:c+2])[0]
                                        if val == 0 or val == 0xFFFF:
                                            break
                                        txt += chr(val)
                                    lfn_parts.insert(0, txt)
                                else:
                                    is_dir = bool(attr & 0x10)
                                    is_del = (entry[0] == 0xE5)
                                    raw_ext = entry[8:11].decode('latin1', 'ignore').strip().lower()
                                    file_sz = struct.unpack("<I", entry[28:32])[0]
                                    c_hi = struct.unpack("<H", entry[20:22])[0]
                                    c_lo = struct.unpack("<H", entry[26:28])[0]
                                    first_c = (c_hi << 16) | c_lo

                                    if is_dir and first_c >= 2 and first_c not in visited_clusters:
                                        clusters_to_visit.append(first_c)
                                    elif is_del and file_sz > 0 and first_c >= 2:
                                        orig_name = "".join(lfn_parts).strip() if lfn_parts else ""
                                        if orig_name:
                                            clean_name = "".join(c for c in orig_name if c not in '<>:"/\\|?*').strip()
                                            name_ext = os.path.splitext(clean_name)[1].lstrip('.').lower() if "." in clean_name else raw_ext
                                        else:
                                            name_ext = raw_ext
                                            clean_name = f"recovered_{first_c}.{raw_ext}"

                                        if (name_ext in active_ext_set) or (raw_ext in active_ext_set):
                                            if "." not in clean_name and raw_ext:
                                                clean_name += f".{raw_ext}"

                                            base_n, ext_n = os.path.splitext(clean_name)
                                            k = 1
                                            cand_name = clean_name
                                            while cand_name.lower() in seen_names:
                                                cand_name = f"{base_n}_{k}{ext_n}"
                                                k += 1
                                            clean_name = cand_name
                                            seen_names.add(clean_name.lower())

                                            file_start_off = data_start + (first_c - 2) * cluster_size

                                            # التحقق من سلامة البصمة وتفادي القطاعات المستبدلة
                                            disk.seek(file_start_off)
                                            head_probe = disk.read(512)
                                            is_overwritten = False
                                            overwritten_by = ""
                                            if name_ext in ("xlsx", "docx", "pptx", "zip") and not head_probe.startswith(b"PK\x03\x04"):
                                                is_overwritten = True
                                                overwritten_by = "PDF" if head_probe.startswith(b"%PDF") else "بيانات أخرى"
                                            elif name_ext in ("jpg", "jpeg") and not head_probe.startswith(b"\xFF\xD8\xFF"):
                                                is_overwritten = True
                                                overwritten_by = "بيانات أخرى"
                                            elif name_ext == "png" and not head_probe.startswith(b"\x89PNG"):
                                                is_overwritten = True
                                                overwritten_by = "بيانات أخرى"

                                            if is_overwritten:
                                                skip_msg = f"⚠️ تخطي [{clean_name}]: تم استبدال قطاعاته بواسطة ملف أحدث ({overwritten_by})"
                                                self.log(skip_msg)
                                                lfn_parts = []
                                                continue

                                            recovered_count += 1
                                            recovered_ranges.append((file_start_off, file_start_off + file_sz))
                                            sz_mb = file_sz / (1024 * 1024)
                                            self.log(f"✓ تم العثور على ملف [FAT32]: {clean_name} ({sz_mb:.1f} MB)")
                                            self.ui_call(self.card_rec.configure, text=str(recovered_count))
                                            self.ui_call(self.on_file_found, clean_name, raw_device, file_start_off, file_sz, "FAT32", False)
                                    lfn_parts = []

                # فحص نظام exFAT
                elif boot[3:11] == b'EXFAT   ':
                    bytes_per_sec = 1 << boot[108]
                    sec_per_clus = 1 << boot[109]
                    cluster_heap_offset = struct.unpack('<I', boot[88:92])[0]
                    root_cluster = struct.unpack('<I', boot[96:100])[0]
                    cluster_size = bytes_per_sec * sec_per_clus
                    data_start = cluster_heap_offset * bytes_per_sec

                    root_offset = data_start + (root_cluster - 2) * cluster_size
                    disk.seek(root_offset)
                    root_data = disk.read(cluster_size)

                    pending_del_file = None
                    for i in range(0, len(root_data), 32):
                        if not self.is_scanning:
                            break
                        entry = root_data[i:i+32]
                        etype = entry[0]
                        if etype == 0:
                            break
                        if etype == 0x05:
                            pending_del_file = {}
                        elif etype == 0x40 and pending_del_file is not None:
                            first_c = struct.unpack('<I', entry[20:24])[0]
                            vlen = struct.unpack('<Q', entry[24:32])[0]
                            pending_del_file["cluster"] = first_c
                            pending_del_file["size"] = vlen
                            pending_del_file["names"] = []
                        elif etype == 0x41 and pending_del_file is not None:
                            name_part = entry[2:32].decode('utf-16le', 'ignore').rstrip('\x00')
                            pending_del_file.setdefault("names", []).append(name_part)
                        else:
                            if pending_del_file and "cluster" in pending_del_file and pending_del_file.get("names"):
                                full_n = "".join(pending_del_file["names"]).strip()
                                ext_part = full_n.split('.')[-1].lower() if '.' in full_n else ""
                                f_sz = pending_del_file["size"]
                                f_clus = pending_del_file["cluster"]

                                if ext_part in active_ext_set and f_sz > 0 and f_clus >= 2:
                                    clean_name = "".join(c for c in full_n if c not in '<>:"/\\|?*').strip()
                                    base_n, ext_n = os.path.splitext(clean_name)
                                    k = 1
                                    cand_name = clean_name
                                    while cand_name.lower() in seen_names:
                                        cand_name = f"{base_n}_{k}{ext_n}"
                                        k += 1
                                    clean_name = cand_name
                                    seen_names.add(clean_name.lower())

                                    file_start_off = data_start + (f_clus - 2) * cluster_size
                                    recovered_count += 1
                                    recovered_ranges.append((file_start_off, file_start_off + f_sz))

                                    sz_mb = f_sz / (1024 * 1024)
                                    self.log(f"✓ تم العثور على ملف [exFAT]: {clean_name} ({sz_mb:.1f} MB)")
                                    self.ui_call(self.card_rec.configure, text=str(recovered_count))
                                    self.ui_call(self.on_file_found, clean_name, raw_device, file_start_off, f_sz, "exFAT", False)
                            pending_del_file = None
        except Exception as e:
            self.log(f"ملاحظة فحص نظام الملفات: {e}")

        # =========================================================
        # المرحلة 2: الفحص الجنائي العميق للقطاعات الخام (Deep Sector Carving)
        # =========================================================
        if self.is_scanning:
            self.log("🔬 [المرحلة 2]: الفحص الجنائي العميق لكافة قطاعات التخزين الخام (Deep Sector Carving)...")
            self.ui_call(self.set_scan_phase, "المرحلة 2: النبش الجنائي العميق", False)
            if total_drive_bytes > 0:
                self.ui_call(self.progress_bar.configure, mode="determinate")
                self.ui_call(self.progress_bar.set, 0)

            chunk_size = 4 * 1024 * 1024  # 4 MB
            current_disk_pos = 0

            try:
                with open(raw_device, "rb") as disk:
                    while self.is_scanning:
                        disk.seek(current_disk_pos)
                        data = disk.read(chunk_size)
                        if not data:
                            self.log("تم مسح كافة قطاعات محرك الأقراص بنجاح.")
                            break

                        chunk_len = len(data)
                        sec_idx = 0
                        while sec_idx < chunk_len and self.is_scanning:
                            abs_sec_offset = current_disk_pos + sec_idx

                            # تحقق من عدم تكرار الملفات المسترجعة سابقاً
                            skip_forward = False
                            for r_start, r_end in recovered_ranges:
                                if r_start <= abs_sec_offset < r_end:
                                    jump = r_end - abs_sec_offset
                                    sec_idx += ((jump + 511) // 512) * 512
                                    skip_forward = True
                                    break
                            if skip_forward:
                                continue

                            sector_data = data[sec_idx : sec_idx + 512]
                            if len(sector_data) < 512:
                                break

                            if sector_data == b'\x00' * 512:
                                sec_idx += 512
                                continue

                            matched_ext = None
                            file_size = None

                            # 1. MP4 Video: b"ftyp" في الإزاحة 4 من القطاع
                            if "mp4" in active_ext_set and sector_data[4:8] == b'ftyp':
                                matched_ext = "mp4"
                                file_size = parse_mp4_size(disk, abs_sec_offset)

                            # 2. RIFF (AVI, WAV, WEBP)
                            elif sector_data[:4] == b'RIFF':
                                riff_type = sector_data[8:12]
                                if "avi" in active_ext_set and riff_type == b'AVI ':
                                    matched_ext = "avi"
                                    file_size = int.from_bytes(sector_data[4:8], 'little') + 8
                                elif "wav" in active_ext_set and riff_type == b'WAVE':
                                    matched_ext = "wav"
                                    file_size = int.from_bytes(sector_data[4:8], 'little') + 8
                                elif "webp" in active_ext_set and riff_type == b'WEBP':
                                    matched_ext = "webp"
                                    file_size = int.from_bytes(sector_data[4:8], 'little') + 8

                            # 3. BMP Image: b"BM"
                            elif "bmp" in active_ext_set and sector_data[:2] == b'BM':
                                bsz = int.from_bytes(sector_data[2:6], 'little')
                                if 100 <= bsz <= 50 * 1024 * 1024:
                                    matched_ext = "bmp"
                                    file_size = bsz

                            # 4. 7-Zip: b"7z\xbc\xaf\x27\x1c"
                            elif "7z" in active_ext_set and sector_data[:6] == b'7z\xbc\xaf\x27\x1c':
                                n_off = int.from_bytes(sector_data[12:20], 'little')
                                n_sz = int.from_bytes(sector_data[20:28], 'little')
                                if n_off > 0 and n_sz > 0 and (32 + n_off + n_sz) <= 300 * 1024 * 1024:
                                    matched_ext = "7z"
                                    file_size = 32 + n_off + n_sz

                            # 5. MKV Video: b"\x1A\x45\xDF\xA3"
                            elif "mkv" in active_ext_set and sector_data[:4] == b'\x1A\x45\xDF\xA3':
                                matched_ext = "mkv"
                                file_size = parse_mkv_size(disk, abs_sec_offset)

                            # 6. MP3 Audio: b"ID3"
                            elif "mp3" in active_ext_set and sector_data[:3] == b'ID3':
                                matched_ext = "mp3"
                                file_size = parse_mp3_size(disk, abs_sec_offset)

                            # 7. JPG / JPEG: b"\xFF\xD8\xFF"
                            elif "jpg" in active_ext_set and sector_data[:3] == b'\xFF\xD8\xFF':
                                matched_ext = "jpg"
                                file_size = find_footer_size(disk, abs_sec_offset, b'\xFF\xD9', 40 * 1024 * 1024)

                            # 8. PNG Image: b"\x89PNG\r\n\x1a\n"
                            elif "png" in active_ext_set and sector_data[:8] == b'\x89PNG\r\n\x1a\n':
                                matched_ext = "png"
                                file_size = find_footer_size(disk, abs_sec_offset, b'\x49\x45\x4E\x44\xAE\x42\x60\x82', 40 * 1024 * 1024)

                            # 9. GIF Image: b"GIF8"
                            elif "gif" in active_ext_set and sector_data[:4] in (b'GIF87a', b'GIF89a'):
                                matched_ext = "gif"
                                file_size = find_footer_size(disk, abs_sec_offset, b'\x00\x3B', 30 * 1024 * 1024)

                            # 10. PDF Document: b"%PDF"
                            elif "pdf" in active_ext_set and sector_data[:4] == b'%PDF':
                                matched_ext = "pdf"
                                file_size = find_footer_size(disk, abs_sec_offset, b'%%EOF', 100 * 1024 * 1024)

                            # 11. حزم ZIP ومستندات أوفيس الحديثة (Excel, Word, PowerPoint, ZIP): b"PK\x03\x04"
                            elif sector_data[:4] == b'PK\x03\x04':
                                ext_found, sz_found = parse_zip_or_office_archive(disk, abs_sec_offset)
                                if ext_found and sz_found and (ext_found in active_ext_set or "zip" in active_ext_set):
                                    matched_ext = ext_found
                                    file_size = sz_found

                            # 12. مستندات أوفيس الكلاسيكية OLE2 (xls, doc, ppt): b"\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1"
                            elif sector_data[:8] == b'\xD0\xCF\x11\xE0\xA1\xB1\x1A\xE1':
                                ext_found, sz_found = parse_ole2_office(disk, abs_sec_offset)
                                if ext_found and sz_found and (ext_found in active_ext_set or "doc" in active_ext_set or "xls" in active_ext_set):
                                    matched_ext = ext_found
                                    file_size = sz_found

                            # في حال العثور على الملف وتحديد حجمه بدقة
                            if matched_ext and file_size and file_size > 32:
                                recovered_count += 1
                                fname = f"recovered_carved_{recovered_count:05d}.{matched_ext}"
                                recovered_ranges.append((abs_sec_offset, abs_sec_offset + file_size))
                                sz_kb = file_size / 1024
                                sz_str = f"{sz_kb:.1f} KB" if sz_kb < 1024 else f"{sz_kb/1024:.1f} MB"
                                self.log(f"✓ تم العثور على بصمة ملف [نبش عميق]: {fname} ({sz_str})")
                                self.ui_call(self.card_rec.configure, text=str(recovered_count))
                                self.ui_call(self.on_file_found, fname, raw_device, abs_sec_offset, file_size, "نبش عميق", False)

                                jump_sec = ((file_size + 511) // 512) * 512
                                sec_idx += jump_sec
                                continue

                            sec_idx += 512

                        current_disk_pos += chunk_len
                        self.ui_call(self.update_scan_telemetry, current_disk_pos, total_drive_bytes)

            except PermissionError:
                self.log("❌ تم رفض الوصول المباشر للقرص. يجب تشغيل البرنامج كمسؤول!")
            except Exception as e:
                self.log(f"❌ خطأ أثناء الفحص: {e}")

        self.ui_call(self.finish_recovery, recovered_count, threat_count)

    def finish_recovery(self, recovered_count, threat_count):
        self.progress_bar.stop()
        self.progress_bar.configure(mode="determinate")
        self.progress_bar.set(1.0)
        self.scan_ring.set_progress(1.0, complete=True)
        self.lbl_phase_badge.configure(text="اكتمل الفحص — اختر الملفات للاسترجاع")
        self.btn_start.configure(state="normal")
        self.btn_stop.configure(state="disabled")
        self.is_scanning = False
        self.update_selection_summary()
        self.log(f"--- انتهى الفحص | الملفات المكتشفة القابلة للاسترجاع: {recovered_count} ---")
        if recovered_count > 0:
            self.switch_page("results")
            messagebox.showinfo(
                "اكتمال الفحص",
                f"اكتمل الفحص بنجاح!\nتم العثور على {recovered_count} ملف قابل للاسترجاع.\n\nحدد الملفات التي تريدها ثم اضغط على (استرجاع الملفات المحددة)."
            )
        else:
            messagebox.showinfo("اكتمال الفحص", "اكتمل الفحص ولم يتم العثور على ملفات محذوفة مطابقة للاختيارات.")

    def start_secure_wipe(self):
        drive = self.selected_wipe_drive.strip()
        confirm_input = self.entry_confirm_drive.get().strip().upper()

        if not drive:
            messagebox.showerror("خطأ", "يرجى تحديد محرك الأقراص المراد مسحه.")
            return

        if drive.upper().startswith("C"):
            messagebox.showerror("حماية النظام", "ممنوع مسح قرص النظام C: تفادياً لإتلاف نظام ويندوز!")
            return

        target_letter = drive.replace(":", "").upper()
        if confirm_input != target_letter:
            messagebox.showerror("تأكيد غير صحيح", f"للتأكيد، يجب كتابة حرف القرص ({target_letter}) في خانة التأكيد.")
            return

        ans = messagebox.askyesno(
            "تأكيد نهائي وحاسم",
            f"هل أنت متأكد بنسبة 100% أنك تريد تدمير ومسح كافة البيانات على القرص {drive}؟\n\n"
            "هذه العملية لا يمكن التراجع عنها مطلقاً ولن يستطيع أي برنامج استرجاع أي بايت!",
            icon="warning"
        )
        if not ans:
            return

        self.is_wiping = True
        self.btn_start_wipe.configure(state="disabled")
        self.btn_stop_wipe.configure(state="normal")
        self.wipe_progress.configure(mode="indeterminate")
        self.wipe_progress.start()

        method = self.wipe_method.get()
        thread = threading.Thread(target=self.run_wipe_worker, args=(drive, method), daemon=True)
        thread.start()

    def stop_secure_wipe(self):
        self.is_wiping = False
        self.log_wipe("■ جاري إلغاء وإيقاف عملية المسح والتهيئة...")
        if hasattr(self, 'wipe_process') and self.wipe_process:
            try:
                self.wipe_process.terminate()
                time.sleep(0.3)
                if self.wipe_process.poll() is None:
                    self.wipe_process.kill()
            except Exception:
                pass

    def run_wipe_worker(self, drive_letter, method):
        clean_drive = drive_letter.strip().replace("\\", "").replace("/", "").upper()
        if not clean_drive.endswith(":"):
            clean_drive += ":"

        root_path = f"{clean_drive}\\"
        self.log_wipe(f"🚀 بدء عملية التهيئة الآمنة والتطهير للقرص [{clean_drive}]...")

        # 1. الاستعلام عن نظام الملفات الحالي واسم وحدة التخزين
        vol_name = ctypes.create_unicode_buffer(260)
        fs_name = ctypes.create_unicode_buffer(260)
        serial = ctypes.c_ulong()
        max_len = ctypes.c_ulong()
        flags = ctypes.c_ulong()
        ret = ctypes.windll.kernel32.GetVolumeInformationW(
            root_path, vol_name, ctypes.sizeof(vol_name),
            ctypes.byref(serial), ctypes.byref(max_len), ctypes.byref(flags),
            fs_name, ctypes.sizeof(fs_name)
        )
        current_fs = fs_name.value.strip().upper() if ret and fs_name.value else ""
        current_label = vol_name.value.strip() if ret and vol_name.value else ""

        if current_fs in ["NTFS", "FAT32", "EXFAT"]:
            target_fs = current_fs
        else:
            total_size = get_drive_total_size(clean_drive)
            target_fs = "FAT32" if total_size <= 32 * 1024 * 1024 * 1024 else "NTFS"

        passes = "0" if method == "zero" else "1"
        method_desc = "تصفير كامل للقطاعات (Zero-Fill)" if method == "zero" else "بيانات عشوائية مشوشة ثم أصفار (DoD Sanitize)"
        self.log_wipe(f"• نظام الملفات: {target_fs} | أسلوب التطهير: {method_desc}")
        self.log_wipe("⏳ جاري قفل وإلغاء تثبيت وحدة التخزين وبدء مسح وتطهير كافة القطاعات...")

        cmd = [
            "cmd.exe", "/c",
            "format", clean_drive,
            f"/FS:{target_fs}",
            f"/P:{passes}",
            "/X", "/Y"
        ]

        pct_regex = re.compile(r'(\d+)\s*(?:percent|%)', re.IGNORECASE)

        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        si.wShowWindow = 0

        try:
            self.wipe_process = subprocess.Popen(
                cmd,
                stdin=subprocess.PIPE,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                bufsize=1,
                universal_newlines=True,
                startupinfo=si,
                creationflags=subprocess.CREATE_NO_WINDOW
            )

            # تغذية التسمية والموافقة لتفادي أي انتظار لإدخال المستخدم
            try:
                feed = f"{current_label}\nY\n\n"
                self.wipe_process.stdin.write(feed)
                self.wipe_process.stdin.flush()
                self.wipe_process.stdin.close()
            except Exception:
                pass

            last_pct = -1
            for raw_line in iter(self.wipe_process.stdout.readline, ''):
                if not self.is_wiping:
                    break
                line = raw_line.strip()
                if not line:
                    continue

                m = pct_regex.search(line)
                if m:
                    pct = int(m.group(1))
                    if pct != last_pct and pct <= 100:
                        last_pct = pct
                        self.ui_call(self.wipe_progress.set, pct / 100.0)
                        self.log_wipe(f"⏳ تقدم التهيئة والتطهير: {pct}%")
                else:
                    low = line.lower()
                    if "writing zeros" in low or "zeros" in low:
                        self.log_wipe("🔄 جاري تصفير القطاعات بالكامل (Zeroing Sectors)...")
                    elif "creating file system" in low:
                        self.log_wipe("📁 جاري إنشاء بنية نظام الملفات الجديد...")
                    elif "format complete" in low:
                        self.log_wipe("✔ اكتملت تهيئة ومسح القرص بنجاح!")
                    elif "access is denied" in low:
                        self.log_wipe("❌ خطأ: تم رفض الوصول من نظام ويندوز. يرجى التأكد من تشغيل البرنامج كمسؤول وإغلاق أي برامج تستخدم القرص.")
                    elif any(k in low for k in ["volume", "cluster", "serial", "allocat", "bytes"]):
                        self.log_wipe(f"ℹ {line}")

            if hasattr(self, 'wipe_process') and self.wipe_process:
                try:
                    self.wipe_process.stdout.close()
                except Exception:
                    pass
                ret_code = self.wipe_process.wait()
            else:
                ret_code = 0

            if self.is_wiping:
                if ret_code == 0:
                    self.ui_call(self.wipe_progress.set, 1.0)
                    self.log_wipe(f"✔ اكتملت عملية التطهير الآمن بنجاح تام! القرص {clean_drive} تم تدمير بياناته بالكامل وأصبح جاهزاً للاستخدام.")
                    self.ui_call(messagebox.showinfo, "نجاح المسح", f"تمت تهيئة القرص {clean_drive} بنجاح!\nتم مسح وتطهير كافة القطاعات تماماً ويستحيل استرجاع أي بيانات سابقة.")
                else:
                    self.log_wipe(f"⚠️ انتهت عملية التهيئة (رمز الخروج: {ret_code}). يرجى التأكد من تشغيل البرنامج كمسؤول.")
            else:
                self.log_wipe("■ تم إلغاء عملية التهيئة والمسح بنجاح.")

        except Exception as e:
            self.log_wipe(f"❌ حدث خطأ أثناء تنفيذ عملية المسح: {str(e)}")

        self.is_wiping = False
        self.wipe_process = None
        self.ui_call(self.wipe_progress.stop)
        self.ui_call(self.btn_start_wipe.configure, state="normal")
        self.ui_call(self.btn_stop_wipe.configure, state="disabled")


if __name__ == "__main__":
    app = ModernDataRecoveryApp()
    app.mainloop()
