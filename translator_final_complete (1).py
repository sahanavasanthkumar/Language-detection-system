from tkinter import *
from tkinter import ttk, messagebox
from deep_translator import GoogleTranslator
from gtts import gTTS
import pygame
import threading
import tempfile
import os
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import json
from datetime import datetime
import speech_recognition as sr
from PIL import Image, ImageTk, ImageFilter, ImageDraw, ImageFont
import io
import math
import random
import queue
import time as _time

# ---- Excel history imports ----
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ---------- ML IMPORTS ---------- #
import pandas as pd
from sklearn.feature_extraction.text import CountVectorizer
from sklearn.naive_bayes import MultinomialNB

# ---------- ML DATASET ---------- #
data = {
    "text": [
        "Hello how are you", "Good morning",
        "नमस्ते आप कैसे हैं", "शुभ प्रभात",
        "ನಮಸ್ಕಾರ ನೀವು ಹೇಗಿದ್ದೀರಾ", "ಶುಭೋದಯ",
        "வணக்கம் நீங்கள் எப்படி இருக்கிறீர்கள்", "காலை வணக்கம்",
        "Bonjour comment ça va", "Bon matin",
        "Hallo wie geht es dir", "Guten Morgen"
    ],
    "language": [
        "English", "English",
        "Hindi", "Hindi",
        "Kannada", "Kannada",
        "Tamil", "Tamil",
        "French", "French",
        "German", "German"
    ]
}

df = pd.DataFrame(data)
vectorizer = CountVectorizer()
X = vectorizer.fit_transform(df["text"])
y = df["language"]
model = MultinomialNB()
model.fit(X, y)

def detect_language(text):
    for ch in text:
        cp = ord(ch)
        if 0x0C80 <= cp <= 0x0CFF: return "Kannada"
        if 0x0900 <= cp <= 0x097F: return "Hindi"
        if 0x0B80 <= cp <= 0x0BFF: return "Tamil"
        if 0x0C00 <= cp <= 0x0C7F: return "Telugu"
    try:
        text_vec = vectorizer.transform([text])
        return model.predict(text_vec)[0]
    except Exception:
        return "English"

_translation_cache = {}

def smart_translate(text, src_code, dest_code):
    cache_key = f"{text}|{src_code}|{dest_code}"
    if cache_key in _translation_cache:
        return _translation_cache[cache_key]
    try:
        if src_code == "en":
            result = GoogleTranslator(source="en", target=dest_code).translate(text)
        elif dest_code == "en":
            result = GoogleTranslator(source=src_code, target="en").translate(text)
        else:
            english = GoogleTranslator(source=src_code, target="en").translate(text)
            result  = GoogleTranslator(source="en", target=dest_code).translate(english)
    except Exception as e:
        raise Exception(f"Translation failed: {e}")
    _translation_cache[cache_key] = result
    return result

# ============================================================
# ---------- PERSISTENT AUTH ---------------------------------
# ============================================================
USERS_FILE   = "users.json"
SESSION_FILE = "session.json"

def load_users():
    if os.path.exists(USERS_FILE):
        try:
            with open(USERS_FILE, "r") as f:
                data = json.load(f)
            # Migrate old format {user: password_str} → {user: {pwd, email}}
            migrated = False
            for k, v in data.items():
                if isinstance(v, str):
                    data[k] = {"password": v, "email": ""}
                    migrated = True
            if migrated:
                with open(USERS_FILE, "w") as f:
                    json.dump(data, f)
            return data
        except Exception:
            return {}
    return {}

def save_users(users_dict):
    with open(USERS_FILE, "w") as f:
        json.dump(users_dict, f)

def load_session():
    if os.path.exists(SESSION_FILE):
        try:
            with open(SESSION_FILE, "r") as f:
                d = json.load(f)
                return d.get("username", ""), d.get("password", "")
        except Exception:
            return "", ""
    return "", ""

def save_session(uname, pwd):
    with open(SESSION_FILE, "w") as f:
        json.dump({"username": uname, "password": pwd}, f)

def clear_session():
    if os.path.exists(SESSION_FILE):
        os.remove(SESSION_FILE)

users = load_users()
last_username, last_password = load_session()

# ============================================================
# ---------- EXCEL HISTORY -----------------------------------
# ============================================================
HISTORY_FILE = "translation_history.xlsx"

LANG_FILL_COLORS = {
    "English": "DBEAFE",
    "Hindi":   "FEF3C7",
    "Kannada": "F3E8FF",
    "Tamil":   "D1FAE5",
    "Telugu":  "FEF9C3",
    "French":  "CFFAFE",
    "German":  "DCFCE7",
}

def _excel_border():
    thin = Side(style="thin", color="D1D5DB")
    return Border(left=thin, right=thin, top=thin, bottom=thin)

def init_history_excel():
    """Create translation_history.xlsx with styled headers if it doesn't exist."""
    if os.path.exists(HISTORY_FILE):
        try:
            _wb = openpyxl.load_workbook(HISTORY_FILE)
            if "Translation History" not in _wb.sheetnames:
                _wb.close()
                os.remove(HISTORY_FILE)
            else:
                _wb.close()
                return
        except Exception:
            try:
                os.remove(HISTORY_FILE)
            except Exception:
                pass
    wb = openpyxl.Workbook()

    # ---- Translation History sheet ----
    ws = wb.active
    ws.title = "Translation History"

    headers = ["#", "Date", "Time", "Input Method",
               "Source Language", "Destination Language",
               "Input Text", "Translated Text"]

    hdr_fill  = PatternFill("solid", fgColor="2563EB")
    hdr_font  = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    hdr_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    hdr_border = _excel_border()

    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font      = hdr_font
        cell.fill      = hdr_fill
        cell.alignment = hdr_align
        cell.border    = hdr_border

    col_widths = [5, 13, 10, 14, 18, 20, 48, 48]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "A2"

    # ---- Summary sheet ----
    ws2 = wb.create_sheet("Summary")
    s_headers = ["Language", "Source Count", "Destination Count", "Total Usage"]
    s_fill    = PatternFill("solid", fgColor="7C3AED")
    s_font    = Font(bold=True, color="FFFFFF", name="Arial", size=11)
    s_align   = Alignment(horizontal="center", vertical="center")

    for col, h in enumerate(s_headers, 1):
        cell = ws2.cell(row=1, column=col, value=h)
        cell.font      = s_font
        cell.fill      = s_fill
        cell.alignment = s_align
        cell.border    = _excel_border()

    langs = list(LANG_FILL_COLORS.keys())
    for i, lang in enumerate(langs, 2):
        ws2[f"A{i}"] = lang
        ws2[f"B{i}"] = f"=COUNTIF('Translation History'!E:E,A{i})"
        ws2[f"C{i}"] = f"=COUNTIF('Translation History'!F:F,A{i})"
        ws2[f"D{i}"] = f"=B{i}+C{i}"
        lc = LANG_FILL_COLORS.get(lang, "F9FAFB")
        ws2[f"A{i}"].fill   = PatternFill("solid", fgColor=lc)
        ws2[f"A{i}"].font   = Font(bold=True, name="Arial", size=10)
        ws2[f"A{i}"].border = _excel_border()
        ws2[f"A{i}"].alignment = Alignment(horizontal="center")
        for col in ["B", "C", "D"]:
            c = ws2[f"{col}{i}"]
            c.font      = Font(name="Arial", size=10)
            c.border    = _excel_border()
            c.alignment = Alignment(horizontal="center")
            c.fill      = PatternFill("solid", fgColor="F5F3FF" if col == "D" else "FFFFFF")

    total_row = len(langs) + 2
    ws2[f"A{total_row}"] = "TOTAL"
    ws2[f"B{total_row}"] = f"=SUM(B2:B{total_row-1})"
    ws2[f"C{total_row}"] = f"=SUM(C2:C{total_row-1})"
    ws2[f"D{total_row}"] = f"=SUM(D2:D{total_row-1})"
    tot_fill = PatternFill("solid", fgColor="1E3A8A")
    tot_font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    for col in ["A","B","C","D"]:
        c = ws2[f"{col}{total_row}"]
        c.fill      = tot_fill
        c.font      = tot_font
        c.border    = _excel_border()
        c.alignment = Alignment(horizontal="center")

    ws2.column_dimensions["A"].width = 16
    ws2.column_dimensions["B"].width = 16
    ws2.column_dimensions["C"].width = 18
    ws2.column_dimensions["D"].width = 14
    ws2.freeze_panes = "A2"

    wb.save(HISTORY_FILE)

# ============================================================
# ---------- QUEUE-BASED EXCEL WRITER ------------------------
# ============================================================
_excel_queue   = queue.Queue()
_pending_backup = []
_excel_writer_running = [False]

def _write_one_row(row_data):
    """Write a single row dict to the Excel file. Returns True on success."""
    try:
        init_history_excel()
        wb = openpyxl.load_workbook(HISTORY_FILE)
        ws = wb["Translation History"]

        next_row  = ws.max_row + 1
        serial    = next_row - 1
        icon_text = "🎤 Voice" if row_data["icon"] == "🎤" else "⌨ Typed"
        row_color = "EFF6FF" if serial % 2 == 0 else "FFFFFF"
        row_fill  = PatternFill("solid", fgColor=row_color)
        data_font = Font(name="Arial", size=10)
        wrap_align = Alignment(vertical="top", wrap_text=True)
        ctr_align  = Alignment(horizontal="center", vertical="center")
        border     = _excel_border()

        values = [
            serial,
            row_data["date"],
            row_data["time"],
            icon_text,
            row_data["src_lang"],
            row_data["dest_lang"],
            row_data["original"][:500],
            row_data["result"][:500],
        ]

        for col, val in enumerate(values, 1):
            cell = ws.cell(row=next_row, column=col, value=val)
            cell.border = border
            if col in (5, 6):
                fc = LANG_FILL_COLORS.get(val, "F9FAFB")
                cell.fill      = PatternFill("solid", fgColor=fc)
                cell.font      = Font(bold=True, name="Arial", size=10)
                cell.alignment = ctr_align
            elif col in (1, 2, 3, 4):
                cell.fill      = row_fill
                cell.font      = data_font
                cell.alignment = ctr_align
            else:
                cell.fill      = row_fill
                cell.font      = data_font
                cell.alignment = wrap_align

        max_len = max(len(str(values[6])), len(str(values[7])))
        ws.row_dimensions[next_row].height = max(18, min(90, (max_len // 45 + 1) * 15))
        wb.save(HISTORY_FILE)
        return True
    except PermissionError:
        return False
    except Exception as e:
        print(f"Excel write error: {e}")
        return False

def _excel_writer_thread():
    retry_rows = []
    while True:
        while True:
            try:
                row = _excel_queue.get_nowait()
                retry_rows.append(row)
                _excel_queue.task_done()
            except queue.Empty:
                break

        if retry_rows:
            still_pending = []
            for row in retry_rows:
                success = _write_one_row(row)
                if not success:
                    still_pending.append(row)
            retry_rows = still_pending

        _time.sleep(3)

def _start_excel_writer():
    if not _excel_writer_running[0]:
        _excel_writer_running[0] = True
        t = threading.Thread(target=_excel_writer_thread, daemon=True)
        t.start()

def save_to_excel(icon, user, src_lang, dest_lang, original, result):
    now = datetime.now()
    row_data = {
        "icon":     icon,
        "user":     user,
        "src_lang": src_lang,
        "dest_lang":dest_lang,
        "original": original,
        "result":   result,
        "date":     now.strftime("%Y-%m-%d"),
        "time":     now.strftime("%H:%M:%S"),
    }
    _pending_backup.append(row_data)
    _excel_queue.put(row_data)
    _start_excel_writer()

def open_history_excel():
    if not os.path.exists(HISTORY_FILE):
        messagebox.showinfo("No History", "No translation history saved yet.\nTranslate something first!")
        return
    try:
        abs_path = os.path.abspath(HISTORY_FILE)
        if os.name == "nt":
            os.startfile(abs_path)
        elif hasattr(os, "uname") and os.uname().sysname == "Darwin":
            import subprocess
            subprocess.Popen(["open", abs_path])
        else:
            import subprocess
            subprocess.Popen(["xdg-open", abs_path])
        messagebox.showinfo("Excel Opened", f"Opening Excel file:\n{abs_path}\n\nYou can keep translating while Excel is open.\nNew rows will save automatically when you close Excel.")
    except Exception as e:
        abs_path = os.path.abspath(HISTORY_FILE)
        messagebox.showinfo("Excel File Location", f"History saved at:\n{abs_path}\n\nError: {e}")

# ============================================================
# ---------- MAIN WINDOW -------------------------------------
# ============================================================
root = Tk()
root.title("Language Detection System")
root.geometry("880x560")
root.resizable(False, False)

lang_usage        = {}
translation_count = [0]
current_user      = [""]

pygame.mixer.init()

languages = {
    "English": "en", "Hindi": "hi", "Kannada": "kn",
    "Tamil": "ta",   "Telugu": "te", "French": "fr", "German": "de"
}
gtts_lang = languages.copy()

sr_lang_codes = {
    "English": "en-IN", "Hindi": "hi-IN", "Kannada": "kn-IN",
    "Tamil": "ta-IN",   "Telugu": "te-IN", "French": "fr-FR", "German": "de-DE",
}

# Fallback codes if regional fails
fallback_lang_codes = {
    "en-IN": "en-US", "hi-IN": "hi", "kn-IN": "kn",
    "ta-IN": "ta", "te-IN": "te", "fr-FR": "fr", "de-DE": "de"
}

# ============================================================
# -------- COLOR PALETTE -------------------------------------
# ============================================================
C_PRIMARY    = "#2563EB"
C_PRIMARY_DK = "#1D4ED8"
C_BG         = "#F9FAFB"
C_GREEN      = "#22C55E"
C_GREEN_DK   = "#16A34A"
C_PURPLE     = "#7C3AED"
C_PURPLE_DK  = "#6D28D9"
C_CARD       = "#FFFFFF"
C_TEXT       = "#111827"
C_TEXT_SEC   = "#6B7280"
C_BORDER     = "#E5E7EB"
C_SIDEBAR    = "#1E3A8A"
C_SIDEBAR_BTN = "#1E40AF"
C_SIDEBAR_HVR = "#3B82F6"
C_SIDEBAR_FG  = "#DBEAFE"
C_ORANGE     = "#F59E0B"
C_ORANGE_DK  = "#D97706"
C_RED_BTN    = "#EF4444"
C_GRAY_BTN   = "#9CA3AF"

# ============================================================
# ---------- THEME -------------------------------------------
# ============================================================
is_dark = BooleanVar(value=False)

LIGHT = {
    "bg": C_BG, "sidebar": C_SIDEBAR, "sidebar_fg": C_SIDEBAR_FG,
    "sidebar_btn": C_SIDEBAR_BTN, "sidebar_btn_fg": "#FFFFFF",
    "sidebar_hover": C_SIDEBAR_HVR, "main_bg": C_BG,
    "text_bg": C_CARD, "text_fg": C_TEXT, "btn_bg": C_GREEN,
    "btn_fg": "#FFFFFF", "label_fg": C_TEXT, "border": C_BORDER,
    "login_box_bg": C_CARD, "canvas_bg": C_BG, "inner_bg": C_BG,
    "graph_bg": C_CARD, "graph_ax_bg": "#F3F4F6",
    "graph_title_col": C_PURPLE, "graph_label_col": C_TEXT_SEC,
    "graph_tick_col": C_TEXT_SEC, "graph_spine_col": C_BORDER,
    "graph_val_col": C_TEXT,
}
DARK = {
    "bg": "#0F172A", "sidebar": "#0A0F1E", "sidebar_fg": "#E0E7FF",
    "sidebar_btn": "#1E2D4E", "sidebar_btn_fg": "#E0E7FF",
    "sidebar_hover": C_PRIMARY, "main_bg": "#0F172A",
    "text_bg": "#1E293B", "text_fg": "#E2E8F0", "btn_bg": C_GREEN,
    "btn_fg": "#FFFFFF", "label_fg": "#E2E8F0", "border": "#334155",
    "login_box_bg": "#1E293B", "canvas_bg": "#0F172A", "inner_bg": "#0F172A",
    "graph_bg": "#1E293B", "graph_ax_bg": "#0F172A",
    "graph_title_col": "#818CF8", "graph_label_col": "#94A3B8",
    "graph_tick_col": "#94A3B8", "graph_spine_col": "#334155",
    "graph_val_col": "#E2E8F0",
}

def theme():
    return DARK if is_dark.get() else LIGHT

# ============================================================
# ---------- BACKGROUND GENERATION ---------------------------
# ============================================================
SCRIPT_CHARS = [
    "A","B","Z","α","β","Ω","あ","い","字","中",
    "अ","आ","क","ल","ಕ","ನ","ಅ","க","ன","த",
    "а","б","ф","ع","ب","م","Δ","Σ","Φ","한","글","나","→","⇌","≡",
]

def _get_font(size=15):
    candidates = [
        "C:/Windows/Fonts/seguisym.ttf",
        "C:/Windows/Fonts/arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
    ]
    for path in candidates:
        if os.path.exists(path):
            try: return ImageFont.truetype(path, size)
            except: continue
    return ImageFont.load_default()

def _draw_script_pattern(draw, width, height, char_color_fn, grid_color, fnt):
    random.seed(42)
    for _ in range(80):
        ch  = random.choice(SCRIPT_CHARS)
        x   = random.randint(0, width - 20)
        y   = random.randint(0, height - 20)
        draw.text((x, y), ch, font=fnt, fill=char_color_fn())
    for x in range(0, width, 44):
        draw.line([(x, 0), (x, height)], fill=grid_color, width=1)
    for y in range(0, height, 44):
        draw.line([(0, y), (width, y)], fill=grid_color, width=1)

def make_bg_light(width=880, height=560):
    img  = Image.new("RGB", (width, height))
    draw = ImageDraw.Draw(img)
    for y in range(height):
        draw.line([(0, y), (width, y)],
                  fill=(int(240+(y/height)*9), int(246+(y/height)*4), int(255-(y/height)*5)))
    for r in range(200, 0, -6):
        v = int(8*(1-r/200))
        draw.ellipse([(width-60-r,60-r),(width-60+r,60+r)], outline=(220+v,234+v,255))
    for r in range(180, 0, -6):
        v = int(6*(1-r/180))
        draw.ellipse([(80-r,height-60-r),(80+r,height-60+r)], outline=(235+v,228+v,255))
    fnt = _get_font(15)
    _draw_script_pattern(draw, width, height,
                         lambda: (random.randint(185,215), random.randint(195,225), 240),
                         (210,225,248), fnt)
    return img

def make_bg_dark(width=880, height=560):
    img  = Image.new("RGB", (width, height))
    draw = ImageDraw.Draw(img)
    for y in range(height):
        draw.line([(0,y),(width,y)],
                  fill=(int(10+(y/height)*14), int(18+(y/height)*10), int(40+(y/height)*28)))
    cx, cy = width//2, height//2
    for radius in range(260, 0, -7):
        v = int(8*(1-radius/260))
        draw.ellipse([(cx-radius,cy-radius),(cx+radius,cy+radius)],
                     outline=(20+v,35+v,80+v*2))
    fnt = _get_font(15)
    _draw_script_pattern(draw, width, height,
                         lambda: (random.randint(20,50), random.randint(35,65), random.randint(75,105)),
                         (18,28,65), fnt)
    return img

_bg_light_photo = None
_bg_dark_photo  = None

def get_bg_photo():
    global _bg_light_photo, _bg_dark_photo
    if is_dark.get():
        if _bg_dark_photo is None:
            _bg_dark_photo = ImageTk.PhotoImage(make_bg_dark())
        return _bg_dark_photo
    else:
        if _bg_light_photo is None:
            _bg_light_photo = ImageTk.PhotoImage(make_bg_light())
        return _bg_light_photo

# ============================================================
# ---------- CANVAS LAYOUT -----------------------------------
# ============================================================
login_canvas = Canvas(root, width=880, height=560, highlightthickness=0)
login_canvas.pack(fill="both", expand=True)
trans_canvas = Canvas(root, width=880, height=560, highlightthickness=0)

_login_bg_item = None
_trans_bg_item = None

def refresh_canvas_bg():
    global _login_bg_item, _trans_bg_item
    photo = get_bg_photo()
    for canvas, attr in [(login_canvas,"_login_bg_item"),(trans_canvas,"_trans_bg_item")]:
        item = globals()[attr]
        if item is not None:
            try:
                canvas.itemconfig(item, image=photo)
                canvas.tag_lower(item)
                continue
            except Exception:
                globals()[attr] = None
        new_item = canvas.create_image(0, 0, anchor="nw", image=photo)
        canvas.tag_lower(new_item)
        globals()[attr] = new_item

# ============================================================
# ---------- LANGUAGE COLORS FOR GRAPH -----------------------
# ============================================================
LANG_COLORS = {
    "English": C_PRIMARY, "Hindi": "#F97316", "Kannada": C_PURPLE,
    "Tamil": C_GREEN, "Telugu": "#F59E0B", "French": "#06B6D4", "German": "#10B981",
}

# ============================================================
# ---------- TEXT TO SPEECH ----------------------------------
# ============================================================
def speak(text, lang_name):
    def run():
        try:
            if not text.strip():
                messagebox.showwarning("Warning", "No text to speak!"); return
            lang_code = gtts_lang.get(lang_name, "en")
            tts = gTTS(text=text, lang=lang_code)
            tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".mp3")
            tts.save(tmp.name); tmp.close()
            pygame.mixer.music.load(tmp.name)
            pygame.mixer.music.play()
            while pygame.mixer.music.get_busy(): pass
            os.remove(tmp.name)
        except Exception as e:
            messagebox.showerror("TTS Error", str(e))
    threading.Thread(target=run, daemon=True).start()

# ============================================================
# ---------- VOICE INPUT -------------------------------------
# ============================================================
is_listening = [False]
_last_input_was_voice = [False]

def start_voice_input():
    if is_listening[0]: return

    selected_lang = voice_lang_var.get()
    src_lang.set(selected_lang)
    lang_code = sr_lang_codes.get(selected_lang, "en-IN")

    mic_btn.config(text="🔴 Listening...", bg="#EF4444", state=DISABLED)
    input_text.delete("1.0", END)
    input_text.insert(END, f"🎤 Listening in {selected_lang}... Speak now!")
    is_listening[0] = True

    def recognize():
        recognizer = sr.Recognizer()
        
        # ✅ FIX: Set dynamic threshold AFTER calibration (not before)
        recognizer.pause_threshold = 2.0
        recognizer.non_speaking_duration = 0.8
        recognizer.phrase_threshold = 0.3

        try:
            mic_list = sr.Microphone.list_microphone_names()
            if not mic_list:
                root.after(0, lambda: _on_voice_error(
                    "No microphone found.\nCheck: Settings → Privacy → Microphone → Allow desktop apps."))
                return
        except Exception as e:
            root.after(0, lambda: _on_voice_error(
                f"Microphone access error: {e}\nEnsure pyaudio is installed: pip install pyaudio"))
            return

        try:
            with sr.Microphone() as source:
                # ✅ FIX: Calibrate FIRST, then enable dynamic threshold
                recognizer.adjust_for_ambient_noise(source, duration=1.0)
                recognizer.dynamic_energy_threshold = True  # ✅ Now set AFTER calibration
                
                root.after(0, lambda: input_text.delete("1.0", END) or
                           input_text.insert(END, f"🎤 Ready! Speak in {selected_lang} now..."))
                audio = recognizer.listen(source, timeout=15, phrase_time_limit=15)

            # ✅ FIX: Try primary code, fallback to generic if it fails
            try:
                spoken_text = recognizer.recognize_google(audio, language=lang_code)
            except sr.RequestError:
                fallback = fallback_lang_codes.get(lang_code, "en-US")
                spoken_text = recognizer.recognize_google(audio, language=fallback)
                
            root.after(0, lambda: _on_voice_success(spoken_text))

        except sr.WaitTimeoutError:
            root.after(0, lambda: _on_voice_error(
                "No speech detected within 15 seconds.\n• Make sure your microphone is not muted\n• Speak clearly after the prompt appears\n• Check Windows mic volume in Sound settings"))
        except sr.UnknownValueError:
            root.after(0, lambda: _on_voice_error(
                f"Could not understand speech in {selected_lang}.\n• Speak more clearly and closer to the mic\n• Reduce background noise\n• Try speaking a bit slower"))
        except sr.RequestError as e:
            root.after(0, lambda: _on_voice_error(
                f"Google Speech API error: {e}\n• Check your internet connection\n• Try again in a moment"))
        except OSError as e:
            root.after(0, lambda: _on_voice_error(
                f"Microphone hardware error: {e}\n• Is the microphone plugged in?\n• Check Windows Settings → Sound → Input\n• Try: pip uninstall pyaudio && pipwin install pyaudio"))
        except Exception as e:
            root.after(0, lambda: _on_voice_error(f"Unexpected error: {e}\nPlease try again."))

    threading.Thread(target=recognize, daemon=True).start()

def _on_voice_success(spoken_text):
    is_listening[0] = False
    _last_input_was_voice[0] = True  # ✅ Mark that voice was used
    mic_btn.config(text="🎤 Voice", bg=C_ORANGE, state=NORMAL)
    input_text.delete("1.0", END)
    input_text.insert(END, spoken_text)
    translate_text()

def _on_voice_error(msg):
    is_listening[0] = False
    _last_input_was_voice[0] = False
    mic_btn.config(text="🎤 Voice", bg=C_ORANGE, state=NORMAL)
    input_text.delete("1.0", END)
    messagebox.showwarning("🎤 Voice Input Error", msg)

# ============================================================
# ---------- GRAPH -------------------------------------------
# ============================================================
graph_frame = None

def show_graph():
    if not lang_usage:
        messagebox.showinfo("No Data", "No translations done yet!"); return
    main_content.place_forget()
    sidebar_frame.place_forget()
    _build_graph_frame()

def _build_graph_frame():
    global graph_frame
    t = theme()
    if graph_frame is not None:
        try: graph_frame.destroy()
        except: pass
    graph_frame = Frame(trans_canvas, bg=t["graph_bg"], highlightthickness=0)
    graph_frame.place(x=0, y=0, relwidth=1, relheight=1)
    draw_graph()

def draw_graph():
    global graph_frame
    if graph_frame is None: return
    t = theme()
    for w in graph_frame.winfo_children(): w.destroy()
    hdr = Frame(graph_frame, bg=C_PRIMARY, height=48)
    hdr.pack(fill="x"); hdr.pack_propagate(False)
    Label(hdr, text="📊  Language Usage Statistics",
          font=("Helvetica",13,"bold"), bg=C_PRIMARY, fg="#FFFFFF"
          ).pack(side="left", padx=16, pady=10)
    fig, ax = plt.subplots(figsize=(7,3.6), facecolor=t["graph_bg"])
    ax.set_facecolor(t["graph_ax_bg"])
    langs  = list(lang_usage.keys())
    counts = list(lang_usage.values())
    bars   = ax.bar(langs, counts,
                    color=[LANG_COLORS.get(l,C_PRIMARY) for l in langs],
                    edgecolor="none", width=0.52)
    ax.set_title("Most Used Languages", color=t["graph_title_col"], fontsize=12, fontweight="bold", pad=8)
    ax.set_xlabel("Language",    color=t["graph_label_col"], fontsize=9)
    ax.set_ylabel("Usage Count", color=t["graph_label_col"], fontsize=9)
    ax.tick_params(colors=t["graph_tick_col"])
    for spine in ax.spines.values():
        spine.set_edgecolor(t["graph_spine_col"]); spine.set_linewidth(0.5)
    ax.yaxis.grid(True, color=t["graph_spine_col"], linestyle="--", linewidth=0.4, alpha=0.6)
    ax.set_axisbelow(True)
    for bar, count in zip(bars, counts):
        ax.text(bar.get_x()+bar.get_width()/2, bar.get_height()+0.05,
                str(count), ha="center", va="bottom",
                color=t["graph_val_col"], fontsize=9, fontweight="bold")
    legend_patches = [mpatches.Patch(color=LANG_COLORS.get(l,C_PRIMARY), label=l) for l in langs]
    ax.legend(handles=legend_patches, loc="upper right",
              facecolor=t["graph_ax_bg"], edgecolor=t["graph_spine_col"],
              labelcolor=t["graph_label_col"], fontsize=8)
    fig.tight_layout(pad=1.2)
    canvas_fig = FigureCanvasTkAgg(fig, master=graph_frame)
    canvas_fig.draw()
    canvas_fig.get_tk_widget().pack(fill="both", expand=True, padx=16, pady=8)
    plt.close(fig)
    btn_bar = Frame(graph_frame, bg=t["graph_bg"])
    btn_bar.pack(pady=(0,12))
    Button(btn_bar, text="⬅  Back to Translator",
           bg=C_PRIMARY, fg="#FFFFFF", font=("Helvetica",10,"bold"),
           relief="flat", cursor="hand2", padx=12, pady=6,
           command=_back_from_graph).pack()

def _back_from_graph():
    global graph_frame
    if graph_frame is not None:
        try: graph_frame.destroy()
        except: pass
        graph_frame = None
    sidebar_frame.place(x=0, y=0, width=190, relheight=1)
    main_content.place(x=190, y=0, relwidth=1, relheight=1, width=-190)

# ============================================================
# ---------- TRANSLATOR LAYOUT -------------------------------
# ============================================================
sidebar_frame = Frame(trans_canvas, bg=C_SIDEBAR, bd=0)
main_content  = Frame(trans_canvas, bg=C_BG, bd=0)

def show_translator_frame():
    login_canvas.pack_forget()
    trans_canvas.pack(fill="both", expand=True)
    refresh_canvas_bg()
    sidebar_frame.place(x=0, y=0, width=190, relheight=1)
    main_content.place(x=190, y=0, relwidth=1, relheight=1, width=-190)
    apply_theme()

# ---- SIDEBAR ----
sidebar_hdr = Frame(sidebar_frame, bg=C_PRIMARY, height=90)
sidebar_hdr.pack(fill="x"); sidebar_hdr.pack_propagate(False)
Label(sidebar_hdr, text="👤", font=("Helvetica",26), bg=C_PRIMARY, fg="#FFFFFF").pack(pady=(12,2))

user_label = Label(sidebar_frame, text="", font=("Helvetica",11,"bold"),
                   bg=C_SIDEBAR, fg="#FFFFFF", wraplength=172)
user_label.pack(pady=(6,2))
login_time_label = Label(sidebar_frame, text="", font=("Helvetica",8),
                         bg=C_SIDEBAR, fg=C_SIDEBAR_FG)
login_time_label.pack(pady=(0,6))
ttk.Separator(sidebar_frame, orient="horizontal").pack(fill="x", padx=10, pady=4)
count_label = Label(sidebar_frame, text="🔤 Translations: 0",
                    font=("Helvetica",9), bg=C_SIDEBAR, fg=C_SIDEBAR_FG)
count_label.pack(pady=3)
most_used_label = Label(sidebar_frame, text="🌐 Most Used: —",
                        font=("Helvetica",9), bg=C_SIDEBAR, fg=C_SIDEBAR_FG, wraplength=172)
most_used_label.pack(pady=3)
ttk.Separator(sidebar_frame, orient="horizontal").pack(fill="x", padx=10, pady=6)

_sidebar_buttons = []

def make_sidebar_btn(parent, text, cmd):
    btn = Button(parent, text=text, command=cmd,
                 bg=C_SIDEBAR_BTN, fg="#FFFFFF",
                 font=("Helvetica",9), relief="flat",
                 anchor="w", padx=12, cursor="hand2", width=20)
    btn.pack(fill="x", padx=8, pady=2)
    btn.bind("<Enter>", lambda e, b=btn: b.config(bg=C_SIDEBAR_HVR))
    btn.bind("<Leave>", lambda e, b=btn: b.config(bg=theme()["sidebar_btn"]))
    _sidebar_buttons.append(btn)
    return btn

def toggle_dark_mode():
    is_dark.set(not is_dark.get())
    apply_theme()

def clear_all_text():
    input_text.delete("1.0", END)
    output_text.delete("1.0", END)

def show_history():
    if not history_list:
        messagebox.showinfo("History", "No translation history yet!"); return
    t = theme()
    win = Toplevel(root)
    win.title("Translation History")
    win.geometry("580x430")
    win.config(bg=t["bg"])
    hdr = Frame(win, bg=C_PURPLE, height=46)
    hdr.pack(fill="x"); hdr.pack_propagate(False)
    Label(hdr, text="📜  Translation History",
          font=("Helvetica",12,"bold"), bg=C_PURPLE, fg="#FFFFFF"
          ).pack(side="left", padx=14, pady=10)
    Button(hdr, text="📊 Open Excel File",
           bg=C_GREEN, fg="#FFFFFF",
           font=("Helvetica",9,"bold"), relief="flat",
           cursor="hand2", padx=8,
           command=open_history_excel
           ).pack(side="right", padx=10, pady=8)
    txt = Text(win, bg=t["text_bg"], fg=t["text_fg"],
               font=("Helvetica",9), relief="flat",
               insertbackground=t["text_fg"], padx=8, pady=6)
    txt.pack(fill="both", expand=True, padx=12, pady=8)
    for item in reversed(history_list[-30:]):
        txt.insert(END, item + "\n" + "─"*52 + "\n")
    txt.config(state=DISABLED)
    ftr = Frame(win, bg=t["bg"])
    ftr.pack(pady=6)
    Button(ftr, text="📊 Open in Excel",
           bg=C_GREEN, fg="#FFFFFF",
           font=("Helvetica",10,"bold"), relief="flat",
           cursor="hand2", padx=12, pady=5,
           command=open_history_excel).pack(side="left", padx=8)
    Button(ftr, text="✖ Close",
           bg=C_GRAY_BTN, fg="#FFFFFF",
           font=("Helvetica",10), relief="flat",
           cursor="hand2", padx=12, pady=5,
           command=win.destroy).pack(side="left", padx=8)

def show_about():
    messagebox.showinfo("About",
        "🌐 Language Detection System\n\n"
        "• ML-based language detection\n"
        "• Translates 7 languages\n"
        "• 🎤 Voice input in any language\n"
        "• Virtual keyboard for Indic scripts\n"
        "• Text-to-speech output\n"
        "• Dark / Light mode\n"
        "• 📊 History saved to Excel automatically\n\n"
        "Built with Python & Tkinter")

def change_font_size(delta):
    try: cur = int(str(input_text.cget("font")).split()[-1])
    except: cur = 10
    new = max(8, min(20, cur + delta))
    input_text.config(font=("Helvetica", new))
    output_text.config(font=("Helvetica", new))

def logout():
    clear_session()
    current_user[0] = ""
    translation_count[0] = 0
    history_list.clear()
    trans_canvas.pack_forget()
    login_canvas.pack(fill="both", expand=True)
    refresh_canvas_bg()
    username_entry.delete(0, END)
    password_entry.delete(0, END)

make_sidebar_btn(sidebar_frame, "🌙  Dark Mode",    toggle_dark_mode)
make_sidebar_btn(sidebar_frame, "📊  Statistics",   show_graph)
make_sidebar_btn(sidebar_frame, "📜  History",      show_history)
make_sidebar_btn(sidebar_frame, "📂  Open Excel",   open_history_excel)
make_sidebar_btn(sidebar_frame, "🗑   Clear All",   clear_all_text)
make_sidebar_btn(sidebar_frame, "🔍  Font +",       lambda: change_font_size(2))
make_sidebar_btn(sidebar_frame, "🔎  Font −",       lambda: change_font_size(-2))
make_sidebar_btn(sidebar_frame, "ℹ   About",        show_about)
ttk.Separator(sidebar_frame, orient="horizontal").pack(fill="x", padx=10, pady=8)
logout_btn = make_sidebar_btn(sidebar_frame, "🚪  Logout", logout)
logout_btn.config(bg="#7F1D1D", fg="#FCA5A5")
logout_btn.bind("<Enter>", lambda e: logout_btn.config(bg=C_RED_BTN))
logout_btn.bind("<Leave>", lambda e: logout_btn.config(bg="#7F1D1D"))

# ============================================================
# ---------- MAIN CONTENT ------------------------------------
# ============================================================
history_list = []

header_bar = Frame(main_content, bg=C_PRIMARY, height=46)
header_bar.pack(fill="x"); header_bar.pack_propagate(False)
Label(header_bar, text="🌐  Language Detection System",
      font=("Helvetica",13,"bold"), bg=C_PRIMARY, fg="#FFFFFF"
      ).pack(side="left", padx=16, pady=10)
hdr_toggle = Button(header_bar, text="🌙",
                    font=("Helvetica",11), bg=C_PRIMARY_DK, fg="#FFFFFF",
                    relief="flat", cursor="hand2", padx=8,
                    command=toggle_dark_mode)
hdr_toggle.pack(side="right", padx=10, pady=8)

card = Frame(main_content, bg=C_CARD,
             highlightthickness=1, highlightbackground=C_BORDER)
card.pack(fill="both", expand=True, padx=16, pady=12)

voice_row = Frame(card, bg=C_CARD)
voice_row.pack(pady=(10,4), padx=14, anchor="w")
Label(voice_row, text="🎤  Speak in:", font=("Helvetica",9),
      bg=C_CARD, fg=C_TEXT_SEC).grid(row=0, column=0, padx=(0,6))
voice_lang_var  = StringVar(value="English")
voice_lang_menu = ttk.Combobox(voice_row, textvariable=voice_lang_var,
                                values=list(languages.keys()), width=11, state="readonly")
voice_lang_menu.grid(row=0, column=1)

def sync_voice_lang(event=None):
    voice_lang_var.set(src_lang.get())

Label(card, text="Input Text", font=("Helvetica",9,"bold"),
      bg=C_CARD, fg=C_PURPLE).pack(anchor="w", padx=14, pady=(4,2))

input_text = Text(card, height=4, width=52, font=("Helvetica",10),
                  bg=C_CARD, fg=C_TEXT, insertbackground=C_TEXT,
                  relief="solid", bd=1, highlightthickness=2,
                  highlightbackground=C_BORDER, highlightcolor=C_PRIMARY)
input_text.pack(pady=(0,6), padx=14)

lang_row = Frame(card, bg=C_CARD)
lang_row.pack(pady=4)

src_lang = ttk.Combobox(lang_row, values=list(languages.keys()), width=14)
src_lang.set("English")
src_lang.grid(row=0, column=0, padx=6)
src_lang.bind("<<ComboboxSelected>>", sync_voice_lang)

arrow_lbl = Label(lang_row, text="→", font=("Helvetica",16,"bold"),
                  bg=C_CARD, fg=C_PURPLE)
arrow_lbl.grid(row=0, column=1, padx=4)

dest_lang = ttk.Combobox(lang_row, values=list(languages.keys()), width=14)
dest_lang.set("Hindi")
dest_lang.grid(row=0, column=2, padx=6)

def translate_text():
    # ✅ FIX: DO NOT reset _last_input_was_voice here - it's needed for Excel save
    # _last_input_was_voice[0] = False  # ← REMOVED!
    
    text = input_text.get("1.0", END).strip()
    if not text or text.startswith("🎤"):
        messagebox.showwarning("Warning", "Enter text or use Voice Input"); return
    detected = detect_language(text)
    src_lang.set(detected)
    src  = languages[detected]
    dest = languages[dest_lang.get()]
    if src == dest:
        messagebox.showinfo("Info", "Source and destination are the same!"); return
    output_text.delete("1.0", END)
    output_text.insert(END, "Translating…")
    translate_btn.config(state=DISABLED, text="⏳ Wait…", bg=C_GRAY_BTN)
    def run():
        try:
            result = smart_translate(text, src, dest)
            root.after(0, lambda: _show_result(result, detected, text, dest_lang.get()))
        except Exception as e:
            root.after(0, lambda: _show_error(str(e)))
    threading.Thread(target=run, daemon=True).start()

def _show_result(result, detected, original, dest_name):
    output_text.delete("1.0", END)
    output_text.insert(END, result)
    output_text.config(highlightbackground=C_PURPLE, highlightcolor=C_PURPLE)
    translate_btn.config(state=NORMAL, text="Translate", bg=C_GREEN)

    translation_count[0] += 1
    count_label.config(text=f"🔤 Translations: {translation_count[0]}")
    lang_usage[detected]  = lang_usage.get(detected,  0) + 1
    lang_usage[dest_name] = lang_usage.get(dest_name, 0) + 1
    most = max(lang_usage, key=lang_usage.get)
    most_used_label.config(text=f"🌐 Most Used: {most}")

    timestamp = datetime.now().strftime("%H:%M:%S")
    icon  = "🎤" if _last_input_was_voice[0] else "⌨"
    
    entry = (f"[{timestamp}] {icon} {detected} → {dest_name}\n"
             f"  IN:  {original[:60]}\n  OUT: {result[:60]}")
    history_list.append(entry)

    # Queue Excel save in background thread
    threading.Thread(
        target=save_to_excel,
        args=(icon, current_user[0], detected, dest_name, original, result),
        daemon=True
    ).start()
    
    # ✅ FIX: Reset voice flag HERE, after Excel save is queued
    _last_input_was_voice[0] = False

def _show_error(err):
    output_text.delete("1.0", END)
    translate_btn.config(state=NORMAL, text="Translate", bg=C_GREEN)
    messagebox.showerror("Error", err)

def voice_input_clicked():
    src_lang.set(voice_lang_var.get())
    start_voice_input()

btn_row = Frame(card, bg=C_CARD)
btn_row.pack(pady=6)

translate_btn = Button(btn_row, text="Translate", command=translate_text,
                       bg=C_GREEN, fg="#FFFFFF", font=("Helvetica",10,"bold"),
                       padx=12, pady=4, relief="flat", cursor="hand2")
translate_btn.grid(row=0, column=0, padx=5)
translate_btn.bind("<Enter>", lambda e: translate_btn.config(bg=C_GREEN_DK))
translate_btn.bind("<Leave>", lambda e: translate_btn.config(bg=C_GREEN))

kb_btn = Button(btn_row, text="⌨  Keyboard", bg=C_PRIMARY, fg="#FFFFFF",
                font=("Helvetica",9), relief="flat", cursor="hand2", padx=10, pady=4,
                command=lambda: open_virtual_keyboard())
kb_btn.grid(row=0, column=1, padx=5)
kb_btn.bind("<Enter>", lambda e: kb_btn.config(bg=C_PRIMARY_DK))
kb_btn.bind("<Leave>", lambda e: kb_btn.config(bg=C_PRIMARY))

mic_btn = Button(btn_row, text="🎤 Voice", command=voice_input_clicked,
                 bg=C_ORANGE, fg="#FFFFFF", font=("Helvetica",9,"bold"),
                 relief="flat", cursor="hand2", padx=10, pady=4)
mic_btn.grid(row=0, column=2, padx=5)
mic_btn.bind("<Enter>", lambda e: mic_btn.config(bg=C_ORANGE_DK))
mic_btn.bind("<Leave>", lambda e: mic_btn.config(bg=C_ORANGE))

clr_btn = Button(btn_row, text="↺  Reset", command=clear_all_text,
                 bg=C_GRAY_BTN, fg="#FFFFFF", font=("Helvetica",9),
                 relief="flat", cursor="hand2", padx=10, pady=4)
clr_btn.grid(row=0, column=3, padx=5)
clr_btn.bind("<Enter>", lambda e: clr_btn.config(bg="#6B7280"))
clr_btn.bind("<Leave>", lambda e: clr_btn.config(bg=C_GRAY_BTN))

Label(card, text="Translation Output", font=("Helvetica",9,"bold"),
      bg=C_CARD, fg=C_PURPLE).pack(anchor="w", padx=14, pady=(6,2))

output_text = Text(card, height=4, width=52, font=("Helvetica",10),
                   bg="#FAF5FF", fg=C_TEXT, insertbackground=C_TEXT,
                   relief="solid", bd=1, highlightthickness=2,
                   highlightbackground=C_BORDER, highlightcolor=C_PURPLE)
output_text.pack(pady=(0,6), padx=14)

tts_row = Frame(card, bg=C_CARD)
tts_row.pack(pady=(2,8))
tts_in = Button(tts_row, text="🔊 Speak Input", bg=C_PURPLE, fg="#FFFFFF",
                relief="flat", cursor="hand2", padx=10, pady=4,
                command=lambda: speak(input_text.get("1.0",END), src_lang.get()))
tts_in.grid(row=0, column=0, padx=8)
tts_in.bind("<Enter>", lambda e: tts_in.config(bg=C_PURPLE_DK))
tts_in.bind("<Leave>", lambda e: tts_in.config(bg=C_PURPLE))

tts_out = Button(tts_row, text="🔊 Speak Output", bg=C_PURPLE, fg="#FFFFFF",
                 relief="flat", cursor="hand2", padx=10, pady=4,
                 command=lambda: speak(output_text.get("1.0",END), dest_lang.get()))
tts_out.grid(row=0, column=1, padx=8)
tts_out.bind("<Enter>", lambda e: tts_out.config(bg=C_PURPLE_DK))
tts_out.bind("<Leave>", lambda e: tts_out.config(bg=C_PURPLE))

# ============================================================
# ---------- APPLY THEME -------------------------------------
# ============================================================
def apply_theme():
    t = theme()
    refresh_canvas_bg()
    login_canvas.config(bg=t["canvas_bg"])
    trans_canvas.config(bg=t["canvas_bg"])
    dm_text = "☀  Light Mode" if is_dark.get() else "🌙  Dark Mode"
    sidebar_frame.config(bg=t["sidebar"])
    sidebar_hdr.config(bg=C_PRIMARY)
    for lbl in (user_label, login_time_label, count_label, most_used_label):
        lbl.config(bg=t["sidebar"], fg=t["sidebar_fg"])
    for btn in _sidebar_buttons:
        txt = str(btn.cget("text"))
        if "Mode" in txt: btn.config(text=dm_text)
        if "Logout" not in txt: btn.config(bg=t["sidebar_btn"], fg=t["sidebar_btn_fg"])
    main_content.config(bg=t["main_bg"])
    header_bar.config(bg=C_PRIMARY)
    hdr_toggle.config(bg=C_PRIMARY_DK, text="☀" if is_dark.get() else "🌙")
    card.config(bg=t["text_bg"], highlightbackground=t["border"])
    for row in (voice_row, lang_row, btn_row, tts_row):
        row.config(bg=t["text_bg"])
    arrow_lbl.config(bg=t["text_bg"])
    for w in card.winfo_children():
        if isinstance(w, Label): w.config(bg=t["text_bg"])
    voice_row.winfo_children()[0].config(bg=t["text_bg"], fg=t["label_fg"])
    input_text.config(bg=t["text_bg"], fg=t["text_fg"],
                      insertbackground=t["text_fg"], highlightbackground=t["border"])
    output_text.config(fg=t["text_fg"], insertbackground=t["text_fg"],
                       bg=t["text_bg"] if is_dark.get() else "#FAF5FF")
    try:
        login_box.config(bg=t["login_box_bg"])
        for w in login_box.winfo_children():
            if isinstance(w, Label):
                w.config(bg=t["login_box_bg"], fg=t["label_fg"])
            elif isinstance(w, Entry):
                w.config(bg=t["text_bg"], fg=t["text_fg"], insertbackground=t["text_fg"])
            elif isinstance(w, Checkbutton):
                w.config(bg=t["login_box_bg"], fg=t["label_fg"],
                         selectcolor=t["text_bg"], activebackground=t["login_box_bg"])
            elif isinstance(w, Frame):
                w.config(bg=t["login_box_bg"])
    except Exception:
        pass

# ============================================================
# ---------- VIRTUAL KEYBOARD --------------------------------
# ============================================================
KEYBOARD_TABS = {
    "Kannada": {
        "ಸ್ವರ & ವ್ಯಂಜನ": [
            ["ಅ","ಆ","ಇ","ಈ","ಉ","ಊ","ಋ","ಎ","ಏ","ಐ"],
            ["ಒ","ಓ","ಔ","ಅಂ","ಅಃ","ಕ","ಖ","ಗ","ಘ","ಙ"],
            ["ಚ","ಛ","ಜ","ಝ","ಞ","ಟ","ಠ","ಡ","ಢ","ಣ"],
            ["ತ","ಥ","ದ","ಧ","ನ","ಪ","ಫ","ಬ","ಭ","ಮ"],
            ["ಯ","ರ","ಲ","ವ","ಶ","ಷ","ಸ","ಹ","ಳ","ಱ"],
        ],
        "ಮಾತ್ರೆ & ಚಿಹ್ನೆ": [
            ["ಾ","ಿ","ೀ","ು","ೂ","ೆ","ೇ","ೈ","ೊ","ೋ"],
            ["ೌ","್","ಂ","ಃ","ಁ","಼","ೱ","ೲ"," "," "],
            ["೦","೧","೨","೩","೪","೫","೬","೭","೮","೯"],
        ],
        "ಒತ್ತಕ್ಷರ": [
            ["ಕ್ಕ","ಕ್ತ","ಕ್ನ","ಕ್ಯ","ಕ್ರ","ಕ್ಲ","ಕ್ವ","ಕ್ಷ","ಕ್ಸ","ಕ್ಟ"],
            ["ಗ್ಗ","ಗ್ದ","ಗ್ಧ","ಗ್ನ","ಗ್ಯ","ಗ್ರ","ಗ್ಲ","ಗ್ವ","ಗ್ಧ","ಗ್ಭ"],
            ["ಚ್ಚ","ಜ್ಜ","ಜ್ಞ","ಟ್ಟ","ಡ್ಡ","ತ್ತ","ತ್ನ","ತ್ಯ","ತ್ರ","ತ್ವ"],
            ["ದ್ದ","ದ್ಧ","ದ್ನ","ದ್ಯ","ದ್ರ","ದ್ವ","ನ್ನ","ನ್ಯ","ನ್ರ","ನ್ವ"],
            ["ಲ್ಲ","ಲ್ಯ","ವ್ವ","ವ್ಯ","ಶ್ರ","ಷ್ಟ","ಸ್ತ","ಸ್ವ","ಕ್ಷ","ಜ್ಞ"],
        ],
        "ಸಂಖ್ಯೆ & ವಿಶೇಷ": [
            ["೦","೧","೨","೩","೪","೫","೬","೭","೮","೯"],
            ["0","1","2","3","4","5","6","7","8","9"],
            ["।","॥","ಽ",".",",","?","!",":",";","  "],
        ],
    },
    "Hindi": {
        "स्वर & व्यंजन": [
            ["अ","आ","इ","ई","उ","ऊ","ऋ","ए","ऐ","ओ"],
            ["औ","अं","अः","क","ख","ग","घ","ङ","च","छ"],
            ["ज","झ","ञ","ट","ठ","ड","ढ","ण","त","थ"],
            ["द","ध","न","प","फ","ब","भ","म","य","र"],
            ["ल","व","श","ष","स","ह","ळ","ड़","ढ़","ऱ"],
        ],
        "मात्रा & चिह्न": [
            ["ा","ि","ी","ु","ू","े","ै","ो","ौ","्"],
            ["ं","ः","ँ","़","ऽ","।","॥"," "," "," "],
            ["०","१","२","३","४","५","६","७","८","९"],
        ],
        "संयुक्त अक्षर": [
            ["क्क","क्त","क्न","क्य","क्र","क्ल","क्व","क्ष","क्स","क्ट"],
            ["ग्ग","ग्द","ग्ध","ग्न","ग्य","ग्र","ग्ल","ग्व","ग्म","ग्भ"],
            ["क्ष","त्र","ज्ञ","श्र","द्य","द्ध","ट्ट","त्त","प्र","ग्र"],
        ],
        "संख्या & विशेष": [
            ["०","१","२","३","४","५","६","७","८","९"],
            ["0","1","2","3","4","5","6","7","8","9"],
            ["।","॥","ऽ",".",",","?","!",":",";","  "],
        ],
    },
    "Tamil": {
        "உயிர் & மெய்": [
            ["அ","ஆ","இ","ஈ","உ","ஊ","எ","ஏ","ஐ","ஒ"],
            ["ஓ","ஔ","க","ங","ச","ஞ","ட","ண","த","ந"],
            ["ப","ம","ய","ர","ல","வ","ழ","ள","ற","ன"],
        ],
        "குறில் & நெடில்": [
            ["ா","ி","ீ","ு","ூ","ெ","ே","ை","ொ","ோ"],
            ["ௌ","்","ஂ","ஃ"," "," "," "," "," "," "],
            ["௦","௧","௨","௩","௪","௫","௬","௭","௮","௯"],
        ],
        "எண் & சிறப்பு": [
            ["௦","௧","௨","௩","௪","௫","௬","௭","௮","௯"],
            ["0","1","2","3","4","5","6","7","8","9"],
            ["।","॥",".",",","?","!",":",";","ஃ","  "],
        ],
    },
    "Telugu": {
        "స్వర & వ్యంజన": [
            ["అ","ఆ","ఇ","ఈ","ఉ","ఊ","ఋ","ఎ","ఏ","ఐ"],
            ["ఒ","ఓ","ఔ","అం","అః","క","ఖ","గ","ఘ","ఙ"],
            ["చ","ఛ","జ","ఝ","ఞ","ట","ఠ","డ","ఢ","ణ"],
            ["త","థ","ద","ధ","న","ప","ఫ","బ","భ","మ"],
            ["య","ర","ల","వ","శ","ష","స","హ","ళ","ఱ"],
        ],
        "మాత్ర & చిహ్న": [
            ["ా","ి","ీ","ు","ూ","ె","ే","ై","ొ","ో"],
            ["ౌ","్","ం","ః","ఁ","఼"," "," "," "," "],
            ["౦","౧","౨","౩","౪","౫","౬","౭","౮","౯"],
        ],
        "సంఖ్య & ప్రత్యేక": [
            ["౦","౧","౨","౩","౪","౫","౬","౭","౮","౯"],
            ["0","1","2","3","4","5","6","7","8","9"],
            ["।","॥",".",",","?","!",":",";","ఽ","  "],
        ],
    },
}

keyboard_window = None

def open_virtual_keyboard():
    global keyboard_window
    selected_lang = src_lang.get()
    if selected_lang not in KEYBOARD_TABS:
        messagebox.showinfo("Not Needed",
            f"'{selected_lang}' uses standard characters.\n"
            "Virtual keyboard available for:\n" + ", ".join(KEYBOARD_TABS.keys()))
        return
    if keyboard_window and keyboard_window.winfo_exists():
        keyboard_window.destroy()
    t = theme()
    keyboard_window = Toplevel(root)
    keyboard_window.title(f"⌨  {selected_lang} Virtual Keyboard")
    keyboard_window.config(bg=t["bg"]); keyboard_window.resizable(True, True)
    kb_hdr = Frame(keyboard_window, bg=C_PURPLE, height=38)
    kb_hdr.pack(fill="x"); kb_hdr.pack_propagate(False)
    Label(kb_hdr, text=f"⌨  {selected_lang} Virtual Keyboard",
          font=("Helvetica",10,"bold"), bg=C_PURPLE, fg="#FFFFFF"
          ).pack(side="left", padx=12, pady=8)
    notebook = ttk.Notebook(keyboard_window)
    notebook.pack(fill="both", expand=True, padx=6, pady=4)
    def insert_char(ch):
        if ch.strip() == "" and ch != " ": return
        input_text.insert(INSERT, ch); input_text.focus_set()
    for tab_name, rows in KEYBOARD_TABS[selected_lang].items():
        tab_frame = Frame(notebook, padx=4, pady=4, bg=t["text_bg"])
        notebook.add(tab_frame, text=tab_name)
        for row_chars in rows:
            row_frame = Frame(tab_frame, bg=t["text_bg"]); row_frame.pack(pady=1)
            for ch in row_chars:
                display = "⎵" if ch == " " else ch
                b = Button(row_frame, text=display, width=4,
                           font=("Helvetica",12), relief="flat",
                           bg=t["sidebar_btn"], fg=t["sidebar_btn_fg"],
                           activebackground=C_PRIMARY,
                           command=lambda c=ch: insert_char(c))
                b.pack(side=LEFT, padx=1, pady=1)
    util_frame = Frame(keyboard_window, pady=6, bg=t["bg"]); util_frame.pack()
    def backspace():
        try: input_text.delete("insert-1c", INSERT); input_text.focus_set()
        except: pass
    def clear_inp(): input_text.delete("1.0", END); input_text.focus_set()
    Button(util_frame, text="⌫  Backspace", command=backspace,
           bg="#F59E0B", fg="#FFFFFF", font=("Helvetica",9),
           relief="flat", padx=8, width=12).grid(row=0, column=0, padx=5)
    Button(util_frame, text="🗑  Clear All", command=clear_inp,
           bg=C_RED_BTN, fg="#FFFFFF", font=("Helvetica",9),
           relief="flat", padx=8, width=12).grid(row=0, column=1, padx=5)
    Button(util_frame, text="✔  Close", command=keyboard_window.destroy,
           bg=C_GREEN, fg="#FFFFFF", font=("Helvetica",9),
           relief="flat", padx=8, width=12).grid(row=0, column=2, padx=5)
    keyboard_window.attributes("-topmost", True)

def on_src_lang_change(event=None):
    global keyboard_window
    sync_voice_lang()
    if keyboard_window and keyboard_window.winfo_exists():
        keyboard_window.destroy(); open_virtual_keyboard()

src_lang.bind("<<ComboboxSelected>>", on_src_lang_change)

# ============================================================
# ---------- LOGIN PAGE --------------------------------------
# ============================================================
login_canvas.create_rectangle(0, 0, 880, 70,
                               fill=C_PRIMARY, outline=C_PRIMARY, tags="login_hdr")
login_canvas.create_text(440, 38, text="🌐  Language Detection System",
                          font=("Helvetica",18,"bold"), fill="#FFFFFF", tags="title")
login_canvas.create_text(440, 105, text="Speak  •  Translate  •  Understand",
                          font=("Helvetica",11,"italic"), fill=C_TEXT_SEC, tags="subtitle")

login_box = Frame(login_canvas, bg=C_CARD, bd=0,
                  highlightthickness=2, highlightbackground=C_BORDER)
login_canvas.create_window(440, 310, window=login_box, width=340, height=310)

Label(login_box, text="Username", font=("Helvetica",10,"bold"),
      bg=C_CARD, fg=C_TEXT).pack(pady=(14,2), anchor="w", padx=20)
username_entry = Entry(login_box, width=30, font=("Helvetica",11),
                       bg=C_CARD, fg=C_TEXT, insertbackground=C_TEXT,
                       relief="solid", bd=1, highlightthickness=2,
                       highlightbackground=C_BORDER, highlightcolor=C_PRIMARY)
username_entry.pack(pady=2, padx=20)

Label(login_box, text="Password", font=("Helvetica",10,"bold"),
      bg=C_CARD, fg=C_TEXT).pack(pady=(8,2), anchor="w", padx=20)
password_entry = Entry(login_box, width=30, show="*", font=("Helvetica",11),
                        bg=C_CARD, fg=C_TEXT, insertbackground=C_TEXT,
                        relief="solid", bd=1, highlightthickness=2,
                        highlightbackground=C_BORDER, highlightcolor=C_PRIMARY)
password_entry.pack(pady=2, padx=20)

show_pwd_var = BooleanVar()
def toggle_password():
    password_entry.config(show="" if show_pwd_var.get() else "*")
Checkbutton(login_box, text="Show Password", variable=show_pwd_var,
            command=toggle_password, bg=C_CARD, fg=C_TEXT_SEC,
            selectcolor=C_CARD, activebackground=C_CARD,
            font=("Helvetica",9)).pack(pady=3, anchor="w", padx=18)

def login():
    user = username_entry.get().strip()
    pwd  = password_entry.get()
    if not user or not pwd:
        messagebox.showwarning("Warning","Enter username and password"); return
    if user not in users:
        messagebox.showerror("Error", f"Username '{user}' not found!\nPlease register."); return
    stored = users[user]
    stored_pwd = stored["password"] if isinstance(stored, dict) else stored
    if stored_pwd != pwd:
        messagebox.showerror("❌ Wrong Password",
                             f"Incorrect password for '{user}'.\nPlease try again.")
        password_entry.delete(0, END); password_entry.focus_set(); return
    save_session(user, pwd)
    current_user[0] = user
    email_str = stored["email"] if isinstance(stored, dict) and stored.get("email") else ""
    user_label.config(text=f"{user}\n{email_str}" if email_str else user)
    login_time_label.config(text=datetime.now().strftime("Login: %H:%M"))
    translation_count[0] = 0
    count_label.config(text="🔤 Translations: 0")
    most_used_label.config(text="🌐 Most Used: —")
    show_translator_frame()

username_entry.bind("<Return>", lambda e: password_entry.focus_set())
password_entry.bind("<Return>", lambda e: login())

btn_frame_login = Frame(login_box, bg=C_CARD)
btn_frame_login.pack(pady=8)
login_btn = Button(btn_frame_login, text="Login", command=login,
                   bg=C_GREEN, fg="#FFFFFF", font=("Helvetica",10,"bold"),
                   width=11, relief="flat", cursor="hand2", pady=5)
login_btn.grid(row=0, column=0, padx=6)
login_btn.bind("<Enter>", lambda e: login_btn.config(bg=C_GREEN_DK))
login_btn.bind("<Leave>", lambda e: login_btn.config(bg=C_GREEN))

reg_open_btn = Button(btn_frame_login, text="Register",
                      command=lambda: show_register_page(),
                      bg=C_PRIMARY, fg="#FFFFFF", font=("Helvetica",10),
                      width=11, relief="flat", cursor="hand2", pady=5)
reg_open_btn.grid(row=0, column=1, padx=6)
reg_open_btn.bind("<Enter>", lambda e: reg_open_btn.config(bg=C_PRIMARY_DK))
reg_open_btn.bind("<Leave>", lambda e: reg_open_btn.config(bg=C_PRIMARY))

login_toggle_btn = Button(login_canvas, text="🌙", command=toggle_dark_mode,
                           bg=C_PRIMARY_DK, fg="#FFFFFF", font=("Helvetica",11),
                           relief="flat", cursor="hand2", padx=6, pady=2)
login_canvas.create_window(844, 38, window=login_toggle_btn)

# ============================================================
# ---------- REGISTER PAGE  (Username + Email + Password) ----
# ============================================================
register_box = Frame(login_canvas, bg=C_CARD, bd=0,
                     highlightthickness=2, highlightbackground=C_BORDER)
reg_hdr = Frame(register_box, bg=C_PURPLE, height=38)
reg_hdr.pack(fill="x"); reg_hdr.pack_propagate(False)
Label(reg_hdr, text="Create Account", font=("Helvetica",12,"bold"),
      bg=C_PURPLE, fg="#FFFFFF").pack(side="left", padx=14, pady=8)

Label(register_box, text="Username", font=("Helvetica",10,"bold"),
      bg=C_CARD, fg=C_TEXT).pack(pady=(10,2), anchor="w", padx=20)
reg_username = Entry(register_box, width=28, font=("Helvetica",11),
                     bg=C_CARD, fg=C_TEXT, insertbackground=C_TEXT,
                     relief="solid", bd=1, highlightthickness=2,
                     highlightbackground=C_BORDER, highlightcolor=C_PRIMARY)
reg_username.pack(pady=2, padx=20)

Label(register_box, text="Email Address", font=("Helvetica",10,"bold"),
      bg=C_CARD, fg=C_TEXT).pack(pady=(7,2), anchor="w", padx=20)
reg_email = Entry(register_box, width=28, font=("Helvetica",11),
                  bg=C_CARD, fg=C_TEXT, insertbackground=C_TEXT,
                  relief="solid", bd=1, highlightthickness=2,
                  highlightbackground=C_BORDER, highlightcolor=C_PRIMARY)
reg_email.pack(pady=2, padx=20)

Label(register_box, text="Password", font=("Helvetica",10,"bold"),
      bg=C_CARD, fg=C_TEXT).pack(pady=(7,2), anchor="w", padx=20)
reg_password = Entry(register_box, width=28, show="*", font=("Helvetica",11),
                     bg=C_CARD, fg=C_TEXT, insertbackground=C_TEXT,
                     relief="solid", bd=1, highlightthickness=2,
                     highlightbackground=C_BORDER, highlightcolor=C_PRIMARY)
reg_password.pack(pady=2, padx=20)

Label(register_box, text="Confirm Password", font=("Helvetica",10,"bold"),
      bg=C_CARD, fg=C_TEXT).pack(pady=(7,2), anchor="w", padx=20)
reg_confirm = Entry(register_box, width=28, show="*", font=("Helvetica",11),
                    bg=C_CARD, fg=C_TEXT, insertbackground=C_TEXT,
                    relief="solid", bd=1, highlightthickness=2,
                    highlightbackground=C_BORDER, highlightcolor=C_PRIMARY)
reg_confirm.pack(pady=2, padx=20)

def register():
    user  = reg_username.get().strip()
    email = reg_email.get().strip()
    pwd   = reg_password.get()
    conf  = reg_confirm.get()
    if not user or not pwd:
        messagebox.showwarning("Warning","Fill all required fields (Username & Password)"); return
    if "@" not in email or "." not in email.split("@")[-1]:
        messagebox.showerror("Invalid Email",
            "Please enter a valid email address.\nExample: name@gmail.com"); return
    if pwd != conf:
        messagebox.showerror("Error","Passwords do not match!"); return
    if len(pwd) < 6:
        messagebox.showerror("Weak Password","Password must be at least 6 characters."); return
    if user in users:
        messagebox.showerror("Error","Username already exists!"); return
    users[user] = {"password": pwd, "email": email}
    save_users(users)
    messagebox.showinfo("✅ Registered!",
        f"Account created successfully!\n\nUsername: {user}\nEmail: {email}\n\nPlease Sign In.")
    hide_register_page()
    username_entry.delete(0, END); username_entry.insert(0, user)
    password_entry.delete(0, END); password_entry.insert(0, pwd)

reg_btn_frame = Frame(register_box, bg=C_CARD)
reg_btn_frame.pack(pady=8)
reg_submit = Button(reg_btn_frame, text="Register", command=register,
                    bg=C_GREEN, fg="#FFFFFF", font=("Helvetica",10,"bold"),
                    width=11, relief="flat", cursor="hand2", pady=5)
reg_submit.grid(row=0, column=0, padx=6)
reg_submit.bind("<Enter>", lambda e: reg_submit.config(bg=C_GREEN_DK))
reg_submit.bind("<Leave>", lambda e: reg_submit.config(bg=C_GREEN))
reg_back = Button(reg_btn_frame, text="Back",
                  command=lambda: hide_register_page(),
                  bg=C_GRAY_BTN, fg="#FFFFFF", font=("Helvetica",10),
                  width=11, relief="flat", cursor="hand2", pady=5)
reg_back.grid(row=0, column=1, padx=6)
reg_back.bind("<Enter>", lambda e: reg_back.config(bg="#6B7280"))
reg_back.bind("<Leave>", lambda e: reg_back.config(bg=C_GRAY_BTN))

register_win = None
def show_register_page():
    global register_win
    login_canvas.itemconfig("title",    state="hidden")
    login_canvas.itemconfig("subtitle", state="hidden")
    login_box.place_forget()
    register_win = login_canvas.create_window(440, 300, window=register_box,
                                               width=340, height=400)

def hide_register_page():
    if register_win: login_canvas.delete(register_win)
    login_canvas.itemconfig("title",    state="normal")
    login_canvas.itemconfig("subtitle", state="normal")
    login_canvas.create_window(440, 320, window=login_box, width=340, height=300)

# ============================================================
# ---------- AUTO-FILL & STARTUP -----------------------------
# ============================================================
if last_username and last_username in users:
    username_entry.insert(0, last_username)
    password_entry.insert(0, last_password)
    login_canvas.create_text(440, 480, text="✅  Auto-filled from last session",
                              font=("Helvetica",8), fill=C_GREEN, tags="autofill_msg")
elif last_username:
    username_entry.insert(0, last_username)

threading.Thread(target=init_history_excel, daemon=True).start()

def _init_backgrounds():
    global _bg_light_photo, _bg_dark_photo
    light_img = make_bg_light()
    dark_img  = make_bg_dark()
    def _apply():
        global _bg_light_photo, _bg_dark_photo
        _bg_light_photo = ImageTk.PhotoImage(light_img)
        _bg_dark_photo  = ImageTk.PhotoImage(dark_img)
        refresh_canvas_bg()
    root.after(0, _apply)

threading.Thread(target=_init_backgrounds, daemon=True).start()

root.mainloop()