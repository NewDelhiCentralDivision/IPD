#!/usr/bin/env python3
"""
Journey Distance & Fare Calculator — New Delhi Central Division
==================================================================

A desktop tool (Tkinter GUI) for building the "Journey Details" reimbursement
sheet for local road journeys within Delhi, at Rs. 11/km, Mode = "By Road".

Three ways to add a journey:
  1. Type manually
  2. Speak it (records from your microphone, Gemini transcribes + extracts fields)
  3. Photo (upload a photo of a travel note/slip, Gemini reads + extracts fields)

Distance between the two Delhi locations is estimated by asking Gemini
(as a Delhi roads/geography expert) for a realistic road-driving distance.

Output: an .xlsx file with the same columns as the original template:
From Date | From Time | From Place | To Date | To Time | To Place |
Mode | Distance (Km) | Fare Paid | Remarks

--------------------------------------------------------------------
SETUP
--------------------------------------------------------------------
1. Install dependencies:
       pip install -r requirements.txt

2. Get a Gemini API key from https://aistudio.google.com/apikey

3. Run:
       python journey_calculator.py

   The first time, paste your API key into the "Gemini API key" box and
   click "Save key" — it's stored locally in
   ~/.ndcd_journey_calculator/config.json (on your machine only, never sent
   anywhere except to Google's Gemini API for the calls you trigger).

   You can also set it via an environment variable instead of the box:
       export GEMINI_API_KEY="your-key-here"     (macOS/Linux)
       setx GEMINI_API_KEY "your-key-here"        (Windows)
--------------------------------------------------------------------
"""

import os
import sys
import json
import queue
import threading
import tempfile
import wave
from datetime import datetime, date

import tkinter as tk
from tkinter import ttk, messagebox, filedialog

# ---- Friendly dependency check --------------------------------------------
_MISSING = []
try:
    from google import genai
    from google.genai import types
except ImportError:
    _MISSING.append("google-genai")
try:
    import sounddevice as sd
    import numpy as np
except ImportError:
    _MISSING.append("sounddevice numpy")
try:
    from PIL import Image, ImageTk
except ImportError:
    _MISSING.append("Pillow")
try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
except ImportError:
    _MISSING.append("openpyxl")

if _MISSING:
    print("Missing required packages. Please run:\n")
    print(f"    pip install {' '.join(_MISSING)}\n")
    print("or simply:\n\n    pip install -r requirements.txt\n")
    sys.exit(1)

# -----------------------------------------------------------------------
# Config
# -----------------------------------------------------------------------
CONFIG_DIR = os.path.join(os.path.expanduser("~"), ".ndcd_journey_calculator")
CONFIG_PATH = os.path.join(CONFIG_DIR, "config.json")
GEMINI_MODEL = "gemini-2.5-flash"   # update here if Google renames/retires this model
RATE_PER_KM = 11
SAMPLE_RATE = 16000

HEADERS = ["From Date", "From Time", "From Place", "To Date", "To Time",
           "To Place", "Mode", "Distance (Km)", "Fare Paid", "Remarks"]


def load_saved_api_key():
    if os.environ.get("GEMINI_API_KEY"):
        return os.environ["GEMINI_API_KEY"]
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH) as f:
                return json.load(f).get("api_key", "")
        except Exception:
            return ""
    return ""


def save_api_key(key):
    os.makedirs(CONFIG_DIR, exist_ok=True)
    with open(CONFIG_PATH, "w") as f:
        json.dump({"api_key": key}, f)


def dmy(iso_or_text):
    """Convert an ISO (YYYY-MM-DD) date string to DD/MM/YYYY. Passes through
    anything already in another format unchanged."""
    if not iso_or_text:
        return ""
    s = iso_or_text.strip()
    for fmt in ("%Y-%m-%d",):
        try:
            return datetime.strptime(s, fmt).strftime("%d/%m/%Y")
        except ValueError:
            pass
    return s  # already DD/MM/YYYY or free text — leave as-is


def strip_code_fence(raw):
    raw = raw.strip()
    if raw.startswith("```"):
        raw = raw.split("\n", 1)[1] if "\n" in raw else raw
        if raw.endswith("```"):
            raw = raw[:-3]
        if raw.lower().startswith("json"):
            raw = raw[4:]
    return raw.strip()


# -----------------------------------------------------------------------
# Gemini calls
# -----------------------------------------------------------------------
class GeminiHelper:
    def __init__(self, api_key):
        self.client = genai.Client(api_key=api_key)

    def _json_call(self, contents):
        response = self.client.models.generate_content(
            model=GEMINI_MODEL,
            contents=contents,
            config=types.GenerateContentConfig(response_mime_type="application/json"),
        )
        return json.loads(strip_code_fence(response.text))

    def estimate_distance(self, from_place, to_place):
        prompt = f"""You are a Delhi/NCR local geography and road-routing expert used inside a
government office reimbursement tool.

Two locations are given. Both must be within Delhi (NCT of Delhi) premises —
localities, roads, government offices, post offices, landmarks, or well-known
areas of Delhi.

FROM: "{from_place}"
TO: "{to_place}"

Task:
1. Decide if each location is plausibly within Delhi (not another city/state).
   If ambiguous, assume it is a locality/office within Delhi unless it clearly
   names another city.
2. Estimate a realistic one-way ROAD driving distance in kilometers between
   these two points, following typical road routes (not straight-line
   distance). Use your knowledge of Delhi's roads, ring roads, and localities.
3. Round the distance to the nearest whole kilometer, minimum 1.

Respond with ONLY raw JSON in exactly this shape:
{{"from_in_delhi": true, "to_in_delhi": true, "distance_km": 12, "note": ""}}

If either location does not appear to be in Delhi, set that field to false
and briefly explain in "note"."""
        return self._json_call(prompt)

    def parse_audio(self, wav_path):
        uploaded = self.client.files.upload(file=wav_path)
        today_iso = date.today().isoformat()
        prompt = f"""Listen to this audio. A person is describing a local road journey
within Delhi, India, for a travel-reimbursement form.

Transcribe what they said, then extract the journey details.

Today's date is {today_iso} (ISO format) — use this to resolve relative or
partial dates (e.g. "20 August" with no year, or "today"/"yesterday"). If no
date is mentioned at all, use today's date.

Respond with ONLY raw JSON in exactly this shape (use "" for anything not
mentioned, times in 24-hour HH:MM, dates in ISO YYYY-MM-DD):
{{"from_place":"","from_date":"","from_time":"","to_place":"","to_date":"","to_time":"","remarks":""}}"""
        return self._json_call([prompt, uploaded])

    def parse_image(self, image_path):
        img = Image.open(image_path)
        today_iso = date.today().isoformat()
        prompt = f"""This photo shows a note, slip, or screenshot describing a local road
journey within Delhi, India, for a travel-reimbursement form. Read any text
in the image (OCR) and extract the journey details.

Today's date is {today_iso} (ISO format) — use this to resolve relative or
partial dates. If no date is found, use today's date.

Respond with ONLY raw JSON in exactly this shape (use "" for anything not
found, times in 24-hour HH:MM, dates in ISO YYYY-MM-DD):
{{"from_place":"","from_date":"","from_time":"","to_place":"","to_date":"","to_time":"","remarks":""}}"""
        return self._json_call([prompt, img])


# -----------------------------------------------------------------------
# GUI
# -----------------------------------------------------------------------
MAROON = "#6b1e26"
MAROON_DARK = "#4a1319"
GOLD = "#c8a24a"
GOLD_SOFT = "#e8d9b0"
PAPER = "#f7f2e7"
PAPER_DIM = "#efe7d6"
INK = "#241d18"
INK_SOFT = "#6b6255"
LINE = "#ddd0b3"
OK = "#2f6b45"
ERR = "#a3352b"


class JourneyApp:
    def __init__(self, root):
        self.root = root
        root.title("Journey Distance & Fare Calculator — NDCD")
        root.configure(bg=PAPER)
        root.geometry("980x760")
        root.minsize(860, 640)

        self.journeys = []           # list of dicts
        self.gemini = None
        self.recording = False
        self._audio_frames = []
        self._audio_stream = None
        self.last_calc = None        # {"distance":..,"fare":..}
        self.ui_queue = queue.Queue()

        self._build_style()
        self._build_ui()
        self.root.after(150, self._drain_queue)

        saved_key = load_saved_api_key()
        if saved_key:
            self.api_key_var.set(saved_key)
            self._init_gemini(silent=True)

    # ---------------- styling ----------------
    def _build_style(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TFrame", background=PAPER)
        style.configure("Card.TFrame", background="#fffdf8")
        style.configure("TLabel", background=PAPER, foreground=INK, font=("Segoe UI", 10))
        style.configure("Card.TLabel", background="#fffdf8", foreground=INK, font=("Segoe UI", 10))
        style.configure("Title.TLabel", background=PAPER, foreground=MAROON_DARK,
                         font=("Segoe UI Semibold", 19))
        style.configure("Sub.TLabel", background=PAPER, foreground=INK_SOFT, font=("Segoe UI", 10))
        style.configure("Section.TLabel", background="#fffdf8", foreground=MAROON_DARK,
                         font=("Segoe UI Semibold", 11))
        style.configure("Status.TLabel", background="#fffdf8", font=("Segoe UI", 9))
        style.configure("TButton", font=("Segoe UI Semibold", 10), padding=8)
        style.configure("Primary.TButton", background=MAROON, foreground="white")
        style.map("Primary.TButton", background=[("active", MAROON_DARK)])
        style.configure("Gold.TButton", background=GOLD, foreground=MAROON_DARK)
        style.map("Gold.TButton", background=[("active", "#b48f3c")])
        style.configure("TNotebook", background=PAPER)
        style.configure("TNotebook.Tab", font=("Segoe UI Semibold", 10), padding=(14, 8))
        style.configure("Treeview.Heading", font=("Segoe UI Semibold", 9), background=GOLD_SOFT,
                         foreground=MAROON_DARK)
        style.configure("Treeview", font=("Consolas", 9), rowheight=24)

    # ---------------- layout ----------------
    def _build_ui(self):
        outer = ttk.Frame(self.root, padding=18)
        outer.pack(fill="both", expand=True)

        # Top bar
        top = ttk.Frame(outer)
        top.pack(fill="x", pady=(0, 14))
        ttk.Label(top, text="Journey Distance & Fare Calculator", style="Title.TLabel").pack(anchor="w")
        ttk.Label(top, text="New Delhi Central Division · local road journeys within Delhi · ₹11/km · Mode: By Road",
                   style="Sub.TLabel").pack(anchor="w")

        # API key row
        key_card = ttk.Frame(outer, style="Card.TFrame", padding=12)
        key_card.pack(fill="x", pady=(0, 14))
        ttk.Label(key_card, text="Gemini API key:", style="Card.TLabel").grid(row=0, column=0, sticky="w")
        self.api_key_var = tk.StringVar()
        key_entry = ttk.Entry(key_card, textvariable=self.api_key_var, show="•", width=48)
        key_entry.grid(row=0, column=1, padx=8, sticky="w")
        ttk.Button(key_card, text="Save key", command=self._save_key_clicked).grid(row=0, column=2, padx=4)
        self.key_status = ttk.Label(key_card, text="No key loaded", style="Status.TLabel", foreground=ERR)
        self.key_status.grid(row=0, column=3, padx=10)
        key_card.grid_columnconfigure(4, weight=1)

        # Mode tabs
        mode_card = ttk.Frame(outer, style="Card.TFrame", padding=14)
        mode_card.pack(fill="x", pady=(0, 14))

        self.notebook = ttk.Notebook(mode_card)
        self.notebook.pack(fill="x")

        voice_tab = ttk.Frame(self.notebook, style="Card.TFrame", padding=12)
        photo_tab = ttk.Frame(self.notebook, style="Card.TFrame", padding=12)
        self.notebook.add(voice_tab, text="🎙  Speak")
        self.notebook.add(photo_tab, text="📷  Photo")

        # -- Voice tab --
        vrow = ttk.Frame(voice_tab, style="Card.TFrame")
        vrow.pack(fill="x")
        self.record_btn = ttk.Button(vrow, text="● Start recording", style="Primary.TButton",
                                      command=self._toggle_recording)
        self.record_btn.pack(side="left", padx=(0, 12))
        self.voice_status = ttk.Label(vrow, text="Click start, speak the journey, then click stop.",
                                       style="Status.TLabel", foreground=INK_SOFT)
        self.voice_status.pack(side="left")

        # -- Photo tab --
        prow = ttk.Frame(photo_tab, style="Card.TFrame")
        prow.pack(fill="x")
        ttk.Button(prow, text="Choose photo…", style="Primary.TButton",
                   command=self._choose_photo).pack(side="left", padx=(0, 12))
        self.photo_status = ttk.Label(prow, text="Upload a photo of a travel note/slip.",
                                       style="Status.TLabel", foreground=INK_SOFT)
        self.photo_status.pack(side="left")
        self.photo_preview_label = ttk.Label(photo_tab, style="Card.TLabel")
        self.photo_preview_label.pack(anchor="w", pady=(8, 0))

        # Shared form
        form_card = ttk.Frame(outer, style="Card.TFrame", padding=14)
        form_card.pack(fill="x", pady=(0, 14))
        ttk.Label(form_card, text="JOURNEY DETAILS", style="Section.TLabel").grid(
            row=0, column=0, columnspan=6, sticky="w", pady=(0, 10))

        labels = ["From place (Delhi)", "From date (DD/MM/YYYY)", "From time (HH:MM)",
                  "To place (Delhi)", "To date (DD/MM/YYYY)", "To time (HH:MM)"]
        self.form_vars = {k: tk.StringVar() for k in
                           ["from_place", "from_date", "from_time", "to_place", "to_date", "to_time", "remarks"]}

        grid_fields = [
            ("from_place", 1, 0), ("from_date", 1, 2), ("from_time", 1, 4),
            ("to_place", 2, 0), ("to_date", 2, 2), ("to_time", 2, 4),
        ]
        label_map = dict(zip(["from_place", "from_date", "from_time", "to_place", "to_date", "to_time"], labels))
        for key, r, c in grid_fields:
            ttk.Label(form_card, text=label_map[key], style="Card.TLabel").grid(row=r, column=c, sticky="w", padx=(0, 4))
            ttk.Entry(form_card, textvariable=self.form_vars[key], width=20).grid(
                row=r, column=c + 1, sticky="w", padx=(0, 16), pady=4)

        ttk.Label(form_card, text="Mode", style="Card.TLabel").grid(row=3, column=0, sticky="w", pady=(6, 0))
        ttk.Label(form_card, text="By Road (fixed)", style="Card.TLabel",
                  foreground=INK_SOFT, font=("Consolas", 10)).grid(row=3, column=1, sticky="w", pady=(6, 0))

        ttk.Label(form_card, text="Remarks (optional)", style="Card.TLabel").grid(row=4, column=0, sticky="w", pady=(8, 0))
        ttk.Entry(form_card, textvariable=self.form_vars["remarks"], width=60).grid(
            row=4, column=1, columnspan=5, sticky="w", pady=(8, 0))

        btn_row = ttk.Frame(form_card, style="Card.TFrame")
        btn_row.grid(row=5, column=0, columnspan=6, sticky="w", pady=(14, 0))
        ttk.Button(btn_row, text="Calculate distance & fare", style="Primary.TButton",
                   command=self._calculate_clicked).pack(side="left", padx=(0, 10))
        ttk.Button(btn_row, text="Clear form", command=self._clear_form).pack(side="left")

        self.calc_status = ttk.Label(form_card, text="", style="Status.TLabel")
        self.calc_status.grid(row=6, column=0, columnspan=6, sticky="w", pady=(8, 0))

        self.result_frame = ttk.Frame(form_card, style="Card.TFrame")
        self.result_frame.grid(row=7, column=0, columnspan=6, sticky="w", pady=(6, 0))
        self.result_label = ttk.Label(self.result_frame, text="", style="Card.TLabel",
                                       font=("Consolas", 11, "bold"), foreground=MAROON_DARK)
        self.result_label.pack(side="left", padx=(0, 14))
        self.add_btn = ttk.Button(self.result_frame, text="Add to journey list", style="Gold.TButton",
                                   command=self._add_journey, state="disabled")
        self.add_btn.pack(side="left")

        # Table
        table_card = ttk.Frame(outer, style="Card.TFrame", padding=14)
        table_card.pack(fill="both", expand=True)
        ttk.Label(table_card, text="JOURNEY LIST", style="Section.TLabel").pack(anchor="w", pady=(0, 8))

        cols = ["from_date", "from_time", "from_place", "to_date", "to_time",
                "to_place", "mode", "distance", "fare", "remarks"]
        self.tree = ttk.Treeview(table_card, columns=cols, show="headings", height=8)
        for c, h in zip(cols, HEADERS):
            self.tree.heading(c, text=h)
            self.tree.column(c, width=90, anchor="w")
        self.tree.column("from_place", width=130)
        self.tree.column("to_place", width=130)
        self.tree.column("remarks", width=160)
        self.tree.pack(fill="both", expand=True, side="top")

        table_btns = ttk.Frame(table_card, style="Card.TFrame")
        table_btns.pack(fill="x", pady=(8, 0))
        ttk.Button(table_btns, text="Remove selected", command=self._remove_selected).pack(side="left")
        self.totals_label = ttk.Label(table_btns, text="Total: 0 km · ₹0", style="Card.TLabel",
                                       font=("Consolas", 11, "bold"), foreground=MAROON_DARK)
        self.totals_label.pack(side="right", padx=(0, 4))

        export_row = ttk.Frame(outer)
        export_row.pack(fill="x", pady=(12, 0))
        self.export_btn = ttk.Button(export_row, text="⬇  Export Journey_Details.xlsx", style="Primary.TButton",
                                      command=self._export_xlsx, state="disabled")
        self.export_btn.pack(side="left")
        ttk.Label(export_row,
                  text="Distances are AI-estimated road distances within Delhi. Review before submitting.",
                  style="Sub.TLabel").pack(side="left", padx=14)

    # ---------------- API key ----------------
    def _init_gemini(self, silent=False):
        key = self.api_key_var.get().strip()
        if not key:
            self.key_status.config(text="No key loaded", foreground=ERR)
            return False
        try:
            self.gemini = GeminiHelper(key)
            self.key_status.config(text="Key loaded ✓", foreground=OK)
            return True
        except Exception as e:
            self.gemini = None
            self.key_status.config(text=f"Invalid key: {e}", foreground=ERR)
            if not silent:
                messagebox.showerror("Gemini key error", str(e))
            return False

    def _save_key_clicked(self):
        key = self.api_key_var.get().strip()
        if not key:
            messagebox.showwarning("No key", "Please paste your Gemini API key first.")
            return
        save_api_key(key)
        if self._init_gemini():
            messagebox.showinfo("Saved", "API key saved locally and loaded.")

    def _require_gemini(self):
        if self.gemini is None:
            if not self._init_gemini():
                messagebox.showwarning(
                    "Gemini API key needed",
                    "Please paste a Gemini API key at the top and click 'Save key' first.\n\n"
                    "Get one free at https://aistudio.google.com/apikey")
                return None
        return self.gemini

    # ---------------- voice recording ----------------
    def _toggle_recording(self):
        if self.recording:
            self._stop_recording()
        else:
            self._start_recording()

    def _start_recording(self):
        gemini = self._require_gemini()
        if gemini is None:
            return
        self._audio_frames = []
        self.recording = True
        self.record_btn.config(text="■ Stop recording")
        self.voice_status.config(text="Listening… speak the journey details.", foreground=ERR)

        def callback(indata, frames, time_info, status):
            self._audio_frames.append(indata.copy())

        try:
            self._audio_stream = sd.InputStream(
                samplerate=SAMPLE_RATE, channels=1, dtype="int16", callback=callback)
            self._audio_stream.start()
        except Exception as e:
            self.recording = False
            self.record_btn.config(text="● Start recording")
            self.voice_status.config(text=f"Microphone error: {e}", foreground=ERR)

    def _stop_recording(self):
        self.recording = False
        self.record_btn.config(text="● Start recording", state="disabled")
        self.voice_status.config(text="Processing…", foreground=INK_SOFT)
        try:
            if self._audio_stream:
                self._audio_stream.stop()
                self._audio_stream.close()
        except Exception:
            pass

        if not self._audio_frames:
            self.record_btn.config(state="normal")
            self.voice_status.config(text="No audio captured. Try again.", foreground=ERR)
            return

        audio = np.concatenate(self._audio_frames, axis=0)
        tmp_path = os.path.join(tempfile.gettempdir(), "ndcd_journey_voice.wav")
        with wave.open(tmp_path, "wb") as wf:
            wf.setnchannels(1)
            wf.setsampwidth(2)  # int16
            wf.setframerate(SAMPLE_RATE)
            wf.writeframes(audio.tobytes())

        threading.Thread(target=self._voice_worker, args=(tmp_path,), daemon=True).start()

    def _voice_worker(self, wav_path):
        try:
            result = self.gemini.parse_audio(wav_path)
            self.ui_queue.put(("voice_done", result, None))
        except Exception as e:
            self.ui_queue.put(("voice_done", None, str(e)))

    # ---------------- photo ----------------
    def _choose_photo(self):
        gemini = self._require_gemini()
        if gemini is None:
            return
        path = filedialog.askopenfilename(
            title="Choose a photo",
            filetypes=[("Images", "*.jpg *.jpeg *.png *.webp *.bmp"), ("All files", "*.*")])
        if not path:
            return

        try:
            img = Image.open(path)
            img.thumbnail((220, 160))
            self._photo_thumb = ImageTk.PhotoImage(img)
            self.photo_preview_label.config(image=self._photo_thumb)
        except Exception:
            pass

        self.photo_status.config(text="Reading photo…", foreground=INK_SOFT)
        threading.Thread(target=self._photo_worker, args=(path,), daemon=True).start()

    def _photo_worker(self, path):
        try:
            result = self.gemini.parse_image(path)
            self.ui_queue.put(("photo_done", result, None))
        except Exception as e:
            self.ui_queue.put(("photo_done", None, str(e)))

    # ---------------- shared queue drain (thread-safe UI updates) ----------------
    def _drain_queue(self):
        try:
            while True:
                kind, result, err = self.ui_queue.get_nowait()
                if kind == "voice_done":
                    self.record_btn.config(state="normal")
                    if err:
                        self.voice_status.config(text=f"Could not parse speech: {err}", foreground=ERR)
                    else:
                        self._fill_form(result)
                        self.voice_status.config(text="Fields filled in below — please review.", foreground=OK)
                elif kind == "photo_done":
                    if err:
                        self.photo_status.config(text=f"Could not read photo: {err}", foreground=ERR)
                    else:
                        self._fill_form(result)
                        self.photo_status.config(text="Fields filled in below — please review.", foreground=OK)
                elif kind == "distance_done":
                    self._handle_distance_result(result, err)
        except queue.Empty:
            pass
        self.root.after(150, self._drain_queue)

    def _fill_form(self, result):
        if not result:
            return
        if result.get("from_place"):
            self.form_vars["from_place"].set(result["from_place"])
        if result.get("from_date"):
            self.form_vars["from_date"].set(dmy(result["from_date"]))
        if result.get("from_time"):
            self.form_vars["from_time"].set(result["from_time"])
        if result.get("to_place"):
            self.form_vars["to_place"].set(result["to_place"])
        if result.get("to_date"):
            self.form_vars["to_date"].set(dmy(result["to_date"]))
        if result.get("to_time"):
            self.form_vars["to_time"].set(result["to_time"])
        if result.get("remarks"):
            self.form_vars["remarks"].set(result["remarks"])

    # ---------------- distance calc ----------------
    def _calculate_clicked(self):
        gemini = self._require_gemini()
        if gemini is None:
            return
        from_place = self.form_vars["from_place"].get().strip()
        to_place = self.form_vars["to_place"].get().strip()
        from_date = self.form_vars["from_date"].get().strip()
        to_date = self.form_vars["to_date"].get().strip()

        if not from_place or not to_place:
            self.calc_status.config(text="Please enter both From and To locations.", foreground=ERR)
            return
        if not from_date or not to_date:
            self.calc_status.config(text="Please enter both dates.", foreground=ERR)
            return

        self.calc_status.config(text="Estimating road distance within Delhi…", foreground=INK_SOFT)
        self.result_label.config(text="")
        self.add_btn.config(state="disabled")
        self.last_calc = None

        threading.Thread(target=self._distance_worker, args=(from_place, to_place), daemon=True).start()

    def _distance_worker(self, from_place, to_place):
        try:
            result = self.gemini.estimate_distance(from_place, to_place)
            self.ui_queue.put(("distance_done", result, None))
        except Exception as e:
            self.ui_queue.put(("distance_done", None, str(e)))

    def _handle_distance_result(self, result, err):
        if err:
            self.calc_status.config(text=f"Could not estimate distance: {err}", foreground=ERR)
            return
        if result.get("from_in_delhi") is False or result.get("to_in_delhi") is False:
            note = result.get("note") or "One of the locations does not appear to be within Delhi."
            self.calc_status.config(text=f"⚠ {note}", foreground=ERR)
            return

        distance = max(1, round(float(result.get("distance_km", 0))))
        fare = round(distance * RATE_PER_KM)
        self.last_calc = {"distance": distance, "fare": fare}
        self.result_label.config(text=f"Distance: {distance} km   ·   Fare: ₹{fare}")
        self.add_btn.config(state="normal")
        self.calc_status.config(text="Distance estimated. Review and add to the list.", foreground=OK)

    # ---------------- table management ----------------
    def _add_journey(self):
        if not self.last_calc:
            return
        entry = {
            "from_date": self.form_vars["from_date"].get().strip(),
            "from_time": self.form_vars["from_time"].get().strip(),
            "from_place": self.form_vars["from_place"].get().strip(),
            "to_date": self.form_vars["to_date"].get().strip(),
            "to_time": self.form_vars["to_time"].get().strip(),
            "to_place": self.form_vars["to_place"].get().strip(),
            "mode": "By Road",
            "distance": self.last_calc["distance"],
            "fare": self.last_calc["fare"],
            "remarks": self.form_vars["remarks"].get().strip(),
        }
        self.journeys.append(entry)
        self.tree.insert("", "end", values=[entry[c] for c in
                          ["from_date", "from_time", "from_place", "to_date", "to_time",
                           "to_place", "mode", "distance", "fare", "remarks"]])
        self._refresh_totals()
        self._clear_form()

    def _remove_selected(self):
        sel = self.tree.selection()
        if not sel:
            return
        for item in sel:
            idx = self.tree.index(item)
            self.tree.delete(item)
            del self.journeys[idx]
        self._refresh_totals()

    def _refresh_totals(self):
        total_dist = sum(j["distance"] for j in self.journeys)
        total_fare = sum(j["fare"] for j in self.journeys)
        self.totals_label.config(text=f"Total: {total_dist} km · ₹{total_fare}")
        self.export_btn.config(state="normal" if self.journeys else "disabled")

    def _clear_form(self):
        for v in self.form_vars.values():
            v.set("")
        self.result_label.config(text="")
        self.calc_status.config(text="")
        self.add_btn.config(state="disabled")
        self.last_calc = None

    # ---------------- export ----------------
    def _export_xlsx(self):
        if not self.journeys:
            return
        default_name = f"Journey_Details_{date.today().isoformat()}.xlsx"
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx", initialfile=default_name,
            filetypes=[("Excel Workbook", "*.xlsx")])
        if not path:
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "JourneyDetails"

        header_fill = PatternFill(start_color="C8A24A", end_color="C8A24A", fill_type="solid")
        header_font = Font(bold=True, color="4A1319")
        ws.append(HEADERS)
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center")

        for j in self.journeys:
            ws.append([
                j["from_date"], j["from_time"], j["from_place"],
                j["to_date"], j["to_time"], j["to_place"],
                j["mode"], j["distance"], j["fare"], j["remarks"],
            ])

        widths = [12, 10, 22, 12, 10, 22, 10, 14, 12, 30]
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

        wb.save(path)
        messagebox.showinfo("Exported", f"Saved to:\n{path}")


def main():
    root = tk.Tk()
    app = JourneyApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
