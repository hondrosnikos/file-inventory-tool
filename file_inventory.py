#!/usr/bin/env python3
"""
File Inventory Tool
--------------------
Καταγράφει σε αρχείο Excel (.xlsx) όλα τα αρχεία ενός φακέλου (και των
υποφακέλων του), με δυνατότητα φιλτραρίσματος βάσει:
  a) τύπου αρχείου (pdf, doc, docx, xls, xlsx, άλλα)
  b) ημερομηνίας δημιουργίας (από - έως)
  c) ημερομηνίας τελευταίας τροποποίησης (από - έως)
  d) ονόματος αρχείου (περιέχει το κείμενο που δίνεται)

Λειτουργεί σε Windows και macOS (χρειάζεται μόνο Python 3 + openpyxl).
"""

import os
import sys
import time
import threading
import platform
from datetime import datetime

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter


# ----------------------------------------------------------------------
# Χαρούμενη καλοκαιρινή παλέτα χρωμάτων ☀️🍉
# ----------------------------------------------------------------------

COLOR_BG = "#FFF6E5"          # απαλό αμμουδιά/βανίλια
COLOR_HEADER_BG = "#FF7A5C"   # κοραλί ηλιοβασίλεμα
COLOR_HEADER_FG = "#FFFFFF"
COLOR_SECTION_BG = "#FFE8B5"  # ανάλαφρο κίτρινο λεμονάδας
COLOR_SECTION_FG = "#1B4B5A"  # βαθύ πετρόλ (καλό contrast)
COLOR_ACCENT_TEAL = "#17A2A8" # τυρκουάζ θάλασσας
COLOR_ACCENT_PINK = "#FF6F91" # καρπούζι/φλαμίνγκο
COLOR_BTN_RUN_BG = "#19A974"  # tropical πράσινο (palm)
COLOR_BTN_RUN_FG = "#FFFFFF"
COLOR_BTN_SECONDARY_BG = "#FFC857"  # ηλιόλουστο κίτρινο
COLOR_BTN_SECONDARY_FG = "#1B4B5A"
COLOR_TEXT = "#1B4B5A"
COLOR_HINT = "#7A6651"
COLOR_ENTRY_BG = "#FFFFFF"
COLOR_STATUS_BG = "#D7F4E3"   # απαλό μέντα
FONT_TITLE = ("Helvetica", 15, "bold")
FONT_SECTION = ("Helvetica", 11, "bold")
FONT_NORMAL = ("Helvetica", 10)
FONT_HINT = ("Helvetica", 9)


# ----------------------------------------------------------------------
# Βοηθητικές συναρτήσεις
# ----------------------------------------------------------------------

def get_creation_date(path):
    """
    Επιστρέφει την ημερομηνία δημιουργίας ενός αρχείου ως datetime.
    - Windows: st_ctime είναι όντως η ημερομηνία δημιουργίας.
    - macOS: χρησιμοποιούμε st_birthtime αν υπάρχει (συνήθως υπάρχει).
    - Linux (σε περίπτωση δικτυακού δίσκου από Linux server): δεν υπάρχει
      πάντα birthtime, οπότε γίνεται fallback στο st_ctime (που εκεί
      δείχνει την ημ/νία τελευταίας αλλαγής metadata, καλύτερο διαθέσιμο).
    """
    stat = os.stat(path)
    if hasattr(stat, "st_birthtime"):
        ts = stat.st_birthtime
    else:
        ts = stat.st_ctime
    return datetime.fromtimestamp(ts)


def get_modified_date(path):
    return datetime.fromtimestamp(os.stat(path).st_mtime)


def parse_date(date_str):
    """Μετατρέπει string YYYY-MM-DD σε datetime ή None αν είναι κενό."""
    date_str = (date_str or "").strip()
    if not date_str:
        return None
    return datetime.strptime(date_str, "%Y-%m-%d")


def file_extension_category(filename):
    """Επιστρέφει την κατηγορία επέκτασης ενός αρχείου (χωρίς την τελεία)."""
    ext = os.path.splitext(filename)[1].lower().lstrip(".")
    return ext


# ----------------------------------------------------------------------
# Κύρια λογική σάρωσης
# ----------------------------------------------------------------------

KNOWN_EXTENSIONS = {"pdf", "doc", "docx", "xls", "xlsx"}


class ScanOptions:
    def __init__(self):
        self.root_folder = ""
        self.selected_types = set()      # π.χ. {"pdf", "docx", "others"}
        self.created_from = None
        self.created_to = None
        self.modified_from = None
        self.modified_to = None
        self.name_filter = ""            # κείμενο που πρέπει να περιέχει το filename
        self.case_sensitive = False


def matches_filters(filepath, filename, opts: ScanOptions):
    # --- Φίλτρο τύπου αρχείου ---
    if opts.selected_types:
        ext = file_extension_category(filename)
        if ext in KNOWN_EXTENSIONS:
            if ext not in opts.selected_types:
                return False
        else:
            if "others" not in opts.selected_types:
                return False

    # --- Φίλτρο ονόματος ---
    if opts.name_filter:
        name_to_check = filename if opts.case_sensitive else filename.lower()
        needle = opts.name_filter if opts.case_sensitive else opts.name_filter.lower()
        if needle not in name_to_check:
            return False

    # --- Ημερομηνίες (μόνο αν χρειάζεται να τις διαβάσουμε) ---
    needs_dates = any([
        opts.created_from, opts.created_to,
        opts.modified_from, opts.modified_to
    ])
    if needs_dates:
        try:
            created = get_creation_date(filepath)
            modified = get_modified_date(filepath)
        except OSError:
            return False

        if opts.created_from and created < opts.created_from:
            return False
        if opts.created_to and created > opts.created_to.replace(hour=23, minute=59, second=59):
            return False
        if opts.modified_from and modified < opts.modified_from:
            return False
        if opts.modified_to and modified > opts.modified_to.replace(hour=23, minute=59, second=59):
            return False

    return True


def count_files(root_folder, stop_flag=None, progress_callback=None):
    """Γρήγορη προ-μέτρηση συνολικών αρχείων, για να έχει νόημα ένα progress %."""
    total = 0
    dirs_seen = 0
    for dirpath, dirnames, filenames in os.walk(root_folder):
        if stop_flag and stop_flag.is_set():
            break
        total += len(filenames)
        dirs_seen += 1
        if progress_callback:
            progress_callback(total, dirs_seen, dirpath)
    return total


def scan_folder(opts: ScanOptions, progress_callback=None, stop_flag=None):
    """
    Σαρώνει αναδρομικά τον φάκελο opts.root_folder και επιστρέφει λίστα
    από tuples: (full_path, filename, modified_date, created_date)

    progress_callback(checked_count, matched_count, current_path, matched, finished)
    καλείται για κάθε αρχείο, ώστε το UI να μπορεί να δείξει live log.
    """
    results = []
    checked = 0
    for dirpath, dirnames, filenames in os.walk(opts.root_folder):
        if stop_flag and stop_flag.is_set():
            break
        for filename in filenames:
            full_path = os.path.join(dirpath, filename)
            checked += 1

            matched = matches_filters(full_path, filename, opts)
            if matched:
                try:
                    created = get_creation_date(full_path)
                    modified = get_modified_date(full_path)
                except OSError:
                    matched = False

            if matched:
                results.append((
                    full_path,
                    filename,
                    modified.strftime("%Y-%m-%d"),
                    created.strftime("%Y-%m-%d"),
                ))

            if progress_callback:
                progress_callback(checked, len(results), full_path, matched, False)

    if progress_callback:
        progress_callback(checked, len(results), None, False, True)

    return results


# ----------------------------------------------------------------------
# Εξαγωγή σε Excel
# ----------------------------------------------------------------------

def export_to_excel(results, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "File Inventory"

    headers = ["Full Path", "Filename", "Last Modified Date", "Creation Date"]
    ws.append(headers)

    header_font = Font(name="Arial", bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", start_color="4472C4")
    header_align = Alignment(horizontal="center", vertical="center")

    for col_idx, _ in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    body_font = Font(name="Arial", size=10)
    for row in results:
        ws.append(row)

    for row_cells in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=4):
        for cell in row_cells:
            cell.font = body_font

    # Πλάτη στηλών
    widths = [70, 35, 18, 18]
    for col_idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    # Auto filter
    last_row = ws.max_row if ws.max_row >= 1 else 1
    ws.auto_filter.ref = f"A1:D{last_row}"

    # Freeze πρώτης σειράς
    ws.freeze_panes = "A2"

    wb.save(output_path)


# ----------------------------------------------------------------------
# GUI
# ----------------------------------------------------------------------

class FileInventoryApp:
    def __init__(self, root):
        self.root = root
        self.root.title("🌴 File Inventory Tool ☀️")
        self.root.geometry("700x820")
        self.root.minsize(700, 600)
        self.root.resizable(True, True)
        self.root.configure(bg=COLOR_BG)

        self.folder_var = tk.StringVar()
        self.name_filter_var = tk.StringVar()
        self.case_sensitive_var = tk.BooleanVar(value=False)

        self.type_vars = {
            "pdf": tk.BooleanVar(value=True),
            "doc": tk.BooleanVar(value=True),
            "docx": tk.BooleanVar(value=True),
            "xls": tk.BooleanVar(value=True),
            "xlsx": tk.BooleanVar(value=True),
            "others": tk.BooleanVar(value=True),
        }

        self.created_from_var = tk.StringVar()
        self.created_to_var = tk.StringVar()
        self.modified_from_var = tk.StringVar()
        self.modified_to_var = tk.StringVar()

        self.status_var = tk.StringVar(value="✅ Έτοιμο για δράση!")
        self._stop_flag = threading.Event()
        self._scan_thread = None

        self._build_ui()

    # ------------------------------------------------------------------
    def _section(self, parent, emoji_title):
        """Δημιουργεί ένα 'καρτελάκι' ενότητας με χρωματιστή κεφαλίδα."""
        outer = tk.Frame(parent, bg=COLOR_ACCENT_TEAL, bd=0)
        outer.pack(fill="x", padx=14, pady=8)

        header = tk.Label(
            outer, text=emoji_title, font=FONT_SECTION,
            bg=COLOR_SECTION_BG, fg=COLOR_SECTION_FG,
            anchor="w", padx=10, pady=6
        )
        header.pack(fill="x", padx=2, pady=(2, 0))

        body = tk.Frame(outer, bg="#FFFFFF", padx=10, pady=10)
        body.pack(fill="x", padx=2, pady=(0, 2))
        return body

    # ------------------------------------------------------------------
    def _build_ui(self):
        # --- ttk styles για κουμπιά (πιο αξιόπιστο cross-platform rendering
        # του κειμένου σε σχέση με tk.Button, ειδικά σε macOS) ---
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure(
            "Teal.TButton", background=COLOR_ACCENT_TEAL, foreground="white",
            font=FONT_NORMAL, padding=(10, 6), borderwidth=0, relief="flat"
        )
        style.map(
            "Teal.TButton",
            background=[("active", "#13888d"), ("pressed", "#13888d")],
            foreground=[("active", "white"), ("pressed", "white")]
        )

        style.configure(
            "Sun.TButton", background=COLOR_BTN_SECONDARY_BG, foreground=COLOR_BTN_SECONDARY_FG,
            font=FONT_NORMAL, padding=(8, 5), borderwidth=0, relief="flat"
        )
        style.map(
            "Sun.TButton",
            background=[("active", "#ffb732"), ("pressed", "#ffb732")],
            foreground=[("active", COLOR_BTN_SECONDARY_FG), ("pressed", COLOR_BTN_SECONDARY_FG)]
        )

        style.configure(
            "Run.TButton", background=COLOR_BTN_RUN_BG, foreground=COLOR_BTN_RUN_FG,
            font=("Helvetica", 11, "bold"), padding=(14, 8), borderwidth=0, relief="flat"
        )
        style.map(
            "Run.TButton",
            background=[("active", "#15875e"), ("pressed", "#15875e"), ("disabled", "#9fcdb8")],
            foreground=[("active", "white"), ("pressed", "white"), ("disabled", "white")]
        )

        # --- Χαρούμενη μπάρα τίτλου (σταθερή, εκτός scroll) ---
        title_bar = tk.Frame(self.root, bg=COLOR_HEADER_BG)
        title_bar.pack(fill="x", side="top")
        tk.Label(
            title_bar, text="🌞 File Inventory Tool 🏖️",
            font=FONT_TITLE, bg=COLOR_HEADER_BG, fg=COLOR_HEADER_FG,
            pady=14
        ).pack()
        tk.Label(
            title_bar, text="Καταγραφή αρχείων σε Excel — με καλοκαιρινή διάθεση!",
            font=FONT_NORMAL, bg=COLOR_HEADER_BG, fg=COLOR_HEADER_FG
        ).pack(pady=(0, 12))

        # --- Scrollable περιοχή για όλα τα φίλτρα (ώστε να χωράνε πάντα) ---
        scroll_outer = tk.Frame(self.root, bg=COLOR_BG)
        scroll_outer.pack(fill="both", expand=True, side="top")

        canvas = tk.Canvas(scroll_outer, bg=COLOR_BG, highlightthickness=0)
        scrollbar = ttk.Scrollbar(scroll_outer, orient="vertical", command=canvas.yview)
        scroll_area = tk.Frame(canvas, bg=COLOR_BG)

        scroll_area.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        canvas_window = canvas.create_window((0, 0), window=scroll_area, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        def _resize_inner(event):
            canvas.itemconfig(canvas_window, width=event.width)
        canvas.bind("<Configure>", _resize_inner)

        def _on_mousewheel(event):
            delta = -1 * (event.delta // 120) if platform.system() != "Linux" else (1 if event.num == 5 else -1)
            canvas.yview_scroll(int(delta), "units")
        canvas.bind_all("<MouseWheel>", _on_mousewheel)       # Windows / macOS
        canvas.bind_all("<Button-4>", _on_mousewheel)         # Linux scroll up
        canvas.bind_all("<Button-5>", _on_mousewheel)         # Linux scroll down

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        content = scroll_area  # όλα τα frames φιλτραρισμάτων μπαίνουν εδώ μέσα

        # --- Επιλογή φακέλου ---
        body = self._section(content, "📁  Φάκελος προς σάρωση")

        entry_folder = tk.Entry(
            body, textvariable=self.folder_var, width=55,
            bg=COLOR_ENTRY_BG, fg=COLOR_TEXT, relief="flat",
            highlightthickness=1, highlightbackground=COLOR_ACCENT_TEAL,
            font=FONT_NORMAL
        )
        entry_folder.grid(row=0, column=0, padx=(0, 8), pady=4, sticky="we")

        btn_browse = ttk.Button(
            body, text="Επιλογή...", command=self.browse_folder,
            style="Teal.TButton", cursor="hand2"
        )
        btn_browse.grid(row=0, column=1, padx=0, pady=4)
        body.columnconfigure(0, weight=1)

        hint = tk.Label(
            body,
            text="🗺️ Μπορείτε να επιλέξετε τοπικό φάκελο ή φάκελο δικτύου "
                 "(π.χ. στο Windows: \\\\server\\share\\folder ή mapped drive, "
                 "στο macOS: συνδεδεμένο network volume).",
            bg="#FFFFFF", fg=COLOR_HINT, font=FONT_HINT,
            wraplength=600, justify="left"
        )
        hint.grid(row=1, column=0, columnspan=2, pady=(6, 0), sticky="w")

        # --- Τύπος αρχείων ---
        body = self._section(content, "🍉  α) Τύπος αρχείων προς καταγραφή")

        labels = {
            "pdf": "📕 PDF (.pdf)",
            "doc": "📄 Word 97-2003 (.doc)",
            "docx": "📘 Word (.docx)",
            "xls": "📊 Excel 97-2003 (.xls)",
            "xlsx": "📗 Excel (.xlsx)",
            "others": "🐚 Άλλα (οποιαδήποτε άλλη κατάληξη)",
        }
        col = 0
        row = 0
        for key, label in labels.items():
            cb = tk.Checkbutton(
                body, text=label, variable=self.type_vars[key],
                bg="#FFFFFF", fg=COLOR_TEXT, font=FONT_NORMAL,
                activebackground="#FFFFFF", selectcolor=COLOR_SECTION_BG,
                cursor="hand2"
            )
            cb.grid(row=row, column=col, sticky="w", padx=10, pady=4)
            col += 1
            if col == 2:
                col = 0
                row += 1

        btn_all = ttk.Button(
            body, text="☀️ Επιλογή Όλων", command=self.select_all_types,
            style="Sun.TButton", cursor="hand2"
        )
        btn_all.grid(row=row + 1, column=0, sticky="w", padx=10, pady=(8, 2))
        btn_none = ttk.Button(
            body, text="🌙 Καμία Επιλογή", command=self.select_no_types,
            style="Sun.TButton", cursor="hand2"
        )
        btn_none.grid(row=row + 1, column=1, sticky="w", padx=10, pady=(8, 2))

        # --- Ημερομηνία δημιουργίας ---
        body = self._section(content, "📅  β) Ημερομηνία δημιουργίας αρχείου (YYYY-MM-DD)")

        tk.Label(body, text="Από:", bg="#FFFFFF", fg=COLOR_TEXT, font=FONT_NORMAL).grid(row=0, column=0, padx=(0, 4), pady=4, sticky="e")
        tk.Entry(body, textvariable=self.created_from_var, width=14, font=FONT_NORMAL,
                  highlightthickness=1, highlightbackground=COLOR_ACCENT_PINK, relief="flat").grid(row=0, column=1, padx=4, pady=4, sticky="w")
        tk.Label(body, text="Έως:", bg="#FFFFFF", fg=COLOR_TEXT, font=FONT_NORMAL).grid(row=0, column=2, padx=(16, 4), pady=4, sticky="e")
        tk.Entry(body, textvariable=self.created_to_var, width=14, font=FONT_NORMAL,
                  highlightthickness=1, highlightbackground=COLOR_ACCENT_PINK, relief="flat").grid(row=0, column=3, padx=4, pady=4, sticky="w")
        tk.Label(body, text="🌊 (κενό = χωρίς όριο)", bg="#FFFFFF", fg=COLOR_HINT, font=FONT_HINT).grid(row=0, column=4, padx=10, pady=4, sticky="w")

        # --- Ημερομηνία τελευταίας επεξεργασίας ---
        body = self._section(content, "🕑  γ) Ημερομηνία τελευταίας τροποποίησης (YYYY-MM-DD)")

        tk.Label(body, text="Από:", bg="#FFFFFF", fg=COLOR_TEXT, font=FONT_NORMAL).grid(row=0, column=0, padx=(0, 4), pady=4, sticky="e")
        tk.Entry(body, textvariable=self.modified_from_var, width=14, font=FONT_NORMAL,
                  highlightthickness=1, highlightbackground=COLOR_ACCENT_PINK, relief="flat").grid(row=0, column=1, padx=4, pady=4, sticky="w")
        tk.Label(body, text="Έως:", bg="#FFFFFF", fg=COLOR_TEXT, font=FONT_NORMAL).grid(row=0, column=2, padx=(16, 4), pady=4, sticky="e")
        tk.Entry(body, textvariable=self.modified_to_var, width=14, font=FONT_NORMAL,
                  highlightthickness=1, highlightbackground=COLOR_ACCENT_PINK, relief="flat").grid(row=0, column=3, padx=4, pady=4, sticky="w")
        tk.Label(body, text="🌊 (κενό = χωρίς όριο)", bg="#FFFFFF", fg=COLOR_HINT, font=FONT_HINT).grid(row=0, column=4, padx=10, pady=4, sticky="w")

        # --- Φίλτρο ονόματος ---
        body = self._section(content, "🔍  δ) Φίλτρο ονόματος αρχείου (περιέχει το κείμενο)")

        tk.Entry(body, textvariable=self.name_filter_var, width=35, font=FONT_NORMAL,
                  highlightthickness=1, highlightbackground=COLOR_ACCENT_TEAL, relief="flat").grid(row=0, column=0, padx=(0, 12), pady=4, sticky="w")
        tk.Checkbutton(
            body, text="Διάκριση πεζών/κεφαλαίων", variable=self.case_sensitive_var,
            bg="#FFFFFF", fg=COLOR_TEXT, font=FONT_NORMAL,
            activebackground="#FFFFFF", selectcolor=COLOR_SECTION_BG, cursor="hand2"
        ).grid(row=0, column=1, padx=8, pady=4, sticky="w")

        # ====================================================================
        # Από εδώ και κάτω: ΣΤΑΘΕΡΗ ζώνη (εκτός scroll), πάντα ορατή
        # ====================================================================

        # --- Κουμπί εκτέλεσης ---
        frame_run = tk.Frame(self.root, bg=COLOR_BG)
        frame_run.pack(fill="x", side="top", padx=14, pady=(8, 4))

        self.btn_run = ttk.Button(
            frame_run, text="🚀 Έναρξη Σάρωσης & Εξαγωγή σε Excel", command=self.start_scan,
            style="Run.TButton", cursor="hand2"
        )
        self.btn_run.pack(side="left")

        self.counter_var = tk.StringVar(value="")
        tk.Label(
            frame_run, textvariable=self.counter_var, bg=COLOR_BG, fg=COLOR_TEXT,
            font=("Helvetica", 10, "bold")
        ).pack(side="left", padx=14)

        # --- Progress bar (DETERMINATE, με ποσοστό) ---
        progress_frame = tk.Frame(self.root, bg=COLOR_BG)
        progress_frame.pack(fill="x", side="top", padx=14, pady=(0, 6))

        style.configure(
            "Summer.Horizontal.TProgressbar",
            troughcolor=COLOR_SECTION_BG, background=COLOR_ACCENT_PINK,
            bordercolor=COLOR_SECTION_BG, lightcolor=COLOR_ACCENT_PINK,
            darkcolor=COLOR_ACCENT_PINK
        )
        self.progress = ttk.Progressbar(
            progress_frame, mode="determinate", maximum=100, value=0,
            style="Summer.Horizontal.TProgressbar"
        )
        self.progress.pack(fill="x", side="left", expand=True)

        self.progress_pct_var = tk.StringVar(value="")
        tk.Label(
            progress_frame, textvariable=self.progress_pct_var, bg=COLOR_BG,
            fg=COLOR_TEXT, font=FONT_NORMAL, width=5
        ).pack(side="left", padx=(8, 0))

        # --- Status σύνοψης ---
        status_frame = tk.Frame(self.root, bg=COLOR_STATUS_BG)
        status_frame.pack(fill="x", side="top", padx=14, pady=(0, 6))
        tk.Label(
            status_frame, textvariable=self.status_var,
            bg=COLOR_STATUS_BG, fg=COLOR_TEXT, font=FONT_NORMAL,
            wraplength=660, justify="left", padx=10, pady=6
        ).pack(fill="x")

        # --- 📜 Live log: εδώ φαίνεται η εξέλιξη αρχείο-αρχείο ---
        log_outer = tk.Frame(self.root, bg=COLOR_ACCENT_TEAL, bd=0)
        log_outer.pack(fill="both", expand=False, side="top", padx=14, pady=(0, 12))

        tk.Label(
            log_outer, text="📜  Αρχεία υπό επεξεργασία (live log)",
            font=FONT_SECTION, bg=COLOR_SECTION_BG, fg=COLOR_SECTION_FG,
            anchor="w", padx=10, pady=6
        ).pack(fill="x", padx=2, pady=(2, 0))

        log_body = tk.Frame(log_outer, bg="#0F2A33")
        log_body.pack(fill="both", expand=True, padx=2, pady=(0, 2))

        log_scrollbar = ttk.Scrollbar(log_body, orient="vertical")
        self.log_text = tk.Text(
            log_body, height=10, bg="#0F2A33", fg="#A9F5D0",
            insertbackground="#A9F5D0", font=("Consolas", 9),
            relief="flat", wrap="none",
            yscrollcommand=log_scrollbar.set, state="disabled"
        )
        log_scrollbar.config(command=self.log_text.yview)
        self.log_text.pack(side="left", fill="both", expand=True, padx=(6, 0), pady=6)
        log_scrollbar.pack(side="right", fill="y", pady=6, padx=(0, 6))

        # Χρωματικές ετικέτες μέσα στο log (matched = πράσινο, skipped = γκρι)
        self.log_text.tag_configure("matched", foreground="#7CFFB2")
        self.log_text.tag_configure("skipped", foreground="#6B8C95")
        self.log_text.tag_configure("info", foreground="#FFD56B")

    # ------------------------------------------------------------------
    def log_line(self, text, tag=None):
        self.log_text.config(state="normal")
        self.log_text.insert("end", text + "\n", tag if tag else "")
        self.log_text.see("end")
        # Περιορισμός μεγέθους log ώστε να μη "βαρύνει" σε πολύ μεγάλες σαρώσεις
        if float(self.log_text.index("end-1line").split(".")[0]) > 2000:
            self.log_text.delete("1.0", "500.0")
        self.log_text.config(state="disabled")

    # ------------------------------------------------------------------
    def select_all_types(self):
        for var in self.type_vars.values():
            var.set(True)

    def select_no_types(self):
        for var in self.type_vars.values():
            var.set(False)

    def browse_folder(self):
        folder = filedialog.askdirectory(title="Επιλέξτε φάκελο")
        if folder:
            self.folder_var.set(folder)

    # ------------------------------------------------------------------
    def validate_inputs(self):
        folder = self.folder_var.get().strip()
        if not folder:
            messagebox.showerror("Σφάλμα", "Παρακαλώ επιλέξτε έναν φάκελο.")
            return None
        if not os.path.isdir(folder):
            messagebox.showerror("Σφάλμα", "Ο επιλεγμένος φάκελος δεν υπάρχει ή δεν είναι προσβάσιμος.\n"
                                            "Αν είναι φάκελος δικτύου, ελέγξτε τη σύνδεση/μονάδα δικτύου.")
            return None

        selected_types = {key for key, var in self.type_vars.items() if var.get()}
        if not selected_types:
            messagebox.showerror("Σφάλμα", "Επιλέξτε τουλάχιστον έναν τύπο αρχείου.")
            return None

        try:
            created_from = parse_date(self.created_from_var.get())
            created_to = parse_date(self.created_to_var.get())
            modified_from = parse_date(self.modified_from_var.get())
            modified_to = parse_date(self.modified_to_var.get())
        except ValueError:
            messagebox.showerror("Σφάλμα", "Λάθος μορφή ημερομηνίας. Χρησιμοποιήστε YYYY-MM-DD (π.χ. 2024-01-31).")
            return None

        if created_from and created_to and created_from > created_to:
            messagebox.showerror("Σφάλμα", "Στη Δημιουργία αρχείου: η ημερομηνία 'Από' δεν μπορεί να είναι μετά το 'Έως'.")
            return None
        if modified_from and modified_to and modified_from > modified_to:
            messagebox.showerror("Σφάλμα", "Στην Τροποποίηση αρχείου: η ημερομηνία 'Από' δεν μπορεί να είναι μετά το 'Έως'.")
            return None

        opts = ScanOptions()
        opts.root_folder = folder
        opts.selected_types = selected_types
        opts.created_from = created_from
        opts.created_to = created_to
        opts.modified_from = modified_from
        opts.modified_to = modified_to
        opts.name_filter = self.name_filter_var.get().strip()
        opts.case_sensitive = self.case_sensitive_var.get()
        return opts

    # ------------------------------------------------------------------
    def start_scan(self):
        opts = self.validate_inputs()
        if opts is None:
            return

        save_path = filedialog.asksaveasfilename(
            title="Αποθήκευση αρχείου Excel ως...",
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile="file_inventory.xlsx",
        )
        if not save_path:
            return

        self.btn_run.config(state="disabled")
        self.progress.config(mode="indeterminate")
        self.progress.start(12)
        self.progress_pct_var.set("")
        self.counter_var.set("")
        self.status_var.set("🧮 Μέτρηση αρχείων στον φάκελο...")

        self.log_text.config(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.config(state="disabled")
        self.log_line(f"📁 Φάκελος: {opts.root_folder}", "info")
        self.log_line("🧮 Μέτρηση αρχείων (πρώτο πέρασμα)...", "info")

        self._stop_flag = threading.Event()

        # --- throttling για να μη "πνίξουμε" το UI thread σε μεγάλους φακέλους ---
        last_count_update = {"t": 0.0}

        def count_progress_cb(total_so_far, dirs_seen, current_dir):
            t = time.monotonic()
            if t - last_count_update["t"] < 0.1:
                return
            last_count_update["t"] = t

            def update_ui():
                self.counter_var.set(f"🧮 Φάκελοι: {dirs_seen}   ·   Αρχεία βρέθηκαν μέχρι στιγμής: {total_so_far}")
                self.status_var.set(f"🧮 Μέτρηση αρχείων... ({total_so_far} μέχρι στιγμής)")

            self.root.after(0, update_ui)

        # --- throttling για το κυρίως scan ---
        last_ui_update = {"t": 0.0}

        def progress_cb(checked, matched_count, current_path, matched, finished, total):
            t = time.monotonic()
            do_update = finished or (t - last_ui_update["t"] > 0.05)
            if not do_update:
                return
            last_ui_update["t"] = t

            def update_ui():
                if finished:
                    self.status_var.set(f"✨ Σάρωση ολοκληρώθηκε. Εξετάστηκαν {checked} αρχεία. Δημιουργία Excel...")
                    self.progress.config(value=100)
                    self.progress_pct_var.set("100%")
                    self.log_line(f"✅ Ολοκληρώθηκε η σάρωση: {checked} αρχεία εξετάστηκαν, {matched_count} καταγράφηκαν.", "info")
                    return

                pct = int((checked / total) * 100) if total else 0
                pct = min(pct, 100)
                self.progress.config(value=pct)
                self.progress_pct_var.set(f"{pct}%")
                self.counter_var.set(f"🔎 Εξετάστηκαν: {checked}/{total}   ✅ Καταγράφηκαν: {matched_count}")
                self.status_var.set("🔄 Σάρωση σε εξέλιξη...")

                if current_path:
                    rel = current_path
                    tag = "matched" if matched else "skipped"
                    prefix = "✔" if matched else "·"
                    self.log_line(f"{prefix} {rel}", tag)

            self.root.after(0, update_ui)

        def worker():
            try:
                total = count_files(
                    opts.root_folder,
                    stop_flag=self._stop_flag,
                    progress_callback=count_progress_cb,
                )
                if total == 0:
                    total = 1  # αποφυγή διαίρεσης με το μηδέν

                def switch_to_determinate():
                    self.progress.stop()
                    self.progress.config(mode="determinate", value=0, maximum=100)
                    self.status_var.set(f"🔄 Σάρωση σε εξέλιξη... (βρέθηκαν {total} αρχεία προς εξέταση)")
                    self.log_line(f"🔍 Σύνολο {total} αρχεία προς εξέταση. Ξεκινά η σάρωση...", "info")

                self.root.after(0, switch_to_determinate)

                results = scan_folder(
                    opts,
                    progress_callback=lambda checked, matched_count, path, matched, finished:
                        progress_cb(checked, matched_count, path, matched, finished, total),
                    stop_flag=self._stop_flag,
                )
                export_to_excel(results, save_path)
                self.root.after(0, lambda: self.on_scan_done(len(results), save_path))
            except Exception as exc:
                self.root.after(0, lambda: self.on_scan_error(str(exc)))

        self._scan_thread = threading.Thread(target=worker, daemon=True)
        self._scan_thread.start()

    def on_scan_done(self, count, save_path):
        self.progress.stop()
        self.btn_run.config(state="normal")
        self.status_var.set(f"🎉 Ολοκληρώθηκε! Καταγράφηκαν {count} αρχεία στο: {save_path}")
        messagebox.showinfo("🌴 Ολοκληρώθηκε!", f"Η καταγραφή ολοκληρώθηκε με επιτυχία!\n\n☀️ {count} αρχεία βρέθηκαν και αποθηκεύτηκαν στο:\n{save_path}")

    def on_scan_error(self, error_msg):
        self.progress.stop()
        self.btn_run.config(state="normal")
        self.status_var.set("⚠️ Παρουσιάστηκε σφάλμα.")
        self.log_line(f"❌ ΣΦΑΛΜΑ: {error_msg}", "info")
        messagebox.showerror("Σφάλμα", f"Παρουσιάστηκε σφάλμα κατά τη σάρωση:\n\n{error_msg}")


def main():
    # Απαραίτητο όταν το πρόγραμμα τρέχει ως πακεταρισμένο .exe (PyInstaller)
    # σε Windows, ώστε να μη δημιουργούνται ανεπιθύμητα παράθυρα/processes.
    import multiprocessing
    multiprocessing.freeze_support()

    root = tk.Tk()
    # Καλύτερη εμφάνιση σε Windows (DPI scaling)
    try:
        if platform.system() == "Windows":
            from ctypes import windll
            windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    app = FileInventoryApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
