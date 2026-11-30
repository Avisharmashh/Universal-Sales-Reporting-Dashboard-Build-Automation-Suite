import colorsys
import copy
import ctypes
import os
import queue
import re
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox
import warnings

# ==============================================================================
# HIDE CONSOLE WINDOW (AUTOMATIC HEADLESS RELAUNCH ON WINDOWS)
# ==============================================================================
if sys.platform == "win32":
    try:
        hwnd = ctypes.windll.kernel32.GetConsoleWindow()
        if hwnd != 0:
            ctypes.windll.user32.ShowWindow(hwnd, 0)
    except Exception:
        pass

    if sys.executable.lower().endswith("python.exe") and not getattr(sys, 'frozen', False):
        pythonw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
        if os.path.exists(pythonw):
            creationflags = 0x08000000  # CREATE_NO_WINDOW
            subprocess.Popen([pythonw] + sys.argv, creationflags=creationflags)
            sys.exit(0)

try:
    ctypes.windll.shcore.SetProcessDpiAwareness(2)
except Exception:
    try:
        ctypes.windll.user32.SetProcessDpiAwarenessContext(-2)
    except Exception:
        pass

warnings.filterwarnings('ignore', category=UserWarning, module='openpyxl')

import customtkinter as ctk
from openpyxl import Workbook, load_workbook
from openpyxl.styles import PatternFill, GradientFill
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import get_column_letter

# ==============================================================================
# CONFIG & PALETTES
# ==============================================================================

DEFAULT_OUTPUT_DIR = r"E:\Output"
HEADER_ROWS = 15
HEADER_COLS = 50
AUTO_SELECT_KEYS = ["md", "dealer", "sales", "stock", "primary", "secondary", "summary", "order", "wod", "zone"]
INVALID_CHARS = re.compile(r'[\\/*?:"<>|]')

DARK_THEME = {
    "bg":             "#090D16",
    "sidebar_bg":     "#0D121F",
    "card_bg":        "#121826",
    "card_border":    "#1F293D",
    "card_hover":     "#182033",
    "text_primary":   "#F1F5F9",
    "text_secondary": "#94A3B8",
    "text_muted":     "#64748B",
    "blue":           "#38BDF8",
    "blue_soft":      "#0C2A4A",
    "green":          "#34D399",
    "green_soft":     "#062C22",
    "purple":         "#A78BFA",
    "purple_soft":    "#211942",
    "red":            "#F87171",
    "red_soft":       "#3B181E",
    "divider":        "#1E293B",
    "console_bg":     "#060911",
    "console_fg":     "#94A3B8"
}

LIGHT_THEME = {
    "bg":             "#E2E8F0",
    "sidebar_bg":     "#EEF2F6",
    "card_bg":        "#FFFFFF",
    "card_border":    "#94A3B8",
    "card_hover":     "#E2E8F0",
    "text_primary":   "#020617",
    "text_secondary": "#0F172A",
    "text_muted":     "#334155",
    "blue":           "#0284C7",
    "blue_soft":      "#BAE6FD",
    "green":          "#059669",
    "green_soft":     "#A7F3D0",
    "purple":         "#7C3AED",
    "purple_soft":    "#DDD6FE",
    "red":            "#DC2626",
    "red_soft":       "#FECACA",
    "divider":        "#CBD5E1",
    "console_bg":     "#0F172A",
    "console_fg":     "#F8FAFC"
}

OFFICE_THEME_COLORS = [
    "FFFFFF", "000000", "E7E6E6", "44546A",
    "5B9BD5", "ED7D31", "A5A5A5", "FFC000",
    "4472C4", "70AD47", "0563C1", "954F72"
]

ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")

os.makedirs(DEFAULT_OUTPUT_DIR, exist_ok=True)

# ==============================================================================
# HELPER FUNCTIONS & STYLING ENGINE
# ==============================================================================

def extract_theme_colors(theme_xml):
    """Extracts raw 12-color hex palette from workbook's Theme XML stream."""
    if not theme_xml:
        return OFFICE_THEME_COLORS
    if isinstance(theme_xml, bytes):
        theme_xml = theme_xml.decode('utf-8', errors='ignore')
    
    matches = re.findall(r'<a:(?:srgbClr|sysClr)\b[^>]*?\b(?:val|lastClr)="([0-9A-Fa-f]{6})"', theme_xml)
    if len(matches) >= 12:
        return matches[:12]
    return OFFICE_THEME_COLORS

def apply_tint(hex_rgb, tint):
    """Calculates exact RGB hex color after applying Excel HLS luminance tinting via colorsys."""
    if not hex_rgb or len(hex_rgb) < 6:
        return hex_rgb
    hex_rgb = hex_rgb[-6:]
    try:
        r = int(hex_rgb[0:2], 16) / 255.0
        g = int(hex_rgb[2:4], 16) / 255.0
        b = int(hex_rgb[4:6], 16) / 255.0
        h, l, s = colorsys.rgb_to_hls(r, g, b)
        
        if tint < 0:
            l = l * (1.0 + tint)
        elif tint > 0:
            l = l + (1.0 - l) * tint
            
        r_out, g_out, b_out = colorsys.hls_to_rgb(h, l, s)
        return f"{int(round(r_out * 255)):02X}{int(round(g_out * 255)):02X}{int(round(b_out * 255)):02X}"
    except Exception:
        return hex_rgb

def resolve_color_to_hex(color_obj, theme_palette=None):
    """Resolves any openpyxl Color object (Theme, Tint, Indexed, RGB) into an absolute Hex string."""
    if not color_obj:
        return None
    
    if getattr(color_obj, 'type', None) == 'rgb' and color_obj.rgb:
        rgb_str = str(color_obj.rgb)
        return rgb_str[-6:] if len(rgb_str) >= 6 else rgb_str

    if getattr(color_obj, 'type', None) == 'theme' and color_obj.theme is not None:
        palette = theme_palette if theme_palette else OFFICE_THEME_COLORS
        idx = color_obj.theme
        if 0 <= idx < len(palette):
            base_hex = palette[idx]
            tint = getattr(color_obj, 'tint', 0.0) or 0.0
            return apply_tint(base_hex, tint)

    if getattr(color_obj, 'type', None) == 'indexed' and color_obj.indexed is not None:
        idx = color_obj.indexed
        if 0 <= idx < len(COLOR_INDEX):
            hex_str = str(COLOR_INDEX[idx])
            return hex_str[-6:] if len(hex_str) >= 6 else hex_str

    return None

def copy_style_exact(src, dst, theme_palette=None):
    """Copies cell styles and resolves dynamic fills into exact visual RGB fills safely."""
    if not src.has_style:
        return
    
    dst.font = copy.copy(src.font)
    dst.border = copy.copy(src.border)
    dst.alignment = copy.copy(src.alignment)
    dst.number_format = src.number_format
    dst.protection = copy.copy(src.protection)

    if src.fill:
        if isinstance(src.fill, PatternFill) and src.fill.fill_type:
            fg_hex = resolve_color_to_hex(getattr(src.fill, 'fgColor', None), theme_palette)
            bg_hex = resolve_color_to_hex(getattr(src.fill, 'bgColor', None), theme_palette)

            if fg_hex:
                dst.fill = PatternFill(
                    fill_type=src.fill.fill_type,
                    start_color=fg_hex,
                    end_color=bg_hex or fg_hex
                )
            else:
                dst.fill = copy.copy(src.fill)
        else:
            dst.fill = copy.copy(src.fill)

def clean_text(v):
    if v is None:
        return ""
    return re.sub(r'\s+', ' ', str(v)).strip()

def normalize_sheet(v):
    return re.sub(r"[\s_\-.]+", "", clean_text(v).lower())

def sanitize(name):
    return INVALID_CHARS.sub("_", str(name))

def find_header_by_name(ws, search_term="ZONE"):
    target_clean = clean_text(search_term).lower()
    if not target_clean:
        return None, None, None

    max_r = min(HEADER_ROWS, ws.max_row) if ws.max_row else HEADER_ROWS
    max_c = min(HEADER_COLS, ws.max_column) if ws.max_column else HEADER_COLS

    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            val = ws.cell(r, c).value
            if val is not None:
                cell_clean = clean_text(val).lower()
                if cell_clean == target_clean:
                    return r, c, str(val).strip()
    return None, None, None

# ==============================================================================
# UI COMPONENTS
# ==============================================================================

class FileUploadCard(ctk.CTkFrame):
    def __init__(self, master, palette, on_file_selected=None, on_open_output=None, **kwargs):
        self.palette = palette
        super().__init__(
            master, fg_color="transparent", **kwargs
        )
        self.on_file_selected = on_file_selected
        self.on_open_output = on_open_output
        self.files = []

        self.grid_columnconfigure(0, weight=1)

        self.file_card = ctk.CTkFrame(
            self, fg_color=self.palette["card_bg"], corner_radius=8,
            border_width=2, border_color=self.palette["blue"]
        )
        self.file_card.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        self.file_card.grid_columnconfigure(1, weight=1)

        self.icon_label = ctk.CTkLabel(
            self.file_card, text="📊", font=("Segoe UI Emoji", 20),
            text_color=self.palette["blue"], width=36
        )
        self.icon_label.grid(row=0, column=0, rowspan=2, padx=(12, 6), pady=12)

        self.name_label = ctk.CTkLabel(
            self.file_card, text="OPEN EXCEL FILE", font=("Segoe UI", 12, "bold"),
            text_color=self.palette["text_primary"], anchor="w"
        )
        self.name_label.grid(row=0, column=1, sticky="w", pady=(10, 0))

        self.meta_label = ctk.CTkLabel(
            self.file_card, text="Select / open the Excel file (.xlsx)", font=("Segoe UI", 10, "bold"),
            text_color=self.palette["text_secondary"], anchor="w"
        )
        self.meta_label.grid(row=1, column=1, sticky="w", pady=(0, 10))

        self.check_label = ctk.CTkLabel(
            self.file_card, text="", font=("Segoe UI", 12, "bold"),
            text_color=self.palette["green"], width=24
        )
        self.check_label.grid(row=0, column=2, rowspan=2, padx=10)

        self.open_output_btn = ctk.CTkButton(
            self, text="📁  Open Output Folder", font=("Segoe UI", 11, "bold"),
            fg_color=self.palette["card_bg"], hover_color=self.palette["card_hover"],
            border_width=1, border_color=self.palette["card_border"],
            text_color=self.palette["text_primary"], height=34, command=self._open_output
        )
        self.open_output_btn.grid(row=1, column=0, sticky="ew")

        for widget in (self.file_card, self.icon_label, self.name_label, self.meta_label):
            widget.bind("<Button-1>", self._browse)
            widget.configure(cursor="hand2")

    def apply_palette(self, palette):
        self.palette = palette
        border_col = self.palette["green"] if self.files else self.palette["blue"]
        self.file_card.configure(fg_color=self.palette["card_bg"], border_color=border_col)
        self.name_label.configure(text_color=self.palette["text_primary"])
        self.meta_label.configure(text_color=self.palette["text_secondary"])
        if not self.files:
            self.icon_label.configure(text_color=self.palette["blue"])
        else:
            self.icon_label.configure(text_color=self.palette["green"])
            
        if hasattr(self, 'open_output_btn'):
            self.open_output_btn.configure(
                fg_color=self.palette["card_bg"],
                border_color=self.palette["card_border"],
                hover_color=self.palette["card_hover"],
                text_color=self.palette["text_primary"]
            )

    def _open_output(self):
        if self.on_open_output:
            self.on_open_output()

    def _browse(self, event=None):
        chosen = filedialog.askopenfilenames(title="Select Excel Files", filetypes=[("Excel files", "*.xlsx")])
        if not chosen:
            return
        self.files = list(chosen)
        count = len(self.files)
        total_mb = sum(os.path.getsize(p) for p in self.files) / (1024 * 1024)
        
        self.file_card.configure(border_color=self.palette["green"])
        self.icon_label.configure(text="📗", text_color=self.palette["green"])
        if count == 1:
            self.name_label.configure(text=os.path.basename(self.files[0]))
        else:
            self.name_label.configure(text=f"{count} Files Loaded")
        
        self.meta_label.configure(text=f"{total_mb:.2f} MB • XLSX")
        self.check_label.configure(text="✓")
        
        if self.on_file_selected:
            self.on_file_selected(self.files)

    def reset_ui(self):
        self.files = []
        self.file_card.configure(border_color=self.palette["blue"])
        self.icon_label.configure(text="📊", text_color=self.palette["blue"])
        self.name_label.configure(text="OPEN EXCEL FILE")
        self.meta_label.configure(text="Select / open the Excel file (.xlsx)")
        self.check_label.configure(text="")


class TaskCard(ctk.CTkFrame):
    def __init__(self, master, palette, icon, icon_color, icon_bg, title, description, **kwargs):
        self.palette = palette
        super().__init__(
            master, fg_color=self.palette["card_bg"], corner_radius=8,
            border_width=1, border_color=self.palette["card_border"], **kwargs
        )
        self.grid_columnconfigure(1, weight=1)

        icon_frame = ctk.CTkFrame(self, fg_color=icon_bg, corner_radius=6, width=36, height=36)
        icon_frame.grid(row=0, column=0, rowspan=2, padx=(12, 10), pady=(12, 6), sticky="n")
        icon_frame.grid_propagate(False)
        ctk.CTkLabel(icon_frame, text=icon, font=("Segoe UI Emoji", 16), text_color=icon_color).place(relx=0.5, rely=0.5, anchor="center")

        self.title_lbl = ctk.CTkLabel(self, text=title, font=("Segoe UI", 12, "bold"), text_color=self.palette["text_primary"], anchor="w")
        self.title_lbl.grid(row=0, column=1, sticky="w", pady=(10, 0))

        self.desc_lbl = ctk.CTkLabel(self, text=description, font=("Segoe UI", 10, "bold"), text_color=self.palette["text_secondary"], anchor="w")
        self.desc_lbl.grid(row=1, column=1, sticky="w", pady=(0, 2))

        self.status_badge = ctk.CTkLabel(self, text="PENDING", font=("Segoe UI", 9, "bold"), text_color=self.palette["text_primary"], fg_color=self.palette["card_border"], corner_radius=4, width=72, height=20)
        self.status_badge.grid(row=0, column=2, sticky="e", padx=(6, 12), pady=(10, 0))

        self.percent_label = ctk.CTkLabel(self, text="0%", font=("Segoe UI", 14, "bold"), text_color=self.palette["text_primary"])
        self.percent_label.grid(row=1, column=2, sticky="e", padx=(6, 12))

        self.progress = ctk.CTkProgressBar(self, height=6, corner_radius=3, progress_color=self.palette["blue"], fg_color=self.palette["divider"])
        self.progress.set(0)
        self.progress.grid(row=2, column=0, columnspan=3, sticky="ew", padx=12, pady=(6, 6))

    def apply_palette(self, palette):
        self.palette = palette
        self.configure(fg_color=self.palette["card_bg"], border_color=self.palette["card_border"])
        self.title_lbl.configure(text_color=self.palette["text_primary"])
        self.desc_lbl.configure(text_color=self.palette["text_secondary"])
        self.percent_label.configure(text_color=self.palette["text_primary"])
        self.progress.configure(fg_color=self.palette["divider"])

    def set_status(self, status):
        status_styles = {
            "PENDING":   (self.palette["text_primary"], self.palette["card_border"]),
            "RUNNING":   (self.palette["blue"], self.palette["blue_soft"]),
            "COMPLETED": (self.palette["green"], self.palette["green_soft"]),
            "ABORTED":   (self.palette["red"], self.palette["red_soft"]),
        }
        color, bg = status_styles.get(status, status_styles["PENDING"])
        self.status_badge.configure(text=status, text_color=color, fg_color=bg)
        self.percent_label.configure(text_color=color)
        self.progress.configure(progress_color=color)

    def set_progress(self, pct):
        pct = max(0, min(100, pct))
        self.progress.set(pct / 100)
        self.percent_label.configure(text=f"{int(pct)}%")

    def reset_card(self):
        self.set_status("PENDING")
        self.set_progress(0)

# ==============================================================================
# APPLICATION MAIN ENGINE
# ==============================================================================

class AutoReportApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("AutoReport Center — Versatile Dynamic Header Engine")
        self.geometry("1600x950")
        self.minsize(1200, 800)

        self.current_theme = "dark"
        self.palette = DARK_THEME
        self.configure(fg_color=self.palette["bg"])

        self.files = []
        self.output_dir = DEFAULT_OUTPUT_DIR
        self.file_sheet_vars = {}

        self.split_criterion = "ZONE"
        self.all_found_criteria_values = set()
        self.selected_criteria_values = set()
        self.checkbox_vars = {}
        self.sheet_checkbox_widgets = {}
        self.is_processing = False
        self.abort_requested = False

        # --- STATE MANAGEMENT VARIABLES ---
        self.sheets_locked = False
        self.header_locked = False
        self.processing_locked = False

        self.selected_sheets_snapshot = {}
        self.locked_header = ""
        self.empty_column_mode = "Keep Columns Without Data"
        self.formula_mode = "Keep Formulas"

        # Thread-safe Communication Queue
        self.ui_queue = queue.Queue()

        self._build_sidebar()
        self._build_main_split()
        self.update_status("Ready")

        # Start Thread Queue Consumer
        self.after(100, self._process_ui_queue)

    def _process_ui_queue(self):
        """Thread-safe UI update dispatcher using queue + after()."""
        try:
            while True:
                task = self.ui_queue.get_nowait()
                func = task[0]
                args = task[1:]
                func(*args)
                self.ui_queue.task_done()
        except queue.Empty:
            pass
        finally:
            if self.winfo_exists():
                self.after(50, self._process_ui_queue)

    def dispatch_to_ui(self, func, *args):
        """Helper to safely post callable tasks to the UI thread queue."""
        self.ui_queue.put((func, *args))

    def _build_sidebar(self):
        self.sidebar = ctk.CTkFrame(self, fg_color=self.palette["sidebar_bg"], width=340, corner_radius=0)
        self.sidebar.grid(row=0, column=0, sticky="nsew")
        self.sidebar.grid_propagate(False)

        self.title_lbl = ctk.CTkLabel(self.sidebar, text="AutoReport Engine", font=("Segoe UI", 16, "bold"), text_color=self.palette["text_primary"])
        self.title_lbl.pack(anchor="w", padx=16, pady=(16, 2))
        
        self.sub_title_lbl = ctk.CTkLabel(self.sidebar, text="Dynamic Single-Header Multi-File Export", font=("Segoe UI", 10, "bold"), text_color=self.palette["text_secondary"])
        self.sub_title_lbl.pack(anchor="w", padx=16, pady=(0, 10))

        # FILE / OUTPUT SECTION
        self.file_card = FileUploadCard(self.sidebar, self.palette, on_file_selected=self._on_files_selected, on_open_output=self.open_output_folder)
        self.file_card.pack(fill="x", padx=16, pady=(0, 10))

        sheet_ctrl_frame = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        sheet_ctrl_frame.pack(fill="x", padx=16, pady=(0, 6))
        
        self.sheet_select_all_btn = ctk.CTkButton(
            sheet_ctrl_frame, text="Select All", font=("Segoe UI", 10, "bold"),
            fg_color=self.palette["card_border"], hover_color=self.palette["card_hover"],
            text_color=self.palette["text_primary"], height=28, width=80, command=self.sheet_select_all
        )
        self.sheet_select_all_btn.pack(side="left", padx=(0, 4))

        self.sheet_clear_all_btn = ctk.CTkButton(
            sheet_ctrl_frame, text="Clear All", font=("Segoe UI", 10, "bold"),
            fg_color=self.palette["card_border"], hover_color=self.palette["card_hover"],
            text_color=self.palette["text_primary"], height=28, width=80, command=self.sheet_clear_all
        )
        self.sheet_clear_all_btn.pack(side="left", padx=(0, 4))

        self.sheet_lock_btn = ctk.CTkButton(
            sheet_ctrl_frame, text="🔒 Lock Sheets", font=("Segoe UI", 10, "bold"),
            fg_color=self.palette["card_border"], hover_color=self.palette["card_hover"],
            text_color=self.palette["text_primary"], height=28, width=110, command=self.toggle_sheet_lock
        )
        self.sheet_lock_btn.pack(side="left")

        # Extended vertical height for Sheet Scroll region
        self.sheets_scroll = ctk.CTkScrollableFrame(self.sidebar, fg_color=self.palette["card_bg"], corner_radius=8, border_width=1, border_color=self.palette["card_border"])
        self.sheets_scroll.pack(fill="both", expand=True, padx=16, pady=(0, 12))

        ctrl_btn_frame = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        ctrl_btn_frame.pack(fill="x", padx=16, pady=(0, 16))
        ctrl_btn_frame.grid_columnconfigure((0, 1, 2), weight=1)

        self.start_btn = ctk.CTkButton(ctrl_btn_frame, text="▶ Run Processing", font=("Segoe UI", 11, "bold"), fg_color=self.palette["blue"], height=38, command=self.start_pipeline_thread)
        self.start_btn.grid(row=0, column=0, padx=(0, 4), sticky="ew")

        self.reset_btn = ctk.CTkButton(ctrl_btn_frame, text="Reset", font=("Segoe UI", 11, "bold"), fg_color=self.palette["purple"], height=38, command=self.reset_application)
        self.reset_btn.grid(row=0, column=1, padx=2, sticky="ew")

        self.abort_btn = ctk.CTkButton(ctrl_btn_frame, text="Abort", font=("Segoe UI", 11, "bold"), fg_color=self.palette["red"], height=38, command=self.abort_processing)
        self.abort_btn.grid(row=0, column=2, padx=(4, 0), sticky="ew")

    def _build_main_split(self):
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        main = ctk.CTkFrame(self, fg_color=self.palette["bg"])
        main.grid(row=0, column=1, sticky="nsew", padx=16, pady=16)
        main.grid_columnconfigure(0, weight=1)
        main.grid_columnconfigure(1, weight=1)
        main.grid_rowconfigure(1, weight=1)

        # CRITERIA BOX
        self.criteria_box = ctk.CTkFrame(main, fg_color=self.palette["card_bg"], corner_radius=8, border_width=1, border_color=self.palette["card_border"])
        self.criteria_box.grid(row=1, column=0, sticky="nsew", padx=(0, 8))
        self.criteria_box.grid_columnconfigure(0, weight=1)
        self.criteria_box.grid_rowconfigure(3, weight=1)

        search_frame = ctk.CTkFrame(self.criteria_box, fg_color="transparent")
        search_frame.grid(row=0, column=0, sticky="ew", padx=14, pady=(12, 6))
        search_frame.grid_columnconfigure(1, weight=1)

        self.hdr_key_lbl = ctk.CTkLabel(search_frame, text="Header Key:", font=("Segoe UI", 11, "bold"), text_color=self.palette["text_primary"])
        self.hdr_key_lbl.grid(row=0, column=0, padx=(0, 8), sticky="w")
        
        self.search_entry = ctk.CTkEntry(search_frame, font=("Segoe UI", 12, "bold"), fg_color=self.palette["bg"], border_color=self.palette["card_border"], text_color=self.palette["text_primary"], height=32)
        self.search_entry.insert(0, "ZONE")
        self.search_entry.grid(row=0, column=1, sticky="ew", padx=(0, 8))

        header_ctrl_frame = ctk.CTkFrame(self.criteria_box, fg_color="transparent")
        header_ctrl_frame.grid(row=1, column=0, sticky="ew", padx=14, pady=(0, 8))

        self.hdr_select_all_btn = ctk.CTkButton(
            header_ctrl_frame, text="Select All", font=("Segoe UI", 10, "bold"),
            fg_color=self.palette["card_border"], hover_color=self.palette["card_hover"],
            text_color=self.palette["text_primary"], height=28, width=80, command=self.header_select_all
        )
        self.hdr_select_all_btn.pack(side="left", padx=(0, 4))

        self.hdr_clear_all_btn = ctk.CTkButton(
            header_ctrl_frame, text="Clear All", font=("Segoe UI", 10, "bold"),
            fg_color=self.palette["card_border"], hover_color=self.palette["card_hover"],
            text_color=self.palette["text_primary"], height=28, width=80, command=self.header_clear_all
        )
        self.hdr_clear_all_btn.pack(side="left", padx=(0, 4))

        self.header_lock_btn = ctk.CTkButton(
            header_ctrl_frame, text="🔒 Lock Header", font=("Segoe UI", 10, "bold"),
            fg_color=self.palette["card_border"], hover_color=self.palette["card_hover"],
            text_color=self.palette["text_primary"], height=28, width=120, command=self.toggle_header_lock
        )
        self.header_lock_btn.pack(side="left")

        # PROCESSING OPTIONS FRAME
        proc_opts_frame = ctk.CTkFrame(self.criteria_box, fg_color="transparent")
        proc_opts_frame.grid(row=2, column=0, sticky="ew", padx=14, pady=(0, 8))
        proc_opts_frame.grid_columnconfigure((0, 1), weight=1)

        empty_col_lbl = ctk.CTkLabel(proc_opts_frame, text="Columns Without Data:", font=("Segoe UI", 10, "bold"), text_color=self.palette["text_primary"], anchor="w")
        empty_col_lbl.grid(row=0, column=0, sticky="w", pady=(2, 2))
        
        self.empty_col_menu = ctk.CTkOptionMenu(
            proc_opts_frame,
            values=["Keep Columns Without Data", "Delete Columns Without Data"],
            font=("Segoe UI", 10, "bold"),
            fg_color=self.palette["card_bg"],
            button_color=self.palette["card_border"],
            text_color=self.palette["text_primary"],
            height=30
        )
        self.empty_col_menu.set("Keep Columns Without Data")
        self.empty_col_menu.grid(row=1, column=0, sticky="ew", padx=(0, 4))

        formula_lbl = ctk.CTkLabel(proc_opts_frame, text="Formulas:", font=("Segoe UI", 10, "bold"), text_color=self.palette["text_primary"], anchor="w")
        formula_lbl.grid(row=0, column=1, sticky="w", pady=(2, 2))

        self.formula_menu = ctk.CTkOptionMenu(
            proc_opts_frame,
            values=["Keep Formulas", "Remove Formulas"],
            font=("Segoe UI", 10, "bold"),
            fg_color=self.palette["card_bg"],
            button_color=self.palette["card_border"],
            text_color=self.palette["text_primary"],
            height=30
        )
        self.formula_menu.set("Keep Formulas")
        self.formula_menu.grid(row=1, column=1, sticky="ew", padx=(4, 0))

        self.lock_all_btn = ctk.CTkButton(
            proc_opts_frame, text="🔒 Lock All", font=("Segoe UI", 11, "bold"),
            fg_color=self.palette["purple"], hover_color=self.palette["purple_soft"],
            text_color=self.palette["text_primary"], height=34, command=self.toggle_lock_all
        )
        self.lock_all_btn.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(10, 0))

        self.param_scroll = ctk.CTkScrollableFrame(self.criteria_box, fg_color=self.palette["bg"], corner_radius=6, border_width=1, border_color=self.palette["card_border"])
        self.param_scroll.grid(row=3, column=0, sticky="nsew", padx=14, pady=(8, 14))

        # LOGGING & TASKS RIGHT PANEL
        right_panel = ctk.CTkFrame(main, fg_color="transparent")
        right_panel.grid(row=1, column=1, sticky="nsew", padx=(8, 0))
        right_panel.grid_columnconfigure(0, weight=1)
        right_panel.grid_rowconfigure(2, weight=1)

        top_log_bar = ctk.CTkFrame(right_panel, fg_color="transparent")
        top_log_bar.grid(row=0, column=0, sticky="ew", pady=(0, 6))

        self.theme_btn = ctk.CTkButton(
            top_log_bar, text="Toggle Theme (Light ↔ Dark)", font=("Segoe UI", 11, "bold"),
            fg_color=self.palette["card_bg"], border_width=1, border_color=self.palette["card_border"],
            text_color=self.palette["text_primary"], height=32, command=self.toggle_theme
        )
        self.theme_btn.pack(side="left")

        self.status_label = ctk.CTkLabel(
            top_log_bar, text="Current Status: Ready", font=("Segoe UI", 11, "bold"),
            text_color=self.palette["blue"]
        )
        self.status_label.pack(side="right", padx=(10, 0))

        # PROGRESS SECTION
        tasks_frame = ctk.CTkFrame(right_panel, fg_color="transparent")
        tasks_frame.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        tasks_frame.grid_columnconfigure(0, weight=1)

        self.task_parse = TaskCard(tasks_frame, self.palette, "🔍", self.palette["blue"], self.palette["blue_soft"], "Stage 1: Scan & Match Header", "Identifies unique data entries for chosen header")
        self.task_parse.grid(row=0, column=0, sticky="ew", pady=(0, 8))

        self.task_split = TaskCard(tasks_frame, self.palette, "✂️", self.palette["purple"], self.palette["purple_soft"], "Stage 2: Strict Isolation Export", "Generates single-header output files with only selected unique data")
        self.task_split.grid(row=1, column=0, sticky="ew")

        # LOG / ACTIVITY SECTION
        self.log_section_frame = ctk.CTkFrame(right_panel, fg_color="transparent")
        self.log_section_frame.grid(row=2, column=0, sticky="nsew")
        self.log_section_frame.grid_columnconfigure(0, weight=1)
        self.log_section_frame.grid_rowconfigure(1, weight=1)

        log_header_bar = ctk.CTkFrame(self.log_section_frame, fg_color="transparent")
        log_header_bar.grid(row=0, column=0, sticky="ew", pady=(0, 4))

        self.log_header_title = ctk.CTkLabel(
            log_header_bar, text="LOG / ACTIVITY", font=("Segoe UI", 11, "bold"),
            text_color=self.palette["text_secondary"]
        )
        self.log_header_title.pack(side="left")

        self.clear_log_btn = ctk.CTkButton(
            log_header_bar, text="Clear Log", font=("Segoe UI", 10, "bold"),
            fg_color=self.palette["card_bg"], border_width=1, border_color=self.palette["card_border"],
            hover_color=self.palette["card_hover"], text_color=self.palette["text_primary"],
            height=26, width=80, command=self.clear_log
        )
        self.clear_log_btn.pack(side="right")

        self.log_frame = ctk.CTkFrame(self.log_section_frame, fg_color=self.palette["card_bg"], corner_radius=8, border_width=1, border_color=self.palette["card_border"])
        self.log_frame.grid(row=1, column=0, sticky="nsew")
        self.log_frame.grid_columnconfigure(0, weight=1)
        self.log_frame.grid_rowconfigure(0, weight=1)

        self.console_log = tk.Text(self.log_frame, bg=self.palette["console_bg"], fg=self.palette["console_fg"], font=("Consolas", 10, "bold"), bd=0, highlightthickness=0, wrap="word")
        self.console_log.grid(row=0, column=0, sticky="nsew", padx=10, pady=10)

    # ==========================================================================
    # LOCKING MECHANISMS & HANDLERS
    # ==========================================================================

    def toggle_sheet_lock(self):
        if not self.sheets_locked:
            self._lock_sheets_action()
        else:
            self._unlock_sheets_action()

    def _lock_sheets_action(self):
        self.sheets_locked = True
        self.sheet_lock_btn.configure(text="🔓 Unlock Sheets", fg_color=self.palette["green"])
        self.sheet_select_all_btn.configure(state="disabled")
        self.sheet_clear_all_btn.configure(state="disabled")
        
        # Take Snapshot of Selected Sheets
        self.selected_sheets_snapshot = {}
        for fp, sheets in self.file_sheet_vars.items():
            self.selected_sheets_snapshot[fp] = [sname for sname, var in sheets.items() if var.get()]

        for cb in self.sheet_checkbox_widgets.values():
            cb.configure(state="disabled")
        self.log("🔒 Sheet selection locked.")

    def _unlock_sheets_action(self):
        if self.processing_locked:
            self._unlock_processing_action()
        self.sheets_locked = False
        self.sheet_lock_btn.configure(text="🔒 Lock Sheets", fg_color=self.palette["card_border"])
        self.sheet_select_all_btn.configure(state="normal")
        self.sheet_clear_all_btn.configure(state="normal")
        
        for cb in self.sheet_checkbox_widgets.values():
            cb.configure(state="normal")
        self.log("🔓 Sheet selection unlocked.")

    def toggle_header_lock(self):
        if not self.header_locked:
            self._lock_header_action()
        else:
            self._unlock_header_action()

    def _lock_header_action(self):
        hdr = self.search_entry.get().strip()
        if not hdr:
            messagebox.showerror("Validation Error", "Please enter a valid header key before locking.")
            return
        
        # Take snapshot of selected sheets if sheets lock wasn't manually clicked
        if not self.sheets_locked:
            self._lock_sheets_action()

        self.header_locked = True
        self.locked_header = hdr
        self.header_lock_btn.configure(text="🔓 Unlock Header", fg_color=self.palette["green"])
        self.search_entry.configure(state="disabled")
        self.hdr_select_all_btn.configure(state="disabled")
        self.hdr_clear_all_btn.configure(state="disabled")
        self.log(f"🔒 Header locked to: '{self.locked_header}'. Initializing background scan...")

        # EXPLICIT TRIGGER: Execute header scan ONLY when Header Lock is engaged
        threading.Thread(target=self._backend_header_scan_worker, daemon=True).start()

    def _unlock_header_action(self):
        if self.processing_locked:
            self._unlock_processing_action()
        self.header_locked = False
        self.locked_header = ""
        self.header_lock_btn.configure(text="🔒 Lock Header", fg_color=self.palette["card_border"])
        self.search_entry.configure(state="normal")
        self.hdr_select_all_btn.configure(state="normal")
        self.hdr_clear_all_btn.configure(state="normal")
        self.log("🔓 Header unlocked.")

    def toggle_lock_all(self):
        if not self.processing_locked:
            self._lock_all_action()
        else:
            self._unlock_processing_action()

    def _lock_all_action(self):
        if not self.files:
            messagebox.showerror("Validation Error", "Please load at least one Excel file.")
            return

        if not self.sheets_locked:
            self._lock_sheets_action()

        any_sheets = any(len(slist) > 0 for slist in self.selected_sheets_snapshot.values())
        if not any_sheets:
            messagebox.showerror("Validation Error", "At least one sheet must be selected before locking all.")
            self._unlock_sheets_action()
            return

        if not self.header_locked:
            self._lock_header_action()

        if not self.locked_header:
            return

        self.processing_locked = True
        self.empty_column_mode = self.empty_col_menu.get()
        self.formula_mode = self.formula_menu.get()

        self.empty_col_menu.configure(state="disabled")
        self.formula_menu.configure(state="disabled")
        self.lock_all_btn.configure(text="🔓 Unlock All Configuration", fg_color=self.palette["green"])

        self.log("🔒 Configuration locked. Engine ready for processing pipeline.")

    def _unlock_processing_action(self):
        self.processing_locked = False
        self.empty_col_menu.configure(state="normal")
        self.formula_menu.configure(state="normal")
        self.lock_all_btn.configure(text="🔒 Lock All", fg_color=self.palette["purple"])
        self.log("🔓 Configuration unlocked.")

    # ==========================================================================
    # UI RENDERING & THEME
    # ==========================================================================

    def update_status(self, status_text):
        def _update():
            if hasattr(self, 'status_label') and self.status_label.winfo_exists():
                self.status_label.configure(text=f"Current Status: {status_text}")
        self.dispatch_to_ui(_update)

    def toggle_theme(self):
        if self.current_theme == "dark":
            self.current_theme = "light"
            self.palette = LIGHT_THEME
            ctk.set_appearance_mode("light")
        else:
            self.current_theme = "dark"
            self.palette = DARK_THEME
            ctk.set_appearance_mode("dark")

        self.configure(fg_color=self.palette["bg"])
        self.sidebar.configure(fg_color=self.palette["sidebar_bg"])
        self.title_lbl.configure(text_color=self.palette["text_primary"])
        self.sub_title_lbl.configure(text_color=self.palette["text_secondary"])
        self.hdr_key_lbl.configure(text_color=self.palette["text_primary"])
        
        self.criteria_box.configure(fg_color=self.palette["card_bg"], border_color=self.palette["card_border"])
        self.search_entry.configure(fg_color=self.palette["bg"], border_color=self.palette["card_border"], text_color=self.palette["text_primary"])
        self.param_scroll.configure(fg_color=self.palette["bg"], border_color=self.palette["card_border"])
        self.sheets_scroll.configure(fg_color=self.palette["card_bg"], border_color=self.palette["card_border"])
        self.log_frame.configure(fg_color=self.palette["card_bg"], border_color=self.palette["card_border"])
        self.console_log.configure(bg=self.palette["console_bg"], fg=self.palette["console_fg"])
        if hasattr(self, 'log_header_title'):
            self.log_header_title.configure(text_color=self.palette["text_secondary"])
        
        self.file_card.apply_palette(self.palette)
        self.task_parse.apply_palette(self.palette)
        self.task_split.apply_palette(self.palette)

        for btn in (self.hdr_select_all_btn, self.hdr_clear_all_btn, self.sheet_select_all_btn, self.sheet_clear_all_btn, self.sheet_lock_btn, self.header_lock_btn):
            btn.configure(fg_color=self.palette["card_border"], hover_color=self.palette["card_hover"], text_color=self.palette["text_primary"])

        self.theme_btn.configure(fg_color=self.palette["card_bg"], border_color=self.palette["card_border"], text_color=self.palette["text_primary"])
        if hasattr(self, 'clear_log_btn'):
            self.clear_log_btn.configure(fg_color=self.palette["card_bg"], border_color=self.palette["card_border"], hover_color=self.palette["card_hover"], text_color=self.palette["text_primary"])
        self.status_label.configure(text_color=self.palette["blue"])
        
        self.render_sheets_tree()
        self.render_parameter_list()

    def open_output_folder(self):
        try:
            if self.output_dir and os.path.exists(self.output_dir):
                if sys.platform == "win32":
                    os.startfile(self.output_dir)
                elif sys.platform == "darwin":
                    subprocess.Popen(["open", self.output_dir])
                else:
                    subprocess.Popen(["xdg-open", self.output_dir])
            else:
                messagebox.showerror("Error", f"Output folder does not exist:\n{self.output_dir}")
        except Exception as e:
            messagebox.showerror("Error", f"Could not open output folder:\n{e}")

    def header_select_all(self):
        for val, var in self.checkbox_vars.items():
            var.set(True)
            self.selected_criteria_values.add(val)

    def header_clear_all(self):
        for val, var in self.checkbox_vars.items():
            var.set(False)
            self.selected_criteria_values.discard(val)

    def sheet_select_all(self):
        """Modifies selection state without triggering scanning."""
        for fp, sheets in self.file_sheet_vars.items():
            for sname, var in sheets.items():
                var.set(True)

    def sheet_clear_all(self):
        """Modifies selection state without triggering scanning."""
        for fp, sheets in self.file_sheet_vars.items():
            for sname, var in sheets.items():
                var.set(False)

    def reset_application(self):
        self.abort_requested = True
        self.is_processing = False

        self._unlock_processing_action()
        self._unlock_header_action()
        self._unlock_sheets_action()

        self.files.clear()
        self.file_sheet_vars.clear()
        self.all_found_criteria_values.clear()
        self.selected_criteria_values.clear()
        self.sheet_checkbox_widgets.clear()

        for w in self.sheets_scroll.winfo_children():
            w.destroy()
        for w in self.param_scroll.winfo_children():
            w.destroy()
        self.checkbox_vars.clear()

        self.file_card.reset_ui()

        self.search_entry.delete(0, tk.END)
        self.search_entry.insert(0, "ZONE")
        self.split_criterion = "ZONE"

        self.empty_col_menu.set("Keep Columns Without Data")
        self.formula_menu.set("Keep Formulas")

        self.task_parse.reset_card()
        self.task_split.reset_card()
        self.clear_log()

        self.update_status("Reset")
        self.log("🔄 Reset performed. Application state restored.")
        self.after(500, lambda: self.update_status("Ready"))

    def abort_processing(self):
        if self.is_processing:
            self.abort_requested = True
            self.update_status("Aborted")
            self.task_parse.set_status("ABORTED")
            self.task_split.set_status("ABORTED")
            self.log("⚠️ Abort requested by user. Stopping processing...")
        else:
            self.update_status("Aborted")

    def log(self, message):
        def _append():
            if not self.winfo_exists():
                return
            self.console_log.insert(tk.END, f"[{time.strftime('%H:%M:%S')}] {message}\n")
            self.console_log.see(tk.END)
        self.dispatch_to_ui(_append)

    def clear_log(self):
        def _clear():
            if hasattr(self, 'console_log') and self.console_log.winfo_exists():
                self.console_log.delete("1.0", tk.END)
        self.dispatch_to_ui(_clear)

    def _on_files_selected(self, files_list):
        self.files = files_list
        self.file_sheet_vars.clear()
        
        def _bg_load_files():
            self.update_status("Loading Excel files...")
            for fp in self.files:
                wb = None
                try:
                    wb = load_workbook(fp, read_only=False)
                    self.file_sheet_vars[fp] = {}
                    for s in wb.sheetnames:
                        auto = any(k in normalize_sheet(s) for k in AUTO_SELECT_KEYS)
                        self.file_sheet_vars[fp][s] = tk.BooleanVar(value=auto)
                except Exception as e:
                    self.dispatch_to_ui(messagebox.showerror, "Error", f"Failed loading {os.path.basename(fp)}: {e}")
                finally:
                    if wb:
                        wb.close()
            
            self.dispatch_to_ui(self.render_sheets_tree)
            self.update_status("Ready")

        threading.Thread(target=_bg_load_files, daemon=True).start()

    def render_sheets_tree(self):
        for w in self.sheets_scroll.winfo_children():
            w.destroy()
        self.sheet_checkbox_widgets.clear()
        
        for fp, sheets in self.file_sheet_vars.items():
            ctk.CTkLabel(self.sheets_scroll, text=f"📄 {os.path.basename(fp)}", text_color=self.palette["text_primary"], font=("Segoe UI", 10, "bold"), anchor="w").pack(fill="x", padx=4, pady=(6, 2))
            for sname, var in sheets.items():
                cb = ctk.CTkCheckBox(self.sheets_scroll, text=sname, variable=var, text_color=self.palette["text_primary"], font=("Segoe UI", 10, "bold"))
                cb.pack(fill="x", anchor="w", padx=12, pady=2)
                self.sheet_checkbox_widgets[(fp, sname)] = cb
                if self.sheets_locked:
                    cb.configure(state="disabled")

    def _backend_header_scan_worker(self):
        """Worker executing header scanning strictly on demand in a background thread."""
        self.update_status("Scanning Header")
        self.dispatch_to_ui(self.task_parse.set_status, "RUNNING")
        self.dispatch_to_ui(self.task_parse.set_progress, 0)

        found_values = set()
        total_files = len(self.files) if self.files else 1

        for idx, fp in enumerate(self.files):
            if self.abort_requested:
                break
            
            selected_sheets = self.selected_sheets_snapshot.get(fp, [])

            if not selected_sheets:
                continue
            
            wb = None
            try:
                wb = load_workbook(fp, data_only=True)
                for sheet in selected_sheets:
                    if sheet not in wb.sheetnames:
                        continue
                    ws = wb[sheet]
                    hr, hc, _ = find_header_by_name(ws, self.locked_header)
                    
                    if hr and hc:
                        for r in range(hr + 1, ws.max_row + 1):
                            val = ws.cell(r, hc).value
                            if val is not None:
                                cleaned_val = clean_text(val)
                                norm_v = cleaned_val.upper()
                                if cleaned_val and "TOTAL" not in norm_v:
                                    found_values.add(cleaned_val)
            except Exception as e:
                self.dispatch_to_ui(self.log, f"Error scanning {os.path.basename(fp)}: {e}")
            finally:
                if wb:
                    wb.close()

            progress_pct = ((idx + 1) / total_files) * 100
            self.dispatch_to_ui(self.task_parse.set_progress, progress_pct)

        self.all_found_criteria_values = found_values
        self.selected_criteria_values = set(found_values)

        def _finish_header_scan():
            self.task_parse.set_status("COMPLETED")
            self.task_parse.set_progress(100)
            self.render_parameter_list()
            self.log(f"🔍 Scanned header '{self.locked_header}'. Discovered {len(found_values)} unique element(s).")
            self.update_status("Ready")

        self.dispatch_to_ui(_finish_header_scan)

    def render_parameter_list(self):
        for w in self.param_scroll.winfo_children():
            w.destroy()
        self.checkbox_vars.clear()

        for val in sorted(list(self.all_found_criteria_values)):
            var = tk.BooleanVar(value=True)
            self.checkbox_vars[val] = var
            cb = ctk.CTkCheckBox(self.param_scroll, text=val, variable=var, text_color=self.palette["text_primary"], font=("Segoe UI", 10, "bold"), command=lambda v=val, vr=var: self._toggle_val(v, vr))
            cb.pack(fill="x", anchor="w", padx=8, pady=3)

    def _toggle_val(self, val, var):
        if var.get():
            self.selected_criteria_values.add(val)
        else:
            self.selected_criteria_values.discard(val)

    # ==========================================================================
    # PIPELINE EXECUTION ENGINE (ISSUE 2 FORMULA TRANSLATION INCLUDED)
    # ==========================================================================

    def start_pipeline_thread(self):
        missing = []
        if not self.sheets_locked:
            missing.append("• Sheets Selection must be Locked")
        if not self.header_locked:
            missing.append("• Header Key Selection must be Locked")
        if not self.processing_locked:
            missing.append("• Master Processing Configuration must be Locked (Lock All)")
        if not self.selected_criteria_values:
            missing.append("• Valid Split Elements must be discovered and selected")

        if missing:
            messagebox.showerror("Pipeline Lock Error", "Cannot start processing. The following requirements must be completed:\n\n" + "\n".join(missing))
            return

        if not self.files:
            messagebox.showerror("Error", "Please select valid files.")
            return

        self.is_processing = True
        self.abort_requested = False
        threading.Thread(target=self.process_pipeline, daemon=True).start()

    def process_pipeline(self):
        self.update_status("Processing")
        
        hdr_key = self.locked_header
        empty_cols_opt = self.empty_column_mode
        formula_opt = self.formula_mode

        self.log(f"▶ Starting backend processing pipeline:")
        self.log(f"   • Header Key: '{hdr_key}'")
        self.log(f"   • Empty Columns: '{empty_cols_opt}'")
        self.log(f"   • Formula Handling: '{formula_opt}'")

        self.dispatch_to_ui(self.task_parse.reset_card)
        self.dispatch_to_ui(self.task_split.reset_card)

        # Stage 1: Fast Scan Checklist
        self.dispatch_to_ui(self.task_parse.set_status, "RUNNING")
        total_files = len(self.files)
        for idx, file_path in enumerate(self.files):
            if self.abort_requested:
                break
            time.sleep(0.01)
            pct = ((idx + 1) / total_files) * 100
            self.dispatch_to_ui(self.task_parse.set_progress, pct)

        if not self.abort_requested:
            self.dispatch_to_ui(self.task_parse.set_status, "COMPLETED")
            self.dispatch_to_ui(self.task_parse.set_progress, 100)
        else:
            self.dispatch_to_ui(self.task_parse.set_status, "ABORTED")

        # Stage 2: Strict Isolation Export
        self.dispatch_to_ui(self.task_split.set_status, "RUNNING")
        target_map = {clean_text(v).upper(): clean_text(v) for v in self.selected_criteria_values}
        total_steps = len(self.files) * len(target_map) if target_map else 1
        current_step = 0

        try:
            for file_path in self.files:
                if self.abort_requested:
                    break
                report_name = os.path.splitext(os.path.basename(file_path))[0]
                
                wb_style = load_workbook(file_path, data_only=False)
                wb_value = load_workbook(file_path, data_only=True)

                selected_sheets = self.selected_sheets_snapshot.get(file_path, [])

                for val_upper, val_display in target_map.items():
                    if self.abort_requested:
                        break
                    out_wb = Workbook()
                    out_wb.remove(out_wb.active)

                    theme_xml = None
                    if hasattr(wb_style, 'loaded_theme') and wb_style.loaded_theme:
                        out_wb.loaded_theme = copy.deepcopy(wb_style.loaded_theme)
                        theme_xml = wb_style.loaded_theme
                    elif hasattr(wb_style, '_theme') and wb_style._theme:
                        out_wb._theme = copy.deepcopy(wb_style._theme)
                        theme_xml = wb_style._theme

                    theme_palette = extract_theme_colors(theme_xml)

                    if hasattr(wb_style, 'dxf_list') and wb_style.dxf_list:
                        out_wb.dxf_list = copy.deepcopy(wb_style.dxf_list)

                    has_written = False

                    for sheet in selected_sheets:
                        if self.abort_requested:
                            break
                        if sheet not in wb_style.sheetnames:
                            continue

                        ws_style = wb_style[sheet]
                        ws_value = wb_value[sheet]

                        hr, hc, _ = find_header_by_name(ws_style, hdr_key)
                        if not hr or not hc:
                            continue

                        matching_rows = []
                        for r in range(hr + 1, ws_value.max_row + 1):
                            cell_val = ws_value.cell(r, hc).value
                            if cell_val is not None and clean_text(cell_val).upper() == val_upper:
                                matching_rows.append(r)

                        if not matching_rows:
                            continue

                        out_ws = out_wb.create_sheet(title=sheet[:31])

                        if ws_style.sheet_properties.tabColor:
                            out_ws.sheet_properties.tabColor = copy.copy(ws_style.sheet_properties.tabColor)

                        max_col = ws_style.max_column
                        row_map = {}

                        def _update_formula_refs(formula_str, r_map, c_map):
                            """Updates formula cell references using explicit row and column mappings."""
                            cell_ref_regex = re.compile(r'(\$?[A-Za-z]{1,3}\$?[1-9][0-9]*)')
                            
                            def replace_ref(match):
                                ref = match.group(1)
                                col_str = re.search(r'[A-Za-z]+', ref).group(0)
                                row_str = re.search(r'[0-9]+', ref).group(0)
                                
                                has_col_dollar = ref.startswith('$')
                                has_row_dollar = '$' in ref[1:]
                                
                                # Convert column letter to 1-indexed number
                                col_num = 0
                                for char in col_str.upper():
                                    col_num = col_num * 26 + (ord(char) - ord('A') + 1)
                                
                                orig_row = int(row_str)
                                new_row = r_map.get(orig_row, orig_row)
                                new_col = c_map.get(col_num, col_num)
                                new_col_str = get_column_letter(new_col)
                                
                                res = ""
                                res += "$" if has_col_dollar else ""
                                res += new_col_str
                                res += "$" if has_row_dollar else ""
                                res += str(new_row)
                                return res

                            return cell_ref_regex.sub(replace_ref, formula_str)

                        def _get_cell_value(ws_st, ws_val, r_idx, c_idx, target_r_idx):
                            """Translates formula references dynamically when copying to destination row."""
                            st_val = ws_st.cell(r_idx, c_idx).value
                            val_v = ws_val.cell(r_idx, c_idx).value

                            if formula_opt == "Remove Formulas":
                                return val_v
                            
                            return st_val

                        # 1. Copy Header Structure
                        for h_idx in range(1, hr + 1):
                            row_map[h_idx] = h_idx
                            src_rd = ws_style.row_dimensions[h_idx]
                            dst_rd = out_ws.row_dimensions[h_idx]
                            dst_rd.hidden = src_rd.hidden
                            dst_rd.height = src_rd.height

                            for c in range(1, max_col + 1):
                                src = ws_style.cell(h_idx, c)
                                dst = out_ws.cell(h_idx, c)
                                dst.value = _get_cell_value(ws_style, ws_value, h_idx, c, h_idx)
                                copy_style_exact(src, dst, theme_palette)

                        # 2. Export Row Data Matching Unique Element
                        out_r = hr + 1
                        for mr in matching_rows:
                            row_map[mr] = out_r
                            src_rd = ws_style.row_dimensions[mr]
                            dst_rd = out_ws.row_dimensions[out_r]
                            dst_rd.hidden = src_rd.hidden
                            dst_rd.height = src_rd.height

                            for c in range(1, max_col + 1):
                                src = ws_style.cell(mr, c)
                                dst = out_ws.cell(out_r, c)
                                dst.value = _get_cell_value(ws_style, ws_value, mr, c, out_r)
                                copy_style_exact(src, dst, theme_palette)

                            out_r += 1

                        # 3. Preserve Conditional Formatting
                        for cf in ws_style.conditional_formatting:
                            new_ranges = []
                            for rng in cf.sqref.ranges:
                                has_mapped_rows = any(r in row_map for r in range(rng.min_row, rng.max_row + 1))
                                if not has_mapped_rows:
                                    continue

                                start_out_row = row_map.get(rng.min_row, hr + 1)
                                end_out_row = out_r - 1

                                if start_out_row <= end_out_row:
                                    min_letter = get_column_letter(rng.min_col)
                                    max_letter = get_column_letter(rng.max_col)
                                    new_ranges.append(f"{min_letter}{start_out_row}:{max_letter}{end_out_row}")

                            if new_ranges:
                                sqref_str = " ".join(list(dict.fromkeys(new_ranges)))
                                for rule in cf.rules:
                                    out_ws.conditional_formatting.add(sqref_str, copy.deepcopy(rule))

                        # 4. Preserve Merged Regions
                        for rng in ws_style.merged_cells.ranges:
                            if rng.min_row in row_map and rng.max_row in row_map:
                                valid = True
                                for r in range(rng.min_row, rng.max_row + 1):
                                    if r not in row_map or row_map[r] != row_map[rng.min_row] + (r - rng.min_row):
                                        valid = False
                                        break
                                if valid:
                                    start_r = row_map[rng.min_row]
                                    end_r = row_map[rng.max_row]
                                    out_ws.merge_cells(
                                        start_row=start_r,
                                        start_column=rng.min_col,
                                        end_row=end_r,
                                        end_column=rng.max_col
                                    )
                                    top_left_src = ws_style.cell(rng.min_row, rng.min_col)
                                    for r_idx in range(start_r, end_r + 1):
                                        for c_idx in range(rng.min_col, rng.max_col + 1):
                                            copy_style_exact(top_left_src, out_ws.cell(r_idx, c_idx), theme_palette)

                        # 5. Column Widths and Hidden State
                        for c in range(1, max_col + 1):
                            col_letter = get_column_letter(c)
                            src_cd = ws_style.column_dimensions[col_letter]
                            dst_cd = out_ws.column_dimensions[col_letter]
                            dst_cd.hidden = src_cd.hidden
                            if src_cd.width:
                                dst_cd.width = src_cd.width

                        # Map original column positions to current column positions
                        col_map = {c: c for c in range(1, max_col + 1)}

                        # Delete Empty Columns Handler
                        if empty_cols_opt == "Delete Columns Without Data":
                            cols_to_delete = []
                            for c in range(max_col, 0, -1):
                                has_data = False
                                for r in range(hr + 1, out_ws.max_row + 1):
                                    val = out_ws.cell(r, c).value
                                    if val is not None and str(val).strip() != "":
                                        has_data = True
                                        break
                                if not has_data:
                                    cols_to_delete.append(c)

                            for c_del in cols_to_delete:
                                out_ws.delete_cols(c_del)

                            # Rebuild column mapping after deletion
                            deleted_set = set(cols_to_delete)
                            col_map = {}
                            current_new_col = 1
                            for orig_c in range(1, max_col + 1):
                                if orig_c not in deleted_set:
                                    col_map[orig_c] = current_new_col
                                    current_new_col += 1

                        # Remap formula cell references to point to exact original data positions
                        if formula_opt == "Keep Formulas":
                            for r in range(1, out_ws.max_row + 1):
                                for c in range(1, out_ws.max_column + 1):
                                    cell_val = out_ws.cell(r, c).value
                                    if isinstance(cell_val, str) and cell_val.startswith("="):
                                        out_ws.cell(r, c).value = _update_formula_refs(cell_val, row_map, col_map)

                        has_written = True

                    if has_written and not self.abort_requested:
                        out_filename = f"{sanitize(val_display)} - {sanitize(report_name)}.xlsx"
                        out_wb.save(os.path.join(self.output_dir, out_filename))
                        self.log(f"Exported Single Unique File: {out_filename}")

                    out_wb.close()

                    current_step += 1
                    split_pct = (current_step / total_steps) * 100
                    self.dispatch_to_ui(self.task_split.set_progress, split_pct)

                wb_style.close()
                wb_value.close()

        except Exception as e:
            self.log(f"❌ Error during processing: {e}")
            self.dispatch_to_ui(self.task_split.set_status, "ABORTED")
            self.update_status("Error")
            self.is_processing = False
            return

        if self.abort_requested:
            self.dispatch_to_ui(self.task_parse.set_status, "ABORTED")
            self.dispatch_to_ui(self.task_split.set_status, "ABORTED")
            self.update_status("Aborted")
            self.log("❌ Processing operation was aborted.")
        else:
            self.dispatch_to_ui(self.task_parse.set_status, "COMPLETED")
            self.dispatch_to_ui(self.task_split.set_status, "COMPLETED")
            self.dispatch_to_ui(self.task_parse.set_progress, 100)
            self.dispatch_to_ui(self.task_split.set_progress, 100)
            self.update_status("Completed")
            self.log("🎉 Execution finished! Every output file contains unique data for the selected header key only.")

        self.is_processing = False

if __name__ == "__main__":
    app = AutoReportApp()
    app.mainloop()