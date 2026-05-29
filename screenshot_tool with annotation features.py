"""
Screenshot Tool with Annotation & Spreadsheet Logging
======================================================
Run in PyCharm. Hotkeys work globally while the script is running.

HOTKEYS:
  Ctrl+Shift+S  →  Take screenshot (saves PNG + logs to Excel)
  Ctrl+Shift+A  →  Annotate last screenshot (opens annotation window)
  Ctrl+Shift+Q  →  Quit

Requirements (install via PyCharm terminal):
  pip install pillow keyboard openpyxl

HOW ANNOTATION WORKS:
  After pressing Ctrl+Shift+A, a window opens with your last screenshot.
  - Left-click + drag  →  Draw a highlight rectangle (yellow, semi-transparent)
  - Right-click + drag →  Draw a circle/oval (red outline)
  - Press S            →  Save annotated version
  - Press Z            →  Undo last annotation
  - Press Esc          →  Close without saving
"""

import keyboard
import os
import sys
import threading
import tkinter as tk
from datetime import datetime
from tkinter import messagebox

from PIL import Image, ImageDraw, ImageFont, ImageGrab, ImageTk
from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill

# ─────────────────────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────────────────────
HOTKEY_SCREENSHOT  = "ctrl+shift+s"
HOTKEY_ANNOTATE    = "ctrl+shift+a"
HOTKEY_QUIT        = "ctrl+shift+q"

SAVE_FOLDER        = "screenshots"      # folder for PNGs
EXCEL_FILE         = "screenshot_log.xlsx"  # log file (created next to script)
IMAGE_FORMAT       = "PNG"
ALL_SCREENS        = False              # True = capture all monitors
ADD_OVERLAY_TIMESTAMP = True
TASKBAR_HEIGHT     = 50                # px — keeps overlay above taskbar clock
# ─────────────────────────────────────────────────────────────

# Global: path of the most recently saved screenshot
_last_screenshot_path: str = ""
_lock = threading.Lock()


# ══════════════════════════════════════════════════════════════
# HELPERS
# ══════════════════════════════════════════════════════════════

def script_dir() -> str:
    return os.path.dirname(os.path.abspath(__file__))


def get_save_folder() -> str:
    folder = os.path.join(script_dir(), SAVE_FOLDER)
    os.makedirs(folder, exist_ok=True)
    return folder


def get_excel_path() -> str:
    return os.path.join(script_dir(), EXCEL_FILE)


def build_filename(now: datetime, suffix: str = "") -> str:
    ts = now.strftime("%Y-%m-%d_%H-%M-%S")
    ext = IMAGE_FORMAT.lower()
    return f"screenshot_{ts}{suffix}.{ext}"


def load_font(size: int):
    for path in [
        "C:/Windows/Fonts/consola.ttf",
        "C:/Windows/Fonts/cour.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf",
        "/System/Library/Fonts/Menlo.ttc",
    ]:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except Exception:
                pass
    return ImageFont.load_default()


def add_timestamp_overlay(img: Image.Image, now: datetime) -> Image.Image:
    draw = ImageDraw.Draw(img)
    label = now.strftime("%Y-%m-%d  %H:%M:%S")
    font_size = max(14, img.width // 80)
    font = load_font(font_size)

    bbox = draw.textbbox((0, 0), label, font=font)
    text_w = bbox[2] - bbox[0]
    text_h = bbox[3] - bbox[1]

    margin = 10
    x = margin
    y = img.height - text_h - margin * 2 - TASKBAR_HEIGHT

    bg = Image.new("RGBA", img.size, (0, 0, 0, 0))
    bg_draw = ImageDraw.Draw(bg)
    bg_draw.rectangle(
        [x - margin, y - margin, x + text_w + margin, y + text_h + margin],
        fill=(0, 0, 0, 160),
    )
    img = img.convert("RGBA")
    img = Image.alpha_composite(img, bg)
    img = img.convert("RGB")

    ImageDraw.Draw(img).text((x, y), label, font=font, fill=(255, 255, 102))
    return img


# ══════════════════════════════════════════════════════════════
# EXCEL LOGGING
# ══════════════════════════════════════════════════════════════

def init_excel(path: str) -> Workbook:
    """Create a new workbook with headers."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Screenshot Log"

    headers = ["#", "Timestamp", "Filename", "Annotated", "Notes"]
    widths   = [5,   22,          50,          10,          40]

    header_fill = PatternFill("solid", start_color="1F4E79")
    header_font = Font(bold=True, color="FFFFFF", name="Arial")

    for col, (h, w) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = w

    ws.row_dimensions[1].height = 20
    ws.freeze_panes = "A2"
    wb.save(path)
    return wb


def log_to_excel(path: str, now: datetime, filename: str, annotated: bool = False):
    """Append one row to the Excel log."""
    if not os.path.exists(path):
        init_excel(path)

    wb = load_workbook(path)
    ws = wb.active

    next_row = ws.max_row + 1
    row_num  = next_row - 1         # exclude header

    # Alternating row color
    fill_color = "D6E4F0" if row_num % 2 == 0 else "FFFFFF"
    row_fill = PatternFill("solid", start_color=fill_color)

    values = [
        row_num,
        now.strftime("%Y-%m-%d %H:%M:%S"),
        filename,
        "Yes" if annotated else "No",
        "",          # Notes — user fills in manually
    ]
    for col, val in enumerate(values, start=1):
        cell = ws.cell(row=next_row, column=col, value=val)
        cell.fill = row_fill
        cell.font = Font(name="Arial", size=10)
        cell.alignment = Alignment(horizontal="left", vertical="center")

    # Highlight "Yes" in green
    if annotated:
        ann_cell = ws.cell(row=next_row, column=4)
        ann_cell.font = Font(name="Arial", size=10, bold=True, color="276221")
        ann_cell.fill = PatternFill("solid", start_color="C6EFCE")

    wb.save(path)


# ══════════════════════════════════════════════════════════════
# SCREENSHOT
# ══════════════════════════════════════════════════════════════

def take_screenshot():
    global _last_screenshot_path
    now = datetime.now()
    try:
        img = ImageGrab.grab(all_screens=ALL_SCREENS)
        if ADD_OVERLAY_TIMESTAMP:
            img = add_timestamp_overlay(img, now)

        fname = build_filename(now)
        fpath = os.path.join(get_save_folder(), fname)
        img.save(fpath, IMAGE_FORMAT)

        with _lock:
            _last_screenshot_path = fpath

        log_to_excel(get_excel_path(), now, fname, annotated=False)
        print(f"[{now.strftime('%H:%M:%S')}]  ✅  Saved → {fpath}")

    except Exception as e:
        print(f"[ERROR] Screenshot failed: {e}")


# ══════════════════════════════════════════════════════════════
# ANNOTATION WINDOW
# ══════════════════════════════════════════════════════════════

class AnnotationWindow:
    """
    Tkinter canvas for drawing highlights and circles over a screenshot.
    Left-drag  → yellow highlight rectangle
    Right-drag → red circle/oval
    S key      → save annotated image
    Z key      → undo last shape
    Esc        → close
    """

    HIGHLIGHT_COLOR = "#FFFF00"
    HIGHLIGHT_ALPHA = 120          # 0-255
    CIRCLE_COLOR    = "#FF0000"
    CIRCLE_WIDTH    = 3

    def __init__(self, image_path: str):
        self.image_path = image_path
        self.base_img   = Image.open(image_path).convert("RGBA")
        self.shapes: list[dict] = []   # list of drawn shapes

        # ── Build window ─────────────────────────────────────
        self.root = tk.Tk()
        self.root.title(f"Annotate — {os.path.basename(image_path)}")
        self.root.resizable(True, True)

        # Scale image to fit screen (max 90% of screen size)
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        iw, ih = self.base_img.size
        scale = min(sw * 0.9 / iw, sh * 0.9 / ih, 1.0)
        self.scale   = scale
        self.disp_w  = int(iw * scale)
        self.disp_h  = int(ih * scale)

        # Canvas
        self.canvas = tk.Canvas(
            self.root,
            width=self.disp_w,
            height=self.disp_h,
            cursor="crosshair",
        )
        self.canvas.pack(fill=tk.BOTH, expand=True)

        # Toolbar
        toolbar = tk.Frame(self.root, bg="#2b2b2b", pady=4)
        toolbar.pack(fill=tk.X)

        btn_style = dict(bg="#444", fg="white", relief=tk.FLAT,
                         padx=10, pady=4, font=("Arial", 9, "bold"))

        tk.Label(toolbar, text="Left-drag: Highlight    Right-drag: Circle",
                 bg="#2b2b2b", fg="#aaa", font=("Arial", 9)).pack(side=tk.LEFT, padx=10)

        tk.Button(toolbar, text="💾  Save (S)",
                  command=self.save, **btn_style).pack(side=tk.RIGHT, padx=6)
        tk.Button(toolbar, text="↩  Undo (Z)",
                  command=self.undo, **btn_style).pack(side=tk.RIGHT, padx=2)
        tk.Button(toolbar, text="✕  Close (Esc)",
                  command=self.root.destroy, **btn_style).pack(side=tk.RIGHT, padx=2)

        # Bindings
        self.canvas.bind("<ButtonPress-1>",   self._on_left_press)
        self.canvas.bind("<B1-Motion>",        self._on_left_drag)
        self.canvas.bind("<ButtonRelease-1>",  self._on_left_release)
        self.canvas.bind("<ButtonPress-3>",    self._on_right_press)
        self.canvas.bind("<B3-Motion>",        self._on_right_drag)
        self.canvas.bind("<ButtonRelease-3>",  self._on_right_release)

        self.root.bind("s", lambda _: self.save())
        self.root.bind("S", lambda _: self.save())
        self.root.bind("z", lambda _: self.undo())
        self.root.bind("Z", lambda _: self.undo())
        self.root.bind("<Escape>", lambda _: self.root.destroy())

        self._drag_start  = (0, 0)
        self._temp_shape  = None    # canvas item id being dragged

        self._refresh_canvas()
        self.root.mainloop()

    # ── Canvas rendering ─────────────────────────────────────

    def _render_composite(self) -> Image.Image:
        """Return base image with all saved shapes composited."""
        img = self.base_img.copy()
        overlay = Image.new("RGBA", img.size, (0, 0, 0, 0))
        draw = ImageDraw.Draw(overlay)

        for shape in self.shapes:
            x0, y0, x1, y1 = shape["coords"]   # full-res coords
            if shape["type"] == "highlight":
                draw.rectangle(
                    [x0, y0, x1, y1],
                    fill=(255, 255, 0, self.HIGHLIGHT_ALPHA),
                )
            elif shape["type"] == "circle":
                draw.ellipse(
                    [x0, y0, x1, y1],
                    outline=(255, 0, 0, 255),
                    width=max(3, int(self.CIRCLE_WIDTH / self.scale)),
                )

        return Image.alpha_composite(img, overlay)

    def _refresh_canvas(self):
        composite = self._render_composite()
        display   = composite.resize((self.disp_w, self.disp_h), Image.LANCZOS)
        self._tk_img = ImageTk.PhotoImage(display)
        self.canvas.delete("all")
        self.canvas.create_image(0, 0, anchor=tk.NW, image=self._tk_img)

    # ── Drag helpers ─────────────────────────────────────────

    def _canvas_to_full(self, x, y):
        """Convert display coordinates → full-res image coordinates."""
        return int(x / self.scale), int(y / self.scale)

    def _on_left_press(self, event):
        self._drag_start = (event.x, event.y)

    def _on_left_drag(self, event):
        if self._temp_shape:
            self.canvas.delete(self._temp_shape)
        x0, y0 = self._drag_start
        self._temp_shape = self.canvas.create_rectangle(
            x0, y0, event.x, event.y,
            outline=self.HIGHLIGHT_COLOR, width=2,
            fill=self.HIGHLIGHT_COLOR, stipple="gray25",
        )

    def _on_left_release(self, event):
        if self._temp_shape:
            self.canvas.delete(self._temp_shape)
            self._temp_shape = None
        x0, y0 = self._canvas_to_full(*self._drag_start)
        x1, y1 = self._canvas_to_full(event.x, event.y)
        if abs(x1 - x0) > 4 and abs(y1 - y0) > 4:
            self.shapes.append({"type": "highlight",
                                 "coords": (min(x0,x1), min(y0,y1),
                                            max(x0,x1), max(y0,y1))})
        self._refresh_canvas()

    def _on_right_press(self, event):
        self._drag_start = (event.x, event.y)

    def _on_right_drag(self, event):
        if self._temp_shape:
            self.canvas.delete(self._temp_shape)
        x0, y0 = self._drag_start
        self._temp_shape = self.canvas.create_oval(
            x0, y0, event.x, event.y,
            outline=self.CIRCLE_COLOR, width=self.CIRCLE_WIDTH,
        )

    def _on_right_release(self, event):
        if self._temp_shape:
            self.canvas.delete(self._temp_shape)
            self._temp_shape = None
        x0, y0 = self._canvas_to_full(*self._drag_start)
        x1, y1 = self._canvas_to_full(event.x, event.y)
        if abs(x1 - x0) > 4 and abs(y1 - y0) > 4:
            self.shapes.append({"type": "circle",
                                 "coords": (min(x0,x1), min(y0,y1),
                                            max(x0,x1), max(y0,y1))})
        self._refresh_canvas()

    # ── Actions ──────────────────────────────────────────────

    def undo(self):
        if self.shapes:
            self.shapes.pop()
            self._refresh_canvas()

    def save(self):
        if not self.shapes:
            messagebox.showinfo("Nothing to save",
                                "Draw some highlights or circles first!")
            return

        composite = self._render_composite().convert("RGB")
        base      = os.path.splitext(self.image_path)[0]
        out_path  = base + "_annotated.png"
        composite.save(out_path, "PNG")

        # Update Excel log — mark original row as annotated
        _update_excel_annotated(get_excel_path(),
                                 os.path.basename(self.image_path))

        # Also log the annotated file as its own entry
        now = datetime.now()
        log_to_excel(get_excel_path(), now,
                     os.path.basename(out_path), annotated=True)

        print(f"[{now.strftime('%H:%M:%S')}]  🖊   Annotated → {out_path}")
        messagebox.showinfo("Saved!", f"Annotated screenshot saved:\n{out_path}")
        self.root.destroy()


def _update_excel_annotated(path: str, original_filename: str):
    """Find the original filename row and flip Annotated → Yes."""
    if not os.path.exists(path):
        return
    wb = load_workbook(path)
    ws = wb.active
    for row in ws.iter_rows(min_row=2):
        if row[2].value == original_filename:
            row[3].value = "Yes"
            row[3].font  = Font(name="Arial", size=10, bold=True, color="276221")
            row[3].fill  = PatternFill("solid", start_color="C6EFCE")
            break
    wb.save(path)


# ══════════════════════════════════════════════════════════════
# ANNOTATION TRIGGER (runs Tkinter on main thread via flag)
# ══════════════════════════════════════════════════════════════

_annotate_requested = threading.Event()

def request_annotate():
    """Called from keyboard thread — signals main thread."""
    with _lock:
        path = _last_screenshot_path
    if not path:
        print("[INFO]  No screenshot taken yet. Press Ctrl+Shift+S first.")
        return
    _annotate_requested.set()


def quit_app():
    print("\nStopping... Goodbye!")
    os._exit(0)


# ══════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════

def main():
    print("=" * 60)
    print("  Screenshot Tool  —  Running in PyCharm")
    print("=" * 60)
    print(f"  {HOTKEY_SCREENSHOT.upper():<22} Take screenshot")
    print(f"  {HOTKEY_ANNOTATE.upper():<22} Annotate last screenshot")
    print(f"  {HOTKEY_QUIT.upper():<22} Quit")
    print(f"  Save folder : {get_save_folder()}")
    print(f"  Excel log   : {get_excel_path()}")
    print("=" * 60)
    print()

    # Init Excel log if it doesn't exist
    if not os.path.exists(get_excel_path()):
        init_excel(get_excel_path())
        print(f"[INFO]  Created Excel log → {get_excel_path()}")

    keyboard.add_hotkey(HOTKEY_SCREENSHOT, take_screenshot)
    keyboard.add_hotkey(HOTKEY_ANNOTATE,   request_annotate)
    keyboard.add_hotkey(HOTKEY_QUIT,       quit_app)

    # Main loop — needed so Tkinter can open on the main thread
    while True:
        if _annotate_requested.wait(timeout=0.2):
            _annotate_requested.clear()
            with _lock:
                path = _last_screenshot_path
            if path and os.path.exists(path):
                AnnotationWindow(path)   # blocks until window closed


if __name__ == "__main__":
    main()
