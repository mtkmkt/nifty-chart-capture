import keyboard, pyautogui, openpyxl, os, time, threading, json
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import PatternFill, Alignment, Font
from openpyxl.utils import get_column_letter
from datetime import date, timedelta
from PIL import ImageGrab, Image
import tkinter as tk
from config import *

DAY_TO_COL = {0:1, 1:2, 2:3, 3:4, 4:5}
HEADERS = ["MONDAY","TUESDAY","WEDNESDAY","THURSDAY","FRIDAY"]
COORDS_FILE = os.path.join(os.path.dirname(__file__), "chart_coords.json")

os.makedirs(SCREENSHOTS_FOLDER, exist_ok=True)

# ─────────────────────────────────────────────
# CHART AREA SELECTION
# ─────────────────────────────────────────────

def save_coords(coords):
    with open(COORDS_FILE, "w") as f:
        json.dump(coords, f)

def load_coords():
    if os.path.exists(COORDS_FILE):
        with open(COORDS_FILE, "r") as f:
            return json.load(f)
    return None

def select_chart_area():
    print("[→] Close any popups, make sure TradingView chart is fully visible")
    print("[→] Screen will dim in 3 seconds — drag to select chart area only")
    time.sleep(3)

    coords = {}

    # Take a screenshot of current screen to use as background
    bg = ImageGrab.grab()

    root = tk.Tk()
    root.attributes("-fullscreen", True)
    root.attributes("-topmost", True)
    root.overrideredirect(True)

    # Show actual screen as background so user can see chart
    from PIL import ImageTk
    bg_tk = ImageTk.PhotoImage(bg)

    canvas = tk.Canvas(root, cursor="cross", highlightthickness=0)
    canvas.pack(fill="both", expand=True)
    canvas.create_image(0, 0, anchor="nw", image=bg_tk)

    # Dim overlay
    canvas.create_rectangle(0, 0, root.winfo_screenwidth(), root.winfo_screenheight(),
                             fill="black", stipple="gray25", outline="")

    rect = None
    start_x = start_y = 0

    def on_press(event):
        nonlocal start_x, start_y, rect
        start_x, start_y = event.x_root, event.y_root
        rect = canvas.create_rectangle(start_x, start_y, start_x, start_y,
                                       outline="red", width=2, fill="")

    def on_drag(event):
        canvas.coords(rect, start_x, start_y, event.x_root, event.y_root)

    def on_release(event):
        coords["x1"] = min(start_x, event.x_root)
        coords["y1"] = min(start_y, event.y_root)
        coords["x2"] = max(start_x, event.x_root)
        coords["y2"] = max(start_y, event.y_root)
        root.destroy()

    canvas.bind("<ButtonPress-1>", on_press)
    canvas.bind("<B1-Motion>", on_drag)
    canvas.bind("<ButtonRelease-1>", on_release)
    root.mainloop()

    save_coords(coords)
    print(f"[✓] Chart area saved: {coords}")
    return coords

# ─────────────────────────────────────────────
# CAPTURE
# ─────────────────────────────────────────────

def capture():
    coords = load_coords()
    if not coords:
        print("[!] No chart area set — launching selector now")
        coords = select_chart_area()
    time.sleep(0.3)
    img = ImageGrab.grab(bbox=(coords["x1"], coords["y1"], coords["x2"], coords["y2"]))
    return img.resize((IMAGE_WIDTH_PX, IMAGE_HEIGHT_PX), Image.LANCZOS)

# ─────────────────────────────────────────────
# EXCEL
# ─────────────────────────────────────────────

def ensure_headers(ws):
    if ws.cell(row=1, column=1).value != "MONDAY":
        fill = PatternFill("solid", start_color="D9EAD3")
        for i, day in enumerate(HEADERS, 1):
            c = ws.cell(row=1, column=i, value=day)
            c.font = Font(bold=True)
            c.fill = fill
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 20

def get_row(ws, today):
    monday = today - timedelta(days=today.weekday())
    monday_str = monday.strftime("%Y-%m-%d")
    for r in range(2, ws.max_row + 3):
        marker = ws.cell(row=r, column=7).value
        if marker is None:
            ws.cell(row=r, column=7).value = monday_str
            return r
        if marker == monday_str:
            return r
    return ws.max_row + 1

def insert(screenshot, today):
    # Add date text directly onto the image
    from PIL import ImageDraw, ImageFont
    draw = ImageDraw.Draw(screenshot)
    date_text = today.strftime("%d %b %Y").upper()
    draw.rectangle([0, screenshot.height-22, screenshot.width, screenshot.height],
                   fill=(209, 234, 211))
    draw.text((10, screenshot.height-18), date_text, fill=(0,0,0))

    img_path = os.path.join(SCREENSHOTS_FOLDER, f"nifty_{today}.png")
    screenshot.save(img_path)

    wb = openpyxl.load_workbook(EXCEL_PATH) if os.path.exists(EXCEL_PATH) else openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet"
    ensure_headers(ws)

    col = DAY_TO_COL[today.weekday()]
    row = get_row(ws, today)
    col_letter = get_column_letter(col)

    for c in range(1, 6):
        ws.column_dimensions[get_column_letter(c)].width = CELL_WIDTH
    ws.column_dimensions[get_column_letter(7)].hidden = True
    ws.column_dimensions[get_column_letter(7)].width = 0
    ws.row_dimensions[row].height = CELL_HEIGHT

    # Remove ALL existing images in this cell
    ws._images = [i for i in ws._images
                  if not (i.anchor._from.row == row-1 and i.anchor._from.col == col-1)]

    xl_img = XLImage(img_path)
    xl_img.width = IMAGE_WIDTH_PX
    xl_img.height = IMAGE_HEIGHT_PX
    xl_img.anchor = f"{col_letter}{row}"
    ws.add_image(xl_img)

    wb.save(EXCEL_PATH)
    print(f"[✓] Inserted at {col_letter}{row} — {today.strftime('%A %d %b %Y')}")

# ─────────────────────────────────────────────
# HOTKEY ACTIONS
# ─────────────────────────────────────────────

def on_hotkey():
    today = date.today()
    if today.weekday() > 4:
        pyautogui.alert("Today is a weekend!", "Nifty Capture")
        return
    print(f"[→] Capturing for {today}...")
    try:
        insert(capture(), today)
        pyautogui.alert(f"✅ Chart captured for {today.strftime('%d %b %Y')}!", "Nifty Capture")
    except Exception as e:
        print(f"[✗] Error: {e}")
        pyautogui.alert(f"❌ Error: {e}", "Nifty Capture")

def on_reselect():
    print("[→] Reselecting chart area...")
    select_chart_area()
    pyautogui.alert("✅ Chart area updated!", "Nifty Capture")

# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────

print("=" * 47)
print("  Nifty Chart Capture — RUNNING")
print("  Ctrl+Shift+S  → Capture chart")
print("  Ctrl+Shift+R  → Reselect chart area")
print("  Ctrl+C        → Quit")
print("=" * 47)

keyboard.add_hotkey(HOTKEY, lambda: threading.Thread(target=on_hotkey, daemon=True).start())
keyboard.add_hotkey("ctrl+shift+r", lambda: threading.Thread(target=on_reselect, daemon=True).start())
keyboard.wait()