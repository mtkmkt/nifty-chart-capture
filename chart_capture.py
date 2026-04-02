import keyboard, pyautogui, openpyxl, os, sys, time, threading
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import PatternFill, Alignment, Font
from openpyxl.utils import get_column_letter
from datetime import date, timedelta
from PIL import ImageGrab, Image
import win32gui, win32con
from config import *

DAY_TO_COL = {0:1, 1:2, 2:3, 3:4, 4:5}
HEADERS = ["MONDAY","TUESDAY","WEDNESDAY","THURSDAY","FRIDAY"]

os.makedirs(SCREENSHOTS_FOLDER, exist_ok=True)

def find_tv_window():
    result = []
    def cb(hwnd, _):
        if win32gui.IsWindowVisible(hwnd) and CAPTURE_WINDOW_TITLE.lower() in win32gui.GetWindowText(hwnd).lower():
            result.append(hwnd)
    win32gui.EnumWindows(cb, None)
    return result[0] if result else None

def capture():
    hwnd = find_tv_window()
    if hwnd:
        win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
        win32gui.SetForegroundWindow(hwnd)
        time.sleep(0.7)
        x,y,x2,y2 = win32gui.GetWindowRect(hwnd)
        img = ImageGrab.grab(bbox=(x,y,x2,y2))
    else:
        print("[!] TradingView not found - fullscreen capture")
        img = ImageGrab.grab()
    return img.resize((IMAGE_WIDTH_PX, IMAGE_HEIGHT_PX), Image.LANCZOS)

def get_row(ws, today):
    monday = today - timedelta(days=today.weekday())
    for r in range(2, ws.max_row + 2):
        marker = ws.cell(row=r, column=7).value
        if marker is None:
            ws.cell(row=r, column=7).value = monday.strftime("%Y-%m-%d")
            return r
        if marker == monday.strftime("%Y-%m-%d"):
            return r
    return ws.max_row + 1

def ensure_headers(ws):
    if ws.cell(row=1, column=1).value != "MONDAY":
        fill = PatternFill("solid", start_color="D9EAD3")
        for i, day in enumerate(HEADERS, 1):
            c = ws.cell(row=1, column=i, value=day)
            c.font = Font(bold=True)
            c.fill = fill
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 20

def insert(screenshot, today):
    img_path = os.path.join(SCREENSHOTS_FOLDER, f"nifty_{today}.png")
    screenshot.save(img_path)

    wb = openpyxl.load_workbook(EXCEL_PATH) if os.path.exists(EXCEL_PATH) else openpyxl.Workbook()
    ws = wb.active
    ensure_headers(ws)

    col = DAY_TO_COL[today.weekday()]
    row = get_row(ws, today)
    col_letter = get_column_letter(col)

    ws.column_dimensions[col_letter].width = CELL_WIDTH
    ws.row_dimensions[row].height = CELL_HEIGHT
    ws._images = [i for i in ws._images if not (i.anchor._from.row==row-1 and i.anchor._from.col==col-1)]

    xl_img = XLImage(img_path)
    xl_img.width = IMAGE_WIDTH_PX
    xl_img.height = IMAGE_HEIGHT_PX
    xl_img.anchor = f"{col_letter}{row}"
    ws.add_image(xl_img)
    ws[f"{col_letter}{row}"].alignment = Alignment(horizontal="center", vertical="bottom")

    wb.save(EXCEL_PATH)
    print(f"[✓] Inserted at {col_letter}{row} — {today.strftime('%A %d %b %Y')}")

def on_hotkey():
    today = date.today()
    if today.weekday() > 4:
        pyautogui.alert("Today is a weekend!", "Nifty Capture"); return
    print(f"[→] Capturing for {today}...")
    try:
        insert(capture(), today)
        pyautogui.alert(f"✅ Chart captured for {today.strftime('%d %b %Y')}!", "Nifty Capture")
    except Exception as e:
        pyautogui.alert(f"❌ Error: {e}", "Nifty Capture")

print("="*45)
print("  Nifty Chart Capture — RUNNING")
print(f"  Hotkey: {HOTKEY.upper()}")
print("  Press hotkey on TradingView to capture")
print("  Ctrl+C to quit")
print("="*45)

keyboard.add_hotkey(HOTKEY, lambda: threading.Thread(target=on_hotkey, daemon=True).start())
keyboard.wait()
```

---

## FILE 3 — `requirements.txt`
```
keyboard
pyautogui
openpyxl
pillow
pywin32