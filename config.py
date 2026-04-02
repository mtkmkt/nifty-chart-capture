# ─────────────────────────────────────────────────────────────
#  NIFTY CHART CAPTURE — CONFIGURATION
#  Edit ONLY this file when setting up on a new system.
# ─────────────────────────────────────────────────────────────

# Full path to your Excel file
EXCEL_PATH = r"C:\Users\YourName\Documents\dailychart.xlsx"

# Folder where screenshots will be saved
SCREENSHOTS_FOLDER = r"C:\Users\YourName\Documents\nifty-chart-capture\screenshots"

# Hotkey to press for capturing
HOTKEY = "ctrl+shift+s"

# Part of the TradingView window title
CAPTURE_WINDOW_TITLE = "TradingView"

# Size of the image inside Excel (pixels)
IMAGE_WIDTH_PX  = 480
IMAGE_HEIGHT_PX = 155

# Excel column width and row height
CELL_WIDTH  = 62
CELL_HEIGHT = 118
```

**What this file does:** Think of it as your settings panel. Every path, hotkey, and size setting lives here. When you move to a new system, this is the ONLY file you touch — just update the two folder paths.

**Right now, edit these two lines** with your actual username:
- `EXCEL_PATH` → path to where your `dailychart.xlsx` is saved
- `SCREENSHOTS_FOLDER` → path to the `screenshots` folder inside your project

For example if your Windows username is `Benny`:
```
C:\Users\POOJA MTK\Documents\dailychart.xlsx
C:\Users\POOJA MTK\Documents\nifty-chart-capture\screenshots