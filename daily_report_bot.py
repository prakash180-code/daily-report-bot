
import pyautogui
import time
import pyperclip
import re
import os
import mss
from mss import tools
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Border,
    Side, Alignment
)

# ==================================
# STAGE 1 - BROWSER AUTOMATION
# ==================================

print("Opening Chrome...")

pyautogui.hotkey('win', 'r')
time.sleep(1)

pyautogui.write('chrome')
pyautogui.press('enter')
time.sleep(5)

# Search Chennai Weather
print("Searching Chennai weather...")

pyautogui.hotkey('ctrl', 'l')
pyautogui.write('Chennai weather')
pyautogui.press('enter')
time.sleep(5)

# Copy webpage information
pyautogui.hotkey('ctrl', 'a')
pyautogui.hotkey('ctrl', 'c')
time.sleep(1)

weather_data = pyperclip.paste()

# ==================================
# STAGE 2 - DATA EXTRACTION
# ==================================

print("\nExtracting weather information...")

temperature = re.search(
    r'(\d{1,2})\s*°C',
    weather_data
)

humidity = re.search(
    r'Humidity:\s*(\d+)%',
    weather_data
)

wind = re.search(
    r'Wind:\s*(\d+\s*km/h)',
    weather_data
)

temp_value = (
    temperature.group(1) + "°C"
    if temperature else "N/A"
)

humidity_value = (
    humidity.group(1) + "%"
    if humidity else "N/A"
)

wind_value = (
    wind.group(1)
    if wind else "N/A"
)

print("\n===== CHENNAI WEATHER REPORT =====")

print("Temperature:", temp_value)
print("Humidity:", humidity_value)
print("Wind:", wind_value)

print("==================================")

# ==================================
# STAGE 3 - PREPARE EXCEL DATA
# ==================================

print("\nPreparing Excel report...")

current_time = datetime.now()

project_folder = os.path.dirname(
    os.path.abspath(__file__)
)

today = current_time.strftime("%Y-%m-%d")

filename = f"daily_report_{today}.xlsx"

save_path = os.path.join(
    project_folder,
    filename
)

report = [
    ["Date & Time", "Temperature", "Humidity", "Wind", "Comments"],

    [
        current_time.strftime("%d-%b-%Y %I:%M %p"),
        temp_value,
        humidity_value,
        wind_value,
        "Chennai weather report generated automatically"
    ]
]

# ==================================
# STAGE 4 - CREATE EXCEL WORKBOOK
# ==================================

print("\nCreating Excel workbook...")

wb = Workbook()

ws = wb.active

ws.title = "Weather Report"

# Enter report data
for row in report:
    ws.append(row)

print("Weather information transferred to Excel!")

# ==================================
# STAGE 5 - PROFESSIONAL FORMATTING
# ==================================

print("\nApplying professional formatting...")

# Header background
header_fill = PatternFill(
    start_color="17365D",
    end_color="17365D",
    fill_type="solid"
)

# Header font
header_font = Font(
    bold=True,
    color="FFFFFF",
    size=11
)

# Borders
thin_border = Border(
    left=Side(style="thin", color="B7C9D6"),
    right=Side(style="thin", color="B7C9D6"),
    top=Side(style="thin", color="B7C9D6"),
    bottom=Side(style="thin", color="B7C9D6")
)

# Format header
for cell in ws[1]:

    cell.fill = header_fill
    cell.font = header_font

    cell.alignment = Alignment(
        horizontal="center",
        vertical="center"
    )

    cell.border = thin_border

# Format data
for row in ws.iter_rows(min_row=2):

    for cell in row:

        cell.border = thin_border

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

# Comments alignment
ws["E2"].alignment = Alignment(
    horizontal="left",
    vertical="center",
    wrap_text=True
)

# Column widths
column_widths = {
    "A": 24,
    "B": 16,
    "C": 14,
    "D": 14,
    "E": 48
}

for column, width in column_widths.items():

    ws.column_dimensions[column].width = width

# Row heights
ws.row_dimensions[1].height = 25
ws.row_dimensions[2].height = 30

# Freeze header
ws.freeze_panes = "A2"

# Enable filters
ws.auto_filter.ref = "A1:E2"

# Zoom level
ws.sheet_view.zoomScale = 90

# ==================================
# STAGE 6 - SAVE EXCEL REPORT
# ==================================

print("\nSaving Excel report...")

# Save workbook BEFORE opening Excel
wb.save(save_path)

print("Report saved successfully:", save_path)

# ==================================
# STAGE 6.1 - OPEN EXCEL REPORT
# ==================================

print("\nOpening final Excel report...")

os.startfile(save_path)

# Wait for Excel to open
time.sleep(8)

# ==================================
# STAGE 6.2 - CAPTURE SCREENSHOT
# ==================================

print("Capturing Excel screenshot...")

screenshot_path = os.path.join(
    project_folder,
    f"daily_report_{today}.png"
)

with mss.mss() as sct:

    monitor = sct.monitors[1]

    screenshot = sct.grab(monitor)

    tools.to_png(
        screenshot.rgb,
        screenshot.size,
        output=screenshot_path
    )

print("Screenshot saved successfully:", screenshot_path)

# ==================================
# STAGE 7 - FINAL STATUS
# ==================================

print("\n===== FINAL STATUS =====")

print("Report saved:", save_path)

print("Weather:", temp_value)

print("Humidity:", humidity_value)

print("Wind:", wind_value)

print("Automation completed!")

print("========================")
