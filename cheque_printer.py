import openpyxl 
from num2words import num2words
import customtkinter as ctk
from tkinter import messagebox
import win32ui
import win32con
import ctypes
import win32print
from math import radians, cos, sin
from datetime import datetime

# 1. GET DEFAULT PRINTER
PRINTER_NAME = win32print.GetDefaultPrinter()

# 2. CONSTANTS & SCALING
PX = 12  # 1 mm ≈ 12 px

CHEQUE_HEIGHT_MM = 230
CHEQUE_HEIGHT_PX = CHEQUE_HEIGHT_MM * PX

# FONT SIZES
FONT_NAME_SIZE = int(9 * PX)
FONT_WORDS_SIZE = FONT_NAME_SIZE
FONT_NUMBER_SIZE = int(11 * PX)
FONT_DATE_SIZE = int(7 * PX)
FONT_ACP_SIZE = int(6 * PX)

# EXTRA SHIFTS
EXTRA_LEFT_6MM = -6 * PX
EXTRA_RIGHT_5MM = 5 * PX
EXTRA_RIGHT_4MM = 4 * PX
EXTRA_RIGHT_2MM = 2 * PX

ACP_SHIFT_LEFT = (-10 * PX) + EXTRA_LEFT_6MM + EXTRA_RIGHT_5MM + EXTRA_RIGHT_4MM + EXTRA_RIGHT_2MM
ACP_SHIFT_UP = -2 * PX

# -------------------------------------------------------
# REQUIRED POSITION CHANGES ONLY
# -------------------------------------------------------
NAME_SHIFT_UP_5MM = -5 * PX
DATE_SHIFT_RIGHT_5MM = 5 * PX

# BASE COORDINATES
base_offsets = {
    "name": (300, -48 - 17 * PX + NAME_SHIFT_UP_5MM),
    "amount_words": (300, 180 - 17 * PX),
    "amount_number": (2616, 216),
    "date": (2688 + DATE_SHIFT_RIGHT_5MM, -444),
    "acp_x": (60 + (20 * PX) - (8 * PX)) + ACP_SHIFT_LEFT,
    "acp_y": (-108 + (15 * PX) - (20 * PX) - (12 * PX) - (10 * PX) + (2 * PX)) + ACP_SHIFT_UP
}


# --------------------------------------------------------------------
# AU OVERRIDES (ONLY REQUIRED CHANGES)
#  - Name: DOWN 2 mm
#  - Date: LEFT 5 mm total, DOWN 3 mm
# --------------------------------------------------------------------
AU_NAME_SHIFT_DOWN_PX = 2 * PX
AU_DATE_SHIFT_LEFT_PX = -5 * PX
AU_DATE_SHIFT_DOWN_PX = 3 * PX

au_offsets = base_offsets.copy()
au_offsets["name"] = (
    base_offsets["name"][0],
    base_offsets["name"][1] + AU_NAME_SHIFT_DOWN_PX
)
au_offsets["date"] = (
    base_offsets["date"][0] + AU_DATE_SHIFT_LEFT_PX,
    base_offsets["date"][1] + AU_DATE_SHIFT_DOWN_PX
)

coords = {
    "HDFC": base_offsets,
    "AU": au_offsets,
    "KOTAK": base_offsets,
    "IDFC": base_offsets
}

# --------------------------------------------------------------------
# HELPER FUNCTIONS
# --------------------------------------------------------------------
def format_indian_currency(value):
    try:
        s = str(value).replace(',', '').replace(' ', '').strip()
        if not s.replace('.', '', 1).isdigit():
            return str(value)
        if '.' in s:
            integer_part, decimal_part = s.split('.')
        else:
            integer_part, decimal_part = s, ""

        if len(integer_part) <= 3:
            formatted = integer_part
        else:
            last_three = integer_part[-3:]
            remaining = integer_part[:-3]
            groups = []
            while len(remaining) > 0:
                groups.append(remaining[-2:])
                remaining = remaining[:-2]
            groups.reverse()
            formatted = ",".join(groups) + "," + last_three

        if decimal_part:
            return f"{formatted}.{decimal_part}"
        return formatted
    except:
        return str(value)


def format_ddmmyyyy(val):
    try:
        d = datetime.strptime(str(val), "%d/%m/%Y")
    except:
        return "00000000"
    return d.strftime("%d%m%Y")


def amount_in_words(amount):
    try:
        amt = int(float(str(amount).replace(",", "").replace(" ", "")))
    except:
        amt = 0

    words = num2words(amt, lang="en_IN")
    words = words.replace("-", " ")
    words = words.replace(",", "")
    return words.upper() + " ONLY"


def rotate_page(hdc):
    XF = ctypes.c_float * 6
    matrix = XF(0, 1, -1, 0, float(CHEQUE_HEIGHT_PX), 0)
    ctypes.windll.gdi32.ModifyWorldTransform(hdc.GetHandleOutput(), matrix, 2)


def print_text(hdc, text, x, y, size, angle=0, align=None):
    font = win32ui.CreateFont({
        "name": "Arial",
        "height": size,
        "weight": 600,
        "escapement": angle,
        "orientation": angle
    })
    old_font = hdc.SelectObject(font)
    if align is not None:
        old_align = hdc.SetTextAlign(align)
    else:
        old_align = None

    hdc.TextOut(int(x), int(y), str(text))

    if old_align is not None:
        hdc.SetTextAlign(old_align)
    hdc.SelectObject(old_font)


def print_date_spaced(hdc, date_value, x, y):
    d = format_ddmmyyyy(date_value)
    spacing = 10 * PX

    font = win32ui.CreateFont({"name": "Arial", "height": FONT_DATE_SIZE, "weight": 600})
    old = hdc.SelectObject(font)

    cx = x
    for ch in d:
        hdc.TextOut(cx, y, ch)
        cx += spacing

    hdc.SelectObject(old)


# --------------------------------------------------------------------
# A/C PAYEE
# --------------------------------------------------------------------
def draw_ac_payee(hdc, cx, cy, text="A/C PAYEE"):
    tilt_angle = 35
    text_angle = tilt_angle * 10
    line_rad = radians(-tilt_angle)

    font = win32ui.CreateFont({
        "name": "Arial",
        "height": int(FONT_ACP_SIZE * 0.9),
        "weight": 800,
        "escapement": text_angle,
        "orientation": text_angle
    })
    old_font = hdc.SelectObject(font)

    tw, th = hdc.GetTextExtent(text)

    ux = cos(line_rad)
    uy = sin(line_rad)

    gap = int(th * 0.50)
    margin = 10 * PX
    line_len = tw + margin * 2

    pen = win32ui.CreatePen(win32con.PS_SOLID, 3, 0x000000)
    old_pen = hdc.SelectObject(pen)

    sx1 = cx - ux * (line_len / 2)
    sy1 = cy - uy * (line_len / 2)
    ex1 = cx + ux * (line_len / 2)
    ey1 = cy + uy * (line_len / 2)

    hdc.MoveTo(int(sx1), int(sy1))
    hdc.LineTo(int(ex1), int(ey1))

    hdc.SelectObject(old_pen)
    hdc.SetTextAlign(win32con.TA_CENTER | win32con.TA_BASELINE)
    hdc.TextOut(int(cx), int(cy), text)
    hdc.SetTextAlign(win32con.TA_LEFT)
    hdc.SelectObject(old_font)


# --------------------------------------------------------------------
# EXCEL LOAD
# --------------------------------------------------------------------
try:
    wb = openpyxl.load_workbook("cheque_data.xlsx", data_only=True)
    sheet = wb.active
except:
    sheet = None

# --------------------------------------------------------------------
# PRINT FUNCTION
# --------------------------------------------------------------------
def direct_print(row, bank):
    if sheet is None:
        messagebox.showerror("Error", "cheque_data.xlsx not found")
        return

    c = coords[bank]

    name = (sheet.cell(row, 2).value or "").strip()
    raw_val = sheet.cell(row, 3).value
    final_amount_str = raw_val if isinstance(raw_val, str) and "," in raw_val else format_indian_currency(raw_val)
    date_val = sheet.cell(row, 4).value

    hdc = win32ui.CreateDC()
    hdc.CreatePrinterDC(PRINTER_NAME)
    hdc.SetMapMode(win32con.MM_TEXT)
    hdc.StartDoc("Cheque Print")
    hdc.StartPage()

    rotate_page(hdc)
    hdc.SetBkMode(win32con.TRANSPARENT)

    # NAME (AU DOWN shift already applied in coords)
    print_text(hdc, name, c["name"][0], c["name"][1], FONT_NAME_SIZE)

    shift_left = (55 * PX) - (25 * PX)
    shift_up = 36

    print_text(
        hdc,
        amount_in_words(raw_val),
        c["amount_words"][0] + shift_left,
        c["amount_words"][1] - shift_up,
        FONT_WORDS_SIZE
    )

    print_text(
        hdc,
        final_amount_str,
        c["amount_number"][0] + 70 * PX + 4 * PX + 96,
        c["amount_number"][1] - 10 * PX + 3 * PX - 2 * PX - 72 + 36,
        FONT_NUMBER_SIZE
    )

    print_date_spaced(
        hdc,
        date_val,
        c["date"][0] + 68 * PX + 60 - (3 * PX) + (6 * PX) - (2 * PX),
        c["date"][1] - 12 * PX + 4 * PX - 1 * PX - 48 + 36 - (2 * PX) - (1 * PX)
    )

    draw_ac_payee(hdc, c["acp_x"], c["acp_y"])

    hdc.EndPage()
    hdc.EndDoc()


# --------------------------------------------------------------------
# RANGE PRINT
# --------------------------------------------------------------------
def range_print():
    try:
        start_sr = int(entry_from.get().strip())
        end_sr = int(entry_to.get().strip())
    except:
        messagebox.showerror("Error", "Enter Valid Range Numbers Only")
        return

    for r in range(2, sheet.max_row + 1):
        sr_no = sheet.cell(r, 1).value
        if sr_no and start_sr <= int(sr_no) <= end_sr:
            direct_print(r, bank_select.get())


# --------------------------------------------------------------------
# SINGLE / BULK PRINT
# --------------------------------------------------------------------
def single_print():
    sr = entry_single.get().strip()
    if sr.isdigit():
        direct_print(int(sr), bank_select.get())


def bulk_print():
    for r in range(2, sheet.max_row + 1):
        direct_print(r, bank_select.get())


# --------------------------------------------------------------------
# UI
# --------------------------------------------------------------------
ctk.set_appearance_mode("light")
app = ctk.CTk()
app.title("Cheque Printing Software - Vertical")
app.geometry("900x900")

ctk.CTkLabel(app, text="Select Bank", font=("Segoe UI", 20, "bold")).pack(pady=8)
bank_select = ctk.CTkComboBox(app, values=list(coords.keys()), width=250, font=("Segoe UI", 18))
bank_select.set("HDFC")
bank_select.pack(pady=8)

entry_single = ctk.CTkEntry(app, width=200, font=("Segoe UI", 18), placeholder_text="Sr No")
entry_single.pack()

ctk.CTkButton(app, text="Print", command=single_print, width=260, height=45).pack(pady=10)

ctk.CTkLabel(app, text="Print by SR Range", font=("Segoe UI", 18, "bold")).pack(pady=10)

entry_from = ctk.CTkEntry(app, width=150, font=("Segoe UI", 18), placeholder_text="From SR")
entry_from.pack(pady=4)

entry_to = ctk.CTkEntry(app, width=150, font=("Segoe UI", 18), placeholder_text="To SR")
entry_to.pack(pady=4)

ctk.CTkButton(app, text="Print Range", command=range_print, width=260, height=45).pack(pady=10)
ctk.CTkButton(app, text="Print All", command=bulk_print, width=260, height=55).pack(pady=20)

app.mainloop()
