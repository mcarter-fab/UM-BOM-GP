"""
GP POLE IMPORT
==============
Reads the open Inventor drawing, the Pole Master and the METAL item list,
then updates Dynamics GP:

    Item Maintenance  - Shipping Weight
    Item Details      - Drawing Number
    Price List        - Price Group, Selling U of M, Price Level, line 1, All QTY
    Bill of Materials - adds only the components that are missing, then saves

Every GP step is sent straight into GP through its automation interface
(Dynamics.Application). There is NO mouse movement, NO clicking by position
and NO simulated keystrokes anywhere in this program, so it works the same
on any screen, resolution or scaling.

Every GP change is read back and checked. If anything doesn't match, the
program stops and says why instead of guessing.
"""

import datetime
import os
import re
import sys
import time

import threading

import win32api
import win32com.client
import win32gui
from pywinauto import Desktop


# =====================================================
# SETTINGS
# =====================================================

EXCEL_FILE = r"R:\Reports\METAL\Inventory\METAL Item List KB.xlsx"
EXCEL_SHEET = "Fabricated Metals Consolidated"
EXCEL_ITEM_HEADER = "Item Number"
EXCEL_UOM_HEADER = "Purchasing U Of M"

POLE_MASTER_FILE = (
    r"Y:\SALES-PUBLIC\UTILITY METALS\POLE BUILDER"
    r"\UM Pole Part Number Master.xlsm"
)
POLE_MASTER_SHEET = "pn Database"

# Pole drawings live in: INVENTOR_ROOT \ "INVENTOR <letter>" \ "<DWG> <title>" \ "<DWG> <title>.idw"
INVENTOR_ROOT = r"K:\UM\INVENTOR"
INVENTOR_LETTER_FOLDER = "INVENTOR {letter}"

# Close the pole drawing after reading it (only if the program opened it)
CLOSE_POLE_DRAWING_WHEN_DONE = True

# Shaft length correction: before reading weights, set the shaft part's
# length to the Pole Master length (in memory only - the file is never saved)
CORRECT_SHAFT_LENGTH = True
SHAFT_DESCRIPTION_CONTAINS = "TUBE"   # shaft = heaviest parts-list row with this in its description

PACKAGING_DWG_FILE = (
    r"K:\UM\INVENTOR\INVENTOR G"
    r"\G-11704-0 PACKAGING KITS FOR POLES"
    r"\G-11704-0 PACKAGING KITS FOR POLES.idw"
)

# Confirmations (False = fully automated, no Y/N questions)
#   CONFIRM_BEFORE_GP_CHANGES: ask "Make these changes?" after the summary
#   ASK_BEFORE_EACH_SAVE:      ask "Save now?" before each of the four saves
CONFIRM_BEFORE_GP_CHANGES = False
ASK_BEFORE_EACH_SAVE = False

# Items that always go on the BOM with this U of M and quantity, wherever
# they come from (the parts list or the powder color)
FIXED_BOM_ITEMS = {
    "PNT000045": ("GAL", 0.02),
}

# Price List values
PRICE_GROUP = "EACH"
SELLING_UOM = "EACH"
PRICE_LEVEL = "LEVEL1"
PRICE_LINE_UOM = "EACH"


# =====================================================
# POWDER PAINT SETTINGS
# =====================================================

POWDER_ITEM_MAP = {
    "UM DB": "PWD000004",
    "UM DARK BRONZE": "PWD000004",
    "UM BLACK": "PWD000079",
    "UM WHITE": "PWD000016",
    "UM NATL ALUM": "PWD000001",
    "NATURAL ALUMINUM": "PWD000001",
    "CORVAL GRAY": "PWD000054",
    "CORVEL GRAY": "PWD000054",
    "ATLAS BRONZE": "PWD000052",
    "ATLAS BRNZ": "PWD000052",
    "LIGHT GRAY PRIMER": "PWD000042",
    "GE GRAY": "PWD000055",
    "RAL 8019": "PWD000071",
    "HOLOPHANE GRAY": "PWD000013",
    "SEABOARD BLACK": "PNT000045",
    "COOPER GRAY": "PWD000012",
    "COOPER BRNZ": "PWD000002",
    "COOPER BLACK": "PWD000005",
    "COOPER BRONZE": "PWD000002",
    "TIGER DRYLAC: 138/81009, RAILING BLACK": "PWD000084",
    "RAL 6005 MOSS GREEN": "PWD000097",
    "TEXT DB": "PWD000061",
    "TIGER DRYLAC: 049/92790, NO SMUDGE SILVER": "PWD000073",
    "049/92790": "PWD000073",
    "RAL 9003": "PWD000081",
    "MINERAL BRNZ": "PWD000008",
    "FEDERAL BLACK #27038": "PWD000024",
    "GE BRNZ": "PWD000003",
    "COOPER DARK PLATINUM": "PWD000009",
    "RAL 9017 SMOOTH BLACK": "PWD000076",
    "RAL 7038 GRAY": "PWD000055",
}

NO_POWDER_VALUES = {"", "NO PAINT", "N/A", "#N/A", "NA"}

SHAFT_PAINT_FEET_PER_LB = {4.0: 17.5, 4.5: 15.5, 5.0: 14.5, 6.0: 12.5}

PAINT_LB_PER_SQUARE_INCH = 0.000253


# =====================================================
# GP NAMES (from macros recorded in this company's GP)
# =====================================================

MANUFACTURING_PRODUCT_ID = 346
EXTENDER_PRODUCT_ID = 3107

IM_FORM = "IV_Item_Maintenance"
IM_WINDOW = "IV_Item_Maintenance"
PL_FORM = "ivItemPriceListMnt"
PL_WINDOW = "ivItemPriceListMnt"
BOM_FORM = "Graphical_BOM_Edit"
BOM_WINDOW = "Graphical_BOM"

IM_ACTIVE = "NewActiveWin dictionary 'default'  form 'IV_Item_Maintenance' window 'IV_Item_Maintenance' "

DETAILS_OPEN = "  MenuSelect title Additional entry 'Item Details' "
DETAILS_DRAWING_FIELD = "'User Defined Long String'[4]"
DETAILS_DRAWING_REF = f"{DETAILS_DRAWING_FIELD} of window 'User Defined Window' of form 'EXT_Window_1'"

PL_ACTIVE = "NewActiveWin dictionary 'default'  form ivItemPriceListMnt window ivItemPriceListMnt "
PL_ALL_QTY_REF = "'All QTY' of window PriceListScroll of form ivItemPriceListMnt"

BOM_ACTIVE = "NewActiveWin dictionary 'Manufacturing'  form 'Graphical_BOM_Edit' window 'Graphical_BOM' "

TITLE_ITEM_MAINT = r"^Item Maintenance\b"
TITLE_ITEM_DETAILS = r"^Item Details$"
TITLE_PRICE_LIST = r"^Item Price List Maintenance\b"
TITLE_BOM = r"^Bill of Materials Entry\b"


def ref(field_name, window, form):
    return f"'{field_name}' of window {window} of form {form}"


# =====================================================
# LOG FILE (everything printed also goes to a log)
# =====================================================

class Tee:
    def __init__(self, *streams):
        self.streams = streams

    def write(self, text):
        for stream in self.streams:
            try:
                stream.write(text)
                stream.flush()
            except Exception:
                pass

    def flush(self):
        for stream in self.streams:
            try:
                stream.flush()
            except Exception:
                pass


def start_log():
    folder = (
        os.path.dirname(sys.executable)
        if getattr(sys, "frozen", False)
        else os.path.dirname(os.path.abspath(__file__))
    )
    log_folder = os.path.join(folder, "logs")
    try:
        os.makedirs(log_folder, exist_ok=True)
        stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        path = os.path.join(log_folder, f"gp_import_{stamp}.txt")
        log_file = open(path, "w", encoding="utf-8")
        sys.stdout = Tee(sys.__stdout__, log_file)
        return path
    except Exception:
        return None


def banner(title):
    print()
    print("=" * 60)
    print(f" {title}")
    print("=" * 60)


class StopRequested(Exception):
    pass


def log_input(prompt):
    """input() that also records the typed answer in the log file."""
    answer = input(prompt)
    if isinstance(sys.stdout, Tee):
        for stream in sys.stdout.streams[1:]:
            try:
                stream.write(answer + "\n")
                stream.flush()
            except Exception:
                pass
    return answer


def ask_yes_no(question):
    while True:
        answer = log_input(f"{question} (Y/N): ").strip().upper()
        if answer in ("Y", "YES"):
            return True
        if answer in ("N", "NO"):
            return False


# =====================================================
# GENERAL HELPERS
# =====================================================

def normalize_column_name(name):
    return re.sub(r"[^A-Z0-9]", "", str(name).upper())


def clean_text(value):
    return "" if value is None else str(value).strip()


def normalize_item_number(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip().upper()


def normalize_color_name(value):
    return re.sub(r"\s+", " ", clean_text(value).upper()).strip()


def get_number(value, default=0.0):
    if value is None:
        return default
    text = str(value).strip().replace(",", "")
    if text == "":
        return default
    try:
        return float(text)
    except ValueError:
        return default


def parse_number(value, field_name):
    if isinstance(value, (int, float)):
        return float(value)
    text = clean_text(value)
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    if not match:
        raise Exception(f"Could not determine {field_name} from value '{text}'.")
    return float(match.group())


def format_simple_number(value):
    return f"{float(value):g}"


def full_drawing_number(value):
    """
    Drawing number with its suffix, for comparing: 'G-12250' and 'G-12250-0'
    both become 'G-12250-0'; 'G-10538-01' stays 'G-10538-01'.
    """
    text = clean_text(value).upper()
    if re.fullmatch(r"[A-Z]-\d+", text):
        text += "-0"
    return text


def is_sales_drawing(file_name):
    """True for drawings like '... - SALES.idw', which are never used."""
    stem = os.path.splitext(os.path.basename(file_name))[0]
    return re.search(r"\s-\s*SALES$", stem.strip(), re.I) is not None


# A measurement like 24"  27-5/8"  22 3/4"  30.688"  1-1/2"
_DIM = r'\d+(?:\.\d+)?(?:[\- ]\d+/\d+|/\d+)?\s*"'
# Two measurements joined by x - but not a mesh opening ("2" x 2" SQ ... Opening)
_PRECUT_SIZE = re.compile(_DIM + r'\s*[xX]\s*' + _DIM + r'(?!\s*(?:SQ|OPEN))', re.I)


def sheet_uom_from_description(description):
    """
    For SHT items with no U of M in the METAL list: a cut size in the
    description (24" X 24", 27-5/8" x 36-3/4") or the word BLANK means a
    precut piece bought EACH; otherwise it is sheet stock bought by LBS.
    """
    text = clean_text(description)
    if re.search(r"\bBLANK\b", text, re.I) or _PRECUT_SIZE.search(text):
        return "EACH"
    return "LBS"


def find_excel_column(headers, column_name):
    wanted = normalize_column_name(column_name)
    normalized = [normalize_column_name(h) for h in headers]
    if wanted not in normalized:
        raise Exception(f"Excel column '{column_name}' was not found.")
    return normalized.index(wanted)


# =====================================================
# EXCEL
# =====================================================

def open_excel():
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.EnableEvents = False
    return excel


def close_excel(excel, workbook):
    if workbook is not None:
        try:
            workbook.Close(SaveChanges=False)
        except Exception:
            pass
    if excel is not None:
        try:
            excel.Quit()
        except Exception:
            pass


def load_uom_lookup():
    banner("LOADING COMPONENT U OF M DATA")
    print(f"File: {EXCEL_FILE}")

    excel = workbook = None
    try:
        excel = open_excel()
        print("Opening METAL item list...")
        workbook = excel.Workbooks.Open(EXCEL_FILE, UpdateLinks=0, ReadOnly=True)

        print("Refreshing Excel data...")
        workbook.RefreshAll()
        try:
            excel.CalculateUntilAsyncQueriesDone()
        except Exception:
            pass
        time.sleep(2)

        worksheet = workbook.Worksheets(EXCEL_SHEET)
        if worksheet.ListObjects.Count == 0:
            raise Exception(f"No Excel table was found on '{EXCEL_SHEET}'.")

        data = worksheet.ListObjects.Item(1).Range.Value
        if data is None:
            raise Exception("The Excel item table contains no data.")

        headers = [clean_text(v) for v in data[0]]
        item_column = find_excel_column(headers, EXCEL_ITEM_HEADER)
        uom_column = find_excel_column(headers, EXCEL_UOM_HEADER)

        uom_lookup = {}
        for row in data[1:]:
            item_number = normalize_item_number(row[item_column])
            if not item_number:
                continue

            uom = clean_text(row[uom_column]).upper()
            if not uom:
                if item_number.startswith(("PLA", "STR")):
                    uom = "LBS"
                elif item_number.startswith("SHT"):
                    uom = ""    # decided per drawing row: see sheet_uom_from_description
                else:
                    uom = "EACH"

            if item_number in uom_lookup and uom_lookup[item_number] != uom:
                raise Exception(
                    f"Conflicting U of M values were found for {item_number}: "
                    f"{uom_lookup[item_number]} and {uom}"
                )
            uom_lookup[item_number] = uom

        print(f"Loaded {len(uom_lookup)} component U of M records.")
        return uom_lookup

    finally:
        close_excel(excel, workbook)


class PoleMaster:
    """The Pole Master sheet, read once per run."""

    def __init__(self, header_row, data, col):
        self.header_row = header_row
        self.last_row = header_row + len(data) - 1
        self.data = data
        self.col = col


def load_pole_master():
    banner("LOADING POLE MASTER")
    print(f"File: {POLE_MASTER_FILE}")

    excel = workbook = None
    try:
        excel = open_excel()
        print("Opening UM Pole Part Number Master...")
        workbook = excel.Workbooks.Open(POLE_MASTER_FILE, UpdateLinks=0, ReadOnly=True)

        used_range = workbook.Worksheets(POLE_MASTER_SHEET).UsedRange
        data = used_range.Value
        if data is None:
            raise Exception("The Pole Master sheet contains no data.")

        headers = [clean_text(v) for v in data[0]]
        col = {
            name: find_excel_column(headers, name)
            for name in (
                "GP ITEM NUMBER", "DRAWING NUMBER", "INSTALL", "SHAPE",
                "MATERIAL", "DIAMETER", "LENGTH", "COLOR",
            )
        }
        master = PoleMaster(int(used_range.Row), data, col)
        print(f"Loaded rows {master.header_row + 1} to {master.last_row}.")
        return master

    finally:
        close_excel(excel, workbook)


def pole_info_from_row(master, excel_row):
    """
    Read one row of the Pole Master by its Excel row number (the number
    shown on the left edge of the sheet).
    """
    banner("LOOKING UP POLE INFORMATION")
    print(f"Pole Master row: {excel_row}")

    if excel_row <= master.header_row or excel_row > master.last_row:
        raise Exception(
            f"Row {excel_row} is outside the Pole Master data. "
            f"Enter a row from {master.header_row + 1} to {master.last_row}."
        )

    col = master.col
    row = master.data[excel_row - master.header_row]

    item_number = normalize_item_number(row[col["GP ITEM NUMBER"]])
    if not item_number:
        raise Exception(
            f"Row {excel_row} has no GP Item Number in the UM Pole Part "
            f"Number Master."
        )

    drawing_number = clean_text(row[col["DRAWING NUMBER"]]).upper()
    if not drawing_number:
        raise Exception(
            f"The Drawing Number cell is blank in the UM Pole Part Number "
            f"Master for item {item_number} (row {excel_row})."
        )

    pole_info = {
        "item_number": item_number,
        "drawing_number": drawing_number,
        "install": clean_text(row[col["INSTALL"]]).upper(),
        "shape": clean_text(row[col["SHAPE"]]).upper(),
        "material": clean_text(row[col["MATERIAL"]]).upper(),
        "diameter": parse_number(row[col["DIAMETER"]], "pole diameter"),
        "length_ft": parse_number(row[col["LENGTH"]], "pole length"),
        "color": clean_text(row[col["COLOR"]]).upper(),
    }

    print()
    print("-" * 45)
    print(" POLE INFORMATION")
    print("-" * 45)
    print(f"Excel Row:   {excel_row}")
    print(f"Item Number: {pole_info['item_number']}")
    print(f"Drawing No:  {pole_info['drawing_number']}")
    print(f"Install:     {pole_info['install']}")
    print(f"Shape:       {pole_info['shape']}")
    print(f"Material:    {pole_info['material']}")
    print(f"Diameter:    {format_simple_number(pole_info['diameter'])} in")
    print(f"Length:      {format_simple_number(pole_info['length_ft'])} ft")
    print(f"Color:       {pole_info['color']}")
    return pole_info


# =====================================================
# PACKAGING
# =====================================================

def determine_packaging_table(pole_info):
    install = pole_info["install"].strip().upper()
    material = pole_info["material"].strip().upper()
    shape = pole_info["shape"].strip().upper()
    diameter = float(pole_info["diameter"])

    if install == "DIRECT BURIAL" or material == "ALUMINUM":
        return "AL & BURIED POLES"

    if material == "STEEL":
        if shape == "ROUND":
            return "ROUND POLES"
        if shape == "SQUARE":
            closest = min([4.0, 5.0, 6.0], key=lambda size: abs(size - diameter))
            return f'{format_simple_number(closest)}" SQUARE POLES'
        raise Exception(f"Steel pole has unsupported shape '{shape}'.")

    raise Exception(f"Unsupported pole material '{material}'.")


def parse_feet_inches(text):
    text = (
        clean_text(text)
        .replace("’", "'").replace("‘", "'")
        .replace("”", '"').replace("“", '"')
    )
    match = re.search(r"(\d+(?:\.\d+)?)\s*'\s*(\d+(?:\.\d+)?)?", text)
    if match:
        feet = float(match.group(1))
        inches = float(match.group(2)) if match.group(2) else 0.0
        return feet + inches / 12.0

    number_match = re.search(r"\d+(?:\.\d+)?", text)
    if number_match:
        return float(number_match.group())

    raise Exception(f"Could not read packaging height value '{text}'.")


def parse_height_range(height_text):
    text = clean_text(height_text).replace("–", "-").replace("—", "-")
    pieces = text.split("-", 1)
    if len(pieces) != 2:
        raise Exception(f"Could not read packaging height range '{height_text}'.")
    return parse_feet_inches(pieces[0]), parse_feet_inches(pieces[1])


INVENTOR_DRAWING_DOCUMENT = 12292  # kDrawingDocumentObject


def get_inventor():
    try:
        return win32com.client.GetActiveObject("Inventor.Application")
    except Exception:
        pass
    print("Inventor is not running - starting it (this can take a minute)...")
    try:
        inventor = win32com.client.Dispatch("Inventor.Application")
        inventor.Visible = True
        return inventor
    except Exception as error:
        raise Exception(f"Could not start Inventor. ({error})")


def drawing_name_matches(name, drawing_number):
    """True if a file/folder name starts with this drawing number."""
    wanted = clean_text(drawing_number).upper()
    name = name.upper()
    if re.match(r"^[A-Z]-\d+-\d+$", wanted):   # already has a suffix like -0
        pattern = rf"^{re.escape(wanted)}(?=[\s.]|$)"
    else:
        pattern = rf"^{re.escape(wanted)}(-0)?(?=[\s.]|$)"
    return re.match(pattern, name) is not None


def find_pole_drawing_file(drawing_number, allow_prompts=True):
    drawing_number = clean_text(drawing_number).upper()
    letter = drawing_number[:1]
    letter_folder = os.path.join(
        INVENTOR_ROOT, INVENTOR_LETTER_FOLDER.format(letter=letter)
    )
    print(f"Searching: {letter_folder}")

    if not os.path.isdir(letter_folder):
        raise Exception(
            f"Drawing folder not found: {letter_folder}\n"
            f"Check that the K: drive is connected, or update INVENTOR_ROOT "
            f"at the top of the program."
        )

    matches = []
    for entry in os.scandir(letter_folder):
        if not drawing_name_matches(entry.name, drawing_number):
            continue
        if entry.is_dir():
            for inner in os.scandir(entry.path):
                if (inner.is_file()
                        and inner.name.lower().endswith(".idw")
                        and drawing_name_matches(inner.name, drawing_number)):
                    matches.append(inner.path)
        elif entry.is_file() and entry.name.lower().endswith(".idw"):
            matches.append(entry.path)

    sales = [m for m in matches if is_sales_drawing(m)]
    for path in sales:
        print(f"Ignored (SALES drawing): {path}")
    matches = [m for m in matches if not is_sales_drawing(m)]

    if not matches:
        raise Exception(
            f"No .idw drawing for {drawing_number} was found in {letter_folder} "
            f"(' - SALES' drawings are never used).\n"
            f"Nothing has been changed in Dynamics GP."
        )

    if len(matches) == 1:
        return matches[0]

    print(f"\nMore than one drawing matches {drawing_number}:")
    for number, path in enumerate(matches, start=1):
        print(f"   {number}. {path}")
    if not allow_prompts:
        raise Exception(
            f"More than one drawing matches {drawing_number} (listed above). "
            f"Run this row on its own to choose one."
        )
    while True:
        choice = log_input("Enter the number of the drawing to use (or Q to quit): ").strip().upper()
        if choice == "Q":
            raise StopRequested("Stopped. Nothing has been changed in Dynamics GP.")
        if choice.isdigit() and 1 <= int(choice) <= len(matches):
            return matches[int(choice) - 1]


def open_pole_drawing(inventor, drawing_number, allow_prompts=True):
    """Use the drawing if it's already open in Inventor, otherwise find and open it."""
    for i in range(1, inventor.Documents.Count + 1):
        existing = inventor.Documents.Item(i)
        try:
            if (existing.DocumentType == INVENTOR_DRAWING_DOCUMENT
                    and drawing_name_matches(existing.DisplayName, drawing_number)
                    and not is_sales_drawing(existing.DisplayName)):
                print(f"Drawing already open in Inventor: {existing.DisplayName}")
                try:
                    existing.Activate()
                except Exception:
                    pass
                return existing, False
        except Exception:
            pass

    path = find_pole_drawing_file(drawing_number, allow_prompts)
    print(f"Opening: {path}")
    try:
        doc = inventor.Documents.Open(path, True)
    except Exception as error:
        raise Exception(f"Inventor could not open the drawing. ({error})")
    return doc, True


def get_or_open_inventor_document(inventor, file_path):
    wanted = os.path.normcase(os.path.normpath(file_path))
    for i in range(1, inventor.Documents.Count + 1):
        existing = inventor.Documents.Item(i)
        try:
            if os.path.normcase(os.path.normpath(existing.FullFileName)) == wanted:
                return existing, False
        except Exception:
            pass
    return inventor.Documents.Open(file_path, False), True


def find_packaging_kit(inventor, table_title, pole_length_ft):
    banner("PACKAGING KIT LOOKUP")
    print(f"Required Table: {table_title}")
    print(f"Pole Length:    {format_simple_number(pole_length_ft)} ft")
    print(f"Drawing: {PACKAGING_DWG_FILE}")

    packaging_doc = None
    opened_by_script = False

    try:
        packaging_doc, opened_by_script = get_or_open_inventor_document(
            inventor, PACKAGING_DWG_FILE
        )
        try:
            packaging_doc.Update()
        except Exception:
            pass

        wanted = normalize_column_name(table_title)
        selected_table = None
        available_tables = []

        for sheet_index in range(1, packaging_doc.Sheets.Count + 1):
            custom_tables = packaging_doc.Sheets.Item(sheet_index).CustomTables
            for table_index in range(1, custom_tables.Count + 1):
                custom_table = custom_tables.Item(table_index)
                title = clean_text(custom_table.Title)
                available_tables.append(title)
                if normalize_column_name(title) == wanted:
                    selected_table = custom_table
                    break
            if selected_table is not None:
                break

        if selected_table is None:
            raise Exception(
                f"Packaging table '{table_title}' was not found in G-11704-0.\n"
                f"Tables found: {', '.join(available_tables)}"
            )

        print(f"Found Table: {selected_table.Title}")

        height_column = kit_column = None
        for column_index in range(1, selected_table.Columns.Count + 1):
            column_title = normalize_column_name(
                selected_table.Columns.Item(column_index).Title
            )
            if column_title == "HEIGHT":
                height_column = column_index
            elif column_title == "KITNUMBER":
                kit_column = column_index

        if height_column is None:
            raise Exception(f"Could not find Height column in '{table_title}'.")
        if kit_column is None:
            raise Exception(f"Could not find Kit Number column in '{table_title}'.")

        packaging_rows = []
        for row_index in range(1, selected_table.Rows.Count + 1):
            table_row = selected_table.Rows.Item(row_index)
            try:
                height_text = clean_text(table_row.Item(height_column).Value)
                kit_number = normalize_item_number(table_row.Item(kit_column).Value)
            except Exception:
                continue

            if not kit_number.startswith("PKG") or not height_text:
                continue

            try:
                min_height, max_height = parse_height_range(height_text)
            except Exception:
                continue

            packaging_rows.append({
                "height_text": height_text,
                "min_height": min_height,
                "max_height": max_height,
                "kit_number": kit_number,
            })

        if not packaging_rows:
            raise Exception(f"No valid packaging kit rows were found in '{table_title}'.")

        packaging_rows.sort(key=lambda r: r["max_height"])

        selected_row = next(
            (r for r in packaging_rows if pole_length_ft <= r["max_height"]), None
        )
        if selected_row is None:
            selected_row = packaging_rows[-1]
            print("Pole is longer than the largest listed range.")
            print("Using the largest packaging kit.")

        print()
        print(f"Table:        {table_title}")
        print(f"Height Range: {selected_row['height_text']}")
        print(f"Kit Number:   {selected_row['kit_number']}")

        return {
            "table": table_title,
            "height_range": selected_row["height_text"],
            "kit_number": selected_row["kit_number"],
        }

    finally:
        if packaging_doc is not None and opened_by_script:
            try:
                packaging_doc.Close(True)
            except Exception:
                pass


# =====================================================
# INVENTOR MODEL
# =====================================================

def get_referenced_model(drawing_doc):
    sheet = drawing_doc.ActiveSheet
    if sheet.DrawingViews.Count == 0:
        raise Exception("No drawing views were found on the active drawing sheet.")

    for i in range(1, sheet.DrawingViews.Count + 1):
        try:
            model_doc = (
                sheet.DrawingViews.Item(i)
                .ReferencedDocumentDescriptor.ReferencedDocument
            )
            if model_doc is not None:
                return model_doc
        except Exception:
            pass

    raise Exception("Could not find a referenced Inventor model.")


def calculate_fh(model_doc):
    model_doc.Update()
    box = model_doc.ComponentDefinition.RangeBox
    x_in = float(box.MaxPoint.X - box.MinPoint.X) / 2.54
    y_in = float(box.MaxPoint.Y - box.MinPoint.Y) / 2.54
    z_in = float(box.MaxPoint.Z - box.MinPoint.Z) / 2.54
    fh = round((max(x_in, y_in, z_in) - 0.625) / 12, 1)
    return fh, x_in, y_in, z_in


def model_mass_lb(model_doc):
    """Assembly weight without printing (used for the before/after check)."""
    model_doc.Update()
    return float(model_doc.ComponentDefinition.MassProperties.Mass) * 2.2046226218


def get_model_weight_lb(model_doc):
    model_doc.Update()
    mass_lb = float(model_doc.ComponentDefinition.MassProperties.Mass) * 2.2046226218
    print(f"Inventor weight: {mass_lb:.2f} lb")
    return mass_lb


def get_model_surface_area_in2(model_doc):
    model_doc.Update()
    area_in2 = float(model_doc.ComponentDefinition.MassProperties.Area) / (2.54 ** 2)
    print(f"Inventor surface area: {area_in2:.2f} in^2")
    return area_in2


# =====================================================
# SHAFT LENGTH CORRECTION (in memory only - never saved)
# =====================================================

LENGTH_UNITS = {"in", "inch", "ft", "foot", "feet", "mm", "cm", "m"}
PLAIN_LENGTH = re.compile(r"^\s*-?\d+(?:\.\d+)?\s*(in|inch|ft|foot|feet|mm|cm|m|\")?\s*$", re.I)


class ShaftCorrection:
    """Remembers what was changed so it can be put back exactly."""

    def __init__(self):
        self.row_index = None
        self.item_number = ""
        self.part_doc = None
        self.parameter = None
        self.original_expression = None
        self.changed = False
        self.weight_lb = None      # corrected weight for the parts-list row
        self.old_weight_lb = None
        self.old_length_in = None
        self.new_length_in = None

    def revert(self):
        if not self.changed:
            return
        try:
            self.parameter.Expression = self.original_expression
            self.part_doc.Update()
            self.changed = False
            print(f"Shaft length put back to its original value "
                  f"({self.original_expression}) - nothing saved.")
        except Exception as error:
            print(f"!! WARNING: could not put the shaft length back ({error}). "
                  f"Close Inventor WITHOUT saving the shaft part.")


def parts_list_columns(parts_list):
    columns = {}
    for i in range(1, parts_list.PartsListColumns.Count + 1):
        title = clean_text(parts_list.PartsListColumns.Item(i).Title)
        columns[normalize_column_name(title)] = i
    return columns


def part_document_for_row(inventor, row):
    """The part file behind a parts-list row."""
    try:
        drawing_rows = row.ReferencedRows
        for i in range(1, drawing_rows.Count + 1):
            definition = drawing_rows.Item(i).BOMRow.ComponentDefinitions.Item(1)
            if definition.Document is not None:
                return definition.Document
    except Exception:
        pass
    try:
        files = row.ReferencedFiles
        for i in range(1, files.Count + 1):
            wanted = os.path.normcase(os.path.normpath(files.Item(i).FullFileName))
            for j in range(1, inventor.Documents.Count + 1):
                doc = inventor.Documents.Item(j)
                if os.path.normcase(os.path.normpath(doc.FullFileName)) == wanted:
                    return doc
    except Exception:
        pass
    return None


def in_ft(inches):
    """A length shown with both units, e.g. '192.000 in (16.000 ft)'."""
    return f"{inches:.3f} in ({inches / 12:.3f} ft)"


def longest_dimension_cm(part_doc):
    box = part_doc.ComponentDefinition.RangeBox
    return max(
        abs(box.MaxPoint.X - box.MinPoint.X),
        abs(box.MaxPoint.Y - box.MinPoint.Y),
        abs(box.MaxPoint.Z - box.MinPoint.Z),
    )


def part_weight_lb(part_doc):
    return float(part_doc.ComponentDefinition.MassProperties.Mass) * 2.2046226218


def length_parameter_candidates(part_doc, current_length_cm):
    """
    Every length parameter whose value equals the shaft's measured length.
    Ones typed in as a plain number come first, because they are the ones
    that drive the shape; each candidate is proven by re-measuring.
    """
    params = part_doc.ComponentDefinition.Parameters
    candidates = []
    for collection in (params.ModelParameters, params.UserParameters):
        for i in range(1, collection.Count + 1):
            p = collection.Item(i)
            try:
                if str(p.Units).strip().lower() not in LENGTH_UNITS:
                    continue
                if abs(float(p.Value) - current_length_cm) <= 0.127:   # within 0.05"
                    candidates.append(p)
            except Exception:
                continue
    candidates.sort(key=lambda p: 0 if PLAIN_LENGTH.match(str(p.Expression)) else 1)
    return candidates


def correct_shaft_length(inventor, drawing_doc, model_doc, pole_length_ft):
    """
    Set the shaft part's length to the Pole Master length (in memory only),
    update the model, and return a ShaftCorrection describing it.
    Raises an Exception (row skipped, GP untouched) if it can't be proven correct.
    """
    banner("SHAFT LENGTH CHECK")
    target_in = float(pole_length_ft) * 12.0
    fix = ShaftCorrection()

    sheet = drawing_doc.ActiveSheet
    if sheet.PartsLists.Count == 0:
        raise Exception("No Parts List was found on the active drawing sheet.")
    parts_list = sheet.PartsLists.Item(1)
    columns = parts_list_columns(parts_list)
    for needed in ("WEIGHT", "DESCRIPTION", "QTY", "PARTNUMBER", "MATLNUMBER"):
        if needed not in columns:
            raise Exception(f"Parts list has no {needed} column - can't find the shaft.")

    # ---- The shaft: the heaviest row with TUBE in its description ----
    tubes = []
    for row_index in range(1, parts_list.PartsListRows.Count + 1):
        row = parts_list.PartsListRows.Item(row_index)
        description = clean_text(row.Item(columns["DESCRIPTION"]).Value).upper()
        if SHAFT_DESCRIPTION_CONTAINS not in description:
            continue
        weight = get_number(row.Item(columns["WEIGHT"]).Value)
        qty = get_number(row.Item(columns["QTY"]).Value)
        item = (normalize_item_number(row.Item(columns["PARTNUMBER"]).Value)
                or normalize_item_number(row.Item(columns["MATLNUMBER"]).Value))
        print(f"   Row {row_index}: {item or '(no number)':<12} {weight:>10.3f} lb  "
              f"QTY {format_simple_number(qty)}  {description[:45]}")
        tubes.append((weight, row_index, row, item, qty))

    if not tubes:
        raise Exception(
            f"No parts-list row has '{SHAFT_DESCRIPTION_CONTAINS}' in its description, "
            f"so the shaft could not be found. Nothing was changed in GP."
        )

    tubes.sort(key=lambda t: t[0], reverse=True)
    if len(tubes) > 1 and abs(tubes[0][0] - tubes[1][0]) < 0.0005:
        raise Exception(
            f"Rows {tubes[0][1]} and {tubes[1][1]} are tied for the heaviest tube, "
            f"so the shaft can't be identified. Nothing was changed in GP."
        )

    weight, row_index, row, item, qty = tubes[0]
    if abs(qty - 1) > 0.0001:
        raise Exception(
            f"The shaft (row {row_index}, {item}) has QTY {format_simple_number(qty)}, "
            f"not 1. Check this drawing. Nothing was changed in GP."
        )

    part_doc = part_document_for_row(inventor, row)
    if part_doc is None:
        raise Exception(
            f"Could not open the part file for the shaft (row {row_index}, {item}). "
            f"Nothing was changed in GP."
        )

    fix.row_index, fix.item_number, fix.part_doc = row_index, item, part_doc
    length_cm = longest_dimension_cm(part_doc)
    fix.old_length_in = length_cm / 2.54
    old_weight = part_weight_lb(part_doc)
    fix.old_weight_lb = old_weight

    print(f"Shaft:          row {row_index}, {item} ({part_doc.DisplayName})")
    print(f"Pole Master:    {in_ft(target_in)}")
    print(f"Shaft in model: {in_ft(fix.old_length_in)}, {old_weight:.3f} lb")

    if abs(fix.old_length_in - target_in) <= 0.01:
        print("   Shaft length already correct - no change needed.")
        fix.new_length_in = fix.old_length_in
        fix.weight_lb = old_weight
        return fix

    candidates = length_parameter_candidates(part_doc, length_cm)
    if not candidates:
        raise Exception(
            f"No parameter in {part_doc.DisplayName} holds the shaft's length "
            f"({in_ft(fix.old_length_in)}), so it can't be changed. "
            f"Nothing was changed in GP."
        )

    # ---- Try each candidate; keep the one proven by re-measuring ----
    tried = []
    for parameter in candidates:
        original = str(parameter.Expression)
        try:
            parameter.Expression = f"{target_in:.4f} in"
            part_doc.Update()
            model_doc.Update()
            measured_in = longest_dimension_cm(part_doc) / 2.54
        except Exception as error:
            measured_in = None
            print(f"   {parameter.Name}: could not be changed ({error})")

        if measured_in is not None and abs(measured_in - target_in) <= 0.1:
            fix.parameter = parameter
            fix.original_expression = original
            fix.changed = True
            fix.new_length_in = measured_in
            print(f"Length parameter: {parameter.Name} (was {original}) - "
                  f"shaft now measures {in_ft(measured_in)}")
            break

        # Not the one - put it back exactly before trying the next
        if measured_in is not None:
            print(f"   {parameter.Name} ({original}): shaft measured {in_ft(measured_in)} "
                  f"after changing it - not the length parameter, put back.")
        try:
            parameter.Expression = original
            part_doc.Update()
            model_doc.Update()
        except Exception as error:
            raise Exception(
                f"Could not put parameter {parameter.Name} back to {original} ({error}). "
                f"Close Inventor WITHOUT saving {part_doc.DisplayName}. "
                f"Nothing was changed in GP."
            )
        tried.append(f"{parameter.Name} ({original})"
                     + (f" -> measured {in_ft(measured_in)}" if measured_in is not None else ""))

    if not fix.changed:
        raise Exception(
            f"No parameter made the shaft measure {in_ft(target_in)}. Tried: "
            f"{'; '.join(tried)}. All put back. Nothing was changed in GP."
        )

    fix.weight_lb = part_weight_lb(part_doc)
    print(f"Shaft corrected: {in_ft(fix.old_length_in)} -> {in_ft(fix.new_length_in)}, "
          f"{old_weight:.3f} lb -> {fix.weight_lb:.3f} lb (in memory only)")
    return fix


# =====================================================
# POWDER PAINT
# =====================================================

def calculate_powder_information(pole_color, pole_diameter, pole_length_ft, model_doc):
    banner("POWDER PAINT LOOKUP")
    color = normalize_color_name(pole_color)
    print(f"Pole Color: {color}")

    if color in NO_POWDER_VALUES:
        print("No powder will be added (COLOR is blank, NO PAINT, or N/A).")
        return {"add_to_bom": False, "color": color, "method": "NO POWDER"}

    if color not in POWDER_ITEM_MAP:
        print(f"Color '{color}' does not have a mapped PWD/PNT item.")
        print("No powder will be added.")
        return {"add_to_bom": False, "color": color, "method": "CUSTOM / UNMAPPED"}

    item_number = POWDER_ITEM_MAP[color]
    diameter = float(pole_diameter)
    length_ft = float(pole_length_ft)

    matched = next(
        (d for d in SHAFT_PAINT_FEET_PER_LB if abs(diameter - d) < 0.001), None
    )

    if matched is not None:
        feet_per_lb = SHAFT_PAINT_FEET_PER_LB[matched]
        quantity = length_ft / feet_per_lb
        method = "SHAFT LENGTH"
        print(f"Method:      {method} ({format_simple_number(length_ft)} ft "
              f"/ {format_simple_number(feet_per_lb)} ft/lb)")
    else:
        area = get_model_surface_area_in2(model_doc)
        quantity = area * PAINT_LB_PER_SQUARE_INCH
        method = "INVENTOR SURFACE AREA"
        print(f"Method:      {method} ({area:.2f} in^2 x {PAINT_LB_PER_SQUARE_INCH})")

    print(f"Powder Item: {item_number}")
    print(f"Quantity:    {quantity:.5f} LBS")

    return {
        "add_to_bom": True,
        "color": color,
        "item_number": item_number,
        "quantity_lb": quantity,
        "method": method,
    }


# =====================================================
# READ INVENTOR PARTS LIST
# =====================================================

def read_parts_list_components(drawing_doc, uom_lookup, weight_overrides=None):
    sheet = drawing_doc.ActiveSheet
    if sheet.PartsLists.Count == 0:
        raise Exception("No Parts List was found on the active drawing sheet.")

    parts_list = sheet.PartsLists.Item(1)
    print(f"Parts List Rows: {parts_list.PartsListRows.Count}")

    columns = {}
    for i in range(1, parts_list.PartsListColumns.Count + 1):
        title = clean_text(parts_list.PartsListColumns.Item(i).Title)
        columns[normalize_column_name(title)] = i

    required = ["WEIGHT", "DESCRIPTION", "QTY", "PARTNUMBER", "MATLNUMBER"]
    missing = [c for c in required if c not in columns]
    if missing:
        raise Exception("Missing required BOM column(s): " + ", ".join(missing))

    components = []
    skipped = []
    errors = []

    for row_index in range(1, parts_list.PartsListRows.Count + 1):
        row = parts_list.PartsListRows.Item(row_index)

        def cell(name):
            return row.Item(columns[name]).Value

        weight = get_number(cell("WEIGHT"))
        if weight_overrides and row_index in weight_overrides:
            weight = weight_overrides[row_index]
        description = clean_text(cell("DESCRIPTION"))
        qty = get_number(cell("QTY"))
        part_number = normalize_item_number(clean_text(cell("PARTNUMBER")))
        material_number = clean_text(cell("MATLNUMBER"))

        if part_number == "SEE MO":
            skipped.append(f"Row {row_index}: PART NUMBER = SEE MO")
            continue

        if part_number:
            item_number = part_number
        elif material_number:
            item_number = normalize_item_number(material_number)
        else:
            skipped.append(f"Row {row_index}: no PART NUMBER or MAT'L NUMBER")
            continue

        if item_number.startswith("PKG"):
            skipped.append(f"Row {row_index}: {item_number} original PKG component ignored")
            continue

        if item_number in FIXED_BOM_ITEMS:
            uom, quantity = FIXED_BOM_ITEMS[item_number]
            components.append({
                "item_number": item_number,
                "description": description,
                "quantity": quantity,
                "uom": uom,
                "source": f"DRAWING ROW {row_index}",
            })
            continue

        if item_number not in uom_lookup:
            errors.append(f"Row {row_index}: {item_number} was not found in the METAL Item List.")
            continue

        uom = uom_lookup[item_number].strip().upper()
        if not uom and item_number.startswith("SHT"):
            uom = sheet_uom_from_description(description)
            reason = "precut size in description" if uom == "EACH" else "sheet stock"
            print(f"Row {row_index}: {item_number} has no U of M in the METAL list - "
                  f"using {uom} ({reason})")
        if uom == "EACH":
            quantity = qty
        elif uom == "LBS":
            quantity = weight
        else:
            errors.append(f"Row {row_index}: {item_number} has unsupported U of M '{uom}'.")
            continue

        components.append({
            "item_number": item_number,
            "description": description,
            "quantity": quantity,
            "uom": uom,
            "source": f"DRAWING ROW {row_index}",
        })

    return components, skipped, errors


# =====================================================
# GP CONNECTION (no mouse, no keyboard)
# =====================================================

class GPStepError(Exception):
    pass


class GP:
    def __init__(self):
        try:
            self.app = win32com.client.Dispatch("Dynamics.Application")
            self.macro = self.app.GetMacroObject()
            self.app.CurrentProductID = 0
        except Exception as error:
            raise Exception(
                f"Could not connect to Dynamics GP. Make sure GP is open and "
                f"logged in. ({error})"
            )

    def product(self, product_id):
        self.app.CurrentProductID = product_id

    def sanscript(self, code, label):
        result = self.app.ExecuteSanscript(code, "")
        if isinstance(result, tuple):
            error_code, message = result[0], result[1]
        else:
            error_code, message = result, ""
        if error_code != 0:
            raise GPStepError(f"GP rejected '{label}' (code {error_code}) {message}")

    def set_field(self, field_ref, value, label):
        if isinstance(value, str):
            if '"' in value:
                raise GPStepError(f"Value for '{label}' contains a double quote.")
            literal = f'"{value}"'
        elif isinstance(value, int):
            literal = str(value)
        else:
            literal = f"{float(value):.5f}"
        self.sanscript(f"{field_ref} = {literal};\r\nrun script {field_ref};", label)

    def press(self, field_ref, label):
        self.sanscript(f"run script {field_ref};", label)

    def get(self, field_ref):
        value = self.app.GetDataValue(field_ref)
        if isinstance(value, tuple):
            value = value[0]
        return value

    def macro_lines(self, lines, label):
        results = []
        for line in lines:
            if "''" in line:
                raise GPStepError(f"Macro line for '{label}' has an empty value.")
            try:
                self.macro.ClearError()
            except Exception:
                pass
            try:
                results.append((line.strip(), self.macro.ExecuteLine(line)))
            except Exception as error:
                raise GPStepError(f"'{label}' failed at: {line.strip()} ({error})")
            try:
                error_code = self.app.MacroError
            except Exception:
                error_code = 0
            if error_code not in (0, None):
                raise GPStepError(
                    f"'{label}' failed at: {line.strip()} (MacroError {error_code})"
                )
        return results

    def active_window_name(self):
        """Which window GP itself considers active (for diagnostics)."""
        try:
            value = self.app.GetDexActiveWindow()
            return value[0] if isinstance(value, tuple) else value
        except Exception as error:
            return f"<unavailable: {error}>"


def macro_text(value):
    text = str(value).strip()
    if "'" in text:
        raise GPStepError(f"Value can't contain a single quote: {text}")
    return f"'{text}'"


def parse_gp_number(value):
    return float(str(value).replace(",", "").strip() or 0)


def parse_gp_bool(value):
    text = str(value).strip().upper()
    if text in ("TRUE", "1", "-1", "YES"):
        return True
    if text in ("FALSE", "0", "NO"):
        return False
    return None


# ---- Window checks (read-only, by title) ----

def window_exists(title_pattern, timeout=0.5):
    try:
        return Desktop(backend="uia").window(title_re=title_pattern).exists(timeout=timeout)
    except Exception:
        return False


def wait_for_window(title_pattern, name, timeout=15):
    end = time.time() + timeout
    while time.time() < end:
        if window_exists(title_pattern):
            return
        time.sleep(0.3)
    raise GPStepError(f"{name} did not open. Check GP for a message.")


def wait_for_window_closed(title_pattern, name, timeout=15):
    end = time.time() + timeout
    while time.time() < end:
        if not window_exists(title_pattern, timeout=0.2):
            return
        time.sleep(0.3)
    raise GPStepError(
        f"{name} did not close after saving. Check GP for a message - "
        f"the save may not have gone through."
    )


def confirm_save(what):
    if not ASK_BEFORE_EACH_SAVE:
        return
    if not ask_yes_no(f"\nSave {what} now?"):
        raise StopRequested(
            f"Stopped before saving {what}. Close the open GP windows "
            f"and choose not to save."
        )


# ---- BOM reading (read-only, by name) ----

BOM_ROW = re.compile(
    r"^\s*(?P<position>\d+)\s*:\s*(?P<item>\S+)\s*:\s*(?P<description>.*)"
    r"\s*:\s*(?P<quantity>[\d,]+(?:\.\d+)?)\s*:\s*(?P<uom>\S+)\s*$"
)
BOM_PARENT = re.compile(r"^\s*\d+\s*:\s*(?P<item>\S+)\s*:")


def get_bom_root(parent_item_number):
    window = Desktop(backend="uia").window(title_re=TITLE_BOM)
    if not window.exists(timeout=0.5):
        return None
    tree = window.child_window(control_type="Tree", found_index=0)
    roots = tree.children(control_type="TreeItem")
    if not roots:
        return None
    match = BOM_PARENT.match(roots[0].window_text())
    if match and match.group("item").upper() == parent_item_number:
        return roots[0]
    return None


def read_bom(parent_item_number, timeout=15):
    end = time.time() + timeout
    while time.time() < end:
        try:
            root = get_bom_root(parent_item_number)
            if root is not None:
                components = []
                for item in root.children(control_type="TreeItem"):
                    match = BOM_ROW.match(item.window_text())
                    if match:
                        components.append({
                            "position": match.group("position"),
                            "item_number": match.group("item").upper(),
                            "quantity": float(match.group("quantity").replace(",", "")),
                            "uom": match.group("uom").upper(),
                        })
                return components
        except Exception:
            pass
        time.sleep(0.5)
    raise GPStepError(
        f"The BOM for {parent_item_number} did not load in Bill of Materials Entry."
    )


# =====================================================
# GP STEPS
# =====================================================

def gp_preflight():
    open_windows = [
        name for name, pattern in (
            ("Item Maintenance", TITLE_ITEM_MAINT),
            ("Item Details", TITLE_ITEM_DETAILS),
            ("Item Price List Maintenance", TITLE_PRICE_LIST),
            ("Bill of Materials Entry", TITLE_BOM),
        )
        if window_exists(pattern)
    ]
    if open_windows:
        raise GPStepError(
            "Close these GP windows before running (so nothing unsaved gets "
            "mixed in):\n   " + "\n   ".join(open_windows)
        )


def gp_open_bom(gp, parent_item_number):
    gp.product(MANUFACTURING_PRODUCT_ID)
    try:
        gp.sanscript(f"open form {BOM_FORM};", "open Bill of Materials Entry")
        wait_for_window(TITLE_BOM, "Bill of Materials Entry")
        gp.set_field(ref("PPN", BOM_WINDOW, BOM_FORM), parent_item_number,
                     f"load BOM {parent_item_number}")
        return read_bom(parent_item_number)
    finally:
        gp.product(0)


def plan_bom(wanted, existing):
    existing_by_item = {}
    for c in existing:
        existing_by_item.setdefault(c["item_number"], c)

    to_add, already_ok, qty_mismatch, duplicates = [], [], [], []
    seen = set()

    for c in wanted:
        item = c["item_number"]
        if item in seen:
            duplicates.append(c)
            continue
        seen.add(item)

        current = existing_by_item.get(item)
        if current is None:
            to_add.append(c)
        elif (abs(round(current["quantity"], 5) - round(c["quantity"], 5)) < 0.000005
              and current["uom"] == c["uom"]):
            already_ok.append(c)
        else:
            qty_mismatch.append((c, current))

    extras = [c for c in existing if c["item_number"] not in seen]
    return to_add, already_ok, qty_mismatch, duplicates, extras


def press_button(gp, product_id, window, form, names, label):
    """
    Run a button's own action directly inside GP (the method proven to work
    for Add and Item Details). Tries each possible field name in turn;
    an unknown name is rejected by GP without doing anything.
    """
    gp.product(product_id)
    try:
        errors = []
        for name in names:
            try:
                gp.sanscript(
                    f"run script '{name}' of window {window} of form {form};",
                    f"{label} ({name})",
                )
                return name
            except GPStepError as error:
                errors.append(str(error))
        raise GPStepError(f"GP would not run '{label}':\n   " + "\n   ".join(errors))
    finally:
        gp.product(0)


def close_form(gp, product_id, form, title_pattern, name):
    """Close a window only after its data has been verified as saved."""
    gp.product(product_id)
    try:
        gp.sanscript(f"close form {form};", f"close {name}")
    finally:
        gp.product(0)
    wait_for_window_closed(title_pattern, name)


def window_cleared(gp, product_id, field_ref):
    """GP clears a window after a successful save."""
    gp.product(product_id)
    try:
        return clean_text(gp.get(field_ref)) == ""
    finally:
        gp.product(0)


def save_item_details(gp):
    """
    Save Item Details by pressing its own Save button by name (accessibility
    action - the mouse does not move). Tested: this keeps GP healthy.
    Saving it with a direct command instead leaves Extender unable to
    reopen Item Details until GP is restarted.
    """
    try:
        window = Desktop(backend="uia").window(title_re=TITLE_ITEM_DETAILS)
        button = window.child_window(title="Save", control_type="Button")
        button.wait("exists", timeout=5)
        button.invoke()
    except Exception as error:
        raise GPStepError(f"Could not press Save on Item Details ({error}).")

    try:
        wait_for_window_closed(TITLE_ITEM_DETAILS, "Item Details", timeout=10)
    except GPStepError:
        raise GPStepError(
            "Item Details is still open after Save, so the save probably did not "
            "go through. Check GP for a message."
        )


def set_drawing_number(gp, drawing_number):
    """Enter the drawing number with a direct command (no macro lines)."""
    gp.product(EXTENDER_PRODUCT_ID)
    try:
        gp.set_field(DETAILS_DRAWING_REF, drawing_number, "set Drawing Number")
    finally:
        gp.product(0)


def read_drawing_number(gp):
    gp.product(EXTENDER_PRODUCT_ID)
    try:
        return clean_text(gp.get(DETAILS_DRAWING_REF)).upper()
    finally:
        gp.product(0)


def open_item_details(gp):
    """
    Open Item Details from Item Maintenance with one menu command, after
    pointing GP's macro engine at Item Maintenance.
    """
    results = gp.macro_lines([IM_ACTIVE, DETAILS_OPEN], "open Item Details")
    try:
        wait_for_window(TITLE_ITEM_DETAILS, "Item Details", timeout=8)
    except GPStepError:
        for line, result in results:
            print(f"      {result!r}  <- {line}")
        raise GPStepError(
            "Item Details did not open. If this keeps happening, restart GP."
        )


def gp_update_item_maintenance(gp, item_number, weight_lb, drawing_number):
    banner("GP: ITEM MAINTENANCE + ITEM DETAILS")
    gp.product(0)
    item_ref = ref("Item Number", IM_WINDOW, IM_FORM)
    weight_ref = ref("Item Shipping Weight", IM_WINDOW, IM_FORM)

    gp.sanscript(f"open form {IM_FORM};", "open Item Maintenance")
    wait_for_window(TITLE_ITEM_MAINT, "Item Maintenance")
    gp.set_field(item_ref, item_number, f"load item {item_number}")

    try:
        description = clean_text(gp.get(ref("Item Description", IM_WINDOW, IM_FORM)))
        if not description:
            raise GPStepError(
                f"Item {item_number} has no description in GP - it may not exist. "
                f"Close Item Maintenance without saving."
            )
        print(f"Item loaded: {description}")
    except GPStepError:
        raise
    except Exception:
        print("Item loaded (description could not be read for a double-check).")

    # ---- Shipping weight (GP stores hundredths) ----
    print(f"Shipping Weight: {gp.get(weight_ref)} -> {weight_lb:.2f}")
    gp.set_field(weight_ref, int(round(weight_lb * 100)), "set Shipping Weight")
    if abs(parse_gp_number(gp.get(weight_ref)) - round(weight_lb, 2)) > 0.006:
        raise GPStepError(f"Shipping Weight did not take the value {weight_lb:.2f}.")
    print("   Shipping Weight entered.")

    # ---- Item Details: drawing number ----
    try:
        open_item_details(gp)
    except GPStepError as error:
        raise GPStepError(
            f"{error}\nItem Maintenance is still open with the new weight NOT saved "
            f"- close it without saving, then run again."
        )

    current_drawing = read_drawing_number(gp)
    print(f"Drawing Number: {current_drawing or '(blank)'} -> {drawing_number}")

    if current_drawing != drawing_number.upper():
        set_drawing_number(gp, drawing_number)
        if read_drawing_number(gp) != drawing_number.upper():
            raise GPStepError(f"Drawing Number did not take the value {drawing_number}.")
        print("   Drawing Number entered.")
    else:
        print("   Drawing Number already correct.")

    confirm_save("Item Details")
    save_item_details(gp)
    print("Item Details saved.")

    # ---- Save Item Maintenance ----
    confirm_save("Item Maintenance")
    press_button(gp, 0, IM_WINDOW, IM_FORM, ["Save Button"], "save Item Maintenance")
    time.sleep(1.5)

    if not window_cleared(gp, 0, item_ref):
        raise GPStepError(
            "Item Maintenance still shows the item after Save, so the save did not "
            "go through. Check GP for a message. Item Maintenance is still open "
            "with the new weight - you can click Save yourself."
        )

    # ---- Prove it: reload the item and read back what GP saved ----
    print("Reloading the item to confirm the save...")
    gp.set_field(item_ref, item_number, f"reload item {item_number}")

    saved_weight = parse_gp_number(gp.get(weight_ref))
    if abs(saved_weight - round(weight_lb, 2)) > 0.006:
        raise GPStepError(
            f"After saving, GP shows Shipping Weight {saved_weight:.2f}, "
            f"expected {weight_lb:.2f}. The weight did NOT save."
        )
    print(f"   Saved Shipping Weight confirmed: {saved_weight:.2f}")

    try:
        open_item_details(gp)
    except GPStepError:
        print("   !! WARNING: could not reopen Item Details to double-check the")
        print("      Drawing Number. It closed normally after Save, which means it")
        print("      saved - but check it in GP when convenient.")
    else:
        saved_drawing = read_drawing_number(gp)
        save_item_details(gp)   # nothing changed - this just closes it
        if saved_drawing != drawing_number.upper():
            raise GPStepError(
                f"After saving, GP shows Drawing Number '{saved_drawing}', "
                f"expected '{drawing_number}'. The drawing number did NOT save."
            )
        print(f"   Saved Drawing Number confirmed: {saved_drawing}")

    close_form(gp, 0, IM_FORM, TITLE_ITEM_MAINT, "Item Maintenance")
    print("Item Maintenance + Item Details SAVED and CONFIRMED.")


def read_price_list_state(gp):
    gp.product(0)
    state = {}
    for field_name in ("Price Group", "Selling U Of M", "PriceLevel"):
        state[field_name] = clean_text(gp.get(ref(field_name, PL_WINDOW, PL_FORM))).upper()
    gp.macro_lines([
        PL_ACTIVE,
        "  MoveTo line 1 scrollwin PriceListScroll field 'All QTY' ",
    ], "go to price table line 1")
    state["All QTY"] = parse_gp_bool(gp.get(PL_ALL_QTY_REF))
    return state


def gp_update_price_list(gp, item_number):
    banner("GP: PRICE LIST")
    gp.product(0)
    item_ref = ref("Item Number", PL_WINDOW, PL_FORM)
    wanted = {"Price Group": PRICE_GROUP, "Selling U Of M": SELLING_UOM, "PriceLevel": PRICE_LEVEL}

    gp.sanscript(f"open form {PL_FORM};", "open Item Price List Maintenance")
    wait_for_window(TITLE_PRICE_LIST, "Item Price List Maintenance")
    gp.set_field(item_ref, item_number, f"load price list {item_number}")
    time.sleep(0.5)

    # ---- Header fields: only change what's different ----
    for field_name, value in wanted.items():
        field_ref = ref(field_name, PL_WINDOW, PL_FORM)
        current = clean_text(gp.get(field_ref)).upper()
        if current != value:
            gp.set_field(field_ref, value, f"set {field_name}")
            if clean_text(gp.get(field_ref)).upper() != value:
                raise GPStepError(f"{field_name} did not take the value {value}.")
            print(f"{field_name}: set to {value}")
        else:
            print(f"{field_name}: already {value}")

    # ---- Line 1 of the price table ----
    gp.macro_lines([
        PL_ACTIVE,
        "  MoveTo line 1 scrollwin PriceListScroll field PriceLevel ",
        f"  TypeTo line 1 scrollwin PriceListScroll field PriceLevel , {macro_text(PRICE_LEVEL)}",
        "  MoveTo line 1 scrollwin PriceListScroll field 'U Of M' ",
        f"  TypeTo line 1 scrollwin PriceListScroll field 'U Of M' , {macro_text(PRICE_LINE_UOM)}",
        "  MoveTo line 1 scrollwin PriceListScroll field 'All QTY' ",
    ], "fill price table line 1")
    print(f"Line 1: {PRICE_LEVEL} / {PRICE_LINE_UOM}")

    # ---- All QTY checkbox: read the real state, no pixels ----
    state = parse_gp_bool(gp.get(PL_ALL_QTY_REF))
    if state is None:
        raise GPStepError("Could not read the All QTY checkbox. Close the Price List without saving.")
    if state:
        print("All QTY: already checked")
    else:
        gp.macro_lines([
            "  ClickHit line 1 scrollwin PriceListScroll field 'All QTY' ",
        ], "check All QTY")
        if parse_gp_bool(gp.get(PL_ALL_QTY_REF)) is not True:
            raise GPStepError("All QTY still reads as unchecked after checking it.")
        print("All QTY: checked")

    # ---- Save ----
    confirm_save("the Price List")
    press_button(gp, 0, PL_WINDOW, PL_FORM, ["Save Button"], "save Price List")
    time.sleep(1.5)

    if not window_cleared(gp, 0, item_ref):
        raise GPStepError(
            "The Price List still shows the item after Save, so the save did not "
            "go through. Check GP for a message. The Price List is still open - "
            "you can click Save yourself."
        )

    # ---- Prove it: reload and read back ----
    print("Reloading the price list to confirm the save...")
    gp.set_field(item_ref, item_number, f"reload price list {item_number}")
    time.sleep(0.5)
    saved = read_price_list_state(gp)

    problems = [
        f"{name} is '{saved[name]}', expected '{value}'"
        for name, value in wanted.items() if saved[name] != value
    ]
    if saved["All QTY"] is not True:
        problems.append("All QTY is not checked")
    if problems:
        raise GPStepError("After saving, the Price List does not match:\n   " + "\n   ".join(problems))
    print("   Saved Price List confirmed.")

    close_form(gp, 0, PL_FORM, TITLE_PRICE_LIST, "Item Price List Maintenance")
    print("Price List SAVED and CONFIRMED.")


# =====================================================
# AUTO-ANSWER GP's "Do you want to save these changes?"
# =====================================================

BM_CLICK = 0x00F5   # Windows "press this button" message - no mouse involved
GP_DIALOG_TITLE = "Microsoft Dynamics GP"


def find_gp_question(required_buttons):
    """
    Find a visible GP message box whose buttons include all of
    required_buttons. Returns {button text: handle} or None.
    """
    found = []

    def check_window(hwnd, _):
        try:
            if not win32gui.IsWindowVisible(hwnd):
                return True
            if win32gui.GetWindowText(hwnd) != GP_DIALOG_TITLE:
                return True
            buttons = {}

            def collect(child, _):
                try:
                    if (win32gui.GetClassName(child) == "Button"
                            and win32gui.IsWindowVisible(child)):
                        text = win32gui.GetWindowText(child).replace("&", "").strip()
                        if text:
                            buttons[text] = child
                except Exception:
                    pass
                return True

            win32gui.EnumChildWindows(hwnd, collect, None)
            if all(name in buttons for name in required_buttons) and len(buttons) <= 6:
                found.append(buttons)
        except Exception:
            pass
        return True

    try:
        win32gui.EnumWindows(check_window, None)
    except Exception:
        pass
    return found[0] if found else None


class AutoAnswer:
    """
    While active, watches for GP's question (identified by its exact set of
    buttons) and presses the chosen answer by name. Used around GP steps
    that can pop this question up, because GP waits for an answer before
    the step finishes.
    """

    def __init__(self, required_buttons, answer, question):
        self.required_buttons = required_buttons
        self.answer = answer
        self.question = question
        self.answered = 0
        self._stop = threading.Event()
        self._thread = threading.Thread(target=self._run, daemon=True)

    def __enter__(self):
        self._thread.start()
        return self

    def __exit__(self, *exc):
        self._stop.set()
        self._thread.join(timeout=3)
        return False

    def _run(self):
        shown_since = None
        while not self._stop.is_set():
            buttons = find_gp_question(self.required_buttons)
            if buttons:
                if shown_since is None:
                    shown_since = time.time()
                    try:
                        win32api.PostMessage(buttons[self.answer], BM_CLICK, 0, 0)
                        self.answered += 1
                        print(f"   GP asked '{self.question}' - answered "
                              f"{self.answer} automatically.")
                    except Exception as error:
                        print(f"   Could not answer GP's question ({error}).")
                elif time.time() - shown_since > 5:
                    print(f"   !! GP's question is still showing - please click "
                          f"{self.answer} in GP.")
                    shown_since = time.time()
            else:
                shown_since = None
            time.sleep(0.3)


def answer_save_question(answer):
    """
    Watch for GP's "Do you want to save these changes?" (buttons Save,
    Discard, Cancel) and answer it with `answer`.

    Green + : answer Save - GP must save the top of the BOM before it
              opens the component section (Discard leaves it closed).
    Tree view: answer Discard - the only unsaved change would be a leftover
               entry in the component section.
    """
    return AutoAnswer(
        ("Save", "Discard", "Cancel"), answer, "Do you want to save these changes?"
    )


def date_text_is_today(text):
    """True if GP's date text (e.g. '11/17/2026') is today's date."""
    numbers = [int(n) for n in re.findall(r"\d+", clean_text(text))]
    if len(numbers) != 3:
        return False
    today = datetime.date.today()
    year_forms = {today.year, today.year % 100}
    a, b, c = numbers
    return (
        (a == today.month and b == today.day and c in year_forms)     # M/D/Y
        or (a == today.day and b == today.month and c in year_forms)  # D/M/Y
        or (a in year_forms and b == today.month and c == today.day)  # Y/M/D
    )


def set_bom_effective_date_today(gp):
    """Set the BOM Effective Date to today and confirm it. Call with the
    Manufacturing product active."""
    field_ref = ref("Effective Date0", BOM_WINDOW, BOM_FORM)
    before = clean_text(gp.get(field_ref))
    gp.sanscript(
        f"{field_ref} = sysdate();\r\nrun script {field_ref};",
        "set Effective Date to today",
    )
    after = clean_text(gp.get(field_ref))
    print(f"Effective Date: {before or '(blank)'} -> {after}")
    if not date_text_is_today(after):
        raise GPStepError(
            f"Effective Date reads '{after}' after setting it to today. "
            f"The BOM has NOT been saved."
        )
    print("   Effective Date confirmed.")


def gp_add_bom_components(gp, parent_item_number, to_add):
    banner("GP: BILL OF MATERIALS")
    bom_field = lambda name: ref(name, BOM_WINDOW, BOM_FORM)

    if not window_exists(TITLE_BOM):
        raise GPStepError("Bill of Materials Entry is no longer open.")

    if not to_add:
        print("Nothing to add - closing Bill of Materials Entry without changes.")
        close_form(gp, MANUFACTURING_PRODUCT_ID, BOM_FORM, TITLE_BOM, "Bill of Materials Entry")
        return

    gp.product(MANUFACTURING_PRODUCT_ID)
    try:
        with answer_save_question("Save"):
            gp.press(bom_field("(L) Add Component Button"), "Add Component (+)")

        for c in to_add:
            item = c["item_number"]
            quantity = round(c["quantity"], 5)
            print(f"Adding {item}  {quantity:.5f} {c['uom']}...")

            gp.set_field(bom_field("CPN"), item, f"component {item}")
            gp.set_field(bom_field("(L) l_Quantity"), quantity, f"quantity for {item}")
            gp.set_field(bom_field("U Of M"), c["uom"], f"U of M for {item}")
            gp.press(bom_field("Add Button"), f"Add {item}")

            found = None
            end = time.time() + 10
            while found is None and time.time() < end:
                time.sleep(0.5)
                try:
                    found = next(
                        (x for x in read_bom(parent_item_number, timeout=2)
                         if x["item_number"] == item), None
                    )
                except GPStepError:
                    pass

            if found is None:
                raise GPStepError(
                    f"{item} did not appear on the BOM. Check GP for a message. "
                    f"The BOM has NOT been saved."
                )
            if abs(found["quantity"] - quantity) > 0.000005 or found["uom"] != c["uom"]:
                raise GPStepError(
                    f"{item} was added as {found['quantity']:.5f} {found['uom']}, "
                    f"expected {quantity:.5f} {c['uom']}. The BOM has NOT been saved."
                )
            print("   verified.")

        # GP only saves the BOM from the tree view, not the component panel
        print("Returning to tree view...")
        with answer_save_question("Discard"):
            gp.press(bom_field("(L) BackToTreeview"), "Back to Tree View")
        time.sleep(1)

        # Effective Date = today, set from the tree view right before saving
        set_bom_effective_date_today(gp)
    finally:
        gp.product(0)

    confirm_save("the Bill of Materials")
    used = press_button(
        gp, MANUFACTURING_PRODUCT_ID, BOM_WINDOW, BOM_FORM,
        ["ICSave", "Save Button"], "save BOM",
    )
    print(f"   Save sent ({used}).")
    time.sleep(2)

    # GP clears the BOM window (blank Item Number) after a successful save
    if not window_cleared(gp, MANUFACTURING_PRODUCT_ID, bom_field("PPN")):
        raise GPStepError(
            "Bill of Materials Entry still shows the item after Save, so the save "
            "did not go through. Check GP for a message. The BOM is still open "
            "with your components - you can click Save yourself."
        )
    print("BOM saved (GP cleared the window).")


def gp_verify_bom(gp, parent_item_number, wanted_items):
    banner("GP: CONFIRMING SAVED BOM")
    # Reload the item in the (cleared) BOM window. Closing a blank BOM window
    # makes GP complain about item engineering data, so it is only closed
    # below, once the item is loaded again.
    saved = gp_open_bom(gp, parent_item_number)
    saved_items = {c["item_number"] for c in saved}
    missing = [i for i in wanted_items if i not in saved_items]

    close_form(gp, MANUFACTURING_PRODUCT_ID, BOM_FORM, TITLE_BOM, "Bill of Materials Entry")

    if missing:
        raise GPStepError(
            "After reopening, these components are NOT on the saved BOM - the BOM "
            "save did not go through:\n   " + ", ".join(missing)
        )
    print(f"   All {len(wanted_items)} components confirmed on the saved BOM.")
    print("BOM SAVED and CONFIRMED.")


# =====================================================
# ROW LIST PARSING ("818, 819, 820-822")
# =====================================================

def parse_row_list(text):
    """
    Turn '818, 819, 820-822' into [818, 819, 820, 821, 822].
    Commas, spaces or semicolons separate entries; a dash makes a range.
    Order is kept and repeats are removed.
    """
    text = clean_text(text).replace("–", "-").replace("—", "-")
    if not text:
        raise ValueError("No rows were entered.")

    rows = []
    for part in re.split(r"[,\s;]+", text):
        if not part:
            continue
        range_match = re.fullmatch(r"(\d+)-(\d+)", part)
        if range_match:
            start, end = int(range_match.group(1)), int(range_match.group(2))
            if start > end:
                raise ValueError(f"'{part}' goes backwards - write it as {end}-{start}.")
            rows.extend(range(start, end + 1))
        elif part.isdigit():
            rows.append(int(part))
        else:
            raise ValueError(f"'{part}' is not a row number or a range like 820-822.")

    unique = []
    for row in rows:
        if row < 1:
            raise ValueError("Row numbers start at 1.")
        if row not in unique:
            unique.append(row)
    return unique


QUIT_WORDS = {"Q", "QUIT", "EXIT"}


def ask_for_rows(again=False):
    """Ask for Pole Master rows. Returns the rows, or None if the user enters Q."""
    banner("RUN ANOTHER POLE?" if again else "ENTER POLE MASTER ROWS")
    print("Examples:  818      818, 819      820-822      818, 819, 820-822")
    print("Enter Q to close the program.")
    while True:
        text = log_input("\nExcel row number(s): ")
        if clean_text(text).upper() in QUIT_WORDS:
            return None
        try:
            rows = parse_row_list(text)
        except ValueError as error:
            print(f"   {error} Try again.")
            continue
        print(f"\nRows to run ({len(rows)}): {', '.join(str(r) for r in rows)}")
        return rows


# =====================================================
# ONE ROW
# =====================================================

class RowState:
    """Tracks how far a row got, so a failure can be handled safely."""

    def __init__(self, excel_row):
        self.excel_row = excel_row
        self.item_number = ""
        self.gp = None
        self.bom_open_for_reading = False
        self.gp_changes_started = False


def process_row(state, pole_master, uom_lookup, allow_prompts):
    # ---- Pole Master ----
    pole_info = pole_info_from_row(pole_master, state.excel_row)
    parent_item_number = pole_info["item_number"]
    state.item_number = parent_item_number
    packaging_table = determine_packaging_table(pole_info)
    print(f"\nPackaging Table Selected: {packaging_table}")

    # ---- Inventor: open the pole drawing by its drawing number ----
    banner("INVENTOR DRAWING")
    inventor = get_inventor()
    doc, drawing_opened_by_script = open_pole_drawing(
        inventor, pole_info["drawing_number"], allow_prompts
    )

    shaft = None
    try:
        print(f"Drawing File: {doc.DisplayName}")
        model_doc = get_referenced_model(doc)
        print(f"Referenced Model: {model_doc.DisplayName}")

        # ---- FH from the model as drawn (not saved to GP; for reference) ----
        fh, x_in, y_in, z_in = calculate_fh(model_doc)
        fh_text = f"{fh:g}"
        print(f"Size: {x_in:.2f} x {y_in:.2f} x {z_in:.2f} in   FH: {fh_text} ft")

        # ---- Shaft length = Pole Master length (in memory only) ----
        if CORRECT_SHAFT_LENGTH:
            total_before_lb = model_mass_lb(model_doc)
            shaft = correct_shaft_length(inventor, doc, model_doc, pole_info["length_ft"])

        mass_lb = get_model_weight_lb(model_doc)

        # ---- Prove the shipping weight followed the shaft change ----
        if shaft is not None and shaft.changed:
            shaft_change = shaft.weight_lb - shaft.old_weight_lb
            total_change = mass_lb - total_before_lb
            print(f"Weight check:  shaft {shaft_change:+.3f} lb, "
                  f"assembly {total_before_lb:.3f} -> {mass_lb:.3f} lb ({total_change:+.3f} lb)")
            if abs(total_change - shaft_change) > 0.01:
                raise Exception(
                    f"The assembly weight changed by {total_change:+.3f} lb but the shaft "
                    f"changed by {shaft_change:+.3f} lb, so the shipping weight can't be "
                    f"trusted. Nothing was changed in GP."
                )
            print("   Assembly weight matches the shaft change.")

        drawing_match = re.search(r"\b(([FGHI]-\d+)-\d+)\b", doc.DisplayName)
        if not drawing_match:
            raise Exception("Could not determine the DWG Number from the Inventor drawing name.")
        full_dwg_number = drawing_match.group(1)   # e.g. G-10538-01 (compared)
        base_dwg_number = drawing_match.group(2)   # e.g. G-10538    (written to GP)

        # ---- Drawing number check (safety net) ----
        banner("VERIFYING DRAWING NUMBER")
        print(f"Inventor DWG:     {full_dwg_number}")
        print(f"Item Number DWG:  {pole_info['drawing_number']}")
        print(f"Written to GP:    {base_dwg_number}")

        if full_drawing_number(full_dwg_number) != full_drawing_number(pole_info["drawing_number"]):
            raise Exception(
                "The Inventor drawing does not match the Drawing Number for "
                "this Item Number.\nNothing has been changed in Dynamics GP."
            )
        print("Drawing numbers MATCH.")

        # ---- Packaging + powder ----
        packaging_kit = find_packaging_kit(inventor, packaging_table, pole_info["length_ft"])
        powder_info = calculate_powder_information(
            pole_info["color"], pole_info["diameter"], pole_info["length_ft"], model_doc
        )

        # ---- Parts list ----
        banner("READING PARTS LIST")
        overrides = {shaft.row_index: shaft.weight_lb} if shaft else None
        components, skipped, errors = read_parts_list_components(doc, uom_lookup, overrides)

    finally:
        if shaft is not None:
            shaft.revert()
            try:
                model_doc.Update()
            except Exception:
                pass
        if drawing_opened_by_script and CLOSE_POLE_DRAWING_WHEN_DONE:
            try:
                doc.Close(True)   # True = close without saving
                print("Closed the pole drawing in Inventor (not saved).")
            except Exception:
                pass

    for line in skipped:
        print(f"Skipped - {line}")

    if errors:
        banner("COMPONENT U OF M ERRORS")
        for line in errors:
            print(line)
        raise Exception(
            "Component lookup errors (see above). Nothing was sent to Dynamics GP."
        )

    components.append({
        "item_number": packaging_kit["kit_number"],
        "description": f"Packaging Kit - {packaging_table}",
        "quantity": 1.0,
        "uom": "EACH",
        "source": "PACKAGING DRAWING",
    })

    if powder_info["add_to_bom"]:
        uom, quantity = FIXED_BOM_ITEMS.get(
            powder_info["item_number"], ("LBS", powder_info["quantity_lb"])
        )
        components.append({
            "item_number": powder_info["item_number"],
            "description": f"Powder Paint - {powder_info['color']}",
            "quantity": quantity,
            "uom": uom,
            "source": "POLE MASTER COLOR",
        })

    # ---- GP: read the current BOM first (read-only) ----
    banner("READING CURRENT GP BOM")
    gp_preflight()
    gp = GP()
    state.gp = gp
    existing = gp_open_bom(gp, parent_item_number)
    state.bom_open_for_reading = True
    print(f"Components currently on the GP BOM: {len(existing)}")

    to_add, already_ok, qty_mismatch, duplicates, extras = plan_bom(components, existing)

    # ---- Summary ----
    banner("PLANNED GP CHANGES")
    print(f"Item Number:      {parent_item_number}")
    print(f"Shipping Weight:  {mass_lb:.2f} lb")
    if shaft is not None:
        print(f"Shaft Length:     {in_ft(shaft.new_length_in)} "
              f"(was {in_ft(shaft.old_length_in)} in the model)")
    print(f"Drawing Number:   {base_dwg_number}")
    print(f"Price List:       {PRICE_GROUP} / {SELLING_UOM} / {PRICE_LEVEL}, All QTY checked")

    if to_add:
        print(f"BOM Eff. Date:    set to today ({datetime.date.today():%m/%d/%Y}) before saving")
    print(f"\nBOM components to ADD ({len(to_add)}):")
    for c in to_add:
        print(f"   {c['item_number']:<12} {c['quantity']:>12.5f} {c['uom']:<5} {c['source']}")

    print(f"\nAlready on the BOM and correct ({len(already_ok)}):")
    for c in already_ok:
        print(f"   {c['item_number']:<12} {c['quantity']:>12.5f} {c['uom']}")

    warnings = []
    if qty_mismatch:
        print(f"\n!! Already on the BOM with a DIFFERENT quantity - NOT changed ({len(qty_mismatch)}):")
        for wanted, current in qty_mismatch:
            print(f"   {wanted['item_number']:<12} GP: {current['quantity']:.5f} {current['uom']}"
                  f"   Drawing: {wanted['quantity']:.5f} {wanted['uom']}")
        warnings.append(f"{len(qty_mismatch)} qty mismatch")

    if extras:
        print(f"\n!! On the GP BOM but NOT on the drawing - NOT changed ({len(extras)}):")
        for c in extras:
            print(f"   {c['item_number']:<12} {c['quantity']:>12.5f} {c['uom']}")
        warnings.append(f"{len(extras)} extra on BOM")

    if duplicates:
        print(f"\n!! Listed more than once on the drawing - added once only ({len(duplicates)}):")
        for c in duplicates:
            print(f"   {c['item_number']}")
        warnings.append(f"{len(duplicates)} duplicate on drawing")

    print()
    if CONFIRM_BEFORE_GP_CHANGES:
        if not ask_yes_no("Make these changes in Dynamics GP?"):
            raise StopRequested("Skipped at the confirmation. Nothing was changed in GP.")
    else:
        print("Making these changes in Dynamics GP...")

    # ---- GP updates ----
    state.gp_changes_started = True
    gp_update_item_maintenance(gp, parent_item_number, mass_lb, base_dwg_number)
    gp_update_price_list(gp, parent_item_number)
    gp_add_bom_components(gp, parent_item_number, to_add)
    gp_verify_bom(gp, parent_item_number, [c["item_number"] for c in to_add + already_ok])

    # ---- Done ----
    banner(f"ROW {state.excel_row} COMPLETE - {parent_item_number}")
    print(f"Shipping Weight:   {mass_lb:.2f} lb")
    print(f"Drawing Number:    {base_dwg_number}  (full: {base_dwg_number}-{fh_text})")
    print(f"Packaging Kit:     {packaging_kit['kit_number']} ({packaging_kit['height_range']})")
    if powder_info["add_to_bom"]:
        uom, quantity = FIXED_BOM_ITEMS.get(
            powder_info["item_number"], ("LBS", powder_info["quantity_lb"])
        )
        print(f"Powder:            {powder_info['item_number']} "
              f"{quantity:.5f} {uom} ({powder_info['method']})")
    else:
        print(f"Powder:            NONE ({powder_info['method']})")
    print(f"Components added:  {len(to_add)}")
    print(f"Already correct:   {len(already_ok)}")
    if warnings:
        print("\n!! Review the warnings above in GP - those lines were NOT changed.")
    print("\nItem Maintenance, Item Details, Price List and BOM were all SAVED and VERIFIED.")

    detail = f"{len(to_add)} added, {len(already_ok)} already correct"
    if warnings:
        detail += " | REVIEW: " + ", ".join(warnings)
    return detail


def close_bom_after_reading(state):
    """A row stopped after the BOM was opened for reading only: close it."""
    if not (state.bom_open_for_reading and state.gp is not None):
        return True
    try:
        close_form(state.gp, MANUFACTURING_PRODUCT_ID, BOM_FORM, TITLE_BOM,
                   "Bill of Materials Entry")
        return True
    except Exception as error:
        print(f"Could not close Bill of Materials Entry: {error}")
        return False


# =====================================================
# MAIN - RUN EVERY ROW, ONE AFTER ANOTHER
# =====================================================

def run_batch(rows):
    """Run one set of rows. Spreadsheets are re-read each time, so any edits
    made to the Pole Master or METAL list since the last run are picked up."""
    allow_prompts = len(rows) == 1   # never wait for an answer during a batch

    pole_master = load_pole_master()
    uom_lookup = load_uom_lookup()

    results = []   # (row, item, status, detail)
    batch_stopped = False

    for number, excel_row in enumerate(rows, start=1):
        if batch_stopped:
            results.append((excel_row, "", "NOT RUN", "batch stopped earlier"))
            continue

        print("\n\n" + "#" * 60)
        print(f"#  ROW {excel_row}   ({number} of {len(rows)})")
        print("#" * 60)

        state = RowState(excel_row)
        try:
            detail = process_row(state, pole_master, uom_lookup, allow_prompts)
            results.append((excel_row, state.item_number, "DONE", detail))

        except GPStepError as error:
            banner(f"ROW {excel_row}: GP STEP FAILED - BATCH STOPPED")
            print(error)
            print("\nAnything above that said 'saved' was saved; the rest was not touched.")
            print("The batch stopped so the next item can't run into an unfinished GP window.")
            results.append((excel_row, state.item_number, "FAILED", str(error).splitlines()[0]))
            batch_stopped = True

        except Exception as error:
            if state.gp_changes_started:
                banner(f"ROW {excel_row}: ERROR DURING GP CHANGES - BATCH STOPPED")
                print(error)
                results.append((excel_row, state.item_number, "FAILED", str(error).splitlines()[0]))
                batch_stopped = True
            else:
                banner(f"ROW {excel_row}: SKIPPED - NOTHING CHANGED IN GP")
                print(error)
                results.append((excel_row, state.item_number, "SKIPPED", str(error).splitlines()[0]))
                if not close_bom_after_reading(state):
                    print("The batch stopped because GP could not be cleaned up.")
                    batch_stopped = True

    # ---- Batch summary ----
    banner("BATCH SUMMARY")
    for excel_row, item, status, detail in results:
        print(f"Row {excel_row:<6} {item or '-':<12} {status:<8} {detail}")

    counts = {s: sum(1 for r in results if r[2] == s) for s in ("DONE", "SKIPPED", "FAILED", "NOT RUN")}
    print()
    print("  ".join(f"{name}: {count}" for name, count in counts.items()))
    if counts["SKIPPED"] or counts["FAILED"]:
        print("Search this log for the row numbers above to see the details.")


def main():
    """Run rows, then offer to run more until the user enters Q."""
    rows = ask_for_rows()
    while rows:
        try:
            run_batch(rows)
        except StopRequested as stop:
            banner("STOPPED")
            print(stop)
        except Exception as error:
            banner("ERROR")
            print(error)
            print("\nCheck the information above and correct the issue before running again.")
        rows = ask_for_rows(again=True)


if __name__ == "__main__":
    log_path = start_log()
    closed_by_user = False
    try:
        main()
        closed_by_user = True
    except Exception as error:
        banner("ERROR")
        print(error)
    finally:
        if log_path:
            print(f"\nLog saved to: {log_path}")
        if not closed_by_user:
            input("\nPress Enter to close...")
