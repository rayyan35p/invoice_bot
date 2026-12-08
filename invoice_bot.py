"""
Invoice and menu bot for Discord.
  #invoices: post a photo or PDF of an order or invoice (handwritten is fine) and get it
             back as an invoice in your Excel template, plus a PDF of it.
  #menu:     post a photo of the handwritten monthly menu and get the menu picture.

How it works
  Invoices: attachment (+ your message) -> Claude reads it -> JSON with the invoice's
  fields -> saved addresses filled in -> openpyxl fills a copy of template.xlsx
  -> LibreOffice turns it into a PDF -> reply with both
  Menus: photo(s) -> Claude reads the calendar -> menu/menus/menu_<month>_<year>.csv
  -> menu/generate_menu.py draws it on menu/template.png -> reply with the picture

Setup (Python 3.10 or newer, and LibreOffice for the PDFs)
  1. Keep these next to this file: requirements.txt, template.xlsx (the blank
     invoice), keys.txt, and an examples folder with your invoices workbook in it
     (for example examples/invoices.xlsx). Every sheet there is a past invoice, and
     the bot shows Claude the newest ones. You can add more .xlsx files later, like
     invoices from the bot that you've checked. If a one-invoice file has its original
     photo beside it with the same name (20261023001.xlsx + 20261023001.jpg), Claude
     sees that too.
  2. Install the libraries: python -m pip install -r requirements.txt
  3. Install LibreOffice (free, from https://www.libreoffice.org), which makes the PDFs.
     The bot finds it where the installer puts it. On a Mac, open LibreOffice once
     after installing so macOS lets the bot use it. Also install the Roboto font your
     template uses (free, from https://fonts.google.com/specimen/Roboto), or the PDF
     uses a wider look-alike that can cut text off.
  4. Discord Developer Portal: New Application -> Bot -> Reset Token, copy the token
     into keys.txt, and turn on "Message Content Intent". Invite the bot with OAuth2 ->
     URL Generator (scope "bot"; permissions: View Channels, Send Messages, Attach
     Files, Read Message History). Make text channels called #invoices and #menu.
  5. At https://platform.claude.com, buy some API credit, create an API key and copy
     it into keys.txt.
  6. Start it: python invoice_bot.py (it works while this window stays open)

Using it (in #invoices, or in a DM to the bot)
  - Post a photo, with a note if needed, like "add delivery $10". The bot replies with
    the PDF and the Excel file, and keeps copies in output/ (PDFs in output/pdf/).
  - Or type the order as a message of two lines or more, like:
        Acme Office
        Date: 20 Nov
        Nasi Bryani Pakistan chicken set
        20 pax @$6:50
        Delivery na
  - Save the address of a client you usually write in short. Send one message:
        !address acme
        Client name as it should appear on the invoice
        Address line 1
        Address line 2
    From then on, an invoice that just says "Acme Office" gets that name and address.
  - !addresses lists the saved ones, and !forget acme removes one.
  - To fix an invoice, reply to the bot's message with what's wrong, like "the qty is
    35". It redoes that invoice and keeps its number. Attach a clearer photo to the
    reply if the first one was hard to read. (Posting a photo as a new message always
    makes a new invoice with a new number.)

Menus (in #menu)
  - Post a photo of the handwritten menu. If it's on more than one page, attach all the
    pages to one message. The bot replies with the menu picture, and keeps the menu
    file, the picture and your photos in menu/menus/.
  - To change something, reply to the bot's menu with what to change, like "4 Dec is
    Nasi Lemak, not Nasi Putih" or "18 Dec is a public holiday".
  - Every menu's photos and final menu file stay in menu/menus/, and Claude learns
    your dishes and handwriting from them. Short forms it writes out, like MSK for
    Masak, are added to menu/short_forms.txt, which Claude sees every time. You can
    edit that file, and !shortforms in #menu lists what's in it.
  - You can still edit a menu file by hand and redraw it with
    python menu/generate_menu.py menu/menus/menu_december_2026.csv
  - menu/prices.csv has the daily price for each number of pax. The monthly price is
    the daily price times the days on the menu, not counting public holidays.
"""

import asyncio
import base64
import calendar
import importlib.util
import io
import json
import os
import re
import shutil
import subprocess
import zipfile
from datetime import date, datetime, timedelta, timezone
from pathlib import Path

import discord
from anthropic import AsyncAnthropic
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import coordinate_from_string
from PIL import Image, ImageOps

# ── Settings ─────────────────────────────────────────────────────────────────
HERE = Path(__file__).resolve().parent  # all the files live next to this one
KEYS_FILE = HERE / "keys.txt"        # your Discord bot token and Claude API key
TEMPLATE = HERE / "template.xlsx"    # the blank invoice
EXAMPLES_DIR = HERE / "examples"     # past invoices: .xlsx files, one invoice per sheet
OUTPUT_DIR = HERE / "output"
ADDRESS_BOOK = HERE / "addresses.json"  # saved client addresses (managed with !address)
CHANNEL_NAME = "invoices"            # the bot reads attachments here and in DMs
MODEL = "claude-sonnet-5-5"          # claude-haiku-5-5 is cheaper and faster; test it on yours
EFFORT = "medium"                    # "high" if it misreads things, "low" for speed
MAX_EXAMPLES = 12                    # how many of the newest past invoices Claude sees
SPARE_ROWS = 0                       # empty item rows to leave showing under the last item
SGT = timezone(timedelta(hours=8))   # "today" means today in Singapore

# Each invoice is also made into a PDF of columns A to H, from row 1 down to the row
# after the Total line. The unused item rows are hidden, so they're left out too.
MAKE_PDF = True
PDF_COLUMNS = ("A", "H")             # the first and last column in the PDF
PDF_LAST_LINE = ("Total", 1)         # the PDF ends this many rows below the "Total" line
ATTACH_EXCEL = True                  # also attach the .xlsx in Discord (False sends just the PDF)
SOFFICE = None                       # where LibreOffice's soffice program is, if the bot can't find it

# Menus
MENU_CHANNEL = "menu"                # post photos of the handwritten menu here
MENU_DIR = HERE / "menu"             # generate_menu.py, template.png and price_monthly.csv
MENUS = MENU_DIR / "menus"           # each month's menu file, picture and photos
SHORT_FORMS = MENU_DIR / "short_forms.txt"  # short forms the menus have used, like "MSK = Masak"
MENU_EXAMPLES = 12                   # how many past months Claude sees, to learn your dishes

# Each value's cell is found from a label printed on the invoice: the label's row plus
# an offset, in the given column. That way the same map also reads your older layouts.
FIELDS = {
    #  field                   label          rows below  column  type
    "client_name":          ("Invoice for",  1,          "B",    "text"),
    "client_address_line1": ("Invoice for",  2,          "B",    "text"),
    "client_address_line2": ("Invoice for",  3,          "B",    "text"),
    "invoice_date":         ("Invoice for",  5,          "B",    "date"),
    "notes":                ("Subtotal",     0,          "C",    "text"),
    "discount":             ("Adjustments",  0,          "G",    "number"),
    # The template calculates these two. Claude reads them off the photo only so the
    # bot can check the sums.
    "subtotal":             ("Subtotal",     0,          "G",    "number"),
    "total":                ("Total",        0,          "F",    "number"),
}
# Filled in by the bot: the invoice date plus a count that restarts each day.
NUMBER_CELL = ("Invoice #", 1, "G")
# The item table is every row between these two labels.
ITEMS = {
    "below": "Description",
    "above": "Subtotal",
    "columns": {
        "description": ("B", "text"),
        "quantity":    ("E", "number"),
        "unit_price":  ("F", "number"),
        "amount":      ("G", "number"),  # the template calculates Qty x Unit price
    },
}
# Unused item rows are hidden, so the totals sit right under the last item.

# How to record a set, where one line has the price and the other items in it are
# listed after it or in brackets. Write it the way you want it in Excel.
SET_RULE = (
    'Put the set on one line called "Set" (or the set\'s name, if one is written) with its '
    "quantity and unit price. Then put every item in the set on its own line below it, "
    'numbered "1. ", "2. " and so on, with no quantity or price. If the price is written '
    "next to the first item rather than a set name, that item is still item 1."
)

# ── What Claude is asked for ─────────────────────────────────────────────────
SYSTEM_PROMPT = f"""You turn orders and invoices into invoices in our Excel template. They come as photos or PDFs, often handwritten, or typed out as a message.
- is_invoice is false only if the new document or message isn't an order or invoice at
  all, like a chat message. Then leave everything else empty.
- Take every value from the new document and the sender's message. Use "" (or null for
  numbers) for anything they don't give. Never guess. Ignore anything crossed out.
- Numbers are plain numbers like 1234.5, without currency symbols or thousands separators.
  A colon in a price is a decimal point: $6:50 is 6.5. "20 pax @$6:50" is quantity 20 at
  6.5 each.
- invoice_date is the date written on the document ("" if there isn't one). If it has no
  year, use the year that puts it closest to today's date, which is given below.
- The template works out Total price = Qty x Unit price, so every priced line needs both
  (use quantity 1 if none is shown). In amount, give the line's total as written, or null.
- Sets: sometimes one line has the price and the other items in the set are listed after
  it or in brackets. {SET_RULE}
- Lines that only add detail to the line above, like dates or delivery times, stay as
  unnumbered lines under it, the way the past examples do it.
- A delivery charge goes on the last line, written the way the past examples write it,
  with quantity 1. If there's no delivery charge (written as Nil, NA, free or 0), leave
  it out.
- Addresses go on two lines like the past examples: street and unit, then "Singapore"
  and the postal code.
- saved_client: if the document is for one of the saved clients listed in the message
  (by its keyword, even if spelled a little differently) and doesn't write out the full
  address, give that keyword. The bot then fills in the saved name and address.
  Otherwise use "".
- discount is anything taken off the subtotal, as a positive number (null if none).
- subtotal and total are as written, only so we can check the sums (null if not shown).
- Follow the house style in the past examples: how client names, item descriptions and
  notes are written.
- If the sender's message asks for something, like adding a delivery charge, do it.
- Add a warning for anything you couldn't read clearly, had to interpret, or that doesn't
  add up, and for anything in the message you couldn't do."""

TYPES = {
    "text":   {"type": "string"},
    "date":   {"type": "string", "description": "YYYY-MM-DD, or empty if not shown"},
    "number": {"type": ["number", "null"]},  # the API allows up to 16 nullable fields
}


def object_schema(spec):
    return {
        "type": "object",
        "properties": {name: TYPES[s[-1]] for name, s in spec.items()},
        "required": list(spec),
        "additionalProperties": False,
    }


def build_schema(book: dict) -> dict:
    schema = object_schema(FIELDS)
    props = schema["properties"]
    props["line_items"] = {"type": "array", "items": object_schema(ITEMS["columns"])}
    props["saved_client"] = {"type": "string", "enum": [""] + sorted(book)}
    props["warnings"] = {"type": "array", "items": {"type": "string"}}
    props["is_invoice"] = {"type": "boolean"}
    schema["required"] += ["line_items", "saved_client", "warnings", "is_invoice"]
    return schema


# ── Saved client addresses ───────────────────────────────────────────────────
def load_book() -> dict:
    """{keyword: {"name": ..., "address": [line 1, line 2]}}"""
    return json.loads(ADDRESS_BOOK.read_text("utf-8")) if ADDRESS_BOOK.exists() else {}


def save_book(book: dict):
    ADDRESS_BOOK.write_text(json.dumps(book, indent=2, ensure_ascii=False), "utf-8")


def saved_clients_text(book: dict) -> str:
    rows = [f"- {key}: {entry['name']}" for key, entry in sorted(book.items())]
    return "Saved clients (keyword: name):\n" + ("\n".join(rows) or "none yet")


def use_saved_client(data: dict, book: dict) -> list:
    """Swap in the saved name and address when Claude matched a saved client."""
    key = data.get("saved_client") or ""
    entry = book.get(key)
    if not entry:
        return []
    line1, line2 = (entry["address"] + ["", ""])[:2]
    data.update(client_name=entry["name"], client_address_line1=line1, client_address_line2=line2)
    return [f"📇 Used the saved address for '{key}'."]


ADDRESS_HELP = (
    "To save an address, send it as one message:\n"
    "```\n!address acme\nClient name as it should appear\nAddress line 1\nAddress line 2\n```"
)


async def handle_command(message: discord.Message) -> bool:
    """!address / !addresses / !forget. Returns False if the message isn't a command."""
    first, _, rest = message.content.strip().partition("\n")
    command, _, key = first.strip().partition(" ")
    command, key = command.lower(), " ".join(key.split()).lower()
    if command not in ("!address", "!addresses", "!forget"):
        return False
    book = load_book()
    if command == "!addresses":
        rows = [f"**{k}**: {', '.join(filter(None, [e['name'], *e['address']]))}" for k, e in sorted(book.items())]
        await message.reply("\n".join(rows)[:1900] if rows else "No saved addresses yet.\n" + ADDRESS_HELP)
    elif command == "!forget":
        if book.pop(key, None):
            save_book(book)
            await message.reply(f"Removed the saved address for '{key}'.")
        else:
            await message.reply(f"There's no saved address for '{key}'. Send !addresses to see them.")
    else:
        lines = [line.strip() for line in rest.splitlines() if line.strip()]
        if not key or not lines:
            await message.reply(ADDRESS_HELP)
            return True
        book[key] = {"name": lines[0], "address": lines[1:3]}
        save_book(book)
        extra = "\n(Only two address lines fit, so I left out the rest.)" if len(lines) > 3 else ""
        await message.reply(f"Saved. When an invoice says '{key}', I'll use:\n" + "\n".join(lines[:3]) + extra)
    return True


# ── Files -> content blocks Claude can read ──────────────────────────────────
MAX_EDGE, MAX_PIXELS = 2576, 3_750_000  # what Claude sees; bigger images get shrunk anyway
SOURCE_SUFFIXES = {".jpg", ".jpeg", ".png", ".webp", ".pdf"}


def image_block(raw: bytes) -> dict:
    """Fix phone-photo rotation, flatten transparency onto white, shrink, send as JPEG."""
    rgba = ImageOps.exif_transpose(Image.open(io.BytesIO(raw))).convert("RGBA")
    img = Image.new("RGB", rgba.size, "white")
    img.paste(rgba, mask=rgba.getchannel("A"))
    scale = min(1, MAX_EDGE / max(img.size), (MAX_PIXELS / (img.width * img.height)) ** 0.5)
    if scale < 1:
        size = (round(img.width * scale), round(img.height * scale))
        img = img.resize(size, Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=90)
    data = base64.b64encode(buf.getvalue()).decode()
    return {"type": "image", "source": {"type": "base64", "media_type": "image/jpeg", "data": data}}


def pdf_block(raw: bytes) -> dict:
    data = base64.b64encode(raw).decode()
    return {"type": "document", "source": {"type": "base64", "media_type": "application/pdf", "data": data}}


def file_block(raw: bytes, is_pdf: bool) -> dict:
    return pdf_block(raw) if is_pdf else image_block(raw)


TYPED = "_message.txt"  # a typed order is kept as 20261120001_message.txt


def source_block(raw: bytes, suffix: str) -> dict:
    """What Claude is shown of an order: a photo, a PDF, or a message (suffix .txt)."""
    if suffix == ".txt":
        return {"type": "text", "text": "Typed as a message:\n" + raw.decode("utf-8")}
    return file_block(raw, suffix == ".pdf")


def find_original(folder: Path, stem: str):
    """The photo, PDF or typed message an invoice was made from, kept beside it."""
    for path in folder.iterdir():
        if path.stem == stem and path.suffix.lower() in SOURCE_SUFFIXES:
            return path
    typed = folder / f"{stem}{TYPED}"
    return typed if typed.exists() else None


def original_suffix(path: Path) -> str:
    return ".txt" if path.name.endswith(TYPED) else path.suffix.lower()


# ── Reading and filling sheets ───────────────────────────────────────────────
def norm(text: str) -> str:
    return text.strip().rstrip(":").strip().lower()


def read_grid(ws):
    """Every value by (row, column letter), plus the row each label is on."""
    values, labels = {}, {}
    for r, row in enumerate(ws.iter_rows(min_row=1, min_col=1, values_only=True), 1):
        for c, v in enumerate(row, 1):
            if v is not None:
                values[(r, get_column_letter(c))] = v
                if isinstance(v, str):
                    labels.setdefault(norm(v), r)
    return values, labels


def locate(labels, label, offset, col):
    row = labels.get(norm(label))
    return None if row is None else f"{col}{row + offset}"


def cell_at(ws, ref):
    """The cell at ref, or the top-left cell of the merged area ref sits in."""
    cell = ws[ref]
    if isinstance(cell, MergedCell):
        area = next(r for r in ws.merged_cells.ranges if ref in r)
        cell = ws.cell(area.min_row, area.min_col)
    return cell


def read_invoice(ws):
    """Turn one invoice sheet into the same JSON Claude produces (None if it isn't one)."""
    values, labels = read_grid(ws)
    top, end = labels.get(norm(ITEMS["below"])), labels.get(norm(ITEMS["above"]))
    if top is None or end is None:
        return None

    def value(ref):
        if ref is None:
            return None
        col, row = coordinate_from_string(ref)
        v = values.get((row, col))
        if isinstance(v, datetime):
            return v.date().isoformat()
        if isinstance(v, str):
            return v.strip() or None
        return v

    data = {}
    for field, (label, offset, col, _) in FIELDS.items():
        if (v := value(locate(labels, label, offset, col))) is not None:
            data[field] = v
    data["line_items"] = []
    for row in range(top + 1, end):
        item = {f: v for f, (col, _) in ITEMS["columns"].items() if (v := value(f"{col}{row}")) is not None}
        if item:
            data["line_items"].append(item)
    return data


def past_invoices() -> list:
    """The newest invoices in examples/: newest file first, and its last sheets first."""
    files = [p for p in EXAMPLES_DIR.glob("*.xlsx") if not p.name.startswith("~$")]
    files.sort(key=lambda p: p.stat().st_mtime, reverse=True)
    found = []
    for path in files:
        wb = load_workbook(path, read_only=True, data_only=True)  # values as Excel saved them
        try:
            for ws in reversed(wb.worksheets):
                if (data := read_invoice(ws)) is not None:
                    found.append((path, len(wb.worksheets) == 1, data))
                    if len(found) == MAX_EXAMPLES:
                        return found
        finally:
            wb.close()
    return found


def example_blocks() -> list:
    blocks = []
    for n, (path, single, data) in enumerate(reversed(past_invoices()), 1):  # newest last
        blocks.append({"type": "text", "text": f"Past example {n}:"})
        original = single and find_original(EXAMPLES_DIR, path.stem)
        if original:
            blocks.append(source_block(original.read_bytes(), original_suffix(original)))
        entered = json.dumps(data, ensure_ascii=False)
        blocks.append({"type": "text", "text": f"What we entered in our template:\n{entered}"})
    return blocks


def fill_template(data: dict, number: int):
    wb = load_workbook(TEMPLATE)
    wb.template = False  # so an .xltx template saves as a normal .xlsx
    ws = wb.worksheets[0]
    ws.title = str(number)
    _, labels = read_grid(ws)
    notes = []

    def put(ref, value, kind=None):
        if ref is None or value in (None, ""):
            return
        if kind == "date":
            value = date.fromisoformat(value)
        cell = cell_at(ws, ref)
        if cell.data_type != "f":  # never overwrite the template's formulas
            cell.value = value

    put(locate(labels, *NUMBER_CELL), number)
    for field, (label, offset, col, kind) in FIELDS.items():
        put(locate(labels, label, offset, col), data.get(field), kind)

    first = labels[norm(ITEMS["below"])] + 1
    last = labels[norm(ITEMS["above"])] - 1
    items = data.get("line_items", [])
    if len(items) > last - first + 1:
        notes.append(f"Only the first {last - first + 1} of {len(items)} lines fit in the template.")
    for i, item in enumerate(items[: last - first + 1]):
        for field, (col, kind) in ITEMS["columns"].items():
            put(f"{col}{first + i}", item.get(field), kind)
    for row in range(first + len(items) + SPARE_ROWS, last + 1):
        ws.row_dimensions[row].hidden = True

    # The part that gets printed or made into the PDF
    label, rows_after = PDF_LAST_LINE
    if (end := labels.get(norm(label))) is not None:
        ws.print_area = f"{PDF_COLUMNS[0]}1:{PDF_COLUMNS[1]}{end + rows_after}"
    elif MAKE_PDF:
        notes.append(f"I couldn't find the '{label}' line in the template, so the PDF has the whole sheet.")

    wb.calculation.fullCalcOnLoad = True  # Excel recalculates the formulas on open
    return wb, notes


# ── PDF ──────────────────────────────────────────────────────────────────────
PDF_DIR = OUTPUT_DIR / "pdf"
LIBREOFFICE_PROFILE = HERE / ".libreoffice-profile"  # LibreOffice settings only the bot uses


def find_soffice():
    """LibreOffice's soffice program: the SOFFICE setting, then the PATH, then where the
    Windows and Mac installers put it."""
    if SOFFICE:
        return shutil.which(SOFFICE)  # None if there's no program there
    for name in ("soffice", "libreoffice"):
        if found := shutil.which(name):
            return found
    places = [Path(os.environ[var]) / "LibreOffice" / "program" / exe
              for var in ("ProgramFiles", "ProgramW6432", "ProgramFiles(x86)") if os.environ.get(var)
              for exe in ("soffice.com", "soffice.exe")]
    places += [Path(folder) / "LibreOffice.app" / "Contents" / "MacOS" / "soffice"
               for folder in ("/Applications", Path.home() / "Applications")]
    return next((str(p) for p in places if p.is_file()), None)


def make_pdf(xlsx: Path) -> Path:
    """Turn a saved invoice into a PDF with LibreOffice. It prints the sheet's print area
    and leaves out hidden rows, just like printing from Excel."""
    soffice = find_soffice()
    if soffice is None:
        raise RuntimeError("LibreOffice isn't installed, or isn't where the bot looks (see SOFFICE)")
    PDF_DIR.mkdir(parents=True, exist_ok=True)
    pdf = PDF_DIR / f"{xlsx.stem}.pdf"
    pdf.unlink(missing_ok=True)  # a redo replaces the old PDF
    command = [soffice, f"-env:UserInstallation={LIBREOFFICE_PROFILE.as_uri()}", "--headless",
               "--norestore", "--convert-to", "pdf", "--outdir", str(PDF_DIR), str(xlsx)]
    try:
        run = subprocess.run(command, capture_output=True, text=True, errors="replace", timeout=180)
    except subprocess.TimeoutExpired:
        raise RuntimeError("LibreOffice took too long") from None
    if not pdf.exists():
        said = (run.stderr or run.stdout).strip().splitlines()
        raise RuntimeError("LibreOffice didn't make it" + (f" ({said[-1]})" if said else ""))
    return pdf


def stand_in_fonts(xlsx: Path, pdf: Path) -> list:
    """Fonts the invoice uses that aren't installed, so LibreOffice used a look-alike."""
    try:
        embedded = pdf.read_bytes()
        if b"/FontName" not in embedded:
            return []  # can't tell from this PDF
        ws = load_workbook(xlsx).worksheets[0]
        used = {c.font.name for row in ws.iter_rows() for c in row if c.value is not None and c.font.name}
        return sorted(f for f in used if f.replace(" ", "").encode() not in embedded)
    except Exception:
        return []  # it's only a check, so never let it stop the invoice


def pick_date(data: dict, today: date):
    """The date written on the invoice, or today's if there isn't one."""
    written = data.get("invoice_date") or ""
    try:
        day = date.fromisoformat(written)
    except ValueError:
        return today, [f"I couldn't read the date '{written}', so I used today's."] if written else []
    if abs((day - today).days) > 60:
        return day, [f"The invoice date is {day:%d %b %Y}. Check that's right."]
    return day, []


def next_number(day: date) -> int:
    """The date plus a 3-digit count for that day: 20261016001 is the first on 16 Oct 2026."""
    prefix = day.strftime("%Y%m%d")
    taken = [int(p.stem[8:]) for p in OUTPUT_DIR.glob(prefix + "*.xlsx") if p.stem[8:].isdigit()]
    return int(f"{prefix}{max(taken, default=0) + 1:03d}")


# ── Checks and the Discord reply ─────────────────────────────────────────────
def numbers(*xs):
    return all(isinstance(x, (int, float)) for x in xs)


def line_total(item):
    q, p = item.get("quantity"), item.get("unit_price")
    return q * p if numbers(q, p) else None


def check_math(data: dict) -> list:
    """Compare what the template will calculate with what the photo says."""
    issues, items = [], data.get("line_items", [])
    for it in items:
        name, written, total = it.get("description") or "A line", it.get("amount"), line_total(it)
        if total is None and any(numbers(x) and x for x in (it.get("unit_price"), written)):
            issues.append(f"'{name}' has a price but no quantity or unit price, so its total will be blank")
        elif total is not None and numbers(written) and abs(total - written) > 0.02:
            issues.append(f"'{name}': {it['quantity']} x {it['unit_price']} is {total:.2f}, but the order says {written}")
    subtotal = sum(t for it in items if (t := line_total(it)) is not None)
    total = subtotal - (data.get("discount") or 0)
    if numbers(data.get("subtotal")) and abs(subtotal - data["subtotal"]) > 0.02:
        issues.append(f"The lines add up to {subtotal:.2f}, but the order's subtotal says {data['subtotal']}")
    if numbers(data.get("total")) and abs(total - data["total"]) > 0.02:
        issues.append(f"The invoice total will be {total:.2f}, but the order says {data['total']}")
    return issues


def summary(data: dict, number: int, info: list, warnings: list) -> str:
    items = data.get("line_items", [])
    total = sum(t for it in items if (t := line_total(it)) is not None) - (data.get("discount") or 0)
    count = f"{len(items)} line{'' if len(items) == 1 else 's'}"
    lines = [f"🧾 Invoice {number} for {data.get('client_name') or '?'} · {count} · total ${total:,.2f}"]
    lines += info
    lines += [f"⚠️ {w}" for w in warnings] or ["No problems spotted, but give it a quick check."]
    return "\n".join(lines)[:1900]  # Discord's limit is 2000 characters


# ── Claude ───────────────────────────────────────────────────────────────────
def load_keys():
    """Read NAME=value lines from keys.txt. Real environment variables win."""
    if KEYS_FILE.exists():
        for line in KEYS_FILE.read_text("utf-8").splitlines():
            name, sep, value = line.partition("=")
            if sep and not name.strip().startswith("#"):
                os.environ.setdefault(name.strip(), value.strip().strip("'\""))


load_keys()
claude = AsyncAnthropic()  # reads ANTHROPIC_API_KEY


async def ask_claude(system: str, content: list, schema: dict) -> dict:
    response = await claude.messages.create(
        model=MODEL,
        max_tokens=16000,  # room for Claude's thinking plus the JSON
        system=system,
        messages=[{"role": "user", "content": content}],
        output_config={"format": {"type": "json_schema", "schema": schema}, "effort": EFFORT},
    )
    if response.stop_reason in ("refusal", "max_tokens"):
        raise RuntimeError(f"Claude stopped early ({response.stop_reason})")
    return json.loads(next(b.text for b in response.content if b.type == "text"))


async def extract(source: dict, message_text: str, book: dict) -> dict:
    content = example_blocks() + [
        {"type": "text", "text": saved_clients_text(book)},
        {"type": "text", "text": f"Today's date: {datetime.now(SGT):%d %b %Y}"},
        {"type": "text", "text": "New document:"},
        source,
    ]
    if message_text:
        content.append({"type": "text", "text": f"The sender's message: {message_text}"})
    content.append({"type": "text", "text": "Turn the new document into our invoice."})
    return await ask_claude(SYSTEM_PROMPT, content, build_schema(book))


# ── Menus ────────────────────────────────────────────────────────────────────
MONTH_NAMES = [name for name in calendar.month_name if name]

MENU_PROMPT = """You turn photos of our handwritten monthly lunch menu, a calendar of weekdays, into the menu file our menu picture is drawn from.
- month is the month the menu is for. year is the year if the photos show it, or null.
- days has one entry for each date with food or a note on it. day is the date's number.
  Dates are written like 7.12 (day.month). If a box has no date written, work it out
  from where the box is in the calendar. A box with just the month's name isn't a day.
- lines is what goes in that day's box, top to bottom, one line per dish.
- The handwritten menu leaves out the rice. On days of dishes eaten with rice, add
  "Nasi Putih" as the first line, like the newest past menus. Days whose main dish has
  its own rice, noodles or bread (like sets, laksa or nasi lemak) don't get it.
- A line starting with "/" is printed without a bullet. The past menus use it to carry a
  long dish name onto a second line ("Ayam Masak", "/Asam Pedas") and for notes
  ("/Public Holiday", "/($10/pax)"). Do the same. You don't need to split names to make
  them fit: the picture splits lines that are too wide.
- Write out short forms in full, like MSK (Masak) or "Cauliflower G." (Cauliflower
  Goreng). The short forms used before are listed with the past menus. In short_forms,
  give each short form on this menu and what you wrote it out as, so it's remembered.
- When a dish is in the past menus, spell it the same way. Write new dishes as they're
  written, with each word capitalised like the past menus, fixing only clear spelling
  mistakes.
- Ignore anything crossed out. If the menu is on several pages, put them together.
- If the sender's message asks for something, do it.
- Add a warning for anything you couldn't read clearly or had to guess."""

MENU_SCHEMA = {
    "type": "object",
    "properties": {
        "month": {"type": "string", "enum": MONTH_NAMES},
        "year": {"type": ["integer", "null"]},
        "days": {"type": "array", "items": {
            "type": "object",
            "properties": {"day": {"type": "integer"}, "lines": {"type": "array", "items": {"type": "string"}}},
            "required": ["day", "lines"],
            "additionalProperties": False,
        }},
        "short_forms": {"type": "array", "items": {
            "type": "object",
            "properties": {"written": {"type": "string"}, "full": {"type": "string"}},
            "required": ["written", "full"],
            "additionalProperties": False,
        }},
        "warnings": {"type": "array", "items": {"type": "string"}},
    },
    "required": ["month", "year", "days", "short_forms", "warnings"],
    "additionalProperties": False,
}


def load_menu_code():
    """menu/generate_menu.py, which draws the menu pictures (None if it isn't there)."""
    path = MENU_DIR / "generate_menu.py"
    if not path.exists():
        return None
    spec = importlib.util.spec_from_file_location("generate_menu", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


menu_code = load_menu_code()


def menu_photos(stem: str) -> list:
    """The photos a menu was made from, kept beside its menu file."""
    return sorted(p for p in MENUS.glob(f"{stem}_photo*") if p.suffix.lower() in SOURCE_SUFFIXES)


def past_menus(leave_out: str = "") -> list:
    """[(month, year, path)] for the newest past menus, oldest first."""
    found = []
    for path in MENUS.glob("menu_*.csv"):
        if path.stem == leave_out:
            continue
        try:
            month, year, _ = menu_code.read_menu(path)
        except Exception:
            continue  # not a menu file the bot can read
        found.append(((year, MONTH_NAMES.index(month)), month, year, path))
    found.sort()
    return [(month, year, path) for _, month, year, path in found[-MENU_EXAMPLES:]]


def menu_example_blocks(leave_out: str = "") -> list:
    """Your past menus, so Claude learns your dishes and how you write them. The newest
    two that have their photos show Claude your handwriting too."""
    menus = past_menus(leave_out)
    with_photos = [path.stem for _, _, path in menus if menu_photos(path.stem)][-2:]
    blocks = []
    for month, year, path in menus:
        blocks.append({"type": "text", "text": f"Past menu for {month} {year}:"})
        if path.stem in with_photos:
            blocks += [file_block(p.read_bytes(), p.suffix.lower() == ".pdf") for p in menu_photos(path.stem)]
            blocks.append({"type": "text", "text": "The menu file we made from it:"})
        blocks.append({"type": "text", "text": path.read_text("utf-8-sig").strip()})
    return blocks


def load_short_forms() -> dict:
    """{as written: in full}, from short_forms.txt (one "MSK = Masak" per line)."""
    forms = {}
    if SHORT_FORMS.exists():
        for line in SHORT_FORMS.read_text("utf-8-sig").splitlines():
            written, sep, full = line.partition("=")
            if sep and written.strip() and full.strip():
                forms[written.strip()] = full.strip()
    return forms


def remember_short_forms(found: list) -> list:
    """Add the short forms Claude wrote out to short_forms.txt. Returns the new ones."""
    forms = load_short_forms()
    known = {written.lower(): written for written in forms}
    added = []
    for item in found:
        written, full = item["written"].strip(), item["full"].strip()
        if not written or not full or "=" in written or written.lower() == full.lower():
            continue
        written = known.get(written.lower(), written)  # keep the spelling already in the file
        if forms.get(written) == full:
            continue
        forms[written] = full
        known[written.lower()] = written
        added.append(f"{written} = {full}")
    if added:
        SHORT_FORMS.write_text("".join(f"{w} = {f}\n" for w, f in forms.items()), "utf-8")
    return added


async def extract_menu(photos: list, note: str, current: str = "", leave_out: str = "") -> dict:
    content = menu_example_blocks(leave_out)
    if forms := load_short_forms():
        listed = "\n".join(f"{written} = {full}" for written, full in forms.items())
        content.append({"type": "text", "text": f"Short forms used before (as written = in full):\n{listed}"})
    if photos:
        content += [{"type": "text", "text": "Photos of the new menu:"}, *photos]
    if current:
        content.append({"type": "text", "text": f"The menu file as it is now:\n{current}"})
    if note:
        content.append({"type": "text", "text": f"The sender's message: {note}"})
    ask = ("Give the whole menu, with the changes the sender asked for." if current
           else "Turn the new menu into our menu file.")
    content.append({"type": "text", "text": ask})
    return await ask_claude(MENU_PROMPT, content, MENU_SCHEMA)


def nearest_year(month: int, today: date) -> int:
    """The year in which this month is closest to today."""
    return min((today.year - 1, today.year, today.year + 1),
               key=lambda y: abs((date(y, month, 15) - today).days))


def tidy_menu(data: dict, today: date, year_now=None):
    """Claude's reading -> (month, year, {day: lines}, warnings), after the checks."""
    month = data["month"]
    number = MONTH_NAMES.index(month) + 1
    warnings = list(data.get("warnings", []))
    year = data.get("year") or year_now or nearest_year(number, today)
    if abs((date(year, number, 15) - today).days) > 200:
        warnings.append(f"This is the menu for {month} {year}. Check the year's right.")
    last = calendar.monthrange(year, number)[1]
    days = {}
    for entry in sorted(data.get("days", []), key=lambda e: e["day"]):
        day, lines = entry["day"], [line.strip() for line in entry["lines"] if line.strip()]
        if not lines:
            continue
        if not 1 <= day <= last:
            warnings.append(f"{month} {year} has no day {day}, so I left it out.")
        elif (weekday := date(year, number, day).weekday()) >= 5:
            warnings.append(f"{day} {month[:3]} is a {calendar.day_name[weekday]}, so I left it out. "
                            "Check the date.")
        else:
            days.setdefault(day, []).extend(lines)
    if not days:
        raise RuntimeError("I couldn't find any days on the menu")
    missing = [d for d in range(min(days), max(days) + 1)
               if d not in days and date(year, number, d).weekday() < 5]
    if missing:
        listed = ", ".join(f"{calendar.day_abbr[date(year, number, d).weekday()]} {d}" for d in missing)
        warnings.append(f"There's nothing for {listed} {month[:3]}. If it's a holiday, reply "
                        f"\"{missing[0]} {month[:3]} is a public holiday\".")
    return month, year, days, warnings


def save_menu(stem: str, month: str, days: dict, photos: list, notes: str) -> Path:
    """Write the menu file (keeping the version it replaces in menus/replaced/), plus the
    photos and the changes asked for, for redos and as examples later."""
    MENUS.mkdir(parents=True, exist_ok=True)
    path = MENUS / f"{stem}.csv"
    if path.exists():
        (MENUS / "replaced").mkdir(exist_ok=True)
        shutil.copy2(path, MENUS / "replaced" / f"{stem}_{datetime.now(SGT):%Y%m%d-%H%M%S}.csv")
    menu_code.write_menu(path, month, days)
    if photos:
        for old in menu_photos(stem):
            old.unlink()
        for n, (raw, suffix) in enumerate(photos, 1):
            (MENUS / f"{stem}_photo{n}{suffix}").write_bytes(raw)
    (MENUS / f"{stem}.txt").write_text(notes, "utf-8")
    return path


def menu_summary(month: str, year: int, days: dict, info: list, warnings: list) -> str:
    food_days, prices = menu_code.price_table(year, MONTH_NAMES.index(month) + 1, days)
    lines = [f"🍽️ {month} {year} menu · {min(days)}–{max(days)} {month[:3]} · {food_days} days of food",
             f"💲 Monthly: {', '.join(monthly for _, monthly in prices)} for 1–{len(prices)} pax"]
    lines += info
    lines += [f"⚠️ {w}" for w in warnings] or ["No problems spotted, but give it a quick check."]
    return "\n".join(lines)[:1900]  # Discord's limit is 2000 characters


# ── Discord ──────────────────────────────────────────────────────────────────
intents = discord.Intents.default()
intents.message_content = True  # also switch this on in the Developer Portal
bot = discord.Client(intents=intents)
number_lock = asyncio.Lock()    # two invoices at once mustn't get the same number
pdf_lock = asyncio.Lock()       # LibreOffice makes one PDF at a time
menu_lock = asyncio.Lock()      # one menu file written at a time


@bot.event
async def on_ready():
    print(f"Logged in as {bot.user}. Post invoices in #{CHANNEL_NAME} or DM me, and menus in #{MENU_CHANNEL}.")


def suffix_of(att) -> str:
    if (att.content_type or "").startswith("application/pdf"):
        return ".pdf"
    return Path(att.filename).suffix.lower() or ".jpg"


def is_document(att) -> bool:
    kind = (att.content_type or "").split(";")[0].lower()
    return kind.startswith("image/") or kind == "application/pdf"


def saved_original(number: int):
    """The photo, PDF or typed message an invoice was made from, kept in the output folder."""
    return find_original(OUTPUT_DIR, str(number)) if OUTPUT_DIR.exists() else None


def looks_like_order(text: str) -> bool:
    """A typed order has a few lines, or says invoice. Skips chat like "thanks"."""
    lines = [line for line in text.splitlines() if line.strip()]
    return len(lines) >= 2 or "invoice" in text.lower()


async def replied_file(message: discord.Message, pattern: str):
    """If this message replies to one of the bot's messages, the match for pattern in
    the name of a file attached to it."""
    if message.reference is None or message.reference.message_id is None:
        return None
    ref = message.reference.resolved
    if not isinstance(ref, discord.Message):
        try:
            ref = await message.channel.fetch_message(message.reference.message_id)
        except discord.HTTPException:
            return None
    if ref.author.id != bot.user.id:
        return None
    for att in ref.attachments:
        if found := re.fullmatch(pattern, att.filename):
            return found
    return None


async def replied_invoice(message: discord.Message):
    """The invoice number, if this message is a reply to one of the bot's invoices."""
    found = await replied_file(message, r"(\d{11})\.(?:xlsx|pdf)")
    return int(found.group(1)) if found else None


async def replied_menu(message: discord.Message):
    """The menu's file name (like menu_december_2026), if this replies to one of the bot's menus."""
    found = await replied_file(message, r"(menu_[a-z]+_\d{4})\.png")
    return found.group(1) if found else None


async def make_invoice(message, raw: bytes, suffix: str, note: str, number=None):
    """Read the order (a photo, a PDF, or a typed message with suffix .txt), fill the
    template and reply with the invoice. Passing a number redoes that invoice: same
    number, and the old file is replaced."""
    async with message.channel.typing():
        try:
            book = load_book()
            data = await extract(source_block(raw, suffix), note, book)
            if not data.get("is_invoice", True):
                await message.reply("That doesn't look like an order or invoice, so I didn't make one.")
                return
            info = use_saved_client(data, book)
            redo = number is not None
            async with number_lock:
                day, date_notes = pick_date(data, datetime.now(SGT).date())
                data["invoice_date"] = day.isoformat()
                if not redo:
                    number = next_number(day)
                elif str(number)[:8] != day.strftime("%Y%m%d"):
                    date_notes.append("The date changed but the invoice kept its number. Post the photo "
                                      "as a new message if it needs a new number.")
                wb, notes = fill_template(data, number)
                OUTPUT_DIR.mkdir(exist_ok=True)
                path = OUTPUT_DIR / f"{number}.xlsx"
                wb.save(path)
                # Keep the original and the notes sent with it, for redos and as an example later
                if (old := saved_original(number)) is not None:
                    old.unlink()
                kept = f"{number}{TYPED}" if suffix == ".txt" else f"{number}{suffix}"
                (OUTPUT_DIR / kept).write_bytes(raw)
                (OUTPUT_DIR / f"{number}.txt").write_text(note, "utf-8")
            if redo:
                info.insert(0, "🔁 Redone, with the same invoice number.")
            files = []
            if MAKE_PDF:
                try:
                    async with pdf_lock:
                        pdf = await asyncio.to_thread(make_pdf, path)
                    files.append(discord.File(pdf, filename=pdf.name))
                except Exception as e:  # still send the Excel file
                    notes.append(f"No PDF this time: {e}")
                else:
                    if missing := await asyncio.to_thread(stand_in_fonts, path, pdf):
                        it = "them" if len(missing) > 1 else "it"
                        notes.append(f"The PDF uses a look-alike for the {' and '.join(missing)} font"
                                     f"{'s' if len(missing) > 1 else ''} because this computer doesn't have {it}, "
                                     f"so some text may be cut off. Install {it} so the PDF matches your template.")
            if ATTACH_EXCEL or not files:
                files.append(discord.File(path, filename=path.name))
            warnings = data.get("warnings", []) + check_math(data) + date_notes + notes
            await message.reply(summary(data, number, info, warnings), files=files)
        except Exception as e:  # tell the user rather than failing silently
            await message.reply(f"❌ Couldn't make the invoice: {e}")


async def make_menu(message, photos: list, text: str, redo: str = "", keep_current: bool = False):
    """Read the menu photos, save the menu file and reply with the picture.
    redo is the file name of a menu being changed. With keep_current, Claude changes that
    menu as it is now. Without it, Claude reads the photos again from scratch, with every
    change asked for so far."""
    async with message.channel.typing():
        try:
            if menu_code is None:
                raise RuntimeError(f"{MENU_DIR / 'generate_menu.py'} is missing")
            notes_file = MENUS / f"{redo}.txt"
            earlier = notes_file.read_text("utf-8") if redo and notes_file.exists() else ""
            all_notes = "\n".join(filter(None, [earlier, text]))
            current_file = MENUS / f"{redo}.csv"
            current = current_file.read_text("utf-8-sig") if keep_current and current_file.exists() else ""
            year_now = int(redo[-4:]) if redo else None
            blocks = [file_block(raw, suffix == ".pdf") for raw, suffix in photos]
            data = await extract_menu(blocks, text if current else all_notes, current, leave_out=redo)
            month, year, days, warnings = tidy_menu(data, datetime.now(SGT).date(), year_now)
            stem = f"menu_{month.lower()}_{year}"
            async with menu_lock:
                path = save_menu(stem, month, days, photos, all_notes)
                picture, notes = await asyncio.to_thread(menu_code.make_picture, path)
                learned = remember_short_forms(data.get("short_forms", []))
            info = []
            if redo:
                info.append("🔁 Updated." if stem == redo else f"🔁 Updated. It's now the {month} {year} menu.")
            if learned:
                info.append("📝 New short forms remembered: " + "; ".join(learned))
            await message.reply(menu_summary(month, year, days, info, warnings + notes),
                                file=discord.File(picture, filename=picture.name))
        except Exception as e:  # tell the user rather than failing silently
            await message.reply(f"❌ Couldn't make the menu: {e}")


async def on_menu_message(message: discord.Message):
    files = [a for a in message.attachments if is_document(a)]
    text = message.content.strip()
    if text.lower() == "!shortforms":
        forms = load_short_forms()
        listed = "\n".join(f"{written} = {full}" for written, full in forms.items())
        await message.reply(f"Short forms I know (from {SHORT_FORMS.name}):\n{listed}"[:1900] if forms
                            else "I haven't learned any short forms yet.")
        return
    stem = await replied_menu(message)
    if stem is not None:  # a reply to one of the bot's menus: change it
        if files:  # new photos: read them from scratch
            photos = [(await a.read(), suffix_of(a)) for a in files]
            await make_menu(message, photos, text, redo=stem)
        elif text:
            photos = [(p.read_bytes(), p.suffix.lower()) for p in menu_photos(stem)]
            await make_menu(message, photos, text, redo=stem, keep_current=True)
        return
    if files:
        await make_menu(message, [(await a.read(), suffix_of(a)) for a in files], text)


@bot.event
async def on_message(message: discord.Message):
    if message.author.bot:
        return
    if getattr(message.channel, "name", None) == MENU_CHANNEL:
        await on_menu_message(message)
        return
    in_dm = isinstance(message.channel, discord.DMChannel)
    if not (in_dm or getattr(message.channel, "name", None) == CHANNEL_NAME):
        return
    if await handle_command(message):
        return
    files = [a for a in message.attachments if is_document(a)]
    text = message.content.strip()
    number = await replied_invoice(message)
    if number is not None:  # a reply to one of the bot's invoices: redo it with the new notes
        notes_file = OUTPUT_DIR / f"{number}.txt"
        earlier = notes_file.read_text("utf-8") if notes_file.exists() else ""
        note = "\n".join(filter(None, [earlier, text]))
        if files:
            await make_invoice(message, await files[0].read(), suffix_of(files[0]), note, number)
        elif (original := saved_original(number)) is not None:
            await make_invoice(message, original.read_bytes(), original_suffix(original), note, number)
        else:
            await message.reply(f"I can't find the original order for invoice {number}. "
                                "Reply again with the photo attached.")
        return
    for att in files:
        await make_invoice(message, await att.read(), suffix_of(att), text)
    if not files and looks_like_order(text):  # an order typed as a message
        await make_invoice(message, text.encode("utf-8"), ".txt", "")


if __name__ == "__main__":
    if not TEMPLATE.exists():
        raise SystemExit(f"Put your Excel template at {TEMPLATE}")
    for name in ("DISCORD_TOKEN", "ANTHROPIC_API_KEY"):
        if os.environ.get(name, "paste").startswith("paste"):
            raise SystemExit(f"Put your {name} in {KEYS_FILE}")
    with zipfile.ZipFile(TEMPLATE) as z:  # the Excel library drops shapes when it saves
        if any(re.search(rb"<(xdr:)?sp[ >]", z.read(n)) for n in z.namelist() if n.startswith("xl/drawings/")):
            print("Note: template.xlsx has text boxes or shapes, which won't show on the invoices. "
                  "Use pictures instead.")
    if MAKE_PDF and find_soffice() is None:
        print("Note: LibreOffice isn't installed, so invoices will come without a PDF. Get it free "
              "from libreoffice.org, or set SOFFICE to where soffice is.")
    if menu_code is None:
        print(f"Note: {MENU_DIR / 'generate_menu.py'} is missing, so #{MENU_CHANNEL} won't work.")
    else:
        for name in (menu_code.TITLE_FONT, menu_code.MENU_FONT, menu_code.HEADER_FONT):
            try:
                menu_code.find_font(name)
            except FileNotFoundError as e:
                print(f"Note: {e} Menus won't work without it.")
    bot.run(os.environ["DISCORD_TOKEN"])
