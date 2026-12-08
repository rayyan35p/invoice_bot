"""
Draws the monthly menu picture from a menu file such as menus/menu_november_2026.csv,
on top of template.png.

To redraw a menu after editing its file:
    python generate_menu.py menus/menu_november_2026.csv
With no file name, it redraws the menu file you changed last. The picture is saved
next to the menu file with the same name (menus/menu_november_2026.png).

The menu file has the columns month, day, food. In food, a ";" starts a new line in
that day's box. A line starting with "/" has no bullet: use it for a note
("/Public Holiday") or to carry a dish name onto the next line ("Ayam Masak;/Asam Pedas").
Lines too wide for their box are split automatically, and a box with too much in it
is printed a little smaller.

prices.csv has the daily price for each number of pax. The monthly price is the daily
price times the days on the menu, not counting days with only a note, like
"/Public Holiday".
"""

import calendar
import csv
import os
import re
import sys
from datetime import date
from functools import lru_cache
from itertools import combinations
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

HERE = Path(__file__).resolve().parent
TEMPLATE = HERE / "template.png"
PRICES = HERE / "prices.csv"   # columns pax, daily
MENUS_DIR = HERE / "menus"

# Fonts are looked for in a "fonts" folder next to this file, then in Windows' font folders.
TITLE_FONT = "leelawad.ttf"                   # the month name
MENU_FONT = "opensans-semibold.ttf"           # dishes, day numbers, dates, prices
HEADER_FONT = "montserratsubrayada-bold.ttf"  # "Single  Monthly" above the prices

CREAM, OLIVE = "#f2eebe", "#313301"

# The weekday grid, in pixels on the template
GRID_X, GRID_Y = 370, 460     # where Monday's first line starts in the first week
BOX_W, BOX_H = 212, 182       # one day's box
LINE_SPACING = 24
TEXT_SIZES = (15, 14, 13)     # the usual size, then smaller ones for boxes with a lot in them
MAX_LINES = 6                 # lines that fit in one box
MAX_TEXT_WIDTH = 188          # a wider line would run past the box's line
NO_LINE_END = {"&", "and", "dan", "with", "w", "w/", "+"}  # words a split line shouldn't end on

MONTHS = {name.lower(): number for number, name in enumerate(calendar.month_name) if name}


# ── Reading a menu file ──────────────────────────────────────────────────────
def split_food(food: str) -> list:
    """One day's food text -> the lines in its box."""
    return [part.strip() for part in food.replace("\n", ";").split(";") if part.strip()]


def guess_year(month: int, days) -> int:
    """For a menu file without a year: the year, near today, in which its days are weekdays."""
    today = date.today()

    def weekdays(year):
        last = calendar.monthrange(year, month)[1]
        return sum(1 for d in days if d <= last and date(year, month, d).weekday() < 5)

    return max((today.year - 1, today.year, today.year + 1),
               key=lambda y: (weekdays(y), -abs(date(y, month, 1) - today).days))


def read_menu(path):
    """A menu file -> (month name, year, {day: [lines]}), in the file's order."""
    path = Path(path)
    with open(path, newline="", encoding="utf-8-sig") as f:  # -sig: files saved by Excel
        rows = [row for row in csv.DictReader(f) if (row.get("day") or "").strip()]
    if not rows:
        raise ValueError(f"{path.name} has no days in it")
    month = rows[0]["month"].strip().capitalize()
    if month.lower() not in MONTHS:
        raise ValueError(f"{path.name}: '{month}' isn't a month")
    days = {int(float(row["day"])): split_food(row.get("food") or "") for row in rows}
    if found := re.search(r"(\d{4})\D*$", path.stem):
        year = int(found.group(1))
    elif rows[0].get("year", "").strip():
        year = int(rows[0]["year"])
    else:
        year = guess_year(MONTHS[month.lower()], days)
    return month, year, days


def write_menu(path, month: str, days: dict):
    """Save a menu file in the same layout as the ones made by hand."""
    lines = ["month,day,food"]
    for day in sorted(days):
        food = ";".join(days[day]).replace('"', '""')
        lines.append(f'{month},{day},"{food}"')
    Path(path).write_text("\n".join(lines) + "\n", encoding="utf-8")


def read_prices() -> list:
    """The daily price for 1, 2, 3... pax, from prices.csv."""
    with open(PRICES, newline="", encoding="utf-8-sig") as f:
        return [float(row.get("daily") or row["single"]) for row in csv.DictReader(f)]


def money(amount: float) -> str:
    amount = round(amount, 2)
    return f"${amount:.0f}" if amount == int(amount) else f"${amount:.2f}"


def is_meal_day(lines: list) -> bool:
    """A day with at least one dish. A day with only notes, like "/Public Holiday", isn't."""
    return any(not line.startswith("/") for line in lines)


def price_table(year: int, month: int, days: dict):
    """(days with food, [(daily, monthly) as printed]). Monthly is daily x days with food."""
    positions = box_positions(year, month)
    count = sum(1 for day, lines in days.items() if day in positions and is_meal_day(lines))
    return count, [(money(daily), money(daily * count)) for daily in read_prices()]


# ── Laying out the boxes ─────────────────────────────────────────────────────
def find_font(name: str) -> str:
    places = [HERE / "fonts" / name]
    for folder in (os.environ.get("WINDIR"), "C:/Windows"):
        if folder:
            places.append(Path(folder) / "Fonts" / name)
    if local := os.environ.get("LOCALAPPDATA"):  # fonts installed for one user only
        places.append(Path(local) / "Microsoft" / "Windows" / "Fonts" / name)
    for place in places:
        if place.is_file():
            return str(place)
    raise FileNotFoundError(f"Can't find the font {name}. Install it, or put it in {HERE / 'fonts'}.")


@lru_cache(maxsize=None)
def font(name: str, size: int):
    return ImageFont.truetype(find_font(name), size)


def box_positions(year: int, month: int) -> dict:
    """{day: (x, y)} for every weekday. The first row starts with the first weekday."""
    positions, row = {}, 0
    for day in range(1, calendar.monthrange(year, month)[1] + 1):
        weekday = date(year, month, day).weekday()
        if weekday >= 5:
            continue
        positions[day] = (GRID_X + weekday * BOX_W, GRID_Y + row * BOX_H)
        if weekday == 4:
            row += 1
    return positions


def shown(line: str) -> tuple:
    """How a line is printed: (start, text). "/" lines have no bullet."""
    return ("   ", line[1:]) if line.startswith("/") else ("\u2022 ", line)


def wrap(line: str, face) -> list:
    """The printed line, split into as few lines as fit, as evenly as possible."""
    start, text = shown(line)
    if face.getlength(start + text) <= MAX_TEXT_WIDTH:
        return [start + text]
    words = text.split()
    for count in range(2, len(words) + 1):
        best = None
        for cuts in combinations(range(1, len(words)), count - 1):
            parts = [" ".join(words[a:b]) for a, b in zip((0, *cuts), (*cuts, len(words)))]
            lines = [start + parts[0]] + ["   " + p for p in parts[1:]]
            widest = max(face.getlength(x) for x in lines)
            if widest > MAX_TEXT_WIDTH:
                continue
            score = (any(p.split()[-1].lower() in NO_LINE_END for p in parts[:-1]), widest)
            if best is None or score < best[0]:
                best = (score, lines)
        if best:
            return best[1]
    return [start + text]  # one word is too wide on its own


def fit_box(lines: list):
    """(text size, printed lines, whether lines were left out) for one day's box."""
    for size in TEXT_SIZES:
        printed = [x for line in lines for x in wrap(line, font(MENU_FONT, size))]
        if len(printed) <= MAX_LINES:
            return size, printed, False
    return size, printed[:MAX_LINES - 1] + ["\u2022 ..."], True


# ── Drawing ──────────────────────────────────────────────────────────────────
def draw_menu(month: str, year: int, days: dict):
    """The menu picture, and notes about anything that didn't go on it as written."""
    month = month.capitalize()
    month_number = MONTHS[month.lower()]
    img = Image.open(TEMPLATE)
    draw = ImageDraw.Draw(img)
    notes = []

    # Prices
    draw.text((87, 490), "Single         Monthly", font=font(HEADER_FONT, 20), fill=CREAM)
    for i, (daily, monthly) in enumerate(price_table(year, month_number, days)[1]):
        draw.text((106, 520 + i * 30), daily, font=font(MENU_FONT, 24), fill=CREAM)
        draw.text((228, 520 + i * 30), monthly, font=font(MENU_FONT, 24), fill=CREAM)

    # Dates the menu covers, and the month's name
    draw.text((645, 184), f"{min(days)}     {max(days)}  {month[:3].upper()}  {year}",
              font=font(MENU_FONT, 30), fill=CREAM)
    title = font(TITLE_FONT, 65)
    left, _, right, _ = draw.textbbox((0, 0), month.upper(), font=title)
    draw.text((710 - (right - left), 88), month.upper(), font=title, fill=OLIVE, align="right")

    # One box per weekday
    positions = box_positions(year, month_number)
    last_day = calendar.monthrange(year, month_number)[1]
    for day, lines in days.items():
        if day not in positions:
            if 1 <= day <= last_day:
                weekday = calendar.day_name[date(year, month_number, day).weekday()]
                notes.append(f"{day} {month[:3]} is a {weekday}, so it isn't on the picture.")
            else:
                notes.append(f"{month} {year} has no day {day}, so it isn't on the picture.")
            continue
        x, y = positions[day]
        number_x = x + BOX_W - (50 if day > 9 else 42)
        draw.text((number_x, y - 20), str(day), font=font(MENU_FONT, 20), fill="orange")
        size, printed, cut = fit_box(lines)
        for i, text in enumerate(printed):
            draw.text((x, y + i * LINE_SPACING), text, font=font(MENU_FONT, size), fill="black")
        if cut:
            notes.append(f"{day} {month[:3]} has too much to fit, so the last lines were left out.")
    return img, notes


def picture_path(menu_path) -> Path:
    return Path(menu_path).with_suffix(".png")


def make_picture(menu_path):
    """Draw the picture for a menu file and save it next to it. Returns (path, notes)."""
    month, year, days = read_menu(menu_path)
    img, notes = draw_menu(month, year, days)
    path = picture_path(menu_path)
    img.save(path)
    return path, notes


if __name__ == "__main__":
    if len(sys.argv) > 1:
        menu = Path(sys.argv[1])
    else:
        files = list(MENUS_DIR.glob("menu_*.csv")) + list(HERE.glob("menu_*.csv"))
        if not files:
            raise SystemExit(f"No menu files in {MENUS_DIR}")
        menu = max(files, key=lambda p: p.stat().st_mtime)
    path, notes = make_picture(menu)
    print(f"Saved {path}")
    for note in notes:
        print("Note:", note)
