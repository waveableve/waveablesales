"""Turn a VE Store Manager export into a total and a 64x32 ticker image.

No network code lives here, so this part can be tested on a downloaded file:
    python sales_core.py path/to/export.xlsx
"""
import io
import json
import sys
from datetime import datetime, timedelta, timezone
from decimal import Decimal
from zoneinfo import ZoneInfo

import openpyxl
from PIL import Image

# ---------------------------------------------------------------- settings

WEEK_STARTS_ON = 0                          # 0 = Monday ... 6 = Sunday
LOCAL_TZ = ZoneInfo("America/New_York")     # the week resets at midnight here
EXPORT_TZ = ZoneInfo("America/Chicago")     # the portal lists dates in Central Time
WEEK_LABEL = "THIS WEEK"                    # label on the weekly image
TARGET_FILE = "weekly_target.txt"           # holds one number: the weekly sales target

# ---------------------------------------------------------------- totals


def read_weekly_target():
    """The number in weekly_target.txt (commas and $ are fine). 0 means no target."""
    import os
    path = os.path.join(os.path.dirname(os.path.abspath(__file__)), TARGET_FILE)
    try:
        text = open(path).read().strip().replace("$", "").replace(",", "")
        return max(float(text), 0.0)
    except (OSError, ValueError):
        return 0.0


def week_start(now=None):
    """Midnight (local time) at the start of the current week."""
    now = (now or datetime.now(timezone.utc)).astimezone(LOCAL_TZ)
    days_back = (now.weekday() - WEEK_STARTS_ON) % 7
    return (now - timedelta(days=days_back)).replace(hour=0, minute=0, second=0, microsecond=0)


def _col_sum(rows, header, name):
    if name not in header:
        return Decimal("0")
    i = header.index(name)
    return sum((Decimal(str(r[i])) for r in rows if r[i] is not None), Decimal("0"))


def summarize(xlsx_bytes, now=None):
    """Return the figures for the ticker. Buyer names and emails are never kept."""
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True, read_only=True)
    sheet = wb["Sales transactions"]
    rows = [r for r in sheet.iter_rows(values_only=True) if any(c is not None for c in r)]
    header, rows = list(rows[0]), rows[1:]
    if "Total" not in header:
        raise ValueError("The export has no 'Total' column; VE may have changed the file layout.")

    subtotal = _col_sum(rows, header, "Subtotal")
    discount = _col_sum(rows, header, "Discount")      # stored as a negative number
    units = 0
    if "Sales transaction items" in wb.sheetnames:
        items = list(wb["Sales transaction items"].iter_rows(values_only=True))
        if items and "Quantity" in items[0]:
            q = items[0].index("Quantity")
            units = int(sum(r[q] or 0 for r in items[1:]))

    # This week's slice of the same rows.
    since = week_start(now)
    d = header.index("Date")
    week_rows = [r for r in rows
                 if isinstance(r[d], datetime) and r[d].replace(tzinfo=EXPORT_TZ) >= since]
    week_net = _col_sum(week_rows, header, "Subtotal") + _col_sum(week_rows, header, "Discount")

    return {
        "week_total": float(_col_sum(week_rows, header, "Total")),
        "week_net_sales": float(week_net),
        "week_orders": len(week_rows),
        "week_start": since.strftime("%Y-%m-%d"),
        "total": float(_col_sum(rows, header, "Total")),       # what buyers paid, incl. shipping + tax
        "net_sales": float(subtotal + discount),               # products only, after discounts
        "shipping": float(_col_sum(rows, header, "Shipping")),
        "tax": float(_col_sum(rows, header, "Tax")),
        "orders": len(rows),
        "units": units,
        "updated": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
    }

# ---------------------------------------------------------------- image

FONT = {  # 5x7 pixel font, uppercase only (LED panels have no lowercase)
    "A": "01110 10001 10001 11111 10001 10001 10001", "B": "11110 10001 10001 11110 10001 10001 11110",
    "C": "01110 10001 10000 10000 10000 10001 01110", "D": "11110 10001 10001 10001 10001 10001 11110",
    "E": "11111 10000 10000 11110 10000 10000 11111", "F": "11111 10000 10000 11110 10000 10000 10000",
    "G": "01110 10001 10000 10111 10001 10001 01111", "H": "10001 10001 10001 11111 10001 10001 10001",
    "I": "01110 00100 00100 00100 00100 00100 01110", "J": "00111 00010 00010 00010 00010 10010 01100",
    "K": "10001 10010 10100 11000 10100 10010 10001", "L": "10000 10000 10000 10000 10000 10000 11111",
    "M": "10001 11011 10101 10101 10001 10001 10001", "N": "10001 11001 10101 10011 10001 10001 10001",
    "O": "01110 10001 10001 10001 10001 10001 01110", "P": "11110 10001 10001 11110 10000 10000 10000",
    "Q": "01110 10001 10001 10001 10101 10010 01101", "R": "11110 10001 10001 11110 10100 10010 10001",
    "S": "01111 10000 10000 01110 00001 00001 11110", "T": "11111 00100 00100 00100 00100 00100 00100",
    "U": "10001 10001 10001 10001 10001 10001 01110", "V": "10001 10001 10001 10001 10001 01010 00100",
    "W": "10001 10001 10001 10101 10101 11011 10001", "X": "10001 10001 01010 00100 01010 10001 10001",
    "Y": "10001 10001 01010 00100 00100 00100 00100", "Z": "11111 00001 00010 00100 01000 10000 11111",
    "0": "01110 10001 10011 10101 11001 10001 01110", "1": "00100 01100 00100 00100 00100 00100 01110",
    "2": "01110 10001 00001 00010 00100 01000 11111", "3": "11110 00001 00001 01110 00001 00001 11110",
    "4": "00010 00110 01010 10010 11111 00010 00010", "5": "11111 10000 11110 00001 00001 10001 01110",
    "6": "00110 01000 10000 11110 10001 10001 01110", "7": "11111 00001 00010 00100 01000 01000 01000",
    "8": "01110 10001 10001 01110 10001 10001 01110", "9": "01110 10001 10001 01111 00001 00010 01100",
    "$": "00100 01111 10100 01110 00101 11110 00100", "-": "00000 00000 00000 11111 00000 00000 00000",
    ",": "0 0 0 0 0 1 1", ".": "0 0 0 0 0 0 1", " ": "000 000 000 000 000 000 000",
}
COMMA_DROP = 1  # the comma hangs one pixel below the line


def _text_width(s):
    return sum(len(FONT[ch].split()[0]) + 1 for ch in s) - 1


def _draw(img, s, y, color, x=None):
    s = "".join(ch for ch in s.upper() if ch in FONT)
    if x is None:
        x = (img.width - _text_width(s)) // 2
    px = img.load()
    for ch in s:
        rows = FONT[ch].split()
        dy = COMMA_DROP if ch == "," else 0
        for ry, row in enumerate(rows):
            for rx, bit in enumerate(row):
                xx, yy = x + rx, y + ry + dy
                if bit == "1" and 0 <= xx < img.width and 0 <= yy < img.height:
                    px[xx, yy] = color
        x += len(rows[0]) + 1


LOGO_ART = [  # the three WaveAble crescents, traced from the logo: b = light blue, w = white
    "..........bbbbbbbbb..............",
    "........bbbbbbbbbbbbb............",
    "......bbbbbbb........bb..........",
    ".....bbbbb...ww..................",
    "....bbbb...ww....................",
    "...bbbb...ww.....................",
    "..bbbb...ww......................",
    "..bbb...ww.......................",
    ".bbbb..www.......................",
    ".bbb..www........................",
    "bbbb..ww.........................",
    "bbb...ww.........................",
    "bbb..www.........................",
    "bbb..www.........................",
    "bbb..www.........................",
    "bb...www.........................",
    "bb...www.........................",
    "bb...www.........................",
    "bbb..www.........................",
    ".bb..www.........................",
    ".bb..wwww........................",
    "..b...www..b.....................",
    "..bb..www...bb...................",
    "...b...www...bb................b.",
    "....b..wwww...bbb............bb..",
    ".....b..wwww...bbbbbbb...bbbbb...",
    ".........wwww....bbbbbbbbbbb.....",
    "..........wwwww.......b..........",
    "............wwwww................",
    "..............wwwwwwww...........",
]


def money_text(amount, max_width):
    """$44,655 while it fits; falls back to $1.23M style if the panel is too narrow."""
    s = "${:,.0f}".format(amount)
    if _text_width(s) <= max_width:
        return s
    for div, suffix in ((1e6, "M"), (1e3, "K")):
        if amount >= div:
            return "${:.2f}{}".format(amount / div, suffix)
    return s


def render_png(amount, top="WAVEABLE", middle="SALES", width=64):
    teal, azure, white = (33, 160, 190), (57, 213, 255), (255, 255, 255)
    img = Image.new("RGB", (width, 32), (0, 0, 0))
    _draw(img, top, 1, azure)
    _draw(img, middle, 12, teal)
    _draw(img, money_text(amount, width - 2), 23, white)
    out = io.BytesIO()
    img.save(out, format="PNG")
    return out.getvalue()


def render_week_png(amount, target, label=WEEK_LABEL, width=64):
    """Weekly image: label, amount, 'OF $target', and a progress bar along the bottom."""
    teal, azure, white = (33, 160, 190), (57, 213, 255), (255, 255, 255)
    green, dim = (0, 220, 70), (20, 52, 62)
    hit = amount >= target
    img = Image.new("RGB", (width, 32), (0, 0, 0))
    _draw(img, label, 1, azure)
    _draw(img, money_text(amount, width - 2), 10, green if hit else white)
    _draw(img, "OF " + money_text(target, width - 20), 19, teal)
    px = img.load()
    filled = int(round(min(amount / target, 1.0) * (width - 2)))
    for x in range(1, width - 1):
        for y in (28, 29, 30):
            px[x, y] = (green if hit else azure) if x <= filled else dim
    out = io.BytesIO()
    img.save(out, format="PNG")
    return out.getvalue()


def render_logo_png(width=64):
    """A logo screen: the three crescents with WAVE (white) ABLE (blue) across them."""
    azure, white = (57, 213, 255), (255, 255, 255)
    img = Image.new("RGB", (width, 32), (0, 0, 0))
    px = img.load()
    left = max((width - 58) // 2, 0)
    for y, row in enumerate(LOGO_ART):
        for x, ch in enumerate(row):
            if ch != "." and x + left < width:
                px[x + left, y + 1] = white if ch == "w" else azure
    _draw(img, "WAVE", 12, white, x=left + 10)
    _draw(img, "ABLE", 12, azure, x=left + 10 + _text_width("WAVE") + 1)
    out = io.BytesIO()
    img.save(out, format="PNG")
    return out.getvalue()


def write_outputs(summary, out_dir, metric="total", top="WAVEABLE", middle="SALES", width=64):
    import os
    os.makedirs(out_dir, exist_ok=True)
    with open(os.path.join(out_dir, "sales.png"), "wb") as f:
        f.write(render_png(summary[metric], top, middle, width))
    with open(os.path.join(out_dir, "sales_logo.png"), "wb") as f:
        f.write(render_logo_png(width))
    target = read_weekly_target()
    week = summary["week_" + metric]
    summary["week_target"] = target
    summary["week_percent"] = round(100 * week / target, 1) if target else None
    with open(os.path.join(out_dir, "sales_week.png"), "wb") as f:
        if target:
            f.write(render_week_png(week, target, WEEK_LABEL, width))
        else:
            f.write(render_png(week, top, WEEK_LABEL, width))
    with open(os.path.join(out_dir, "sales.json"), "w") as f:
        json.dump(summary, f, indent=2)
    with open(os.path.join(out_dir, "index.html"), "w") as f:
        f.write("<!doctype html><title>WaveAble sales ticker</title>"
                "<body style='background:#111;color:#eee;font-family:sans-serif'>"
                "<img src='sales_logo.png' style='width:512px;image-rendering:pixelated'> "
                "<img src='sales.png' style='width:512px;image-rendering:pixelated'> "
                "<img src='sales_week.png' style='width:512px;image-rendering:pixelated'>"
                "<p>Updated %s</p>" % summary["updated"])


if __name__ == "__main__":
    data = summarize(open(sys.argv[1], "rb").read())
    print(json.dumps(data, indent=2))
    write_outputs(data, "public")
