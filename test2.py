from typing import ValuesView
import fitz
import tkinter as tk
from tkinter import messagebox, filedialog, ttk, colorchooser
from PIL import Image, ImageTk
from openpyxl import load_workbook
from openpyxl.utils import range_boundaries
from openpyxl.drawing.image import Image as WorkbookImage
from datetime import datetime
from copy import copy
from io import BytesIO
import sys, os
import json
import re
import math

DEFAULT_BALLOON_COLOR = "#ff0000"
HIGHLIGHT_FILL_COLOR = "SkyBlue"


def normalize_balloon_color(value, fallback=None):
    if fallback is None:
        fallback = DEFAULT_BALLOON_COLOR
    fallback = fallback if isinstance(fallback, str) else DEFAULT_BALLOON_COLOR
    text = value.strip() if isinstance(value, str) else ""
    if len(text) == 7 and text[0] == "#":
        hex_part = text[1:]
        if all(ch in "0123456789abcdefABCDEF" for ch in hex_part):
            return f"#{hex_part.lower()}"
    return normalize_balloon_color(fallback, DEFAULT_BALLOON_COLOR) if fallback != DEFAULT_BALLOON_COLOR else DEFAULT_BALLOON_COLOR


FEASIBLE_BALLOON_COLOR = "#00a651"
NOT_FEASIBLE_BALLOON_COLOR = "#e00000"


def balloon_display_color(balloon):
    decision = str(balloon.get("feasibility", "")).strip().lower()
    if decision == "feasible":
        return FEASIBLE_BALLOON_COLOR
    if decision == "not feasible":
        return NOT_FEASIBLE_BALLOON_COLOR
    return normalize_balloon_color(balloon.get("color"))


def not_feasible_arrow_segments(x, y, radius):
    """Return a small outward arrow above a not-feasible balloon."""
    direction = (2 ** -0.5, -(2 ** -0.5))
    start_scale, tip_scale, head_length = .96, 1.7, max(5, radius * .6)
    sx, sy = x + radius * start_scale * direction[0], y + radius * start_scale * direction[1]
    tx, ty = x + radius * tip_scale * direction[0], y + radius * tip_scale * direction[1]
    head_angle = 0.48
    head_points = []
    for sign in (-1, 1):
        angle = head_angle * sign
        bx = tx - head_length * (direction[0] * math.cos(angle) - direction[1] * math.sin(angle))
        by = ty - head_length * (direction[0] * math.sin(angle) + direction[1] * math.cos(angle))
        head_points.append((bx, by))
    return [((sx, sy), (tx, ty)), ((tx, ty), head_points[0]), ((tx, ty), head_points[1])]


def hex_to_fitz_rgb(value):
    color_hex = normalize_balloon_color(value)
    return (
        int(color_hex[1:3], 16) / 255.0,
        int(color_hex[3:5], 16) / 255.0,
        int(color_hex[5:7], 16) / 255.0,
    )

#================resolves path of files to be used with pyinstaller
def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS   # PyInstaller temp dir
    except Exception:
        base_path = os.path.abspath(".")

    return os.path.join(base_path, relative_path)

# ================ to apply icon ===================
def apply_icon(window):
    try:
        window.iconbitmap(resource_path("app-icon.ico"))
    except:
        pass

# ================ handle data types ===================
def to_number(value):
    value = value.strip()
    try:
        return int(value) if value.isdigit() else float(value)
    except ValueError:
        return value

def to_number_list_item(value):
    if isinstance(value, (int, float)):
        return value
    try:
        return int(value) if value.isdigit() else float(value)
    except ValueError:
        return 0



# ================= FILES =================
PDF_IN = None
PDF_OUT = None
doc = None
num_pages = 0
current_page_index = 0
current_page = None  # set after a PDF is opened via open_pdf()
TEMPLATE_XLSX = resource_path("FAIR_REPORT_TEMPLATE.xlsx")
TECHNICAL_FEASIBILITY_XLSX = resource_path("TECHNICAL_FEASIBILITY_TEMPLATE.xlsx")

# ================= STATE =================
zoom = 1.5
balloon_no = 1
balloons = []
last_balloon_cache = {"zone": "", "char": "", "req": "", "neg": "", "pos": "", "equip": ""}
current_project_path = None
project_dirty = False
headers_dirty = False
rendered_img = None
rendered_zoom = None
rendered_page_index = None
rendered_rotation = None
page_cache = {}  # cache rendered pages per (page_index, zoom)

pan_start = None
rotation = 0
offset_x, offset_y = 0, 0
# Two-point balloon placement state
two_point_mode = False
pending_start = None
selected_balloon_color = DEFAULT_BALLOON_COLOR

# WORBYN report headers (matches FORMAT_WORBYN_2.xlsx layout from image)
HEADER_KEYS = (
    "fair_number",
    "drawing_number",
    "drawing_rev_no",
    "customer_name",
    "part_number",
    "part_name",
    "material_spec",
    "mtc_no",
    "batch_heat_no",
    "inspection_date",
)

HEADER_CELL_MAP = {
    "fair_number": "D4",
    "drawing_number": "D5",
    "drawing_rev_no": "D6",
    "customer_name": "D7",
    "part_number": "I4",
    "part_name": "I5",
    "material_spec": "M4",
    "mtc_no": "M5",
    "batch_heat_no": "M6",
    "inspection_date": "M7",
}


def default_headers():
    return {key: "" for key in HEADER_KEYS}


def normalize_headers(headers):
    normalized = default_headers()
    if isinstance(headers, dict):
        for key in HEADER_KEYS:
            val = headers.get(key, "")
            normalized[key] = "" if val is None else str(val).strip()
    return normalized


project_headers = default_headers()


def rotate_coords(x, y, w, h, rot):
    if rot == 90:
        return h - y, x
    if rot == 180:
        return w - x, h - y
    if rot == 270:
        return y, w - x
    return x, y


def inverse_rotate_coords(x, y, w, h, rot):
    if rot == 90:
        return y, h - x
    if rot == 180:
        return w - x, h - y
    if rot == 270:
        return w - y, x
    return x, y


def format_zone_label(value):
    text = str(value or "").strip()
    match = re.fullmatch(r"([A-Z])\s*-?\s*(\d+)", text, flags=re.IGNORECASE)
    return f"{match.group(1).upper()}-{match.group(2)}" if match else text


def next_balloon_number():
    if not balloons:
        return 1
    try:
        return int(balloons[-1]["no"]) + 1
    except (TypeError, ValueError, KeyError):
        return len(balloons) + 1


def enable_searchable_combobox(combo):
    """Complete text in place without opening the dropdown or moving focus."""
    all_values = tuple(combo.cget("values"))
    searchable_values = tuple(
        value for value in all_values if value and not str(value).startswith("---")
    )
    ignored_keys = {
        "Return", "Tab", "Escape", "Up", "Down", "Left", "Right",
        "Home", "End", "Shift_L", "Shift_R", "Control_L", "Control_R",
        "Alt_L", "Alt_R", "Caps_Lock",
    }

    def filter_choices(event=None):
        if event and event.keysym in ignored_keys:
            return
        typed = combo.get()
        query = typed.strip().casefold()
        if not query:
            combo.configure(values=all_values)
            return
        matches = [
            value for value in searchable_values
            if str(value).casefold().startswith(query)
        ]
        # Keep the entry and its selection under the user's control. In
        # particular, deleting text or editing in the middle must stay possible.
        combo.configure(values=all_values)
        if not matches or (event and event.keysym in ("BackSpace", "Delete")):
            return
        try:
            at_end = combo.index(tk.INSERT) == len(typed)
            if at_end and len(str(matches[0])) > len(typed):
                combo.set(matches[0])
                combo.selection_range(len(typed), tk.END)
                combo.icursor(len(typed))
        except tk.TclError:
            pass

    def commit_match(event=None):
        query = combo.get().strip().casefold()
        if not query:
            return "break"
        exact = next((value for value in searchable_values if str(value).casefold() == query), None)
        starts_with = next((value for value in searchable_values if str(value).casefold().startswith(query)), None)
        contains = next((value for value in searchable_values if query in str(value).casefold()), None)
        selection = exact or starts_with or contains
        combo.configure(values=all_values)
        if selection:
            combo.set(selection)
            combo.selection_clear()
            combo.icursor(tk.END)
            combo.event_generate("<<ComboboxSelected>>")
        return "break"

    combo.bind("<KeyRelease>", filter_choices, add="+")
    combo.bind("<Return>", commit_match)
    return commit_match


def drawing_grid_axis(words, length, lane_width):
    """Find a regularly spaced sequence starting at 1 (or A) on one border.

    Each word is (position along border, distance from border, ordinal).
    Reject isolated labels and gaps so drawing dimensions cannot extend a grid.
    """
    lanes = []
    lane_tolerance = max(3, lane_width * .12)
    for position, depth, ordinal in sorted(words, key=lambda item: item[1]):
        if depth < 0 or depth > lane_width:
            continue
        lane = next((group for group in lanes if abs(group[0][1] - depth) <= lane_tolerance), None)
        if lane is None:
            lane = []
            lanes.append(lane)
        lane.append((position, depth, ordinal))

    best = []
    for lane in lanes:
        by_ordinal = {}
        for position, depth, ordinal in lane:
            by_ordinal.setdefault(ordinal, []).append((position, depth))
        for first, _ in by_ordinal.get(1, []):
            for second, _ in by_ordinal.get(2, []):
                step = second - first
                if abs(step) < max(12, length * .025):
                    continue
                sequence = [(first, 1), (second, 2)]
                ordinal = 3
                while ordinal in by_ordinal:
                    expected = first + (ordinal - 1) * step
                    position, _ = min(by_ordinal[ordinal], key=lambda item: abs(item[0] - expected))
                    if abs(position - expected) > abs(step) * .75:
                        break
                    sequence.append((position, ordinal))
                    ordinal += 1
                if len(sequence) > len(best):
                    best = sequence
    # A short run can also occur in a title block. Do not guess when the
    # border does not provide enough evidence of a drawing grid.
    if len(best) < 3 or abs(best[-1][0] - best[0][0]) < length * .30:
        return []
    return best


def nearest_drawing_zone(page, x, y):
    """Read the grid labels on this page's borders and locate the balloon."""
    media = page.mediabox
    width, height = media.width, media.height
    # The user's view rotation must not change the printed zone names.
    rotation = page.rotation
    px, py = rotate_coords(x, y, width, height, rotation)
    dw, dh = (height, width) if rotation in (90, 270) else (width, height)
    # Drawing labels sit in the narrow margin. Use the shorter page dimension
    # so wide sheets do not admit labels from the drawing itself.
    margin = min(dw, dh) * .045
    borders = {(edge, kind): [] for edge in ("top", "bottom", "left", "right")
               for kind in ("number", "letter")}
    for word in page.get_text("words"):
        x0, y0, x1, y1, label = word[:5]
        cx, cy = rotate_coords((x0 + x1) / 2, (y0 + y1) / 2, width, height, rotation)
        label = str(label).strip()
        if re.fullmatch(r"[1-9]\d?", label):
            kind, ordinal = "number", int(label)
        elif re.fullmatch(r"[A-Z]", label):
            kind, ordinal = "letter", ord(label) - ord("A") + 1
        else:
            continue
        borders["top", kind].append((cx, cy, ordinal))
        borders["bottom", kind].append((cx, dh - cy, ordinal))
        borders["left", kind].append((cy, cx, ordinal))
        borders["right", kind].append((cy, dw - cx, ordinal))

    axes = {(edge, kind): drawing_grid_axis(items, dw if edge in ("top", "bottom") else dh, margin)
            for (edge, kind), items in borders.items()}

    def locate(edges, kind, position):
        results = []
        for edge in edges:
            sequence = axes[edge, kind]
            if sequence:
                results.append((len(sequence), min(sequence, key=lambda item: abs(item[0] - position))[1]))
        if not results:
            return None
        # If opposing borders disagree, leave the zone for manual entry.
        if len(results) > 1 and results[0][1] != results[1][1]:
            return None
        return max(results)[1]

    horizontal, vertical = ("top", "bottom"), ("left", "right")
    def score(edges, kind):
        return sum(len(axes[edge, kind]) for edge in edges)

    normal = score(horizontal, "number") + score(vertical, "letter")
    reversed_layout = score(horizontal, "letter") + score(vertical, "number")
    if normal == reversed_layout:
        return ""
    if normal > reversed_layout:
        number = locate(horizontal, "number", px)
        letter = locate(vertical, "letter", py)
    else:
        number = locate(vertical, "number", py)
        letter = locate(horizontal, "letter", px)
    return f"{chr(ord('A') + letter - 1)}-{number}" if letter and number else ""


def nearest_drawing_requirement(page, x, y):
    """Get the nominal dimension closest to a balloon location."""
    media = page.mediabox
    page_width, page_height = media.width, media.height
    page_rotation = get_effective_rotation(page)
    point_x, point_y = rotate_coords(x, y, page_width, page_height, page_rotation)
    display_width, display_height = (
        (page_height, page_width) if page_rotation in (90, 270)
        else (page_width, page_height)
    )
    candidates = []
    numeric_pattern = re.compile(r"[-+]?\d+(?:[.,]\d+)?")
    for word in page.get_text("words"):
        x0, y0, x1, y1, text = word[:5]
        text = str(text).strip()
        matches = list(numeric_pattern.finditer(text))
        if not matches:
            continue
        center_x, center_y = (x0 + x1) / 2, (y0 + y1) / 2
        center_x, center_y = rotate_coords(
            center_x, center_y, page_width, page_height, page_rotation
        )
        # Ignore only short integer grid labels right at the page border.
        # A broad quarter-page band incorrectly discarded real dimensions
        # such as 1947 near the top of the drawing.
        edge_distance = min(center_y, display_height - center_y)
        if re.fullmatch(r"\d{1,2}", text) and edge_distance <= display_height * .035:
            continue
        # For multiplier callouts such as 4X Ø10, use the dimension (10),
        # rather than the quantity (4).
        match = matches[1] if len(matches) > 1 and re.search(r"\d\s*[xX×]\s*", text) else matches[0]
        nominal = match.group(0).replace(",", ".")
        try:
            float(nominal)
        except ValueError:
            continue
        distance = ((center_x - point_x) ** 2 + (center_y - point_y) ** 2) ** .5
        candidates.append((distance, nominal))
    return min(candidates, default=(None, ""))[1]


def iso_2768_m_tolerance(nominal, characteristic=""):
    """DIN ISO 2768-m dimensional tolerance from the supplied reference table."""
    try:
        value = abs(float(nominal))
    except (TypeError, ValueError):
        return ""

    name = str(characteristic).strip().lower()
    if any(term in name for term in ("angle", "flatness", "straightness", "perpendicular", "symmetry", "run-out", "runout", "parallelism", "concentricity")):
        # Angular and geometric tolerances need additional drawing data or use
        # a different tolerance zone, so don't infer them from this field.
        return ""
    elif "radius" in name or "chamfer" in name:
        ranges = [(3, .2), (6, .5), (float("inf"), 1.0)]
        tol = next((tol for limit, tol in ranges if value <= limit), None) if value >= .5 else None
    elif any(term in name for term in ("ref dimension", "note", "coating", "aesthetic", "tapping", "riveting", "pem", "torque")):
        return ""
    else:
        ranges = [(3, .1), (6, .1), (30, .2), (120, .3), (400, .5), (1000, .8), (2000, 1.2), (4000, 2.0)]
        tol = next((tol for limit, tol in ranges if value >= .5 and value <= limit), None)

    return "" if tol is None else f"{tol:.4g}"


def copy_worksheet_from_template(source, workbook, title, include_images=True):
    """Copy a template worksheet into the FAIR workbook, including layout and styles."""
    target = workbook.create_sheet(title)
    for row in source.iter_rows():
        for cell in row:
            copied = target.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                copied.font = copy(cell.font)
                copied.fill = copy(cell.fill)
                copied.border = copy(cell.border)
                copied.alignment = copy(cell.alignment)
                copied.number_format = cell.number_format
                copied.protection = copy(cell.protection)
            if cell.hyperlink:
                copied._hyperlink = copy(cell.hyperlink)
            if cell.comment:
                copied.comment = copy(cell.comment)

    for merged_range in source.merged_cells.ranges:
        target.merge_cells(str(merged_range))
    for key, dimension in source.row_dimensions.items():
        target_dimension = target.row_dimensions[key]
        target_dimension.height = dimension.height
        target_dimension.hidden = dimension.hidden
        target_dimension.outlineLevel = dimension.outlineLevel
        target_dimension.collapsed = dimension.collapsed
    for key, dimension in source.column_dimensions.items():
        target_dimension = target.column_dimensions[key]
        target_dimension.width = dimension.width
        target_dimension.hidden = dimension.hidden
        target_dimension.bestFit = dimension.bestFit
        target_dimension.outlineLevel = dimension.outlineLevel
        target_dimension.collapsed = dimension.collapsed
        target_dimension.min = dimension.min
        target_dimension.max = dimension.max

    target.sheet_format = copy(source.sheet_format)
    target.sheet_properties = copy(source.sheet_properties)
    target.views = copy(source.views)
    target.page_setup = copy(source.page_setup)
    target.page_margins = copy(source.page_margins)
    target.print_options = copy(source.print_options)
    target.print_area = source.print_area
    target.print_title_rows = source.print_title_rows
    target.print_title_cols = source.print_title_cols
    target.freeze_panes = source.freeze_panes
    target.auto_filter.ref = source.auto_filter.ref
    target.sheet_state = "visible"

    if include_images:
        for image in source._images:
            copied_image = WorkbookImage(BytesIO(image._data()))
            copied_image.anchor = copy(image.anchor)
            target.add_image(copied_image)
    return target


def add_technical_feasibility_report(workbook, report_balloons, report_headers, include_logo=True):
    """Append the Technical Feasibility sheet based on the supplied template."""
    template_book = load_workbook(TECHNICAL_FEASIBILITY_XLSX)
    try:
        if "Technical Feasibility" in workbook.sheetnames:
            del workbook["Technical Feasibility"]
        feasibility = copy_worksheet_from_template(
            template_book.worksheets[0], workbook, "Technical Feasibility", include_images=include_logo
        )
    finally:
        template_book.close()

    feasibility["D2"] = report_headers.get("description", "") or ""
    feasibility["D3"] = report_headers.get("drawing_number", "") or ""
    feasibility["D4"] = report_headers.get("project", "") or ""
    feasibility["N2"] = report_headers.get("date", "") or ""
    feasibility["N3"] = report_headers.get("customer", "") or ""
    feasibility["N4"] = ""

    first_data_row = 8
    last_template_row = 20
    required_last_row = max(last_template_row, first_data_row + len(report_balloons) - 1)
    for row in range(first_data_row, required_last_row + 1):
        if row > last_template_row:
            for column in range(1, 19):
                feasibility.cell(row=row, column=column)._style = copy(
                    feasibility.cell(row=last_template_row - 1, column=column)._style
                )
            feasibility.row_dimensions[row].height = feasibility.row_dimensions[last_template_row - 1].height
        for column in range(1, 19):
            feasibility.cell(row=row, column=column).value = None
        feasibility.cell(row=row, column=8).value = f'=IF(E{row}="","",E{row}+G{row})'
        feasibility.cell(row=row, column=9).value = f'=IF(E{row}="","",E{row}-G{row})'

    if required_last_row > last_template_row:
        for column in range(1, 19):
            feasibility.cell(row=required_last_row, column=column)._style = copy(
                feasibility.cell(row=last_template_row, column=column)._style
            )
        feasibility.row_dimensions[required_last_row].height = feasibility.row_dimensions[last_template_row].height

    for row, balloon in enumerate(report_balloons, start=first_data_row):
        feasibility.cell(row=row, column=1).value = balloon["no"]
        feasibility.cell(row=row, column=3).value = balloon.get("char", "") or ""
        feasibility.cell(row=row, column=5).value = balloon.get("req", "")
        feasibility.cell(row=row, column=11).value = balloon.get("feasibility", "") or ""
        feasibility.cell(row=row, column=13).value = balloon.get("equip", "") or ""

        try:
            nominal = float(balloon.get("req"))
            positive = float(balloon.get("pos"))
            negative = float(balloon.get("neg"))
        except (TypeError, ValueError):
            continue

        tolerance_cell = feasibility.cell(row=row, column=7)
        if abs(positive - negative) < 1e-9:
            feasibility.cell(row=row, column=6).value = "+/-"
            tolerance_cell.value = positive
            feasibility.cell(row=row, column=8).value = f'=IF(E{row}="","",E{row}+G{row})'
            feasibility.cell(row=row, column=9).value = f'=IF(E{row}="","",E{row}-G{row})'
        else:
            feasibility.cell(row=row, column=6).value = "+/-"
            tolerance_cell.value = f"+{positive:g} / -{negative:g}"
            feasibility.cell(row=row, column=8).value = f"=E{row}+{positive:g}"
            feasibility.cell(row=row, column=9).value = f"=E{row}-{negative:g}"

    feasibility.print_area = f"A1:R{required_last_row}"
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True
    workbook.calculation.calcMode = "auto"


def get_effective_rotation(page):
    return (page.rotation + rotation) % 360

# =====================================================
# RENDER PDF
# =====================================================
def render_pdf():
    global rendered_img, rendered_zoom, rendered_page_index, rendered_rotation

    cache_key = (current_page_index, zoom, rotation)
    cached = page_cache.get(cache_key)
    if cached:
        rendered_img = cached
    else:
        page = doc[current_page_index]
        mat = fitz.Matrix(zoom, zoom).prerotate(rotation)
        pix = page.get_pixmap(matrix=mat)
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
        rendered_img = ImageTk.PhotoImage(img)
        page_cache[cache_key] = rendered_img
    rendered_zoom = zoom
    rendered_page_index = current_page_index
    rendered_rotation = rotation

    canvas.delete("pdf")
    canvas.create_image(offset_x, offset_y, anchor="nw",
                        image=rendered_img, tags="pdf")

def render_overlays():
    canvas.delete("overlay")
    page = doc[current_page_index]
    media = page.mediabox
    w = media.width
    h = media.height
    effective_rotation = get_effective_rotation(page)

    # Pending start marker for two-point mode
    if pending_start and pending_start["page"] == current_page_index:
        marker_color = normalize_balloon_color(selected_balloon_color)
        sx, sy = rotate_coords(pending_start["x"], pending_start["y"], w, h, effective_rotation)
        sx = sx * zoom + offset_x
        sy = sy * zoom + offset_y
        marker_r = max(3, (balloon_radius_slider.get() * zoom) / 10)
        canvas.create_oval(
            sx - marker_r, sy - marker_r, sx + marker_r, sy + marker_r,
            outline=marker_color,
            fill=marker_color,
            width=1,
            tags="overlay"
        )

    for b in balloons:
        if b["page"] != current_page_index:
            continue

        x, y = rotate_coords(b["x"], b["y"], w, h, effective_rotation)
        x = x * zoom + offset_x
        y = y * zoom + offset_y
        r = b["r"] * zoom
        balloon_color = balloon_display_color(b)

        # Draw connector if this balloon was placed via two-point mode
        if b.get("start_x") is not None and b.get("start_y") is not None:
            sx, sy = rotate_coords(b["start_x"], b["start_y"], w, h, effective_rotation)
            sx = sx * zoom + offset_x
            sy = sy * zoom + offset_y
            line_width = max(2, r / 10)
            dx = x - sx
            dy = y - sy
            dist = (dx * dx + dy * dy) ** 0.5
            if dist < 1e-6:
                ex, ey = x, y
            else:
                scale = r / dist
                ex = x - dx * scale
                ey = y - dy * scale
            canvas.create_line(
                sx, sy, ex, ey,
                fill=balloon_color,
                width=line_width,
                tags="overlay"
            )
            handle_r = max(3, line_width)
            canvas.create_oval(
                sx - handle_r, sy - handle_r, sx + handle_r, sy + handle_r,
                outline=balloon_color,
                fill=balloon_color,
                width=1,
                tags="overlay"
            )

        if b.get("highlight"):
            outline = balloon_color
            fill = HIGHLIGHT_FILL_COLOR
            width = max(3, r / 6)
        else:
            outline = balloon_color
            fill = ""
            width = max(2, r / 10)

        canvas.create_oval(
            x - r, y - r, x + r, y + r,
            outline=outline,
            fill=fill,
            width=width,
            tags="overlay"
        )

        canvas.create_text(
            x, y,
            text=str(b["no"]),
            font=("Arial", int(r)),
            fill=outline,
            tags="overlay"
        )
        if str(b.get("feasibility", "")).strip().lower() == "not feasible":
            for (x1, y1), (x2, y2) in not_feasible_arrow_segments(x, y, r):
                canvas.create_line(
                    x1, y1, x2, y2,
                    fill=balloon_color,
                    width=max(2, r / 10),
                    capstyle=tk.ROUND,
                    tags="overlay"
                )


def render(force=False):
    if not doc:
        return

    if force or rendered_zoom != zoom or rendered_page_index != current_page_index or rendered_rotation != rotation:
        render_pdf()

    render_overlays()
    update_balloon_list()




def open_pdf():
    global PDF_IN, doc, num_pages, current_page_index, balloons, balloon_no
    global offset_x, offset_y, page_cache, pending_start, project_dirty, current_project_path
    global project_headers, headers_dirty, rotation

    path = filedialog.askopenfilename(
        title="Select PDF",
        filetypes=[("PDF files", "*.pdf")]
    )

    if not path:
        return

    if doc:
        doc.close()

    PDF_IN = path
    doc = fitz.open(PDF_IN)
    num_pages = len(doc)
    current_page_index = 0
    balloons.clear()
    balloon_no = 1
    offset_x = offset_y = 0
    page_cache.clear()
    pending_start = None
    rotation = 0
    
    # Fresh start - no project file associated, clean state
    current_project_path = None
    project_dirty = False
    project_headers = default_headers()
    headers_dirty = False

    render(force=True)
    update_two_point_ui()
    headers_popup()



# =====================================================
# POPUP (Requirement / Tolerance)
# =====================================================
def safe_insert(entry, value):
    """Ensure values are stored safely in string form only."""
    entry.insert(0, "" if value is None else str(value))


def requirement_popup(existing=None):
    if not doc:
        messagebox.showwarning("No File", "Open file to work on")
        return

    popup = tk.Toplevel(root)
    popup.title("Edit FAIR Dimension" if existing else "FAIR Dimension Entry")
    apply_icon(popup)
    popup.transient(root)
    # Keep the editor modeless so the PDF canvas can still receive mouse drags.

    # Let the grid stretch so buttons can anchor to opposite sides
    popup.columnconfigure(0, weight=1)
    popup.columnconfigure(1, weight=1)

    result = {"action": None}

    # Placeholder/cache helpers (only used for new balloons)
    placeholder_state = {}

    def set_placeholder(widget, text):
        """Show grey placeholder text; mark widget as placeholder."""
        placeholder_state[widget] = {
            "placeholder": bool(text),
            "text": text,
            "pending_clear": False,
        }
        widget.delete(0, tk.END)
        if text:
            widget.insert(0, text)
            _set_fg(widget, "gray")
        else:
            _set_fg(widget, "black")

    def _set_fg(widget, color):
        try:
            widget.configure(foreground=color)
        except Exception:
            try:
                widget.configure(fg=color)
            except Exception:
                pass

    def ensure_state(widget):
        return placeholder_state.get(widget)

    def on_focus_in(event):
        st = ensure_state(event.widget)
        if not st:
            return
        # Keep placeholder visible on focus until user tabs to accept or types.
        if st["placeholder"]:
            _set_fg(event.widget, "gray")

    def on_key_press(event):
        st = ensure_state(event.widget)
        if not st:
            return
        # Ignore control keys that shouldn't clear placeholders
        if event.keysym in ("Tab", "Shift_L", "Shift_R", "Control_L", "Control_R", "Alt_L", "Alt_R", "Return"):
            return
        if st["placeholder"] or st["pending_clear"]:
            event.widget.delete(0, tk.END)
            st["placeholder"] = False
            st["pending_clear"] = False
            _set_fg(event.widget, "black")

    def on_tab(event):
        st = ensure_state(event.widget)
        if not st:
            return
        if st["placeholder"]:
            st["placeholder"] = False
            st["pending_clear"] = False
            _set_fg(event.widget, "black")
        return "break"

    def on_focus_out(event):
        st = ensure_state(event.widget)
        if not st:
            return
        if not event.widget.get().strip() and st["text"]:
            set_placeholder(event.widget, st["text"])

    def on_combobox_select(event):
        st = ensure_state(event.widget)
        if not st:
            return
        st["placeholder"] = False
        st["pending_clear"] = False
        _set_fg(event.widget, "black")

    def bind_placeholder(widget, text):
        set_placeholder(widget, text)
        widget.bind("<FocusIn>", on_focus_in)
        widget.bind("<KeyPress>", on_key_press)
        widget.bind("<FocusOut>", on_focus_out)
        widget.bind("<Tab>", on_tab)  # allow tabbing while accepting placeholder
        if isinstance(widget, ttk.Combobox):
            widget.bind("<<ComboboxSelected>>", on_combobox_select)

    def get_value(widget):
        st = ensure_state(widget)
        if st and st["placeholder"]:
            return ""
        return widget.get().strip()


    tk.Label(popup, text="Zone").grid(row=0, column=0, padx=8, pady=5, sticky="e")
    tk.Label(popup, text="Characteristic Designator").grid(row=1, column=0, padx=8, pady=5, sticky="e")
    tk.Label(popup, text="Requirement").grid(row=2, column=0, padx=8, pady=5, sticky="e")
    tk.Label(popup, text="- Tol").grid(row=3, column=0, padx=8, pady=5, sticky="e")
    tk.Label(popup, text="+ Tol").grid(row=4, column=0, padx=8, pady=5, sticky="e")
    tk.Label(popup, text="Equipment Used").grid(row=5, column=0, padx=8, pady=5, sticky="e")
    tk.Label(popup, text="Feasibility").grid(row=6, column=0, padx=8, pady=5, sticky="e")

    zone = tk.Entry(popup, validate="key")

    char = ttk.Combobox(
        popup,
        values = [
            "--- BASIC DIMENSIONS ---",
            "Length",
            "Width",
            "Thickness",
            "Diameter",
            "Radius",
            "Chamfer",
            "Angle",

            "--- SLOT / CUTOUT ---",
            "Slot length",
            "Slot width",

            "--- HOLE / LOCATION ---",
            "Edge to edge",
            "Edge to hole center",
            "Hole center to edge",
            "Hole center to hole center",
            "Edge to slot",
            "Slot to edge",

            "--- BEND ---",
            "Edge to bend",
            "Bend to edge",
            "Bend to bend",
            "Bending radius",

            "--- EXTRUSION ---",
            "Extrusion height",
            "Extrusion diameter",

            "--- FASTENING ---",
            "Tapping",
            "Riveting",
            "PEM",
            "Torque test",

            "--- FINISH ---",
            "Coating thickness",
            "Aesthetic parameters",

            "--- GD&T ---",
            "Flatness",
            "Parallelism",
            "Perpendicularity",
            "Concentricity",

            "--- MISC ---",
            "Dimension",
            "Ref dimension",
            "Note",
        ],
        width=28
    )

    req = tk.Entry(popup, validate="key")
    tolerance_vcmd = (popup.register(
        lambda value: value == "" or re.fullmatch(r"\d*\.?\d*", value) is not None
    ), "%P")
    neg = tk.Entry(popup, validate="key", validatecommand=tolerance_vcmd)
    pos = tk.Entry(popup, validate="key", validatecommand=tolerance_vcmd)
    tolerance_auto = {"enabled": bool(
        not existing or existing.get("tol_auto", not existing.get("neg") and not existing.get("pos"))
    )}

    equip = ttk.Combobox(
        popup,
        values = [
            "--- BASIC TOOLS ---",
            "Vernier caliper",
            "Digital vernier caliper",
            "Visual",
            "Digital micrometer",

            "--- HEIGHT MEASUREMENT ---",
            "Digital height gauge",
            "Micro height gauge",

            "--- REFERENCE ---",
            "Slip gauge",

            "--- FORM & ANGLE ---",
            "Radius gauge",
            "Feeler gauge",
            "Bevel protractor",

            "--- GO / NO-GO ---",
            "Pin gauge",
            "Thread plug gauge",

            "--- SURFACE ---",
            "DFT meter",

            "--- ASSEMBLY ---",
            "Torque wrench",

            "--- ADVANCED ---",
            "Profile projector",
            "CMM",
        ],
        width=28
    )
    feasibility = ttk.Combobox(
        popup,
        values=("", "Feasible", "Not Feasible"),
        state="normal",
        width=26,
    )
    commit_char = enable_searchable_combobox(char)
    commit_equip = enable_searchable_combobox(equip)
    enable_searchable_combobox(feasibility)

    number_vcmd = (popup.register(
        lambda value: value == "" or value.isdigit()
    ), "%P")
    tk.Label(popup, text="Balloon No.").grid(row=7, column=0, padx=8, pady=5, sticky="e")
    number_entry = tk.Entry(popup, validate="key", validatecommand=number_vcmd)
    number_entry.grid(row=7, column=1, sticky="w")

    if existing:
        zone.insert(0, format_zone_label(existing["zone"]))
        char.insert(0, existing["char"])
        req.insert(0, existing["req"])
        neg.insert(0, existing["neg"])
        pos.insert(0, existing["pos"])
        equip.insert(0, existing["equip"])
        feasibility.set(existing.get("feasibility", ""))
        number_entry.insert(0, str(existing.get("no", balloon_no)))
        _set_fg(zone, "black")
        _set_fg(char, "black")
        _set_fg(req, "black")
        _set_fg(neg, "black")
        _set_fg(pos, "black")
        _set_fg(equip, "black")
    else:
        number_entry.insert(0, str(balloon_no))
        bind_placeholder(zone, last_balloon_cache.get("zone", ""))
        bind_placeholder(char, last_balloon_cache.get("char", ""))
        bind_placeholder(req, last_balloon_cache.get("req", ""))
        bind_placeholder(neg, last_balloon_cache.get("neg", ""))
        bind_placeholder(pos, last_balloon_cache.get("pos", ""))
        bind_placeholder(equip, last_balloon_cache.get("equip", ""))

    zone.grid(row=0, column=1, sticky="w")
    char.grid(row=1, column=1, padx=(0, 16))
    req.grid(row=2, column=1, sticky="w")
    neg.grid(row=3, column=1, sticky="w")
    pos.grid(row=4, column=1, sticky="w")
    equip.grid(row=5, column=1, sticky="w")
    feasibility.grid(row=6, column=1, sticky="w")

    # moves the cursor to the input for ease of use
    zone.focus_set()

    def save():
        number_raw = number_entry.get().strip()
        req_val_raw = get_value(req)
        neg_val_raw = get_value(neg)
        pos_val_raw = get_value(pos)
        req_val = to_number(req_val_raw)
        neg_val = to_number(neg_val_raw)
        pos_val = to_number(pos_val_raw)

        if not req_val_raw:
            messagebox.showwarning("Missing", "Requirement is mandatory")
            return
        if not number_raw or not number_raw.isdigit() or int(number_raw) < 1:
            messagebox.showwarning("Invalid balloon number", "Enter a whole number greater than zero.")
            return
        valid_tolerance = lambda value: (
            not value or re.fullmatch(r"(?:\d+(?:\.\d*)?|\.\d+)", value) is not None
        )
        if not valid_tolerance(neg_val_raw) or not valid_tolerance(pos_val_raw):
            messagebox.showwarning("Invalid tolerance", "Tolerance fields can contain only numbers and one decimal point.")
            return
        result.update({
            "action": "save",
            "no": int(number_raw),
            "zone": format_zone_label(get_value(zone)),
            "char": get_value(char),
            "req": req_val,
            "neg": neg_val,
            "pos": pos_val,
            "equip": get_value(equip),
            "feasibility": feasibility.get(),
            "tol_auto": tolerance_auto["enabled"]
        })
        # Update cache on save for new balloons
        if not existing:
            def keep_or(old, new):
                return new if new else old
            last_balloon_cache.update({
                "zone": keep_or(last_balloon_cache.get("zone", ""), result["zone"]),
                "char": keep_or(last_balloon_cache.get("char", ""), result["char"]),
                "req": keep_or(last_balloon_cache.get("req", ""), req_val_raw),
                "neg": keep_or(last_balloon_cache.get("neg", ""), neg_val_raw),
                "pos": keep_or(last_balloon_cache.get("pos", ""), pos_val_raw),
                "equip": keep_or(last_balloon_cache.get("equip", ""), result["equip"]),
            })
        # print(f"char: {char.get().strip()}, req: {req_val}, tol: {tol_val}, pos: {pos_val}, equip: {equip.get().strip()} \n")
        popup.destroy()

    def delete():
        if messagebox.askyesno("Delete", "Delete this balloon?"):
            result["action"] = "delete"
            popup.destroy()

    if not existing:
        tk.Label(popup, text="Press TAB to autofill", fg="gray").grid(
            row=8, column=0, columnspan=2, sticky="w", padx=(20, 0)
        )
        tk.Button(popup, text="Save", width=10, command=save).grid(
            row=8, column=1, padx=(0, 20), pady=8, sticky="e"
        )

    if existing:
        tk.Button(popup, text="Save", width=10, command=save).grid(
            row=8, column=0, padx=(20, 0), pady=8, sticky="w"
        )
        tk.Button(popup, text="Delete", width=10, fg="red", command=delete).grid(
            row=8, column=1, padx=(0, 20), pady=8, sticky="e"
        )

    # key binds for ease of use
    def refresh_iso_tolerance(event=None):
        if not tolerance_auto["enabled"]:
            return
        tolerance = iso_2768_m_tolerance(get_value(req), get_value(char))
        neg.delete(0, tk.END)
        pos.delete(0, tk.END)
        if tolerance:
            neg.insert(0, tolerance)
            pos.insert(0, tolerance)

    def mark_tolerance_manual(event):
        tolerance_auto["enabled"] = False

    req.bind("<KeyRelease>", refresh_iso_tolerance, add="+")
    char.bind("<KeyRelease>", refresh_iso_tolerance, add="+")
    char.bind("<<ComboboxSelected>>", refresh_iso_tolerance, add="+")
    neg.bind("<KeyPress>", mark_tolerance_manual, add="+")
    pos.bind("<KeyPress>", mark_tolerance_manual, add="+")


    zone.bind("<Return>", lambda e: char.focus_set())
    zone.bind("<Down>", lambda e: char.focus_set())

    def accept_and_focus(commit, next_widget):
        def handle(event):
            commit(event)
            next_widget.focus_set()
            return "break"
        return handle

    char.bind("<Return>", accept_and_focus(commit_char, req))
    char.bind("<Up>", lambda e: zone.focus_set())

    req.bind("<Return>", lambda e: neg.focus_set())
    req.bind("<Up>", lambda e: char.focus_set())
    req.bind("<Down>", lambda e: neg.focus_set())

    neg.bind("<Return>", lambda e: pos.focus_set())
    neg.bind("<Up>", lambda e: req.focus_set())
    neg.bind("<Down>", lambda e: pos.focus_set())

    pos.bind("<Return>", lambda e: equip.focus_set())
    pos.bind("<Up>", lambda e: neg.focus_set())
    pos.bind("<Down>", lambda e: equip.focus_set())

    equip.bind("<Return>", accept_and_focus(commit_equip, feasibility))
    equip.bind("<Up>", lambda e: pos.focus_set())

    popup.bind("<Escape>", lambda e: popup.destroy())

    popup.wait_window()
    return result


# =====================================================
# HEADERS POPUP (WORBYN report metadata)
# =====================================================
def headers_popup():
    global project_headers, project_dirty, headers_dirty

    if not doc:
        messagebox.showwarning("No File", "Open file to work on")
        return

    popup = tk.Toplevel(root)
    popup.title("Headers")
    apply_icon(popup)
    popup.transient(root)
    popup.grab_set()

    popup.columnconfigure(1, weight=1)
    popup.columnconfigure(3, weight=1)

    values = normalize_headers(project_headers)
    if not values["inspection_date"]:
        values["inspection_date"] = datetime.now().strftime("%d/%m/%Y")

    entries = {}
    layout = [
        ("FAIR Number", "fair_number", "Part Number", "part_number"),
        ("Drawing Number", "drawing_number", "Part Name", "part_name"),
        ("Drawing Rev No", "drawing_rev_no", "Material Spec", "material_spec"),
        ("Customer Name", "customer_name", "MTC No", "mtc_no"),
        ("Batch/Heat No", "batch_heat_no", "Inspection Date", "inspection_date"),
    ]

    row_idx = 0
    for left_label, left_key, right_label, right_key in layout:
        tk.Label(popup, text=left_label).grid(row=row_idx, column=0, padx=(10, 6), pady=6, sticky="e")
        left_entry = tk.Entry(popup, width=24)
        safe_insert(left_entry, values.get(left_key, ""))
        left_entry.grid(row=row_idx, column=1, padx=(0, 16), pady=6, sticky="we")
        entries[left_key] = left_entry

        tk.Label(popup, text=right_label).grid(row=row_idx, column=2, padx=(0, 6), pady=6, sticky="e")
        right_entry = tk.Entry(popup, width=24)
        safe_insert(right_entry, values.get(right_key, ""))
        right_entry.grid(row=row_idx, column=3, padx=(0, 10), pady=6, sticky="we")
        entries[right_key] = right_entry
        row_idx += 1

    order = [
        "fair_number", "part_number", "drawing_number", "part_name",
        "drawing_rev_no", "material_spec", "customer_name", "mtc_no",
        "batch_heat_no", "inspection_date",
    ]

    def close_without_save():
        popup.destroy()

    def save_headers():
        for key in HEADER_KEYS:
            project_headers[key] = entries[key].get().strip()
        global project_dirty, headers_dirty
        project_dirty = True
        headers_dirty = True
        popup.destroy()

    for idx, key in enumerate(order):
        if idx < len(order) - 1:
            entries[key].bind("<Return>", lambda e, i=idx: entries[order[i + 1]].focus_set())
        else:
            entries[key].bind("<Return>", lambda e: save_headers())

    popup.bind("<Escape>", lambda e: close_without_save())

    tk.Button(popup, text="Cancel", width=10, command=close_without_save).grid(
        row=row_idx, column=0, padx=(0, 8), pady=(8, 10), sticky="e"
    )
    tk.Button(popup, text="Save", width=10, command=save_headers).grid(
        row=row_idx, column=3, padx=(0, 10), pady=(8, 10), sticky="e"
    )

    entries["fair_number"].focus_set()
    popup.after(50, lambda: entries["fair_number"].select_range(0, tk.END))
    popup.wait_window()


def confirm_missing_headers():
    result = {"continue": True}

    def on_continue():
        result["continue"] = True
        popup.destroy()

    def on_go_headers():
        result["continue"] = False
        popup.destroy()

    popup = tk.Toplevel(root)
    popup.title("Missing Headers")
    apply_icon(popup)
    popup.transient(root)
    popup.grab_set()
    popup.resizable(False, False)

    message = (
        "Some report header details are empty.\n"
        "You can continue, but the exported report will have missing information.\n\n"
        "Do you want to continue?"
    )
    tk.Label(popup, text=message, justify="left", padx=12, pady=12).pack(anchor="w")

    btn_row = tk.Frame(popup, padx=12, pady=12)
    btn_row.pack(fill="x")

    tk.Button(btn_row, text="Continue", width=12, command=on_continue).pack(side="left")
    tk.Button(btn_row, text="Go to Headers", width=12, command=on_go_headers).pack(side="right")

    popup.bind("<Return>", lambda e: on_continue())
    popup.bind("<Escape>", lambda e: on_continue())
    popup.wait_window()
    return result["continue"]


# =====================================================
# ADD balloon (IMMEDIATE)
# =====================================================
def clear_pending_start():
    global pending_start
    pending_start = None
    render_overlays()
    update_two_point_ui()


def toggle_two_point_mode():
    if not doc:
        messagebox.showwarning("No File", "No file to apply setting")
        return

    global two_point_mode
    two_point_mode = not two_point_mode
    clear_pending_start()
    update_two_point_ui()


def add_balloon(event):
    if not doc:
        messagebox.showwarning("No File", "Open file to work on")
        return

    global balloon_no, pending_start

    display_x = (event.x - offset_x) / zoom
    display_y = (event.y - offset_y) / zoom
    page = doc[current_page_index]
    effective_rotation = get_effective_rotation(page)
    page_media = page.mediabox
    pdf_x, pdf_y = inverse_rotate_coords(display_x, display_y, page_media.width, page_media.height, effective_rotation)

    # Two-click flow
    if two_point_mode:
        if pending_start and pending_start["page"] != current_page_index:
            messagebox.showinfo("Two-Point Mode", "Start point was on another page. Starting over on this page.")
            pending_start = None

        if not pending_start:
            pending_start = {"page": current_page_index, "x": pdf_x, "y": pdf_y}
            render_overlays()
            update_two_point_ui()
            return
        else:
            start = pending_start
            pending_start = None

    requirement = nearest_drawing_requirement(page, pdf_x, pdf_y)
    auto_tolerance = iso_2768_m_tolerance(requirement)
    balloons.append({
        "page": current_page_index,
        "no": balloon_no,
        "x": pdf_x,
        "y": pdf_y,
        "r": balloon_radius_slider.get(),
        "zone": nearest_drawing_zone(page, pdf_x, pdf_y),
        "char": "",
        "req": requirement,
        "neg": auto_tolerance,
        "pos": auto_tolerance,
        "equip": "",
        "feasibility": "",
        "tol_auto": True,
        "color": normalize_balloon_color(selected_balloon_color),
        "highlight": False,
        "start_x": start["x"] if two_point_mode else None,
        "start_y": start["y"] if two_point_mode else None,
    })


    balloon_no += 1
    global project_dirty
    project_dirty = True
    render()
    update_two_point_ui()


# =====================================================
# DELETE balloon 
# =====================================================
def delete_balloon(balloon):
    balloons.remove(balloon)

    global balloon_no, project_dirty
    balloon_no = next_balloon_number()
    project_dirty = True

    update_balloon_list()
    render(force=True)


# =====================================================
# highlights balloon when selected to edit 
# =====================================================
def highlight_balloon(balloon, duration=2000):

    balloon["highlight"] = True
    render_overlays()

    def clear():
        balloon["highlight"] = False
        render_overlays()

    root.after(duration, clear)

# =====================================================
# EDIT balloon (from list)
# =====================================================
def on_balloon_edit(balloon):

    highlight_balloon(balloon)

    result = requirement_popup(existing=balloon)

    if result["action"] == "save":
        global project_dirty, balloon_no
        old_number = int(balloon["no"])
        new_number = result["no"]
        balloon_index = balloons.index(balloon)
        balloon["no"] = new_number
        if new_number != old_number:
            for offset, following in enumerate(balloons[balloon_index + 1:], start=1):
                following["no"] = new_number + offset
            balloon_no = next_balloon_number()
        balloon["zone"] = result["zone"]
        balloon["char"] = result["char"]
        balloon["req"]  = result["req"]
        balloon["neg"]  = result["neg"]
        balloon["pos"]  = result["pos"]
        balloon["equip"]  = result["equip"]
        balloon["feasibility"] = result["feasibility"]
        balloon["tol_auto"] = result["tol_auto"]
        
        # Mark project as dirty
        project_dirty = True

    elif result["action"] == "delete":
        delete_balloon(balloon)
        return

    update_balloon_list()
    render(force=True)

def on_balloon_edit_mouse(event):
    lb = event.widget
    idx = lb.nearest(event.y)

    if idx < 2:
        return

    lb.selection_clear(0, tk.END)
    lb.selection_set(idx)
    lb.activate(idx)

    page_balloons = [b for b in balloons if b["page"] == current_page_index]
    balloon_idx = idx - 2

    if balloon_idx >= len(page_balloons):
        return

    on_balloon_edit(page_balloons[balloon_idx])


def on_balloon_edit_key(event):
    lb = event.widget
    sel = lb.curselection()

    if not sel:
        return

    idx = sel[0]
    if idx < 2:
        return

    page_balloons = [b for b in balloons if b["page"] == current_page_index]
    balloon_idx = idx - 2

    if balloon_idx >= len(page_balloons):
        return

    on_balloon_edit(page_balloons[balloon_idx])


def on_balloon_delete_key(event):
    lb = event.widget
    sel = lb.curselection()

    if not sel:
        return

    idx = sel[0]
    if idx < 2:
        return

    page_balloons = [b for b in balloons if b["page"] == current_page_index]
    balloon_idx = idx - 2

    if balloon_idx >= len(page_balloons):
        return

    balloon = page_balloons[balloon_idx]

    if messagebox.askyesno("Delete", "Delete this balloon?"):
        delete_balloon(balloon)


# =====================================================
# ZOOM / PAN
# =====================================================
zoom_job = None

def apply_zoom(factor, center=None):
    """Shared zoom logic for mouse wheel and keybinds."""
    global zoom, offset_x, offset_y, zoom_job, page_cache

    new_zoom = zoom * factor
    if new_zoom > 10.0 or new_zoom < 0.5:
        return

    if center is None:
        mx = canvas.winfo_width() / 2
        my = canvas.winfo_height() / 2
    else:
        mx, my = center

    offset_x = mx - factor * (mx - offset_x)
    offset_y = my - factor * (my - offset_y)
    if new_zoom != zoom:
        page_cache.clear()
    zoom = new_zoom

    update_preview(balloon_radius_slider.get())

    if zoom_job:
        root.after_cancel(zoom_job)

    zoom_job = root.after(120, lambda: render(force=True))
    update_zoom_ui(zoom)

def zoom_canvas(event):
    factor = 1.25 if event.delta > 0 else 1 / 1.25
    apply_zoom(factor, center=(event.x, event.y))

def zoom_in_key(event=None):
    apply_zoom(1.25)

def zoom_out_key(event=None):
    apply_zoom(1 / 1.25)

# =====================================================
# balloon size via keyboard
# =====================================================
def _set_balloon_radius(delta):
    val = balloon_radius_slider.get() + delta
    val = max(balloon_radius_slider.cget("from"), min(balloon_radius_slider.cget("to"), val))
    balloon_radius_slider.set(val)
    update_preview(val)

def radius_increase(event=None):
    _set_balloon_radius(1)

def radius_decrease(event=None):
    _set_balloon_radius(-1)


def start_pan(event):
    global pan_start
    pan_start = (event.x, event.y)

def do_pan(event):
    global offset_x, offset_y, pan_start
    if pan_start:
        dx = event.x - pan_start[0]
        dy = event.y - pan_start[1]
        offset_x += dx
        offset_y += dy
        pan_start = (event.x, event.y)

        canvas.move("pdf", dx, dy)
        canvas.move("overlay", dx, dy)


def end_pan(event):
    global pan_start
    pan_start = None

# =====================================================
# rotating the page
# =====================================================

def rotate_left():
    if not doc:
        return
    global rotation, project_dirty
    rotation = (rotation - 90) % 360
    project_dirty = True
    clear_pending_start()
    render(force=True)

def rotate_right():
    if not doc:
        return
    global rotation, project_dirty
    rotation = (rotation + 90) % 360
    project_dirty = True
    clear_pending_start()
    render(force=True)

# =====================================================
# PAGE NAV / UNDO
# =====================================================
def next_page():
    global current_page_index, offset_x, offset_y
    if current_page_index < num_pages - 1:
        current_page_index += 1
        offset_x = offset_y = 0
        clear_pending_start()
        render()

def prev_page():
    global current_page_index, offset_x, offset_y
    if current_page_index > 0:
        current_page_index -= 1
        offset_x = offset_y = 0
        clear_pending_start()
        render()

def undo():
    global balloon_no, project_dirty
    for i in reversed(range(len(balloons))):
        if balloons[i]["page"] == current_page_index:
            balloons.pop(i)
            balloon_no = next_balloon_number()
            project_dirty = True
            break
    render()


# =====================================================
# SHORTCUTS MENU
# =====================================================
def show_shortcuts():
    win = tk.Toplevel(root)
    win.title("Keyboard Shortcuts")
    win.transient(root)
    win.grab_set()
    apply_icon(win)

    frame = tk.Frame(win, padx=10, pady=10)
    frame.pack(fill="both", expand=True)

    shortcuts = [
        ("Ctrl + O", "Open PDF"),
        ("Ctrl + P", "Open Project (.fairy)"),
        ("Ctrl + Shift + P", "Save Project (.fairy)"),
        ("Ctrl + H", "Open Headers"),
        ("Shift + C", "Change Balloon Color"),
        ("Ctrl + S", "Save PDF"),
        ("Ctrl + Shift + S", "Save Report"),
        ("Escape", "Exit any Popup"),
        ("Ctrl + Q", "Exit Application"),
        ("Ctrl + T", "Toggle balloon Mode"),
        ("Ctrl + Z", "Undo balloon"),
        ("Right-Click x2", "Two-point mode: start then end point"),
        ("Enter", "Edit Selected balloon"),
        ("Delete", "Delete Selected balloon"),
        ("Shift + ↑ / ↓", "Change balloon Size"),
        ("← / →", "Prev / Next Page"),
        ("Shift + ← / →", "Rotate Page"),
        ("↑ / ↓", "Prev / Next List Item"),
        ("Ctrl + + / -", "Zoom In / Out"),
        ("Ctrl + /", "Show Shortcuts"),
    ]

    for i, (key, action) in enumerate(shortcuts):
        tk.Label(frame, text=key, font=("Consolas", 11, "bold")).grid(row=i, column=0, sticky="w", padx=(0, 20))
        tk.Label(frame, text=action, font=("Segoe UI", 11)).grid(row=i, column=1, sticky="w")

    win.bind("<Return>", lambda e: win.destroy())
    win.bind("<Escape>", lambda e: win.destroy())

    win.focus_set()




# =====================================================
# LIST VIEW
# =====================================================
def update_balloon_list():
    # Fixed column widths for neat alignment in the list view
    w_no, w_zone, w_char, w_req, w_tol, w_equip = 3, 6, 28, 8, 6, 22
    header = (
        f"{'No':<{w_no}} | "
        f"{'Zone':<{w_zone}} | "
        f"{'Char':<{w_char}} | "
        f"{'Req':<{w_req}} | "
        f"{'-Tol':<{w_tol}} | "
        f"{'+Tol':<{w_tol}} | "
        f"{'Low':<{w_tol}} | "
        f"{'Up':<{w_tol}} | "
        f"{'Equip':<{w_equip}}"
    )
    sep = "-" * len(header)

    balloon_listbox.delete(0, tk.END)
    balloon_listbox.insert(tk.END, header)
    balloon_listbox.insert(tk.END, sep)

    for b in balloons:
        if b["page"] == current_page_index:     
            balloon_listbox.insert(
                tk.END,
                f"{str(b['no']):<{w_no}} | "
                f"{str(b['zone']):<{w_zone}} | "
                f"{str(b['char']):<{w_char}} | "
                f"{str(b['req']):<{w_req}} | "
                f"{str(b['neg']):<{w_tol}} | "
                f"{str(b['pos']):<{w_tol}} | "
                f"{str(round(to_number_list_item(b['req']) - to_number_list_item(b['neg']), 2)):<{w_tol}} | "
                f"{str(round(to_number_list_item(b['req']) + to_number_list_item(b['pos']), 2)):<{w_tol}} | "
                f"{str(b['equip']):<{w_equip}}"
            )
    balloon_listbox.see(tk.END)

# =====================================================
# SAVE BALLOONED PDF
# =====================================================
def save_pdf():
    if not doc:
        messagebox.showwarning("No File", "No file to save PDF")
        return

    if not balloons:
        messagebox.showwarning("No data", "No balloons to export")
        return

    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M")
    default_name = f"FAIR_QA_drawing_{timestamp}.pdf"

    PDF_OUT = filedialog.asksaveasfilename(
        initialfile=default_name,
        defaultextension=".pdf",
        filetypes=[("PDF files", "*.pdf")],
        title="Save QA Report As"
    )

    if not PDF_OUT:
        return

    out = fitz.open()
    for i in range(num_pages):
        src_page = doc[i]
        effective_rotation = get_effective_rotation(src_page)

        # Copy the source page exactly — content, fonts, resources, and stored
        # page.rotation all transfer intact. No coordinate transformation needed.
        out.insert_pdf(doc, from_page=i, to_page=i)
        p = out[i]

        # Apply any additional user rotation on top of the page's stored rotation.
        if rotation != 0:
            p.set_rotation(effective_rotation % 360)

        for b in balloons:
            if b["page"] != i:
                continue

            # Balloon coords are stored in raw mediabox space (unrotated) by
            # add_balloon's inverse_rotate_coords. PyMuPDF's drawing API on an
            # inserted page also uses raw mediabox coordinates — /Rotate is
            # ignored for drawing. The /Rotate stored on the page handles the
            # visual orientation, so draw directly at raw coords: no transform.
            x, y = b["x"], b["y"]
            r = b["r"]
            balloon_rgb = hex_to_fitz_rgb(balloon_display_color(b))

            # Draw connector line if this was a two-point balloon.
            if b.get("start_x") is not None and b.get("start_y") is not None:
                sx, sy = b["start_x"], b["start_y"]
                dx = x - sx
                dy = y - sy
                dist = (dx * dx + dy * dy) ** 0.5
                if dist < 1e-6:
                    ex, ey = x, y
                else:
                    scale = r / dist
                    ex = x - dx * scale
                    ey = y - dy * scale
                p.draw_line(fitz.Point(sx, sy), fitz.Point(ex, ey), color=balloon_rgb, width=r / 10)
                handle_r = r / 10
                p.draw_oval(
                    fitz.Rect(sx - handle_r, sy - handle_r, sx + handle_r, sy + handle_r),
                    color=balloon_rgb,
                    fill=balloon_rgb,
                    width=1,
                )

            p.draw_oval(fitz.Rect(x - r, y - r, x + r, y + r), color=balloon_rgb, width=r / 10)
            if str(b.get("feasibility", "")).strip().lower() == "not feasible":
                for (x1, y1), (x2, y2) in not_feasible_arrow_segments(x, y, r):
                    p.draw_line(fitz.Point(x1, y1), fitz.Point(x2, y2), color=balloon_rgb, width=max(1, r / 10))
            text = str(b["no"])
            font_size = r
            try:
                text_width = fitz.get_text_length(text, fontsize=font_size)
            except Exception:
                text_width = font_size * 0.6 * len(text)
            tx = x - text_width / 2
            ty = y + font_size * 0.35
            p.insert_text(fitz.Point(tx, ty), text, fontsize=font_size, color=balloon_rgb)
    out.save(PDF_OUT)
    out.close()
    messagebox.showinfo("Saved", f"Ballooned drawing saved as {PDF_OUT}")
    try:
        if messagebox.askyesno("Open file", "Open the saved PDF now?"):
            os.startfile(PDF_OUT)
    except Exception:
        pass


# =====================================================
# SAVE REPORT
# =====================================================
def _save_report_impl():
    if not doc:
        messagebox.showwarning("No File", "No file to save Report")
        return

    if not os.path.isfile(TECHNICAL_FEASIBILITY_XLSX):
        messagebox.showerror(
            "Missing Template",
            "Technical Feasibility template is missing. Place "
            "TECHNICAL_FEASIBILITY_TEMPLATE.xlsx beside the app."
        )
        return

    if not os.path.isfile(TEMPLATE_XLSX):
        messagebox.showerror(
            "Missing Template",
            "First Article Report template is missing. Place "
            "FAIR_REPORT_TEMPLATE.xlsx beside the app."
        )
        return

    if not balloons:
        messagebox.showwarning("No data", "No balloons to export")
        return

    headers = normalize_headers(project_headers)
    filled_headers = [key for key in HEADER_KEYS if headers.get(key)]
    if filled_headers and len(filled_headers) < len(HEADER_KEYS):
        if not confirm_missing_headers():
            headers_popup()
            return

    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M")
    default_name = f"FAIR_Report_{timestamp}.xlsx"

    report_file = filedialog.asksaveasfilename(
        title="Save FAIR Report",
        initialfile=default_name,
        defaultextension=".xlsx",
        filetypes=[("Excel files", "*.xlsx")]
    )

    if not report_file:
        return

    # Build from the FAIR template in memory. This avoids leaving a blank
    # template at the chosen destination if any later export step fails.
    wb = load_workbook(TEMPLATE_XLSX)
    if "FAIR" not in wb.sheetnames:
        raise ValueError("The First Article template does not contain a FAIR sheet.")
    for sheet in list(wb.worksheets):
        if sheet.title != "FAIR":
            wb.remove(sheet)
    ws = wb["FAIR"]

    for key, cell in HEADER_CELL_MAP.items():
        val = headers.get(key)
        if val not in ("", None):
            ws[cell].value = val

    # The template has 36 data rows (10-45). Row 45 participates in the merged
    START_ROW = 10
    TEMPLATE_ROWS = 35
    LAST_TEMPLATE_ROW = START_ROW + TEMPLATE_ROWS - 1 
    INSERT_AT = LAST_TEMPLATE_ROW + 1                 
    template_row_idx = LAST_TEMPLATE_ROW
    footer_rows = {46: ws.row_dimensions[46].height,
                   47: ws.row_dimensions[47].height,
                   48: ws.row_dimensions[48].height}

    def copy_row_style(src_row_idx, dest_row_idx, clear_values=True):
        # Copy styles across all columns to preserve borders/alignment
        for col_idx in range(1, ws.max_column + 1):
            src_cell = ws.cell(row=src_row_idx, column=col_idx)
            dest_cell = ws.cell(row=dest_row_idx, column=col_idx)
            dest_cell._style = copy(src_cell._style)
            if clear_values:
                dest_cell.value = None
        # Copy row height to keep grid consistent
        ws.row_dimensions[dest_row_idx].height = ws.row_dimensions[src_row_idx].height

    balloon_count = len(balloons)
    extra_rows = max(0, balloon_count - TEMPLATE_ROWS)

    # Insert new rows just above the merged footer block (row 23+)
    if extra_rows > 0:
        ws.insert_rows(INSERT_AT, amount=extra_rows)

        for i in range(extra_rows):
            target_row = INSERT_AT + i
            copy_row_style(template_row_idx, target_row)

        # Re-merge the footer block (Legends/Observations/Sign-off) so it
        # stays intact after the shift, and restore footer row heights.
        footer_merges = [
            "A46:B46", "C46:M46",
            "A47:D47", "E47:H47", "I47:J47", "K47:M47",
            "A48:D48", "E48:H48", "I48:J48", "K48:M48",
        ]
        for rng in footer_merges:
            if rng in ws.merged_cells:
                ws.unmerge_cells(rng)
        for rng in footer_merges:
            min_col, min_row, max_col, max_row = range_boundaries(rng)
            ws.merge_cells(
                start_row=min_row + extra_rows,
                start_column=min_col,
                end_row=max_row + extra_rows,
                end_column=max_col,
            )
        for src_row, height in footer_rows.items():
            ws.row_dimensions[src_row + extra_rows].height = height

    # Refresh styles on all data rows (including originals) to keep borders/alignments
    style_src_row = START_ROW  # first data row has canonical formatting
    total_rows = balloon_count + 1
    for r in range(START_ROW, START_ROW + total_rows):
        copy_row_style(style_src_row, r, clear_values=False)

    def write_num(cell, val):
        cell.value = val

        if isinstance(val, float) and val.is_integer():
            cell.number_format = "0.0"
        else:
            cell.number_format = "General"

    # WRITE DATA (flows naturally)
    row = START_ROW
    for b in balloons:
        ws.cell(row=row, column=1).value = b["no"]
        _c2 = ws.cell(row=row, column=2)
        write_num(_c2, b["page"] + 1)
        ws.cell(row=row, column=3).value = b["zone"]
        ws.cell(row=row, column=4).value = b['char']
        _c5 = ws.cell(row=row, column=5)
        write_num(_c5, b["req"])
        _c6 = ws.cell(row=row, column=6)
        write_num(_c6, b["pos"])
        _c7 = ws.cell(row=row, column=7)
        write_num(_c7, b["neg"])
        val8 = "" if b["req"] in ("", None) else round(to_number_list_item(b['req']) - to_number_list_item(b['neg']), 2)
        _c8 = ws.cell(row=row, column=8)
        write_num(_c8, val8)
        val9 = "" if b["req"] in ("", None) else round(to_number_list_item(b['req']) + to_number_list_item(b['pos']), 2)
        _c9 = ws.cell(row=row, column=9)
        write_num(_c9, val9)
        ws.cell(row=row, column=10).value = b["equip"]
        row += 1

    drawing_number = headers.get("drawing_number", "")
    part_number = headers.get("part_number", "")
    if drawing_number and part_number:
        drawing_number = f"{drawing_number} / {part_number}"
    else:
        drawing_number = drawing_number or part_number
    tfr_headers = {
        "description": headers.get("part_name", ""),
        "drawing_number": drawing_number,
        "project": headers.get("fair_number", ""),
        "date": headers.get("inspection_date", ""),
        "customer": headers.get("customer_name", ""),
    }
    add_technical_feasibility_report(wb, balloons, tfr_headers)
    wb.save(report_file)
    messagebox.showinfo("Saved", f"FAIR report created:\n{report_file}")
    try:
        if messagebox.askyesno("Open file", "Open the saved report now?"):
            os.startfile(report_file)
    except Exception:
        pass


def save_report():
    """Run report export and show failures in the app instead of leaving a blank file."""
    try:
        _save_report_impl()
    except Exception as exc:
        messagebox.showerror(
            "Report export failed",
            "The report could not be completed, so no finished workbook was saved.\n\n"
            f"{type(exc).__name__}: {exc}"
        )


# =====================================================
# SAVE PROJECT (.fairy)
# =====================================================
def save_project_to_path(project_file):
    """Save project to a specific path without dialog. Returns True on success."""
    if not doc:
        return False
    
    # Build project data structure
    project_data = {
        "version": 1,
        "pdf": {
            "path": PDF_IN,
            "page_count": num_pages
        },
        "view": {
            "rotation": rotation,
            "selected_balloon_color": normalize_balloon_color(selected_balloon_color)
        },
        "headers": normalize_headers(project_headers),
        "balloons": []
    }

    # Deep copy balloons, excluding UI-only fields
    for b in balloons:
        balloon_data = {
            "page": b["page"],
            "no": b["no"],
            "x": b["x"],
            "y": b["y"],
            "r": b["r"],
            "zone": b["zone"],
            "char": b["char"],
            "req": b["req"],
            "neg": b["neg"],
            "pos": b["pos"],
            "equip": b["equip"],
            "feasibility": b.get("feasibility", ""),
            "tol_auto": b.get("tol_auto", False),
            "color": normalize_balloon_color(b.get("color"))
        }
        # Include connector data if present
        if b.get("start_x") is not None:
            balloon_data["start_x"] = b["start_x"]
        if b.get("start_y") is not None:
            balloon_data["start_y"] = b["start_y"]
        
        project_data["balloons"].append(balloon_data)

    try:
        with open(project_file, 'w') as f:
            json.dump(project_data, f, indent=2)
        
        # Track current project for session persistence and mark clean
        global current_project_path, project_dirty, headers_dirty
        current_project_path = project_file
        project_dirty = False
        headers_dirty = False

        state = {"last_project": project_file}
        save_app_state(state)

        return True
    except Exception:
        return False


def save_project():
    """Save project with dialog (Save As behavior)."""
    if not doc:
        messagebox.showwarning("No File", "No file to save project")
        return False

    if not balloons and not any(normalize_headers(project_headers).values()):
        messagebox.showwarning("No data", "No balloons to save")
        return False

    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M")
    default_name = f"FAIR_Project_{timestamp}.fairy"

    project_file = filedialog.asksaveasfilename(
        title="Save Project As",
        initialfile=default_name,
        defaultextension=".fairy",
        filetypes=[("FAIR Project files", "*.fairy"), ("All files", "*.*")]
    )

    if not project_file:
        return False
    
    if save_project_to_path(project_file):
        messagebox.showinfo("Saved", f"Project saved successfully:\n{project_file}")
        return True
    else:
        messagebox.showerror("Save Error", "Failed to save project")
        return False


# =====================================================
# LOAD PROJECT (.fairy)
# =====================================================
def load_project_from_path(project_file, show_success_msg=True, prompt_for_pdf=True):
    """Core project loading logic (no file dialog). Returns True on success, False on failure."""
    try:
        with open(project_file, 'r') as f:
            project_data = json.load(f)
    except json.JSONDecodeError:
        messagebox.showerror("Load Error", "Invalid project file: corrupted or not valid JSON")
        return False
    except Exception as e:
        messagebox.showerror("Load Error", f"Failed to load project:\n{str(e)}")
        return False

    # Validate version
    if project_data.get("version") != 1:
        messagebox.showerror("Unsupported Version", 
                            f"This project was created with version {project_data.get('version')}.\n"
                            "Only version 1 is supported.")
        return False

    # Validate required keys
    if "pdf" not in project_data or "balloons" not in project_data:
        messagebox.showerror("Invalid Project", "Project file is missing required data")
        return False

    pdf_info = project_data["pdf"]
    if "path" not in pdf_info or "page_count" not in pdf_info:
        messagebox.showerror("Invalid Project", "Project file is missing PDF information")
        return False

    # Handle PDF path
    pdf_path = pdf_info["path"]
    if not os.path.exists(pdf_path):
        if not prompt_for_pdf:
            return False
        
        response = messagebox.askokcancel(
            "PDF Not Found",
            f"Original PDF not found:\n{pdf_path}\n\nWould you like to locate it?"
        )
        if not response:
            return False
        
        pdf_path = filedialog.askopenfilename(
            title="Locate Original PDF",
            filetypes=[("PDF files", "*.pdf")]
        )
        
        if not pdf_path:
            return False

    # Close existing document if open
    global doc, PDF_IN, num_pages, current_page_index, balloons, balloon_no
    global zoom, offset_x, offset_y, page_cache, pending_start, project_dirty
    global project_headers, headers_dirty, rotation, selected_balloon_color, current_project_path

    if doc:
        doc.close()

    # Open the PDF
    try:
        doc = fitz.open(pdf_path)
        PDF_IN = pdf_path
        num_pages = len(doc)
    except Exception as e:
        messagebox.showerror("PDF Error", f"Failed to open PDF:\n{str(e)}")
        doc = None
        return False

    # Validate page count matches
    if num_pages != pdf_info["page_count"]:
        messagebox.showwarning(
            "Page Count Mismatch",
            f"Warning: PDF has {num_pages} pages but project expected {pdf_info['page_count']}"
        )

    # Load balloons
    balloons.clear()
    skipped_balloons = []

    for balloon_data in project_data["balloons"]:
        # Validate balloon has required fields
        required_fields = ["page", "no", "x", "y", "r", "zone", "char", "req", "neg", "pos", "equip"]
        if not all(field in balloon_data for field in required_fields):
            skipped_balloons.append(f"balloon {balloon_data.get('no', '?')} - missing fields")
            continue

        # Skip balloons referencing invalid pages
        if balloon_data["page"] >= num_pages or balloon_data["page"] < 0:
            skipped_balloons.append(f"balloon {balloon_data['no']} - invalid page {balloon_data['page']}")
            continue

        # Create balloon with all data
        balloon = {
            "page": balloon_data["page"],
            "no": balloon_data["no"],
            "x": balloon_data["x"],
            "y": balloon_data["y"],
            "r": balloon_data["r"],
            "zone": format_zone_label(balloon_data["zone"]),
            "char": balloon_data["char"],
            "req": balloon_data["req"],
            "neg": balloon_data["neg"],
            "pos": balloon_data["pos"],
            "equip": balloon_data["equip"],
            "feasibility": balloon_data.get("feasibility", ""),
            "tol_auto": balloon_data.get("tol_auto", False),
            "color": normalize_balloon_color(balloon_data.get("color")),
            "highlight": False,  # UI state not saved
            "start_x": balloon_data.get("start_x"),
            "start_y": balloon_data.get("start_y")
        }
        balloons.append(balloon)

    # Recalculate balloon number
    balloon_no = next_balloon_number()

    # Reset session state
    current_page_index = 0
    zoom = 1.5
    offset_x = offset_y = 0
    page_cache.clear()
    pending_start = None
    view_data = project_data.get("view", {})
    if not isinstance(view_data, dict):
        view_data = {}
    loaded_rotation = view_data.get("rotation", 0)
    try:
        loaded_rotation = int(loaded_rotation) % 360
    except Exception:
        loaded_rotation = 0
    rotation = loaded_rotation if loaded_rotation in (0, 90, 180, 270) else 0
    selected_balloon_color = normalize_balloon_color(
        view_data.get("selected_balloon_color", selected_balloon_color),
        selected_balloon_color,
    )
    project_headers = normalize_headers(project_data.get("headers", {}))

    # Sync color controls with restored project setting.
    update_color_swatch()
    update_preview(balloon_radius_slider.get())

    # Render the first page
    render(force=True)
    update_two_point_ui()

    # Remember loaded project path so Save can overwrite existing projects.
    current_project_path = project_file
    
    # Mark project as clean after successful load
    project_dirty = False
    headers_dirty = False

    # Show warnings if any balloons were skipped
    if show_success_msg:
        if skipped_balloons:
            messagebox.showwarning(
                "Load Warning",
                f"Project loaded, but {len(skipped_balloons)} balloon(s) were skipped:\n\n" +
                "\n".join(skipped_balloons[:5]) +
                (f"\n... and {len(skipped_balloons) - 5} more" if len(skipped_balloons) > 5 else "")
            )
        else:
            messagebox.showinfo("Loaded", f"Project loaded successfully:\n{len(balloons)} balloon(s) restored")
    
    return True


def load_project():
    """Open project with file dialog."""
    project_file = filedialog.askopenfilename(
        title="Open Project",
        filetypes=[("FAIR Project files", "*.fairy"), ("All files", "*.*")]
    )

    if not project_file:
        return
    
    load_project_from_path(project_file)


# =====================================================
# STATE MANAGEMENT (AppData persistence)
# =====================================================
def get_state_path():
    """Return path to app state file in AppData."""
    app_dir = os.path.join(os.environ.get("APPDATA", ""), "FAIR-y")
    os.makedirs(app_dir, exist_ok=True)
    return os.path.join(app_dir, "state.json")

def load_app_state():
    """Load app state from AppData. Returns empty dict if missing."""
    path = get_state_path()
    if not os.path.exists(path):
        return {}
    try:
        with open(path, "r") as f:
            return json.load(f)
    except Exception:
        return {}

def save_app_state(state):
    """Save app state to AppData."""
    try:
        with open(get_state_path(), "w") as f:
            json.dump(state, f, indent=2)
    except Exception:
        pass  # Silent fail - state is non-critical


def auto_restore_last_project():
    """Attempt to restore last project on startup. Fails silently."""
    state = load_app_state()
    last_project = state.get("last_project")
    
    if not last_project:
        return
    
    if not os.path.exists(last_project):
        # Silently skip - file moved/deleted
        return
    
    try:
        # Read project file to check PDF exists
        with open(last_project, 'r') as f:
            project_data = json.load(f)
        
        # Check PDF exists
        pdf_path = project_data.get("pdf", {}).get("path")
        if not pdf_path or not os.path.exists(pdf_path):
            messagebox.showinfo(
                "Session Restore",
                f"Could not restore last session:\nPDF file not found.\n\nStarting fresh.",
                parent=root
            )
            return
        
        # Use internal load logic without prompts
        load_project_from_path(last_project, show_success_msg=False, prompt_for_pdf=False)
        
    except Exception:
        # Silent fail - corrupt file or other error
        pass


#===========handles quitting of app to safely quit without losing information===========
def on_app_close():

    # Check for unsaved changes
    if not project_dirty:
        root.destroy()
        return
    
    # Ask user what to do with unsaved changes
    choice = messagebox.askyesnocancel(
        "Unsaved Changes",
        "You have unsaved changes to the project.\n\nSave before closing?"
    )
    
    if choice is True:  # Save
        # If project has a path, save silently; otherwise show Save As dialog
        if current_project_path:
            if save_project_to_path(current_project_path):
                root.destroy()
            # If save failed, don't close
        else:
            # No path yet - show Save As dialog
            if save_project():
                root.destroy()
            # If user cancelled save dialog or save failed, don't close
    elif choice is False:  # Don't Save
        root.destroy()
    # else: choice is None (Cancel) - do nothing, stay open


# =====================================================
# UI
# =====================================================
def update_two_point_ui():
    if "two_point_button" not in globals():
        return
    mode_text = "Balloon with Line" if two_point_mode else "Balloon without Line"
    two_point_button.config(
        text=mode_text,
        relief="sunken" if two_point_mode else "raised"
    )
    render_two_point_preview()


root = tk.Tk()
# Start maximized to use full screen
try:
    root.state("zoomed")  # Windows
except Exception:
    root.attributes("-zoomed", True)  # fallback
root.title("FAIR-y")
try:
    root.iconbitmap(resource_path("app-icon.ico"))
except Exception:
    pass

root.protocol("WM_DELETE_WINDOW", on_app_close)

toolbar = tk.Frame(root)
toolbar.pack(fill="x", padx=5)

#=======================================================
# UI Button Binds
#=======================================================
tk.Button(toolbar, text="Open PDF", command=open_pdf).pack(side="left")
tk.Button(toolbar, text="Open Project", command=load_project).pack(side="left", padx=(0,5))
tk.Button(toolbar, text="Prev Page", command=prev_page).pack(side="left")
tk.Button(toolbar, text="Next Page", command=next_page).pack(side="left", padx=(0,5))
tk.Button(toolbar, text="Rotate Left", command=rotate_left).pack(side="left")
tk.Button(toolbar, text="Rotate Right", command=rotate_right).pack(side="left", padx=(0,5))
tk.Button(toolbar, text="Undo balloon", command=undo).pack(side="left", padx=(0,5))
tk.Button(toolbar, text="Save PDF", command=save_pdf).pack(side="left")
tk.Button(toolbar, text="Save Report", command=save_report).pack(side="left")
tk.Button(toolbar, text="Save Project", command=save_project).pack(side="left", padx=(0,5))
tk.Button(toolbar, text="Headers", command=headers_popup).pack(side="left", padx=(0,5))
tk.Button(toolbar, text="Help", command=show_shortcuts).pack(side="left")

def render_two_point_preview():
    if "two_point_preview" not in globals():
        return
    c = two_point_preview
    c.delete("all")
    w = int(c.cget("width"))
    h = int(c.cget("height"))
    padding = 6
    r = 9
    cx = w - padding - r
    cy = h // 2
    outline = normalize_balloon_color(selected_balloon_color)
    if two_point_mode:
        sx = padding + 4
        sy = cy
        # project line to circle edge
        dx = cx - sx
        dy = cy - sy
        dist = (dx * dx + dy * dy) ** 0.5 or 1
        ex = cx - dx * (r / dist)
        ey = cy - dy * (r / dist)
        c.create_line(sx, sy, ex, ey, fill=outline, width=2)
        c.create_oval(sx-3, sy-3, sx+3, sy+3, outline=outline, fill=outline, width=1)
    c.create_oval(cx-r, cy-r, cx+r, cy+r, outline=outline, width=2)


def update_color_swatch():
    if "color_swatch" not in globals():
        return
    color_swatch.configure(bg=normalize_balloon_color(selected_balloon_color))


def pick_balloon_color():
    global selected_balloon_color, project_dirty
    _, chosen_hex = colorchooser.askcolor(
        color=normalize_balloon_color(selected_balloon_color),
        title="Select Balloon Color"
    )
    if not chosen_hex:
        return
    new_color = normalize_balloon_color(chosen_hex, selected_balloon_color)
    if new_color == selected_balloon_color:
        return
    selected_balloon_color = new_color
    project_dirty = True
    update_color_swatch()
    update_preview(balloon_radius_slider.get())
    render_two_point_preview()
    if doc:
        render_overlays()

#=======================================================
# Keyboard Button Binds
#=======================================================
root.bind("<Control-O>", lambda e: open_pdf())
root.bind("<Control-o>", lambda e: open_pdf())
root.bind("<Control-P>", lambda e: load_project())
root.bind("<Control-p>", lambda e: load_project())
root.bind("<Control-H>", lambda e: headers_popup())
root.bind("<Control-h>", lambda e: headers_popup())
root.bind("<Shift-C>", lambda e: pick_balloon_color())
root.bind("<Shift-c>", lambda e: pick_balloon_color())
root.bind("<Control-Shift-P>", lambda e: save_project())
root.bind("<Control-Shift-p>", lambda e: save_project())
root.bind("<Control-S>", lambda e: save_pdf())
root.bind("<Control-s>", lambda e: save_pdf())
root.bind("<Control-Shift-S>", lambda e: save_report())
root.bind("<Right>", lambda e: next_page())
root.bind("<Left>", lambda e: prev_page())
root.bind("<Control-Z>", lambda e: undo())
root.bind("<Control-z>", lambda e: undo())
root.bind("<Control-/>", lambda e: show_shortcuts())
root.bind("<Control-plus>", zoom_in_key)
root.bind("<Control-KP_Add>", zoom_in_key)
root.bind("<Control-equal>", zoom_in_key)  # Ctrl+= for + on many keyboards
root.bind("<Control-minus>", zoom_out_key)
root.bind("<Control-KP_Subtract>", zoom_out_key)
root.bind("<Shift-Left>",lambda e:  rotate_left())
root.bind("<Shift-Right>",lambda e: rotate_right())
root.bind("<Shift-Up>", radius_increase)
root.bind("<Shift-Down>", radius_decrease)
root.bind("<Control-Q>", lambda e: on_app_close())
root.bind("<Control-q>", lambda e: on_app_close())
root.bind("<Control-T>", lambda e: toggle_two_point_mode())
root.bind("<Control-t>", lambda e: toggle_two_point_mode())

#=========================zoom slider===============================
def set_zoom_from_slider(val):
    """Set absolute zoom from the slider (%), updating label and render."""
    global zoom
    try:
        target = float(val) / 100.0
    except Exception:
        return
    target = max(0.5, min(10.0, target))
    if zoom_slider_updating:
        return
    apply_zoom(target / zoom)
    update_zoom_ui(target)

def update_zoom_ui(current_zoom):
    """Keep zoom slider/label in sync after any zoom change (keys/mouse/slider)."""
    pct = int(current_zoom * 100)
    if 'zoom_slider' in globals():
        global zoom_slider_updating
        zoom_slider_updating = True
        try:
            zoom_slider.set(pct)
        finally:
            zoom_slider_updating = False

zoom_slider_updating = False

zoom_slider = tk.Scale(
    toolbar,
    from_=50,
    to=1000,
    orient="horizontal",
    label="Zoom %",
    command=set_zoom_from_slider
)
zoom_slider.set(int(zoom * 100))
zoom_slider.pack(padx=5, side="right")
update_zoom_ui(zoom)

balloon_radius_slider = tk.Scale(toolbar, from_=3, to=25, orient="horizontal", label="Balloon Size")
balloon_radius_slider.set(6)
balloon_radius_slider.pack(side="right")

preview_canvas = tk.Canvas(toolbar, width=50, height=50, bg="#ababab")
preview_canvas.pack(side="right", padx=5)

def update_preview(val):
    preview_canvas.delete("all")
    r = int(val) * zoom
    preview_canvas.create_oval(
        25-r,
        25-r,
        25+r,
        25+r,
        outline=normalize_balloon_color(selected_balloon_color),
        width=2
    )

balloon_radius_slider.config(command=update_preview)
update_preview(balloon_radius_slider.get())

#===========================two-point-mode====================================
two_point_button = tk.Button(toolbar, text="Balloon without line", width= 16, command=toggle_two_point_mode)
two_point_button.pack(side="right", padx=(8, 0))
two_point_preview = tk.Canvas(toolbar, width=50, height=50, bg="#ababab", highlightthickness=0)
two_point_preview.pack(side="right", padx=(6, 0))
update_two_point_ui()

color_pick_button = tk.Button(toolbar, text="Pick Balloon Color",width=16, command=pick_balloon_color)
color_pick_button.pack(side="right", padx=(8, 0))
color_swatch = tk.Canvas(toolbar, width=50, height=50, highlightthickness=0)
color_swatch.pack(side="right", padx=(4, 0))
update_color_swatch()

# Splitter so the list can be resized by the user
paned = tk.PanedWindow(root, orient="vertical")
paned.pack(fill="both", expand=True)

balloon_listbox = tk.Listbox(
    paned,
    font=("Consolas", 10),
    selectmode="browse",
    exportselection=False
)

balloon_listbox.bind("<Double-Button-1>", on_balloon_edit_mouse)
balloon_listbox.bind("<Return>", on_balloon_edit_key)
balloon_listbox.bind("<Delete>", on_balloon_delete_key)

paned.add(balloon_listbox, minsize=120)

# Give initial focus so arrow keys work without first click
root.after(50, balloon_listbox.focus_set)


canvas = tk.Canvas(paned, bg="gray")
paned.add(canvas, minsize=200)

canvas.bind("<Button-3>", add_balloon)
canvas.bind("<Button-1>", start_pan)
canvas.bind("<B1-Motion>", do_pan)
canvas.bind("<ButtonRelease-1>", end_pan)
canvas.bind("<MouseWheel>", zoom_canvas)

# Auto-restore last session
root.after(100, auto_restore_last_project)

render()
root.mainloop()
if doc:
    doc.close()
