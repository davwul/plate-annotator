"""96-well plate annotator with up to three Conditions.

Run:  plate-annotator          (after installing, see README.md)
      or, from a checkout:  uv run plate-annotator

How it works
- Name up to three conditions in the cards on the left (e.g. Sample, Antigen concentration, Serum dilution).
- Add values under each condition (e.g. Donor A, 0,5, 1:50).
- Click a value row to arm it. You can arm one value per condition at the same time.
- Click or drag across wells to paint the armed values onto them.
- Shift+drag paints a box. Shift+click paints a box from the last clicked well to this one.
- Painting a well that already has all armed values removes them again (toggle).
- Hover over a well to see its annotations in the panel next to the plate.
- Alt+Z undo, Shift+Alt+Z redo (last 50 steps). Edit > Undo History jumps to any step.
- File > Export to Excel (Alt+S) downloads one file with all plates: List, Plates Combined, Plates Split.
- File > New plate (Alt+N) opens another plate in its own tab; close one with its tab's x (Alt+W).
- Use the arrow on a condition card to collapse it to just its header, or expand it again.
- Click a condition card to make it active: the plate shows that condition's colours.
  Click its 'Condition N' badge again to deactivate (plate shows grey = annotated).
- Hover a condition header or a value to preview it on the plate.
- Right-click or Alt+click (drag) erases wells; right-click a row/column label erases the line.
- Drag the handle next to a value to reorder values.
- Help > Shortcuts lists everything.
- Moving the mouse off the plate (or clicking outside it) disarms all values.
- Font: Commit Mono, loaded from a 'fonts' folder next to this file (download from commitmono.com).
- Values can be calculations: type 5+5 and press Enter to get 10 (also 0,5*3, 2^3, (1+2)/4).
"""
import ast
import operator
import re
from dataclasses import dataclass, field
from itertools import count

from pathlib import Path

from nicegui import app, ui

ROWS = 'ABCDEFGH'
COLS = range(1, 13)
WELLS = [f'{r}{c}' for r in ROWS for c in COLS]
N_CONDITIONS = 3
PLACEHOLDERS = ['e.g. Sample', '', '']   # example text shown in an empty condition name

# Okabe-Ito main colours, one per condition: orange, sky blue, bluish green.
BASE_COLOURS = ['#E69F00', '#56B4E9', '#009E73']

# Light -> dark ramps. Up to 4 values use the short ramp (one hue);
# 5+ values use the long ramp, which continues into a second hue.
SHORT_RAMPS = [
    ['#FCE3A6', '#F5C24A', '#E69F00', '#C47A00', '#9A5B00'],             # orange -> dark orange
    ['#CDE9F8', '#8DCDF1', '#56B4E9', '#1F6FA8', '#1B3A6B'],             # sky blue -> midnight
    ['#C2EDDF', '#6FD1AF', '#009E73', '#007456', '#004D3A'],             # green -> dark green
]
LONG_RAMPS = [
    ['#FCE3A6', '#F5C24A', '#E69F00', '#D98200', '#D55E00', '#C0392B', '#8E1B1B'],   # ... -> red
    ['#CDE9F8', '#8DCDF1', '#56B4E9', '#1F6FA8', '#1B3A6B', '#4B2C83', '#6B2D8C'],   # ... -> purple
    ['#C2EDDF', '#6FD1AF', '#009E73', '#007A5C', '#005C45', '#00402F', '#002A1F'],   # ... -> deep green
]
LIGHT_TINTS = ['#FDF3DC', '#E8F4FC', '#E0F5EE']   # background of an armed value row

WELL_BASE = ('w-8 h-8 rounded-full border cursor-pointer transition hover:scale-110 '
             'flex items-center justify-center overflow-hidden ')
WELL_TEXT = 'text-[7px] leading-none text-center font-medium break-all px-0.5 pointer-events-none'
MINI_BASE = 'w-4 h-4 rounded-full border flex items-center justify-center overflow-hidden'
MINI_TEXT = 'text-[4px] leading-none text-center font-medium break-all pointer-events-none'
WELL_RING = 'ring-2 ring-offset-1 ring-slate-800'   # well already has the armed value(s)
WELL_BOX = 'outline outline-2 outline-offset-2 outline-dashed outline-slate-600'  # Shift+drag preview
EMPTY_STYLE = 'background-color: #ffffff; border-color: #94a3b8'
ANNOTATED_STYLE = 'background-color: #cbd5e1; border-color: #64748b'
FADED_STYLE = 'background-color: #ffffff; border-color: #cbd5e1; opacity: 0.35'


# ---------------------------------------------------------------- value calculator
_OPS = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul,
        ast.Div: operator.truediv, ast.Pow: operator.pow}


def _evaluate(node: ast.AST) -> float:
    if isinstance(node, ast.Constant) and isinstance(node.value, (int, float)):
        return node.value
    if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.USub, ast.UAdd)):
        value = _evaluate(node.operand)
        return -value if isinstance(node.op, ast.USub) else value
    if isinstance(node, ast.BinOp) and type(node.op) in _OPS:
        left, right = _evaluate(node.left), _evaluate(node.right)
        if isinstance(node.op, ast.Pow) and abs(right) > 100:
            raise ValueError('exponent too large')
        return _OPS[type(node.op)](left, right)
    raise ValueError('not allowed')


def calculate(text: str) -> str | None:
    """'5+5' -> '10', '0,5*3' -> '1,5', '2^3' -> '8'. Returns None if `text` is not a calculation.

    Only plain arithmetic is evaluated (numbers, + - * / ^ and brackets), so values such as
    'Donor A' or '1:50' are never touched. A decimal comma in the input gives a comma in the result.
    """
    t = text.strip()
    if not re.fullmatch(r'[\d\s.,+\-*/^()]+', t) or not re.search(r'[\d)]\s*[-+*/^]\s*[\d(.,]', t):
        return None
    try:
        result = _evaluate(ast.parse(t.replace(',', '.').replace('^', '**'), mode='eval').body)
    except (SyntaxError, ValueError, ZeroDivisionError, OverflowError):
        return None
    out = f'{result:.10g}'
    return out.replace('.', ',') if ',' in t else out


def text_colour(hex_colour: str) -> str:
    """Black or white text, whichever reads better on the given background."""
    r, g, b = (int(hex_colour[k:k + 2], 16) for k in (1, 3, 5))
    return '#0f172a' if 0.299 * r + 0.587 * g + 0.114 * b > 150 else '#ffffff'


def shade(cond_index: int, position: int, n_values: int) -> str:
    """Colour for the value at `position` among `n_values` values of a condition."""
    if n_values <= 1:
        return BASE_COLOURS[cond_index]
    ramp = (SHORT_RAMPS if n_values <= 4 else LONG_RAMPS)[cond_index]
    return ramp[round(position * (len(ramp) - 1) / (n_values - 1))]   # spread over the whole ramp

_next_id = count(1)


# ---------------------------------------------------------------- Excel export
GREY_FILL = 'F2F2F2'


def _cell_value(text: str):
    """Plain numbers ('5', '0,5', '-2.5') become real numbers; everything else stays text.

    Writing '1:50' as text stops Excel from turning it into a time.
    """
    t = text.strip()
    if re.fullmatch(r'-?\d+([.,]\d+)?', t):
        number = float(t.replace(',', '.'))
        return int(number) if number.is_integer() and not re.search(r'[.,]', t) else number
    return text


def _used_conditions(plates: list[dict]) -> list[int]:
    """Conditions that have a name or values on any plate (unused ones are left out)."""
    return [i for i in range(N_CONDITIONS)
            if any(p['conditions'][i][0].strip() or p['conditions'][i][1] for p in plates)]


def build_workbook(plates: list[dict]) -> bytes:
    """Build the Excel file: sheets 'List', 'Plates Combined' and 'Plates Split' for all plates."""
    from io import BytesIO

    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    bold = Font(bold=True)
    centre = Alignment(horizontal='center', vertical='center')
    centre_wrap = Alignment(horizontal='center', vertical='center', wrap_text=True)
    thin, medium = Side(style='thin'), Side(style='medium')

    def fill(hex_colour: str) -> PatternFill:
        return PatternFill('solid', fgColor=hex_colour.lstrip('#').upper())

    def frame(ws, top: int, left: int, bottom: int, right: int) -> None:
        """Thin borders inside the block, medium around it (like the example file)."""
        for r in range(top, bottom + 1):
            for c in range(left, right + 1):
                ws.cell(r, c).border = Border(
                    left=medium if c == left else thin, right=medium if c == right else thin,
                    top=medium if r == top else thin, bottom=medium if r == bottom else thin)

    def value_text(plate: dict, i: int, well: str) -> str:
        vid = plate['annotations'][well][i]
        return plate['conditions'][i][1].get(vid, '') if vid is not None else ''

    used = _used_conditions(plates)
    # Columns are always 'Condition 1/2/3' so plates that name a condition differently
    # (e.g. 'Antigen (ug/mL)' vs 'Concentration') still line up in one column.
    titles = {i: f'Condition {i + 1}' for i in used}
    wb = Workbook()

    # ---- Sheet 1: List (one row per well, column by column: A01, B01, ... H12)
    ws = wb.active
    ws.title = 'List'
    headers = ['Plate', 'Position'] + [titles[i] for i in used]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.font, cell.alignment = bold, centre
    r = 2
    for plate in plates:
        for col in COLS:
            for row in ROWS:
                well = f'{row}{col}'
                ws.cell(r, 1, plate['name'])
                ws.cell(r, 2, f'{row}{col:02d}')
                for k, i in enumerate(used, 3):
                    text = value_text(plate, i, well)
                    ws.cell(r, k, _cell_value(text) if text else None)
                for c in range(1, len(headers) + 1):
                    ws.cell(r, c).alignment = centre
                r += 1
    for c, h in enumerate(headers, 1):
        longest = max([len(h)] + [len(str(ws.cell(rr, c).value or '')) for rr in range(2, r)])
        ws.column_dimensions[get_column_letter(c)].width = max(12, longest * 1.15 + 3)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = f'A1:{get_column_letter(len(headers))}{r - 1}'

    # ---- Sheet 2: Plates Combined (all conditions in each well, one per line)
    ws = wb.create_sheet('Plates Combined')
    ws.sheet_view.zoomScale = 85
    lines = max(1, len(used))
    longest = 0
    top = 2
    for plate in plates:
        ws.cell(top, 2, plate['name']).font = bold
        header_row, first = top + 1, top + 2
        for c in COLS:
            ws.cell(header_row, 2 + c, c)
        for k, row in enumerate(ROWS):
            ws.cell(first + k, 2, row)
            for c in COLS:
                parts = [value_text(plate, i, f'{row}{c}') for i in used]
                longest = max([longest] + [len(p) for p in parts])
                text = '\n'.join(parts) if any(parts) else None
                ws.cell(first + k, 2 + c, text).alignment = centre_wrap
            ws.row_dimensions[first + k].height = max(15, 14.4 * lines)
        for rr in range(header_row, first + 8):
            for cc in range(2, 15):
                cell = ws.cell(rr, cc)
                cell.fill = fill(GREY_FILL)
                if rr == header_row or cc == 2:
                    cell.font, cell.alignment = bold, centre
        frame(ws, header_row, 2, first + 7, 14)
        top = first + 8 + 2          # two empty rows between plates
    width = max(14, longest * 1.1 + 3)
    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 6
    for c in COLS:
        ws.column_dimensions[get_column_letter(2 + c)].width = width

    # ---- Sheet 3: Plates Split (one coloured plate per condition, legend in column P)
    ws = wb.create_sheet('Plates Split')
    legend_col = 16
    legend_width = 12
    top = 2
    for plate in plates:
        ws.cell(top, 2, plate['name']).font = bold
        block = top + 1
        for i in used:
            name, values = plate['conditions'][i]
            ids = list(values)
            colour = {vid: shade(i, k, len(ids)) for k, vid in enumerate(ids)}
            header_row, first = block, block + 1
            for c in COLS:
                cell = ws.cell(header_row, 2 + c, c)
                cell.font, cell.alignment = bold, centre
            legend = ws.cell(header_row, legend_col, name.strip() or titles[i])
            legend.font, legend.alignment = bold, centre
            legend_width = max(legend_width, len(legend.value) * 1.1 + 3)
            for k, row in enumerate(ROWS):
                head = ws.cell(first + k, 2, row)
                head.font, head.alignment = bold, centre
                for c in COLS:
                    vid = plate['annotations'][f'{row}{c}'][i]
                    cell = ws.cell(first + k, 2 + c)
                    cell.alignment = centre
                    if vid is not None:
                        cell.fill = fill(colour[vid])
            frame(ws, first, 3, first + 7, 14)
            for k, vid in enumerate(ids):     # legend: one coloured row per value
                text = values[vid]
                cell = ws.cell(first + k, legend_col, _cell_value(text) if text else '(empty)')
                cell.fill, cell.alignment = fill(colour[vid]), centre
                cell.font = Font(color='FFFFFF' if text_colour(colour[vid]) == '#ffffff' else '000000')
                cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
                legend_width = max(legend_width, len(text) * 1.1 + 3)
            block = first + 8 + 2             # two empty rows between condition plates
        top = block + 1                       # one more empty row before the next plate
    ws.column_dimensions['A'].width = 4
    ws.column_dimensions['B'].width = 6
    ws.column_dimensions[get_column_letter(legend_col)].width = legend_width

    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


@dataclass
class Condition:
    name: str = ''
    values: dict[int, str] = field(default_factory=dict)  # value id -> text
    armed: int | None = None                               # armed value id
    expanded: bool = False                                 # card shows mini plate and values


def plate_editor(default_name: str, on_rename, initial: dict | None = None) -> dict:
    """Build one complete plate layouter. Returns its actions (undo, export, ...).

    `initial` (from another editor's export) pre-fills the plate, used by Duplicate Plate.
    """
    conditions = [Condition() for _ in range(N_CONDITIONS)]
    # well -> one value id (or None) per condition
    annotations: dict[str, list[int | None]] = {w: [None] * N_CONDITIONS for w in WELLS}
    if initial:
        default_name = initial['name']
        for cond, (name, values) in zip(conditions, initial['conditions']):
            cond.name, cond.values = name, dict(values)
        for w, a in initial['annotations'].items():
            annotations[w] = a[:]
    count_labels: dict[tuple[int, int], ui.label] = {}   # (condition, value id) -> "12 wells"
    total_labels: dict[int, ui.label] = {}
    cells: dict[str, ui.element] = {}
    mini_cells: dict[tuple[int, str], ui.element] = {}   # (condition index, well) -> mini plate dot
    mini_labels: dict[tuple[int, str], ui.label] = {}
    well_labels: dict[str, ui.label] = {}               # value text shown inside each top-plate well
    plate_info = {'name': default_name}
    # Undo history (like Blender's): a list of (label, state) and a pointer to the current state.
    history: list[tuple[str, dict[str, list]]] = []
    pos = {'i': 0}
    stroke: dict = {'before': None, 'what': ''}
    hovered = {'well': None}                            # well shown in the info panel
    # Painting state. 'box' = Shift was held on press; 'anchor'/'corner' span the box.
    drag = {'active': False, 'adding': True, 'box': False, 'anchor': None, 'corner': None}
    last = {'well': None, 'adding': True}   # last plain click, used by Shift+click
    box_preview: set[str] = set()
    focus = {'value_id': None, 'name': None}  # newly added value whose input should get focus
    # What the plate is previewing while hovering the panel:
    # None, ('condition', i) or ('value', i, value_id)
    preview: dict = {'what': None}
    active: dict = {'i': None}          # index of the condition shown on the plate, or None
    cards: list[ui.card] = []

    # ------------------------------------------------------------ helpers
    def cond_label(i: int) -> str:
        return conditions[i].name.strip() or f'Condition {i + 1}'

    def armed_values() -> list[tuple[int, int]]:
        return [(i, c.armed) for i, c in enumerate(conditions) if c.armed is not None]

    def matches_armed(well: str) -> bool:
        armed = armed_values()
        return bool(armed) and all(annotations[well][i] == v for i, v in armed)

    def value_colour(i: int, vid: int) -> str:
        ids = list(conditions[i].values)
        return shade(i, ids.index(vid), len(ids))

    def coloured(i: int, vid: int) -> str:
        c = value_colour(i, vid)
        return f'background-color: {c}; border-color: {BASE_COLOURS[i]}; color: {text_colour(c)}'

    def value_text(i: int, vid: int | None) -> str:
        return conditions[i].values.get(vid, '') if vid is not None else ''

    def set_text(label: ui.label, text: str) -> None:
        if label.text != text:   # only send changes to the browser
            label.text = text

    def restyle(well: str) -> None:
        what = preview['what']
        ann = annotations[well]
        text = ''
        if what and what[0] == 'condition':
            i = what[1]
            style = coloured(i, ann[i]) if ann[i] is not None else FADED_STYLE
            text = value_text(i, ann[i])
        elif what and what[0] == 'value':
            _, i, vid = what
            style = coloured(i, vid) if ann[i] == vid else FADED_STYLE
            text = value_text(i, vid) if ann[i] == vid else ''
        elif active['i'] is not None:     # active condition decides the colours and text
            i = active['i']
            style = coloured(i, ann[i]) if ann[i] is not None else EMPTY_STYLE
            text = value_text(i, ann[i])
        elif any(v is not None for v in ann):  # no active condition: plain grey
            style = ANNOTATED_STYLE
        else:
            style = EMPTY_STYLE
        ring = WELL_RING if (what is None and matches_armed(well)) else ''
        box = WELL_BOX if well in box_preview else ''
        cells[well].classes(replace=f'{WELL_BASE} {ring} {box}').style(replace=style)
        set_text(well_labels[well], text)

    def mini_style(i: int, well: str) -> str:
        vid = annotations[well][i]
        return coloured(i, vid) if vid is not None else 'background-color: #ffffff; border-color: #cbd5e1'

    def restyle_minis(well: str) -> None:
        for i in range(N_CONDITIONS):
            if (i, well) in mini_cells:
                mini_cells[(i, well)].style(replace=mini_style(i, well))
                set_text(mini_labels[(i, well)], value_text(i, annotations[well][i]))

    def hover(well: str | None) -> None:
        if hovered['well'] != well:
            hovered['well'] = well
            info_panel.refresh()

    def style_cards() -> None:
        for i, card in enumerate(cards):
            if i == active['i']:
                card.style(replace=f'box-shadow: 0 0 0 3px {BASE_COLOURS[i]}, 0 4px 12px rgba(0,0,0,.15)')
            else:
                card.style(replace='')

    def expand_only(i: int) -> bool:
        """Accordion: expand card i, collapse the others. Returns True if anything changed."""
        changed = False
        for k, c in enumerate(conditions):
            if c.expanded != (k == i):
                c.expanded = k == i
                changed = True
        return changed

    def activate(i: int, clicked_tag: str = '') -> None:
        """Clicking a card: show it on the plate and expand it (collapsing the others)."""
        was_active = active['i'] == i
        active['i'] = i
        if expand_only(i):
            if clicked_tag == 'INPUT':        # clicked the name field: keep the cursor there
                focus['name'] = i
            condition_panel.refresh()
            refresh_plate()
        elif not was_active:
            style_cards()
            refresh_plate()

    def toggle_active(i: int) -> None:
        active['i'] = None if active['i'] == i else i
        style_cards()
        refresh_plate()

    def set_preview(what) -> None:
        preview['what'] = what
        for w in WELLS:
            restyle(w)

    def refresh_plate() -> None:
        for w in WELLS:
            restyle(w)
            restyle_minis(w)
        info_panel.refresh()
        update_counts()
        armed = armed_values()
        painting.text = ('Painting: ' + ' · '.join(
            f'{cond_label(i)} = {conditions[i].values[v] or "(empty)"}' for i, v in armed)
            if armed else 'Click a value on the left to start painting.')
        showing.text = (f'Showing: Condition {active["i"] + 1}  (click its "Condition" badge to show all)'
                        if active['i'] is not None else 'Showing: all conditions (grey = annotated)')

    # ------------------------------------------------------------ well counts
    def count_text(n: int) -> str:
        return f'{n} well' if n == 1 else f'{n} wells'

    def value_counts(i: int) -> dict[int, int]:
        counts = {vid: 0 for vid in conditions[i].values}
        for w in WELLS:
            vid = annotations[w][i]
            if vid in counts:
                counts[vid] += 1
        return counts

    def update_counts() -> None:
        for i in range(N_CONDITIONS):
            counts = value_counts(i)
            for vid, n in counts.items():
                if (i, vid) in count_labels:
                    set_text(count_labels[(i, vid)], count_text(n))
            if i in total_labels:
                set_text(total_labels[i], f'{sum(counts.values())} of 96 wells annotated')

    # ------------------------------------------------------------ painting
    def paint(well: str) -> None:
        for i, vid in armed_values():
            if drag['adding']:
                annotations[well][i] = vid
            elif annotations[well][i] == vid:
                annotations[well][i] = None
        restyle(well)
        restyle_minis(well)
        update_counts()
        if well == hovered['well']:
            info_panel.refresh()

    def clear_plate() -> None:
        begin_change()
        for w in WELLS:
            annotations[w] = [None] * N_CONDITIONS
        end_change('Clear plate', where='all wells')
        refresh_plate()

    def paint_line(wells: list[str], where: str) -> None:
        """Click on a row letter or column number: paint (or erase) the whole line."""
        if not armed_values():
            ui.notify('Click a condition value on the left first.')
            return
        begin_change()
        drag['adding'] = not all(matches_armed(w) for w in wells)   # same toggle rule as wells
        for w in wells:
            paint(w)
        end_change(where=where)

    def box_wells(a: str, b: str) -> list[str]:
        r1, r2 = sorted((ROWS.index(a[0]), ROWS.index(b[0])))
        c1, c2 = sorted((int(a[1:]), int(b[1:])))
        return [f'{ROWS[r]}{c}' for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]

    def show_box(wells: set[str]) -> None:
        changed = box_preview ^ wells
        box_preview.clear()
        box_preview.update(wells)
        for w in changed:
            restyle(w)

    # ------------------------------------------------------------ undo (Alt+Z)
    def snapshot() -> dict[str, list]:
        return {w: a[:] for w, a in annotations.items()}

    def begin_change() -> None:
        stroke['before'] = snapshot()
        stroke['what'] = ', '.join(f'{cond_label(i)} = {conditions[i].values[v] or "(empty)"}'
                                   for i, v in armed_values())

    def end_change(label: str | None = None, where: str | None = None) -> None:
        before, stroke['before'] = stroke['before'], None
        if before is None or before == annotations:
            return
        changed = [w for w in WELLS if before[w] != annotations[w]]
        if label is None:
            label = f'{"Paint" if drag["adding"] else "Erase"} {stroke["what"]}'
        if where:
            label += f'  ({where})'
        else:
            label += f'  ({", ".join(changed)})' if len(changed) <= 3 else f'  ({len(changed)} wells)'
        del history[pos['i'] + 1:]            # a new change drops the redo branch
        history.append((label, snapshot()))
        if len(history) > 51:                 # keep the last 50 steps
            history.pop(0)
        pos['i'] = len(history) - 1

    def goto(k: int) -> None:
        if 0 <= k < len(history) and k != pos['i']:
            pos['i'] = k
            for w, a in history[k][1].items():
                annotations[w] = a[:]
            refresh_plate()

    def undo() -> None:
        if pos['i'] == 0:
            ui.notify('Nothing to undo')
        else:
            goto(pos['i'] - 1)

    def redo() -> None:
        if pos['i'] == len(history) - 1:
            ui.notify('Nothing to redo')
        else:
            goto(pos['i'] + 1)

    def erase(well: str) -> None:
        """Empty a well completely (all conditions)."""
        if any(v is not None for v in annotations[well]):
            annotations[well] = [None] * N_CONDITIONS
            restyle(well)
            restyle_minis(well)
            update_counts()
            if well == hovered['well']:
                info_panel.refresh()

    def erase_line(wells: list[str], where: str) -> None:
        begin_change()
        for w in wells:
            erase(w)
        end_change('Erase', where=where)

    def press(well: str, e) -> None:
        if e.args.get('button') == 2 or e.args.get('altKey'):
            # Right-click or Alt+click (and drag): eraser, no armed value needed
            begin_change()
            drag.update(active=True, box=False, erase=True)
            erase(well)
            return
        if e.args.get('button', 0) != 0:
            return
        if not armed_values():
            ui.notify('Click a condition value on the left first.')
            return
        begin_change()
        if e.args.get('shiftKey'):
            # Box mode: painted on release. Default box = last clicked well -> this well.
            anchor = last['well'] or well
            adding = last['adding'] if last['well'] else not matches_armed(well)
            drag.update(active=True, box=True, anchor=anchor, corner=None, adding=adding,
                        start=well)
            show_box(set(box_wells(anchor, well)))
        else:
            drag.update(active=True, box=False, adding=not matches_armed(well))
            last.update(well=well, adding=drag['adding'])
            paint(well)

    def enter(well: str, e) -> None:
        hover(well)
        if not drag['active']:
            return
        if drag.get('erase'):
            if e.args['buttons'] & 3:                         # left or right button held
                erase(well)
            return
        if not e.args['buttons'] & 1:                         # left mouse button held
            return
        if drag['box']:
            # Mouse moved while Shift-pressing: this is a Shift+drag from the start well.
            if drag['corner'] is None:
                drag['adding'] = not matches_armed(drag['start'])
            drag['corner'] = well
            show_box(set(box_wells(drag['start'], well)))
        else:
            paint(well)

    def release() -> None:
        if drag['active'] and drag['box']:
            for w in list(box_preview):
                paint(w)
            show_box(set())
            if drag['corner'] is not None:   # Shift+drag: remember the start as last click
                last.update(well=drag['start'], adding=drag['adding'])
        label = 'Erase' if drag.get('erase') else None
        drag.update(active=False, box=False, erase=False)
        end_change(label)

    def cancel() -> None:
        show_box(set())
        label = 'Erase' if drag.get('erase') else None
        drag.update(active=False, box=False, erase=False)
        end_change(label)
        hover(None)

    # ------------------------------------------------------------ info panel
    @ui.refreshable
    def info_panel() -> None:
        well = hovered['well']
        with ui.card().classes('w-72 min-h-[330px] gap-4 p-6'):
            if well is None:
                ui.label('Hover over a well to see its conditions.').classes('text-slate-400')
                return
            ui.label(well).classes('text-5xl font-bold font-mono text-slate-800')
            for i, vid in enumerate(annotations[well]):
                name = conditions[i].name.strip()
                with ui.column().classes('gap-0.5 w-full'):
                    ui.label(f'Condition {i + 1}' + (f' · {name}' if name else '')) \
                        .classes('text-sm font-semibold') \
                        .style(f'color: {BASE_COLOURS[i]}')
                    with ui.row().classes('items-center gap-2'):
                        if vid is None:
                            ui.label('—').classes('text-lg text-slate-400')
                        else:
                            ui.element('div').classes('w-4 h-4 rounded-full border shrink-0') \
                                .style(coloured(i, vid))
                            ui.label(conditions[i].values[vid] or '(empty)').classes('text-lg')

    # ------------------------------------------------------------ condition editing
    def set_name(cond: Condition, name: str) -> None:
        cond.name = name
        refresh_plate()

    def calculate_value(cond: Condition, vid: int, value_input: ui.input | None = None) -> None:
        """If the value is a calculation (e.g. 5+5), replace it with the result."""
        result = calculate(cond.values.get(vid, ''))
        if result is not None:
            cond.values[vid] = result
            if value_input is not None:
                value_input.value = result   # also triggers set_value_text
            else:
                refresh_plate()

    def set_value_text(cond: Condition, vid: int, text: str) -> None:
        cond.values[vid] = text   # wells store the id, so they follow renames
        refresh_plate()

    def add_value(cond: Condition) -> None:
        vid = next(_next_id)
        cond.values[vid] = ''
        focus['value_id'] = vid
        condition_panel.refresh()

    def delete_value(cond: Condition, vid: int) -> None:
        i = conditions.index(cond)
        del cond.values[vid]
        preview['what'] = None
        if cond.armed == vid:
            cond.armed = None
        for snap in [annotations, *(state for _, state in history)]:   # value no longer exists
            for w in WELLS:
                if snap[w][i] == vid:
                    snap[w][i] = None
        condition_panel.refresh()
        refresh_plate()

    dragged = {'cond': None, 'vid': None}   # value being dragged by its handle

    def start_value_drag(cond: Condition, vid: int) -> None:
        dragged.update(cond=cond, vid=vid)

    def drop_value(cond: Condition, target: int) -> None:
        """Move the dragged value to the target's place (same condition only)."""
        vid = dragged['vid']
        if dragged['cond'] is not cond or vid is None or vid == target:
            return
        ids = list(cond.values)
        moving_down = ids.index(vid) < ids.index(target)
        ids.remove(vid)
        ids.insert(ids.index(target) + (1 if moving_down else 0), vid)
        cond.values = {k: cond.values[k] for k in ids}   # order decides the colour shades
        dragged.update(cond=None, vid=None)
        condition_panel.refresh()
        refresh_plate()

    def arm(cond: Condition, vid: int) -> None:
        active['i'] = conditions.index(cond)
        if cond.armed != vid:
            cond.armed = vid
            condition_panel.refresh()
        else:
            style_cards()
        refresh_plate()

    def toggle_arm(cond: Condition, vid: int) -> None:
        active['i'] = conditions.index(cond)
        cond.armed = None if cond.armed == vid else vid
        condition_panel.refresh()
        refresh_plate()

    def reset_selection() -> None:
        """Disarm all values and forget the Shift+click anchor."""
        last.update(well=None)
        if armed_values():
            for c in conditions:
                c.armed = None
            condition_panel.refresh()
            refresh_plate()

    def toggle_expanded(cond: Condition) -> None:
        if cond.expanded:
            cond.expanded = False
        else:
            expand_only(conditions.index(cond))
        condition_panel.refresh()
        refresh_plate()

    @ui.refreshable
    def condition_panel() -> None:
        cards.clear()
        mini_cells.clear()
        mini_labels.clear()
        count_labels.clear()
        total_labels.clear()
        for i, cond in enumerate(conditions):
            base, light = BASE_COLOURS[i], LIGHT_TINTS[i]
            card = ui.card().classes('w-80 gap-1 cursor-pointer transition-shadow relative')
            # Click anywhere on the card to show and expand it. The JS part stops the click from
            # reaching the page (which would reset the selection) and reports what was clicked.
            card.on('click', lambda e, i=i: activate(i, e.args),
                    js_handler='(e) => { e.stopPropagation(); emit(e.target.tagName); }')
            cards.append(card)
            with card:
                if cond.expanded:
                    # Mini plate: only this condition, in its colours
                    with ui.grid(columns=12).classes('gap-1 self-start p-2 mb-1 rounded-lg bg-slate-50 '
                                                     'border border-slate-200'):
                        for w in WELLS:
                            with ui.element('div').classes(MINI_BASE).style(mini_style(i, w)) as dot:
                                mini_labels[(i, w)] = ui.label(value_text(i, annotations[w][i])) \
                                    .classes(MINI_TEXT)
                            mini_cells[(i, w)] = dot
                # Interactive header pill:  [Condition 1] > [Sample]
                # Expand / collapse, pinned to the card's top-right corner
                ui.button(icon='expand_less' if cond.expanded else 'expand_more') \
                    .props('flat round dense size=sm color=grey-8') \
                    .classes('absolute top-1 right-1 z-10') \
                    .on('click.stop', lambda cond=cond: toggle_expanded(cond)) \
                    .tooltip('Collapse' if cond.expanded else 'Expand')
                with ui.row().classes('w-full items-center no-wrap gap-1'
                                      + ('' if cond.expanded else ' pr-7')):
                    pill = ui.row().classes('flex-grow items-stretch no-wrap gap-0 rounded-full '
                                            'overflow-hidden border-2 transition hover:shadow-md') \
                        .style(f'border-color: {base}')
                    pill.on('mouseenter', lambda i=i: set_preview(('condition', i)))
                    pill.on('mouseleave', lambda: set_preview(None))
                    with pill:
                        with ui.label(f'Condition {i + 1}') \
                                .classes('flex items-center px-3 text-sm font-semibold whitespace-nowrap') \
                                .style(f'background-color: {base}; color: {text_colour(base)}') \
                                .on('click.stop', lambda i=i: toggle_active(i)):
                            ui.tooltip('Click to show on / hide from the plate')
                        ui.icon('chevron_right').classes('self-center').style(f'color: {base}')
                        ui.input(value=cond.name, placeholder=PLACEHOLDERS[i],
                                 on_change=lambda e, cond=cond: set_name(cond, e.value)) \
                            .props('dense borderless' + (' autofocus' if focus.get('name') == i else '')) \
                            .classes('flex-grow pr-4 font-semibold')
                if not cond.expanded:
                    continue
                counts = value_counts(i)
                for vid, text in cond.values.items():
                    is_armed = cond.armed == vid
                    row = ui.row().classes(
                        'w-full items-center gap-1 rounded-lg px-1 cursor-pointer no-wrap border-l-4 '
                        + ('' if is_armed else 'border-transparent hover:bg-slate-100'))
                    if is_armed:
                        row.style(f'background-color: {light}; border-color: {base}')
                    row.on('click', lambda cond=cond, vid=vid: arm(cond, vid))
                    row.on('mouseenter', lambda i=i, vid=vid: set_preview(('value', i, vid)))
                    row.on('mouseleave', lambda: set_preview(None))
                    # Drop target for reordering (highlight while a value is dragged over it)
                    row.on('dragover', js_handler='(e) => { e.preventDefault(); '
                                                  'e.currentTarget.classList.add("drop-target"); }')
                    row.on('dragleave', js_handler='(e) => e.currentTarget.classList.remove("drop-target")')
                    row.on('drop', lambda cond=cond, vid=vid: drop_value(cond, vid),
                           js_handler='(e) => { e.preventDefault(); '
                                      'e.currentTarget.classList.remove("drop-target"); emit(); }')
                    with row:
                        ui.icon('drag_indicator').props('draggable=true') \
                            .classes('text-slate-400 cursor-grab text-base -mr-1') \
                            .on('dragstart', lambda cond=cond, vid=vid: start_value_drag(cond, vid),
                                js_handler='(e) => { e.dataTransfer.effectAllowed = "move"; '
                                           'e.dataTransfer.setData("text/plain", ""); emit(); }') \
                            .tooltip('Drag to reorder')
                        ui.button(icon='radio_button_checked' if is_armed else 'radio_button_unchecked') \
                            .props('flat round dense size=sm color=grey-8') \
                            .on('click.stop', lambda cond=cond, vid=vid: toggle_arm(cond, vid))
                        ui.element('div').classes('w-4 h-4 rounded-full border shrink-0') \
                            .style(f'background-color: {value_colour(i, vid)}; border-color: {base}')
                        value_input = ui.input(value=text, placeholder='value',
                                               on_change=lambda e, cond=cond, vid=vid:
                                               set_value_text(cond, vid, e.value)) \
                            .props('dense borderless').classes('flex-grow')
                        # Enter: calculate (5+5 -> 10), then start the next value. Leaving the field
                        # also calculates.
                        value_input.on('keydown.enter', lambda cond=cond, vid=vid:
                                       (calculate_value(cond, vid), add_value(cond)))
                        value_input.on('blur', lambda cond=cond, vid=vid, inp=value_input:
                                       calculate_value(cond, vid, inp))
                        if focus['value_id'] == vid:
                            value_input.props('autofocus')
                        count_labels[(i, vid)] = ui.label(count_text(counts[vid])) \
                            .classes('text-xs text-slate-500 whitespace-nowrap')
                        ui.button(icon='close').props('flat round dense size=sm color=grey') \
                            .on('click.stop', lambda cond=cond, vid=vid: delete_value(cond, vid))
                total_labels[i] = ui.label(f'{sum(counts.values())} of 96 wells annotated') \
                    .classes('text-xs text-slate-500 px-2')
                with ui.row().classes('gap-1'):
                    ui.button('Add value', icon='add', on_click=lambda cond=cond: add_value(cond)) \
                        .props('flat dense no-caps')
        focus['value_id'] = None
        focus['name'] = None
        style_cards()

    # ------------------------------------------------------------ layout
    # Clicking anywhere outside the plate and the condition cards resets the selection.
    root = ui.column().classes('w-full min-h-[calc(100vh-60px)] p-4 gap-4 items-center')
    root.on('click', lambda: reset_selection())
    with root:
        # Editable plate name
        ui.input(value=plate_info['name'], placeholder='Plate name',
                 on_change=lambda e: (plate_info.update(name=e.value), on_rename(e.value))) \
            .props('borderless dense input-class="text-2xl font-bold text-center"') \
            .classes('w-[32rem] rounded-lg hover:bg-slate-100 focus-within:bg-slate-100') \
            .on('click.stop', lambda: None)   # editing the name doesn't reset the selection

        with ui.row().classes('items-start gap-6 no-wrap'):
            # Left: the three condition cards, stacked
            with ui.column().classes('gap-3'):
                condition_panel()

            # Right: the plate, then the info panel for the hovered well
            with ui.column().classes('gap-2'):
                plate = ui.element('div').classes(
                    'p-4 rounded-2xl bg-white border border-slate-300 shadow-sm select-none')
                plate.on('mouseup', release)
                plate.on('mouseleave', lambda: (cancel(), reset_selection()))   # leaving disarms
                plate.on('click.stop', lambda: None)   # clicks on the plate don't reset
                with plate, ui.grid(columns=13).classes('gap-1.5 items-center justify-items-center'):
                    ui.label('')
                    header = ('text-xs font-mono text-slate-500 px-1.5 py-0.5 rounded cursor-pointer '
                              'hover:bg-slate-300 hover:text-slate-900')

                    def line_header(label: ui.label, wells: list[str], where: str) -> None:
                        """Row/column label: click paints the line, Alt+click or right-click erases it."""
                        label.classes(header).tooltip(f'Paint {where} (right-click: erase)')
                        label.on('click', lambda e: erase_line(wells, where) if e.args.get('altKey')
                                 else paint_line(wells, where), ['altKey'])
                        label.on('contextmenu', lambda: erase_line(wells, where),
                                 js_handler='(e) => { e.preventDefault(); emit(); }')
                    for c in COLS:
                        line_header(ui.label(str(c)), [f'{r}{c}' for r in ROWS], f'column {c}')
                    for r in ROWS:
                        line_header(ui.label(r), [f'{r}{c}' for c in COLS], f'row {r}')
                        for c in COLS:
                            well = f'{r}{c}'
                            with ui.element('div').classes(WELL_BASE).style(EMPTY_STYLE) as cell:
                                well_labels[well] = ui.label('').classes(WELL_TEXT)
                            cell.on('mousedown', lambda e, well=well: press(well, e),
                                    ['shiftKey', 'altKey', 'button'])
                            cell.on('contextmenu', js_handler='(e) => e.preventDefault()')  # no browser menu
                            cell.on('mouseenter', lambda e, well=well: enter(well, e), ['buttons'])
                            cells[well] = cell
                showing = ui.label().classes('text-sm font-semibold text-slate-700')
                painting = ui.label().classes('text-sm text-slate-600')
                with ui.row().classes('gap-4 text-xs text-slate-500'):
                    for cls, style, text in [('', EMPTY_STYLE, 'Empty'), ('', ANNOTATED_STYLE, 'Annotated'),
                                             (WELL_RING, EMPTY_STYLE, 'Has the armed value(s)')]:
                        with ui.row().classes('items-center gap-1.5'):
                            ui.element('div').classes(f'w-3 h-3 rounded-full border {cls}').style(style)
                            ui.label(text)
                ui.label('Click a row letter or column number to paint the whole line. '
                         'Shift+drag or Shift+click to fill a box. '
                         'Hover a condition or value on the left to preview it.') \
                    .classes('text-xs text-slate-500 max-w-[520px]')

            info_panel()

    history.append(('Original', snapshot()))
    refresh_plate()
    return {
        'undo': undo, 'redo': redo, 'goto': goto, 'clear': clear_plate,
        'history': lambda: ([label for label, _ in history], pos['i']),
        'name': lambda: plate_info['name'],
        'export': lambda: {
            'name': plate_info['name'],
            'conditions': [(c.name, dict(c.values)) for c in conditions],
            'annotations': snapshot(),
        },
    }


MENU_PROPS = 'dark square'
MENU_CLASSES = 'bg-slate-800 text-slate-100 min-w-[260px]'


def menu_entry(text: str, shortcut: str = '', on_click=None, icon: str | None = None) -> ui.menu_item:
    """A Blender-style menu row: icon, label, and a grey shortcut on the right."""
    with ui.menu_item(on_click=on_click).classes('min-h-0 py-1.5') as item:
        with ui.row().classes('w-full items-center no-wrap gap-3'):
            ui.icon(icon or 'none').classes('text-lg text-slate-400' + ('' if icon else ' invisible'))
            ui.label(text).classes('flex-grow')
            ui.label(shortcut).classes('text-xs text-slate-400')
    return item


# ---------------------------------------------------------------- app font (Commit Mono)
# Commit Mono font files live in the 'fonts' folder inside this package
# (the unzipped download from commitmono.com, subfolders are fine). Without them the app falls back to a
# standard monospace font.
try:
    from importlib.metadata import version as _version
    APP_VERSION = _version('plate-annotator')
except Exception:          # running from a plain file, not an installed package
    APP_VERSION = '1.0.0'
APP_FONT = 'Commit Mono'
FONT_DIR = Path(__file__).parent / 'fonts'
FONT_FORMATS = {'.woff2': 'woff2', '.woff': 'woff', '.otf': 'opentype', '.ttf': 'truetype'}
if FONT_DIR.is_dir():
    app.add_static_files('/fonts', FONT_DIR)


def font_css() -> str:
    """@font-face rules for every Commit Mono file found, plus a rule that uses it app-wide."""
    faces = []
    if FONT_DIR.is_dir():
        for f in sorted(FONT_DIR.rglob('*')):
            name = f.name.lower().replace('-', '').replace('_', '')
            if f.suffix.lower() not in FONT_FORMATS or 'commitmono' not in name:
                continue
            if 'vf' in name or 'variable' in name:
                weight = '200 700'                              # variable font: all weights
            else:
                weight = '700' if ('700' in f.name or 'bold' in name) else '400'
            style = 'italic' if 'italic' in name else 'normal'
            url = '/fonts/' + f.relative_to(FONT_DIR).as_posix()
            faces.append(f"@font-face {{ font-family: '{APP_FONT}'; src: url('{url}') "
                         f"format('{FONT_FORMATS[f.suffix.lower()]}'); font-weight: {weight}; "
                         f"font-style: {style}; font-display: swap; }}")
    stack = f"'{APP_FONT}', ui-monospace, 'Cascadia Mono', Consolas, 'SF Mono', Menlo, monospace"
    # Everything except icons (which are drawn with their own icon font).
    return ('\n'.join(faces)
            + f"\nbody, body *:not(.q-icon):not(.q-icon *) {{ font-family: {stack} !important; }}")


@ui.page('/')
def index() -> None:
    """Blender-style top bar (File / Edit menus + plate tabs) over one layouter per plate."""
    ui.add_css(font_css())
    ui.add_css('.drop-target { box-shadow: inset 0 3px 0 #0ea5e9; }')
    # Canvas: very light blue-grey with a faint dot grid (like a design tool)
    ui.add_css('''
        body {
            background-color: #f5f7fb;
            background-image: radial-gradient(circle, #d5dbe5 1.2px, transparent 1.5px);
            background-size: 24px 24px;
            background-attachment: fixed;
        }
        .q-tab-panels, .q-tab-panel { background: transparent !important; }
    ''')
    ui.query('.nicegui-content').classes('p-0 gap-0')
    editors: dict[str, dict] = {}                 # tab key -> editor actions
    tab_of: dict[str, ui.tab] = {}
    panel_of: dict[str, ui.tab_panel] = {}
    numbers = count(1)

    def current() -> dict | None:
        return editors.get(tabs.value)

    HELP = [
        ('Painting', [
            ('Click a value', 'Arm it for painting (one value per condition can be armed)'),
            ('Click ◉ next to an armed value', 'Disarm it'),
            ('Click / drag over wells', 'Paint the armed value(s)'),
            ('Click a well that already has them', 'Remove the armed value(s) from it'),
            ('Shift + drag', 'Paint a box'),
            ('Shift + click', 'Paint a box from the last clicked well to this one'),
            ('Click a row letter or column number', 'Paint the whole row or column'),
            ('Right-click or Alt + click (and drag)', 'Eraser: empty wells completely'),
            ('Right-click a row letter or column number', 'Erase the whole row or column'),
            ('Move the mouse off the plate', 'Disarm all values'),
        ]),
        ('Conditions and values', [
            ('Click a condition card', 'Show it on the plate and expand it'),
            ('Click the "Condition N" badge', 'Switch between this condition and the grey overview'),
            ('Arrow in the card corner', 'Collapse / expand the card'),
            ('Hover a condition or value', 'Preview it on the plate'),
            ('Enter in a value', 'Calculate it (5+5 → 10, 0,5*3 → 1,5) and start the next value'),
            ('Drag ⋮⋮ next to a value', 'Reorder values (the colour shades follow the order)'),
            ('× next to a value', 'Delete the value (and remove it from the plate)'),
        ]),
        ('Plates and files', [
            ('Alt + N', 'New plate'),
            ('File › Duplicate Plate', 'Copy a plate into a new tab'),
            ('Alt + S', 'Export all plates to Excel'),
            ('Alt + W  or  × on a tab', 'Close the plate'),
            ('Click the plate title', 'Rename the plate (also renames its tab)'),
        ]),
        ('Undo', [
            ('Alt + Z', 'Undo'),
            ('Shift + Alt + Z', 'Redo'),
            ('Edit › Undo History', 'Jump to any earlier step'),
            ('Edit › Clear plate', 'Empty all wells (undoable)'),
        ]),
    ]

    def show_help() -> None:
        with ui.dialog() as dialog, ui.card().classes('w-[780px] max-w-[95vw] max-h-[90vh] overflow-auto gap-3 p-6'):
            with ui.row().classes('w-full items-center'):
                ui.label('Shortcuts & mouse controls').classes('text-xl font-bold flex-grow')
                ui.button(icon='close', on_click=dialog.close).props('flat round dense')
            for title, rows in HELP:
                ui.label(title).classes('text-sm font-semibold text-sky-700 mt-1')
                with ui.grid(columns='20rem 1fr').classes('w-full gap-x-6 gap-y-1.5 text-sm'):
                    for keys, what in rows:
                        ui.label(keys).classes('font-semibold text-slate-800')
                        ui.label(what).classes('text-slate-600')
            ui.label(f'Plate Annotator · Version {APP_VERSION}').classes('text-xs text-slate-400 self-end')
        dialog.open()

    # ------------------------------------------------------------ top bar
    with ui.row().classes('w-full items-center no-wrap gap-1 px-2 bg-slate-800 text-slate-100'):
        ui.icon('grid_on').classes('text-xl text-sky-400 px-2')

        with ui.button('File').props('flat no-caps dense color=white').classes('px-3'):
            with ui.menu().props(MENU_PROPS).classes(MENU_CLASSES):
                menu_entry('New plate', 'Alt N', lambda: add_plate(), 'add_box')
                with ui.menu_item(auto_close=False).classes('min-h-0 py-1.5') as duplicate_item:
                    with ui.row().classes('w-full items-center no-wrap gap-3'):
                        ui.icon('content_copy').classes('text-lg text-slate-400')
                        ui.label('Duplicate Plate').classes('flex-grow')
                        ui.icon('arrow_right').classes('text-slate-400')
                    duplicate_menu = ui.menu().props(f'{MENU_PROPS} anchor="top end" self="top start"') \
                        .classes(MENU_CLASSES)
                duplicate_item.on('mouseenter', lambda: duplicate_menu.open())
                ui.separator().props('dark')
                menu_entry('Export to Excel…', 'Alt S', lambda: export_excel(), 'file_download')
                ui.separator().props('dark')
                menu_entry('Close plate…', 'Alt W', lambda: confirm_close(tabs.value), 'close')

        with ui.button('Edit').props('flat no-caps dense color=white').classes('px-3'):
            with ui.menu().props(MENU_PROPS).classes(MENU_CLASSES) as edit_menu:
                undo_item = menu_entry('Undo', 'Alt Z', lambda: current() and current()['undo'](), 'undo')
                redo_item = menu_entry('Redo', 'Shift Alt Z', lambda: current() and current()['redo'](), 'redo')
                with ui.menu_item(auto_close=False).classes('min-h-0 py-1.5') as history_item:
                    with ui.row().classes('w-full items-center no-wrap gap-3'):
                        ui.icon('history').classes('text-lg text-slate-400')
                        ui.label('Undo History').classes('flex-grow')
                        ui.icon('arrow_right').classes('text-slate-400')
                    history_menu = ui.menu().props(f'{MENU_PROPS} anchor="top end" self="top start"') \
                        .classes(MENU_CLASSES + ' max-h-[70vh]')
                history_item.on('mouseenter', lambda: history_menu.open())   # open on hover, like Blender
                ui.separator().props('dark')
                menu_entry('Clear plate', '', lambda: current() and current()['clear'](), 'layers_clear')
                ui.separator().props('dark')
                with ui.row().classes('w-full items-center no-wrap gap-3 px-4 py-2 text-xs text-slate-400'):
                    ui.icon('info').classes('text-lg')
                    ui.label(f'Plate Annotator · Version {APP_VERSION}')

        with ui.button('Help').props('flat no-caps dense color=white').classes('px-3'):
            with ui.menu().props(MENU_PROPS).classes(MENU_CLASSES):
                menu_entry('Shortcuts & mouse controls…', '', lambda: show_help(), 'keyboard')

        def fill_edit_menu() -> None:
            """Rebuild the Undo History list and Undo/Redo states each time the menu opens."""
            editor = current()
            labels, here = editor['history']() if editor else (['Original'], 0)
            undo_item.set_enabled(here > 0)
            redo_item.set_enabled(here < len(labels) - 1)
            history_menu.clear()
            with history_menu:
                for k, label in enumerate(labels):
                    with ui.menu_item(on_click=lambda k=k: current() and current()['goto'](k)) \
                            .classes('min-h-0 py-1.5'):
                        with ui.row().classes('items-center no-wrap gap-3'):
                            ui.icon('circle' if k == here else 'radio_button_unchecked') \
                                .classes('text-xs ' + ('text-sky-400' if k == here else 'text-slate-500'))
                            ui.label(label).classes('' if k <= here else 'text-slate-500')

        edit_menu.on('before-show', fill_edit_menu)

        def fill_duplicate_menu() -> None:
            duplicate_menu.clear()
            with duplicate_menu:
                for key, editor in editors.items():
                    menu_entry(editor['name']() or 'Untitled', on_click=lambda key=key: add_plate(key),
                               icon='grid_on')

        duplicate_menu.on('before-show', fill_duplicate_menu)

        tabs = ui.tabs().props('align=left no-caps inline-label dense active-color=white '
                               'indicator-color=sky-400').classes('min-w-0 ml-4 text-slate-300')
        # Right after the last tab, like a browser's new-tab button
        ui.button('New plate', icon='add', on_click=lambda: add_plate()) \
            .props('flat no-caps dense color=sky-300').classes('px-2 shrink-0') \
            .tooltip('New plate (Alt+N)')
        ui.space()

    panels = ui.tab_panels(tabs).props('animated=false keep-alive').classes('w-full')

    # ------------------------------------------------------------ plates
    def add_plate(source: str | None = None) -> None:
        """Open a new plate tab; with `source`, as a copy of that plate."""
        n = next(numbers)
        key, default_name = f'plate-{n}', f'Plate {n}'
        initial = None
        if source in editors:
            initial = editors[source]['export']()
            initial['name'] = f'{initial["name"]} (copy)'
        with tabs:
            tab = ui.tab(key, label=initial['name'] if initial else default_name, icon='grid_on')
            with tab:
                ui.button(icon='close').props('flat round dense size=xs color=grey-5') \
                    .classes('ml-2').on('click.stop', lambda key=key: confirm_close(key)) \
                    .tooltip('Close plate')
        tab_of[key] = tab

        def rename(text: str) -> None:
            tab.label = text.strip() or default_name

        with panels:
            with ui.tab_panel(key).classes('p-0') as panel:
                editors[key] = plate_editor(default_name, rename, initial)
        panel_of[key] = panel
        tabs.set_value(key)

    def close_plate(key: str) -> None:
        keys = list(editors)
        i = keys.index(key)
        tab_of.pop(key).delete()
        panel_of.pop(key).delete()
        editors.pop(key)
        if not editors:
            add_plate()                       # always keep one plate open
        elif tabs.value == key or tabs.value not in editors:
            tabs.set_value(list(editors)[max(i - 1, 0)])

    def export_excel() -> None:
        """Download one Excel file with all open plates (List, Plates Combined, Plates Split)."""
        from datetime import date
        plates = [editor['export']() for editor in editors.values()]
        data = build_workbook(plates)
        ui.download.content(data, f'Plate_Layout_{date.today().isoformat()}.xlsx')
        ui.notify(f'Exported {len(plates)} plate{"s" if len(plates) != 1 else ""} to Excel')

    def confirm_close(key: str | None) -> None:
        if key not in editors:
            return
        with ui.dialog() as dialog, ui.card().classes('gap-4'):
            ui.label(f'Close "{editors[key]["name"]()}"?').classes('text-lg font-semibold')
            ui.label('Its layout will be lost. (Saving to Excel comes later.)').classes('text-slate-600')
            with ui.row().classes('w-full justify-end'):
                ui.button('Cancel', on_click=dialog.close).props('flat no-caps')
                ui.button('Close plate', on_click=lambda: (dialog.close(), close_plate(key))) \
                    .props('unelevated no-caps color=negative')
        dialog.open()

    # ------------------------------------------------------------ shortcuts
    def on_key(e) -> None:
        if not (e.action.keydown and e.modifiers.alt):
            return
        editor = current()
        if e.key == 'KeyZ' and editor:
            editor['redo']() if e.modifiers.shift else editor['undo']()
        elif e.key == 'KeyN':
            add_plate()
        elif e.key == 'KeyS':
            export_excel()
        elif e.key == 'KeyW':
            confirm_close(tabs.value)

    ui.keyboard(on_key=on_key)
    add_plate()


def main() -> None:
    """Entry point for the `plate-annotator` command."""
    ui.run(
        title='Plate Annotator',
        host='127.0.0.1',   # only this computer can open the app (no firewall prompt)
        port=8765,
        reload=False,
        show=True,          # open the browser automatically
        favicon='🧪',
    )


if __name__ in {'__main__', '__mp_main__'}:
    main()