from collections import defaultdict
from datetime import date
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from src.processing.analyzer import (
    STATUS_ORDER,
    TEMP_RANGES,
    CombinedRow,
    SensorAlert,
    summarize_by_district,
    summarize_combined,
)
from src.processing.csv_parser import SensorReading

# ── Colours: protocol sheets (blue) ────────────────────────────────────────────
_C_DARK_BLUE = "1F4E79"
_C_MID_BLUE = "2E75B6"
_C_LIGHT_BLUE = "BDD7EE"
_C_ROW_ALT = "EEF4FB"
_C_WHITE = "FFFFFF"
_C_TEXT = "1A1A2E"
_C_HEADER_TEXT = "FFFFFF"
_C_SUBHEADER_TEXT = "FFFFFF"

_FILL_DARK = PatternFill("solid", fgColor=_C_DARK_BLUE)
_FILL_MID = PatternFill("solid", fgColor=_C_MID_BLUE)
_FILL_COL_HDR = PatternFill("solid", fgColor=_C_LIGHT_BLUE)
_FILL_WHITE = PatternFill("solid", fgColor=_C_WHITE)
_FILL_ALT = PatternFill("solid", fgColor=_C_ROW_ALT)

# ── Colours: normalised data (pale green) ──────────────────────────────────────
_G_DARK = "548235"
_G_HEADER = "C6E0B4"
_G_ROW_ALT = "E2EFDA"
_G_TEXT = "1A1A2E"

_G_FILL_HEADER = PatternFill("solid", fgColor=_G_HEADER)
_G_FILL_ALT = PatternFill("solid", fgColor=_G_ROW_ALT)

# ── Colours: "р-ны" summary + "данные по всем" (soft pastels) ──────────────────
_S_TITLE = "44546A"
_S_TITLE_TEXT = "FFFFFF"
_S_HEADER_BAND = "DDEBF7"
_S_TOTAL = "FBE4F0"
_S_STATUS = {
    "Р": "E2EFDA",
    "НЗ": "FFF2CC",
    "ТО": "FCE4D6",
    "МЖ": "E4DFEC",
    "НД": "D9D9D9",
}
_S_ATTENTION = "F8CBAD"
_S_FLAG = "DDEBF7"

_DISTRICT_PALETTE = ["DDEBF7", "FCE4D6", "E2EFDA", "FFF2CC", "E4DFEC", "D9E1F2"]

_S_FILL_TITLE = PatternFill("solid", fgColor=_S_TITLE)
_S_FILL_HEADER = PatternFill("solid", fgColor=_S_HEADER_BAND)
_S_FILL_TOTAL = PatternFill("solid", fgColor=_S_TOTAL)
_S_FILL_ATTENTION = PatternFill("solid", fgColor=_S_ATTENTION)
_S_FILL_FLAG = PatternFill("solid", fgColor=_S_FLAG)
_S_FILL_STATUS = {k: PatternFill("solid", fgColor=v) for k, v in _S_STATUS.items()}

# ── Borders ───────────────────────────────────────────────────────────────────
_SIDE = Side(style="thin", color="9DC3E6")
_BORDER = Border(left=_SIDE, right=_SIDE, top=_SIDE, bottom=_SIDE)

_G_SIDE = Side(style="thin", color="A9D18E")
_G_BORDER = Border(left=_G_SIDE, right=_G_SIDE, top=_G_SIDE, bottom=_G_SIDE)

_S_SIDE = Side(style="thin", color="BFBFBF")
_S_BORDER = Border(left=_S_SIDE, right=_S_SIDE, top=_S_SIDE, bottom=_S_SIDE)

# ── Alignments ────────────────────────────────────────────────────────────────
_ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
_ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
_ALIGN_LEFT_TOP = Alignment(horizontal="left", vertical="top", wrap_text=True)

# ── Number formats ───────────────────────────────────────────────────────────
_FMT_DATE = "DD.MM.YYYY"
_FMT_TIME = "HH:MM:SS"
_FMT_PCT = "0.0%"


def _font(size: int = 10, bold: bool = False, color: str = _C_TEXT) -> Font:
    return Font(name="Calibri", size=size, bold=bold, color=color)


def _apply(cell, value=None, font=None, fill=None, alignment=None, border=None, number_format=None) -> None:
    if value is not None:
        cell.value = value
    if font is not None:
        cell.font = font
    if fill is not None:
        cell.fill = fill
    if alignment is not None:
        cell.alignment = alignment
    if border is not None:
        cell.border = border
    if number_format is not None:
        cell.number_format = number_format


def _merge_if_needed(ws, r1: int, r2: int, col: int) -> None:
    if r1 < r2:
        ws.merge_cells(start_row=r1, start_column=col, end_row=r2, end_column=col)


# ── Per-district protocol sheet ────────────────────────────────────────────────

def _write_protocol_sheet(ws, alerts: list[SensorAlert], district: str, protocol_date: date) -> None:
    # ── Column widths ──────────────────────────────────────────────────────────
    widths = {1: 5, 2: 30, 3: 14, 4: 11, 5: 45, 6: 12, 7: 36}
    for col, w in widths.items():
        ws.column_dimensions[get_column_letter(col)].width = w

    row = 1

    # ── Header: protocol title ─────────────────────────────────────────────────
    ws.merge_cells(f"A{row}:G{row}")
    _apply(
        ws.cell(row=row, column=1),
        value=f"ПРОТОКОЛ от {protocol_date.strftime('%d.%m.%Y')}",
        font=_font(14, bold=True, color=_C_HEADER_TEXT),
        fill=_FILL_DARK,
        alignment=_ALIGN_CENTER,
    )
    ws.row_dimensions[row].height = 28
    row += 1

    # ── Sub-header: system ────────────────────────────────────────────────────
    for text in [
        'Мониторинг состояния сетей теплоснабжения АО "ТЭК САНКТ-ПЕТЕРБУРГА"',
        "Система мониторинга ORTOMAT MTC",
    ]:
        ws.merge_cells(f"A{row}:G{row}")
        _apply(
            ws.cell(row=row, column=1),
            value=text,
            font=_font(11, bold=True, color=_C_SUBHEADER_TEXT),
            fill=_FILL_MID,
            alignment=_ALIGN_CENTER,
        )
        ws.row_dimensions[row].height = 20
        row += 1

    # ── District label ────────────────────────────────────────────────────────
    ws.merge_cells(f"A{row}:G{row}")
    _apply(
        ws.cell(row=row, column=1),
        value=f"{district} РТС",
        font=_font(12, bold=True, color=_C_DARK_BLUE),
        fill=_FILL_COL_HDR,
        alignment=_ALIGN_LEFT,
    )
    ws.row_dimensions[row].height = 22
    row += 1

    # ── Column headers (two rows) ─────────────────────────────────────────────
    col_headers = [
        "№,\nп/п",
        "Адрес\nустановки\nоборудования",
        "Позиция\nна\nсети",
        "Позиция\nв\nПО",
        "Основания\nдля\nПротокола",
        "Статус",
        "Комментарии",
    ]
    col_sub = [None, None, "№ ТК", "№ Pos", None, None, None]

    hdr_row1 = row
    for c, (h, s) in enumerate(zip(col_headers, col_sub), start=1):
        _apply(
            ws.cell(row=hdr_row1, column=c),
            value=h,
            font=_font(10, bold=True, color=_C_DARK_BLUE),
            fill=_FILL_COL_HDR,
            alignment=_ALIGN_CENTER,
            border=_BORDER,
        )
        _apply(
            ws.cell(row=hdr_row1 + 1, column=c),
            value=s,
            font=_font(9, color=_C_DARK_BLUE),
            fill=_FILL_COL_HDR,
            alignment=_ALIGN_CENTER,
            border=_BORDER,
        )
    ws.row_dimensions[hdr_row1].height = 42
    ws.row_dimensions[hdr_row1 + 1].height = 14
    row += 2

    # ── Data rows ─────────────────────────────────────────────────────────────
    for idx, alert in enumerate(alerts, start=1):
        lines = [l for l in [alert.noise_line, alert.correlation_line, alert.temp_line] if l]
        if not lines:
            lines = [""]
        n = len(lines)
        r_start = row
        r_end = row + n - 1
        fill = _FILL_WHITE if idx % 2 == 1 else _FILL_ALT

        # Write Основания cells
        for i, line in enumerate(lines):
            r = r_start + i
            for c in range(1, 8):
                _apply(ws.cell(row=r, column=c), fill=fill, border=_BORDER)
            _apply(
                ws.cell(row=r, column=5),
                value=line,
                font=_font(10),
                alignment=_ALIGN_LEFT_TOP,
            )
            ws.row_dimensions[r].height = 16

        # Merge and fill identifier columns
        for c in [1, 2, 3, 4, 6, 7]:
            _merge_if_needed(ws, r_start, r_end, c)

        values = {
            1: idx,
            2: alert.address,
            3: alert.network_pos,
            4: alert.pos_id.replace("Pos ", ""),
            6: "",
            7: "",
        }
        for c, val in values.items():
            _apply(
                ws.cell(row=r_start, column=c),
                value=val,
                font=_font(10, bold=(c == 1)),
                alignment=_ALIGN_CENTER if c in (1, 3, 4, 6) else _ALIGN_LEFT,
            )

        row = r_end + 1


def build_protocol_excel(alerts: list[SensorAlert], district: str, protocol_date: date) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Протокол"
    _write_protocol_sheet(ws, alerts, district, protocol_date)

    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


# ── Normalised raw data export ─────────────────────────────────────────────────

# (header, SensorReading attribute, column width, number format)
_NORM_COLUMNS: list[tuple[str, str, int, str | None]] = [
    ("Поз.", "pos_id", 10, None),
    ("Серийный №", "serial_no", 12, None),
    ("Район", "district", 22, None),
    ("Гидрант/задвижка", "network_pos", 16, None),
    ("Адрес", "address", 34, None),
    ("Дата", "date", 11, _FMT_DATE),
    ("Время передачи", "transfer_time", 12, _FMT_TIME),
    ("Т-ра, °С", "temp_c", 9, None),
    ("Зн-е (шум)", "noise", 9, None),
    ("Сигнал", "signal", 8, None),
    ("Аудио", "audio", 7, None),
]


def build_normalized_excel(readings: list[SensorReading]) -> bytes:
    """One sheet per day with cleaned values — analogue of 1_май_выгрузки_ГУП_ТЭК.xlsx.

    The column set always matches `_NORM_COLUMNS`; if a field isn't present
    in the source CSV for a given reading, its cell is simply left empty.
    """
    by_date: dict[date, list[SensorReading]] = defaultdict(list)
    for r in readings:
        by_date[r.date].append(r)

    wb = Workbook()
    wb.remove(wb.active)

    headers = [c[0] for c in _NORM_COLUMNS]
    fields = [c[1] for c in _NORM_COLUMNS]
    widths = [c[2] for c in _NORM_COLUMNS]
    formats = [c[3] for c in _NORM_COLUMNS]

    for d in sorted(by_date.keys()):
        sheet_name = d.strftime("%d_%m_%y")
        ws = wb.create_sheet(title=sheet_name)

        for c, (h, w) in enumerate(zip(headers, widths), start=1):
            ws.column_dimensions[get_column_letter(c)].width = w
            _apply(
                ws.cell(row=1, column=c),
                value=h,
                font=_font(10, bold=True, color=_G_DARK),
                fill=_G_FILL_HEADER,
                alignment=_ALIGN_CENTER,
                border=_G_BORDER,
            )
        ws.row_dimensions[1].height = 30
        ws.freeze_panes = "A2"

        day_readings = sorted(by_date[d], key=lambda r: r.pos_id)
        for ri, r in enumerate(day_readings, start=2):
            fill = None if ri % 2 == 0 else _G_FILL_ALT
            for c, (field, fmt) in enumerate(zip(fields, formats), start=1):
                value = getattr(r, field, None)
                _apply(
                    ws.cell(row=ri, column=c),
                    value=value,
                    font=_font(9),
                    fill=fill,
                    alignment=_ALIGN_LEFT if c in (2, 3, 4, 5) else _ALIGN_CENTER,
                    border=_G_BORDER,
                    number_format=fmt,
                )

    return _save(wb)


# ── "р-ны" summary sheet ────────────────────────────────────────────────────────

_BLOCK_WIDTH = 4  # 3 data columns + 1 gap column


def _summary_block_header(ws, row: int, start_col: int, title: str, fill: PatternFill) -> None:
    ws.merge_cells(start_row=row, start_column=start_col, end_row=row, end_column=start_col + 2)
    for c in range(start_col, start_col + 3):
        _apply(ws.cell(row=row, column=c), fill=fill, border=_S_BORDER)
    _apply(
        ws.cell(row=row, column=start_col),
        value=title,
        font=_font(11, bold=True, color=_C_TEXT),
        alignment=_ALIGN_CENTER,
    )


def _summary_header_row(ws, row: int, start_col: int, labels: tuple[str, str, str]) -> None:
    for offset, label in enumerate(labels):
        _apply(
            ws.cell(row=row, column=start_col + offset),
            value=label,
            font=_font(9, bold=True, color=_C_TEXT),
            fill=_S_FILL_HEADER,
            alignment=_ALIGN_CENTER,
            border=_S_BORDER,
        )


def _write_district_summary_sheet(ws, combined_rows: list[CombinedRow], protocol_date: date) -> None:
    overall = summarize_combined(combined_rows)
    by_district = summarize_by_district(combined_rows)
    blocks = [("Общее количество", overall, "Общее")] + [
        (name, summary, name) for name, summary in by_district.items()
    ]

    last_col = (len(blocks) - 1) * _BLOCK_WIDTH + 3

    # Column widths
    for i in range(len(blocks)):
        start = i * _BLOCK_WIDTH + 1
        ws.column_dimensions[get_column_letter(start)].width = 16
        ws.column_dimensions[get_column_letter(start + 1)].width = 9
        ws.column_dimensions[get_column_letter(start + 2)].width = 9
        ws.column_dimensions[get_column_letter(start + 3)].width = 2

    # ── Title band ─────────────────────────────────────────────────────────────
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    _apply(
        ws.cell(row=1, column=1),
        value=f"СВОДНАЯ ТАБЛИЦА ПО РАЙОНАМ — Протокол от {protocol_date.strftime('%d.%m.%Y')}",
        font=_font(14, bold=True, color=_S_TITLE_TEXT),
        fill=_S_FILL_TITLE,
        alignment=_ALIGN_CENTER,
    )
    ws.row_dimensions[1].height = 28

    # ── Block 1: статус / кол-во / % ──────────────────────────────────────────
    for i, (title, summary, _) in enumerate(blocks):
        start = i * _BLOCK_WIDTH + 1
        fill = _S_FILL_HEADER if i == 0 else PatternFill("solid", fgColor=_DISTRICT_PALETTE[(i - 1) % len(_DISTRICT_PALETTE)])
        _summary_block_header(ws, 2, start, title, fill)
        _summary_header_row(ws, 3, start, ("статус", "кол-во", "%"))

        total = summary.total
        for j, status in enumerate(STATUS_ORDER):
            r = 4 + j
            count = summary.status_counts.get(status, 0)
            pct = (count / total) if total else 0
            status_fill = _S_FILL_STATUS.get(status)
            _apply(ws.cell(row=r, column=start), value=status, font=_font(10), fill=status_fill, alignment=_ALIGN_CENTER, border=_S_BORDER)
            _apply(ws.cell(row=r, column=start + 1), value=count, font=_font(10), fill=status_fill, alignment=_ALIGN_CENTER, border=_S_BORDER)
            _apply(ws.cell(row=r, column=start + 2), value=pct, font=_font(10), fill=status_fill, alignment=_ALIGN_CENTER, border=_S_BORDER, number_format=_FMT_PCT)

        r_total = 4 + len(STATUS_ORDER)
        _apply(ws.cell(row=r_total, column=start), value="ИТОГО", font=_font(10, bold=True), fill=_S_FILL_TOTAL, alignment=_ALIGN_CENTER, border=_S_BORDER)
        _apply(ws.cell(row=r_total, column=start + 1), value=total, font=_font(10, bold=True), fill=_S_FILL_TOTAL, alignment=_ALIGN_CENTER, border=_S_BORDER)
        _apply(ws.cell(row=r_total, column=start + 2), value=1 if total else 0, font=_font(10, bold=True), fill=_S_FILL_TOTAL, alignment=_ALIGN_CENTER, border=_S_BORDER, number_format=_FMT_PCT)

    # ── Block 2: ВНИМАНИЕ / t°C / ШУМ / AUTOCO ────────────────────────────────
    row2_start = 4 + len(STATUS_ORDER) + 2  # row 11
    for i, (title, summary, _) in enumerate(blocks):
        start = i * _BLOCK_WIDTH + 1
        _summary_block_header(ws, row2_start, start, "Изменения", _S_FILL_HEADER)

        metrics = [
            ("ВНИМАНИЕ", summary.attention_count),
            ("t° C", summary.temp_flag_count),
            ("ШУМ", summary.noise_flag_count),
            ("AUTOCO", summary.autoco_count),
        ]
        for j, (label, value) in enumerate(metrics):
            r = row2_start + 1 + j
            _apply(ws.cell(row=r, column=start), value=label, font=_font(10), alignment=_ALIGN_CENTER, border=_S_BORDER)
            _apply(ws.cell(row=r, column=start + 1), value=value, font=_font(10), alignment=_ALIGN_CENTER, border=_S_BORDER)
            _apply(ws.cell(row=r, column=start + 2), fill=None, border=_S_BORDER)

    # ── Block 3: ТЕМПЕРАТУРА ───────────────────────────────────────────────────
    temp_title_row = row2_start + 1 + 4 + 1  # leave one blank row
    ws.merge_cells(start_row=temp_title_row, start_column=1, end_row=temp_title_row, end_column=last_col)
    _apply(
        ws.cell(row=temp_title_row, column=1),
        value="ТЕМПЕРАТУРА",
        font=_font(12, bold=True, color=_S_TITLE_TEXT),
        fill=_S_FILL_TITLE,
        alignment=_ALIGN_CENTER,
    )

    temp_header_row = temp_title_row + 1
    for i, (title, summary, _) in enumerate(blocks):
        start = i * _BLOCK_WIDTH + 1
        fill = _S_FILL_HEADER if i == 0 else PatternFill("solid", fgColor=_DISTRICT_PALETTE[(i - 1) % len(_DISTRICT_PALETTE)])
        _summary_block_header(ws, temp_header_row, start, title, fill)
        _summary_header_row(ws, temp_header_row + 1, start, ("t,°C", "кол-во", "%"))

        temp_total = sum(summary.temp_counts.values())
        for j, (label, _pred) in enumerate(TEMP_RANGES):
            r = temp_header_row + 2 + j
            count = summary.temp_counts.get(label, 0)
            pct = (count / temp_total) if temp_total else 0
            _apply(ws.cell(row=r, column=start), value=label, font=_font(10), alignment=_ALIGN_CENTER, border=_S_BORDER)
            _apply(ws.cell(row=r, column=start + 1), value=count, font=_font(10), alignment=_ALIGN_CENTER, border=_S_BORDER)
            _apply(ws.cell(row=r, column=start + 2), value=pct, font=_font(10), alignment=_ALIGN_CENTER, border=_S_BORDER, number_format=_FMT_PCT)

        r_sum = temp_header_row + 2 + len(TEMP_RANGES)
        _apply(ws.cell(row=r_sum, column=start), value="Сумма", font=_font(10, bold=True), fill=_S_FILL_TOTAL, alignment=_ALIGN_CENTER, border=_S_BORDER)
        _apply(ws.cell(row=r_sum, column=start + 1), value=temp_total, font=_font(10, bold=True), fill=_S_FILL_TOTAL, alignment=_ALIGN_CENTER, border=_S_BORDER)
        _apply(ws.cell(row=r_sum, column=start + 2), value=1 if temp_total else 0, font=_font(10, bold=True), fill=_S_FILL_TOTAL, alignment=_ALIGN_CENTER, border=_S_BORDER, number_format=_FMT_PCT)


# ── "протоколы" combined workbook ───────────────────────────────────────────────

def build_protocols_workbook(
    alerts_by_district: dict[str, list[SensorAlert]],
    combined_rows: list[CombinedRow],
    protocol_date: date,
) -> bytes:
    """One workbook: a 'р-ны' summary sheet followed by one sheet per district."""
    wb = Workbook()
    wb.remove(wb.active)

    ws_summary = wb.create_sheet(title="р-ны")
    _write_district_summary_sheet(ws_summary, combined_rows, protocol_date)

    for district, alerts in alerts_by_district.items():
        ws = wb.create_sheet(title=district[:31])
        _write_protocol_sheet(ws, alerts, district, protocol_date)

    return _save(wb)


# ── "данные по всем" export ──────────────────────────────────────────────────────

# (header, number_format, column width)
_COMBINED_COLUMNS: list[tuple[str, str | None, int]] = [
    ("№\nп/п", None, 5),
    ("Статус", None, 7),
    ("Поз.\nв ПО", None, 10),
    ("Серийн. №", None, 11),
    ("РТС", None, 20),
    ("Поз.\nна сети", None, 18),
    ("Адрес", None, 32),
    ("Дата, передачи", _FMT_DATE, 11),
    ("Время, передачи", _FMT_TIME, 10),
    ("°С\nвчера", None, 7),
    ("°С\nсегодня", None, 8),
    ("∆\nt", None, 6),
    ("ШУМ\nвчера", None, 7),
    ("ШУМ\nсегодня", None, 8),
    ("∆\nшум", None, 6),
    ("%", _FMT_PCT, 7),
    ("зн-е/\nпорог\nКОК", None, 8),
    ("ПОРОГ", None, 8),
    ("УРОВЕНЬ ШУМА\nДЕФЕКТА", None, 10),
    ("ВНИМАНИЕ", _FMT_DATE, 11),
    ("t° C", None, 7),
    ("ШУМ", None, 7),
    ("AUTOCO", None, 8),
    ("ПЛАН\nТО/ПТО/Монтаж/\nДемонтаж/м.н.м", None, 14),
    ("дата\nплана", _FMT_DATE, 11),
    ("Дата\nдефекта", _FMT_DATE, 11),
    ("Статус в\nпротоколе", None, 13),
]


def build_combined_data_excel(combined_rows: list[CombinedRow], target_date: date | None) -> bytes:
    """Replica of the 'данные по всем' sheet, sourced from normalized data.

    Columns Q, R, S, W-AA (КОК/ПОРОГ/AUTOCO/ПЛАН ТО/etc.) cannot be derived
    from the uploaded CSVs and are left empty, but kept in the column set so
    the overall composition matches the reference workbook.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "данные по всем"

    n_cols = len(_COMBINED_COLUMNS)

    title_text = "ДАННЫЕ ПО ВСЕМ"
    if target_date is not None:
        title_text += f" — {target_date.strftime('%d.%m.%Y')}"

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
    _apply(
        ws.cell(row=1, column=1),
        value=title_text,
        font=_font(14, bold=True, color=_S_TITLE_TEXT),
        fill=_S_FILL_TITLE,
        alignment=_ALIGN_CENTER,
    )
    ws.row_dimensions[1].height = 28

    for c, (header, fmt, width) in enumerate(_COMBINED_COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(c)].width = width
        _apply(
            ws.cell(row=2, column=c),
            value=header,
            font=_font(9, bold=True, color=_C_TEXT),
            fill=_S_FILL_HEADER,
            alignment=_ALIGN_CENTER,
            border=_S_BORDER,
        )
    ws.row_dimensions[2].height = 45
    ws.freeze_panes = "A3"

    for r in combined_rows:
        row = r.idx + 2
        row_fill = _S_FILL_STATUS.get(r.status)

        nd = r.status == "НД"
        values = [
            r.idx,
            r.status,
            r.pos_id,
            r.serial_no,
            r.district,
            r.network_pos,
            r.address,
            r.transfer_date,
            r.transfer_time,
            r.temp_prev,
            "НД" if nd else r.temp_curr,
            "НД" if nd else r.temp_delta,
            r.noise_prev,
            "НД" if nd else r.noise_curr,
            "НД" if nd else r.noise_delta,
            "НД" if nd else r.noise_pct,
            None,  # КОК
            None,  # ПОРОГ
            None,  # УРОВЕНЬ ШУМА ДЕФЕКТА
            r.attention_date,
            r.temp_flag or None,
            r.noise_flag or None,
            None,  # AUTOCO
            None,  # ПЛАН ТО
            None,  # дата плана
            None,  # Дата дефекта
            None,  # Статус в протоколе
        ]

        for c, ((_h, fmt, _w), value) in enumerate(zip(_COMBINED_COLUMNS, values), start=1):
            cell = ws.cell(row=row, column=c)
            fill = row_fill
            if c == 20 and value is not None:  # ВНИМАНИЕ
                fill = _S_FILL_ATTENTION
            elif c in (21, 22) and value:  # t°C / ШУМ flag columns
                fill = _S_FILL_FLAG
            _apply(
                cell,
                value=value,
                font=_font(9),
                fill=fill,
                alignment=_ALIGN_CENTER if c not in (5, 6, 7) else _ALIGN_LEFT,
                border=_S_BORDER,
                number_format=fmt,
            )

    return _save(wb)


def _save(wb: Workbook) -> bytes:
    buffer = BytesIO()
    wb.save(buffer)
    return buffer.getvalue()
