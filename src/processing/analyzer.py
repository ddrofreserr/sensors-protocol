import re
from dataclasses import dataclass, field
from datetime import date, time
from typing import Any

from src.processing.csv_parser import SensorReading
from src.settings import NOISE_DROP_PCT, NOISE_RISE_PCT, TEMP_DROP_C, TEMP_HIGH_C, TEMP_RISE_C


@dataclass
class Thresholds:
    noise_rise_pct: float = NOISE_RISE_PCT
    noise_drop_pct: float = NOISE_DROP_PCT
    temp_rise_c: float = TEMP_RISE_C
    temp_drop_c: float = TEMP_DROP_C
    temp_high_c: float = TEMP_HIGH_C


@dataclass
class SensorAlert:
    pos_id: str
    district: str
    network_pos: str
    address: str
    date_curr: date
    date_prev: date | None
    temp_prev: float | None
    temp_curr: float | None
    noise_prev: float | None
    noise_curr: float | None
    noise_line: str      # "1. График - Рост DD.MM (prev/curr)" or ""
    correlation_line: str  # reserved, always "" for now
    temp_line: str       # "3. Температура - Рост DD.MM (prev/curr)" or ""


def _fmt_date(d: date) -> str:
    return d.strftime("%d.%m")


def _noise_line(d_curr: date, prev: float | None, curr: float | None, t: Thresholds) -> str:
    if prev is None or curr is None or prev == 0:
        return ""
    pct = (curr - prev) / prev * 100
    if pct >= t.noise_rise_pct:
        return f"1. График - Рост {_fmt_date(d_curr)} ({prev:.0f}/{curr:.0f})"
    if pct <= t.noise_drop_pct:
        return f"1. График - Снижение {_fmt_date(d_curr)} ({prev:.0f}/{curr:.0f})"
    return ""


def _temp_line(d_curr: date, prev: float | None, curr: float | None, t: Thresholds) -> str:
    if curr is None:
        return ""
    # Check delta first: rise/drop takes priority over absolute high value
    if prev is not None:
        delta = curr - prev
        if delta >= t.temp_rise_c:
            return f"3. Температура - Рост {_fmt_date(d_curr)} ({prev:.0f}/{curr:.0f})"
        if delta <= t.temp_drop_c:
            return f"3. Температура - Снижение {_fmt_date(d_curr)} ({prev:.0f}/{curr:.0f})"
    # Absolute high value — appears even without a prior day to compare
    if curr >= t.temp_high_c:
        return f"3. Температура - {curr:.0f}°С"
    return ""


class SensorAnalyzer:
    def analyze(
        self,
        readings: list[SensorReading],
        thresholds: Thresholds | None = None,
        target_date: date | None = None,
    ) -> list[SensorAlert]:
        if thresholds is None:
            thresholds = Thresholds()
        if not readings:
            return []

        # Group readings by sensor
        by_sensor: dict[str, list[SensorReading]] = {}
        for r in readings:
            by_sensor.setdefault(r.pos_id, []).append(r)

        for lst in by_sensor.values():
            lst.sort(key=lambda r: r.date)

        # Determine target date (most recent date in dataset)
        if target_date is None:
            target_date = max(r.date for r in readings)

        alerts: list[SensorAlert] = []

        for pos_id, sensor_readings in by_sensor.items():
            curr_readings = [r for r in sensor_readings if r.date == target_date]
            if not curr_readings:
                continue
            curr = curr_readings[0]

            # Nearest previous date (not necessarily yesterday)
            prev_dates = sorted(
                {r.date for r in sensor_readings if r.date < target_date},
                reverse=True,
            )
            prev_date = prev_dates[0] if prev_dates else None
            prev = None
            if prev_date:
                prev_list = [r for r in sensor_readings if r.date == prev_date]
                if prev_list:
                    prev = prev_list[0]

            noise_l = _noise_line(target_date, prev.noise if prev else None, curr.noise, thresholds)
            temp_l = _temp_line(target_date, prev.temp_c if prev else None, curr.temp_c, thresholds)

            if not noise_l and not temp_l:
                continue

            # Pull metadata from the most complete reading available
            district = curr.district or (prev.district if prev else None) or ""
            network_pos = curr.network_pos or (prev.network_pos if prev else None) or ""
            address = curr.address or (prev.address if prev else None) or ""

            alerts.append(SensorAlert(
                pos_id=pos_id,
                district=district,
                network_pos=network_pos,
                address=address,
                date_curr=target_date,
                date_prev=prev_date,
                temp_prev=prev.temp_c if prev else None,
                temp_curr=curr.temp_c,
                noise_prev=prev.noise if prev else None,
                noise_curr=curr.noise,
                noise_line=noise_l,
                correlation_line="",
                temp_line=temp_l,
            ))

        alerts.sort(key=lambda a: (a.district, a.pos_id))
        return alerts


# ── "данные по всем" combined-data replication ───────────────────────────────

# Fixed thresholds replicated from the "формула" sheet (independent of the
# user-configurable protocol Thresholds above).
COMBINED_LOW_NOISE = 0.3
COMBINED_TEMP_DELTA = 2.9
COMBINED_NOISE_PCT = 0.29

# Temperature buckets used on the "р-ны" summary page (label, predicate)
TEMP_RANGES: list[tuple[str, Any]] = [
    ("0 - 20", lambda t: t <= 20),
    ("21 - 39", lambda t: 20 < t <= 39),
    ("40 - 49", lambda t: 39 < t <= 49),
    ("50 - 59", lambda t: 49 < t <= 59),
    ("60 - 69", lambda t: 59 < t <= 69),
    ("70 - 80", lambda t: t > 69),
]

STATUS_ORDER = ["Р", "НЗ", "ТО", "МЖ", "НД"]

# District names carry an area suffix in raw data, e.g. "Левобережный (Ю-З)".
# Protocol/summary sheets are grouped by the base district name (5 in the
# original workbook: Восток, Левобережный, Пригородный, Северный, Северо-Западный).
_DISTRICT_RENAME = {"Восточный": "Восток"}


def base_district(raw: str | None) -> str:
    raw = (raw or "").strip()
    if not raw:
        return "Без района"
    m = re.match(r"^(.*?)\s*\(", raw)
    base = (m.group(1) if m else raw).strip()
    return _DISTRICT_RENAME.get(base, base)


@dataclass
class CombinedRow:
    idx: int
    status: str
    pos_id: str
    serial_no: str
    district: str
    network_pos: str
    address: str
    transfer_date: date | None
    transfer_time: time | None
    temp_prev: float | None
    temp_curr: float | None
    temp_delta: float | None
    noise_prev: float | None
    noise_curr: float | None
    noise_delta: float | None
    noise_pct: float | None
    attention_date: date | None
    temp_flag: str
    noise_flag: str


@dataclass
class DistrictSummary:
    name: str
    status_counts: dict[str, int] = field(default_factory=lambda: {s: 0 for s in STATUS_ORDER})
    temp_counts: dict[str, int] = field(default_factory=lambda: {label: 0 for label, _ in TEMP_RANGES})
    attention_count: int = 0
    temp_flag_count: int = 0
    noise_flag_count: int = 0
    autoco_count: int = 0

    @property
    def total(self) -> int:
        return sum(self.status_counts.values())


def build_combined_rows(
    readings: list[SensorReading],
    target_date: date | None = None,
) -> tuple[list[CombinedRow], date | None]:
    """Replicates the per-row formulas of the 'данные по всем' sheet.

    "Сегодня" is `target_date` (defaulting to the most recent date present in
    `readings`), and "вчера" is the date immediately preceding it among the
    dates present — i.e. whatever two (or more) files were uploaded are
    compared as "today" vs "yesterday", regardless of the actual calendar gap
    between them. If there's no earlier date, the "вчера" columns are simply
    left empty.
    """
    if not readings:
        return [], None

    by_sensor: dict[str, list[SensorReading]] = {}
    for r in readings:
        by_sensor.setdefault(r.pos_id, []).append(r)
    for lst in by_sensor.values():
        lst.sort(key=lambda r: r.date)

    all_dates = sorted({r.date for r in readings})
    if target_date is None:
        target_date = all_dates[-1]
    elif target_date not in all_dates:
        return [], None

    idx = all_dates.index(target_date)
    prev_date = all_dates[idx - 1] if idx > 0 else None

    rows: list[CombinedRow] = []
    for pos_id, lst in by_sensor.items():
        curr_list = [r for r in lst if r.date == target_date]
        if not curr_list:
            continue
        curr = curr_list[0]
        prev_list = [r for r in lst if r.date == prev_date]
        prev = prev_list[0] if prev_list else None

        if curr.transfer_date is not None and curr.transfer_date < target_date:
            status = "НД"
        elif curr.noise is not None and curr.noise <= COMBINED_LOW_NOISE:
            status = "НЗ"
        else:
            status = "Р"

        temp_prev = round(prev.temp_c, 1) if prev and prev.temp_c is not None else None
        noise_prev = round(prev.noise, 0) if prev and prev.noise is not None else None

        if status == "НД":
            temp_curr = noise_curr = temp_delta = noise_delta = noise_pct = None
        else:
            temp_curr = round(curr.temp_c, 1) if curr.temp_c is not None else None
            noise_curr = round(curr.noise, 1) if curr.noise is not None else None
            temp_delta = (temp_curr - temp_prev) if temp_curr is not None and temp_prev is not None else None
            if noise_curr is not None and noise_prev is not None:
                noise_delta = noise_curr - noise_prev
                noise_pct = (noise_delta / noise_prev) if noise_prev else None
            else:
                noise_delta = noise_pct = None

        attention_date: date | None = None
        temp_flag = ""
        noise_flag = ""
        temp_alert = temp_delta is not None and abs(temp_delta) > COMBINED_TEMP_DELTA
        noise_alert = noise_pct is not None and abs(noise_pct) > COMBINED_NOISE_PCT
        if temp_alert or noise_alert:
            attention_date = curr.transfer_date
        if status != "НД":
            if temp_alert:
                temp_flag = f"{_fmt_num(temp_prev)}/{_fmt_num(temp_curr)}"
            if noise_alert:
                noise_flag = f"{_fmt_num(noise_prev)}/{_fmt_num(noise_curr)}"

        rows.append(CombinedRow(
            idx=0,
            status=status,
            pos_id=pos_id,
            serial_no=curr.serial_no or "",
            district=curr.district or (prev.district if prev else None) or "",
            network_pos=curr.network_pos or (prev.network_pos if prev else None) or "",
            address=curr.address or (prev.address if prev else None) or "",
            transfer_date=curr.transfer_date,
            transfer_time=curr.transfer_time,
            temp_prev=temp_prev,
            temp_curr=temp_curr,
            temp_delta=temp_delta,
            noise_prev=noise_prev,
            noise_curr=noise_curr,
            noise_delta=noise_delta,
            noise_pct=noise_pct,
            attention_date=attention_date,
            temp_flag=temp_flag,
            noise_flag=noise_flag,
        ))

    rows.sort(key=lambda r: (r.district, r.pos_id))
    for i, r in enumerate(rows, start=1):
        r.idx = i
    return rows, target_date


def _fmt_num(v: float | None) -> str:
    if v is None:
        return ""
    if float(v).is_integer():
        return str(int(v))
    return str(v)


def summarize_combined(rows: list[CombinedRow]) -> DistrictSummary:
    summary = DistrictSummary(name="")
    for r in rows:
        if r.status in summary.status_counts:
            summary.status_counts[r.status] += 1
        if r.temp_curr is not None:
            for label, pred in TEMP_RANGES:
                if pred(r.temp_curr):
                    summary.temp_counts[label] += 1
                    break
        if r.attention_date is not None:
            summary.attention_count += 1
        if r.temp_flag:
            summary.temp_flag_count += 1
        if r.noise_flag:
            summary.noise_flag_count += 1
    return summary


def summarize_by_district(rows: list[CombinedRow]) -> dict[str, DistrictSummary]:
    by_district: dict[str, list[CombinedRow]] = {}
    for r in rows:
        by_district.setdefault(base_district(r.district), []).append(r)

    result: dict[str, DistrictSummary] = {}
    for name, d_rows in sorted(by_district.items()):
        s = summarize_combined(d_rows)
        s.name = name
        result[name] = s
    return result
