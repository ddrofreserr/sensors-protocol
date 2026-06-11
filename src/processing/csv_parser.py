import re
import tempfile
from dataclasses import dataclass
from datetime import date, datetime, time
from pathlib import Path
from typing import Any

import pandas as pd


@dataclass
class SensorReading:
    pos_id: str
    date: date
    district: str | None
    network_pos: str | None
    address: str | None
    temp_c: float | None
    noise: float | None
    status: str | None
    serial_no: str | None
    transfer_date: date | None = None
    transfer_time: time | None = None
    signal: float | None = None
    audio: float | None = None


# Maps normalised column name → canonical field
_COL_MAP: dict[str, str] = {
    "регистратор": "pos_id",
    "серийный №": "serial_no",
    "серийн. №": "serial_no",
    "другая информация 1": "district",
    "рте": "district",
    "гидрант / задвижка": "network_pos",
    "поз.\nна сети": "network_pos",
    "поз. на сети": "network_pos",
    "поз.на сети": "network_pos",
    "позиция на сети": "network_pos",
    "№ / улица ": "address",
    "№ / улица": "address",
    "адрес": "address",
    "последняя передача": "last_transfer",
    "статус": "status",
    "температура": "temp_raw",
    "последнее измеренное значение": "noise",
    "зн-е": "noise",
    "сигнал": "signal",
    "аудио": "audio",
}


def _norm(name: Any) -> str:
    return str(name or "").strip().lower()


def _parse_temp(raw: Any) -> float | None:
    if raw is None:
        return None
    m = re.search(r"([\d.]+)", str(raw))
    if m:
        try:
            return float(m.group(1))
        except ValueError:
            return None
    return None


def _parse_noise(raw: Any) -> float | None:
    if raw is None:
        return None
    try:
        v = float(str(raw).replace(",", "."))
        return v if v >= 0 else None
    except (ValueError, TypeError):
        return None


def _parse_signal(raw: Any) -> float | None:
    if raw is None:
        return None
    m = re.search(r"(-?[\d.,]+)", str(raw))
    if not m:
        return None
    try:
        return float(m.group(1).replace(",", "."))
    except ValueError:
        return None


def _parse_audio(raw: Any) -> float | None:
    if raw is None:
        return None
    try:
        return float(str(raw).replace(",", "."))
    except (ValueError, TypeError):
        return None


def _parse_transfer(raw: Any) -> tuple[date | None, time | None]:
    if raw is None:
        return None, None
    s = str(raw).strip()
    if not s:
        return None, None
    for fmt in ("%d.%m.%Y %H:%M:%S", "%d.%m.%Y %H:%M"):
        try:
            dt = datetime.strptime(s, fmt)
            return dt.date(), dt.time()
        except ValueError:
            continue
    return None, None


def parse_date_from_filename(filename: str) -> date | None:
    m = re.search(r"(\d{2})_(\d{2})_(\d{2})", filename)
    if not m:
        return None
    day, month, year_short = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        return date(2000 + year_short, month, day)
    except ValueError:
        return None


def _map_columns(df: pd.DataFrame) -> dict[str, str]:
    """Returns mapping canonical_field → actual_df_column for matched columns."""
    result: dict[str, str] = {}
    for col in df.columns:
        canonical = _COL_MAP.get(_norm(col))
        if canonical and canonical not in result:
            result[canonical] = col
    return result


class CsvParser:
    def parse_file(self, path: Path, file_date: date | None = None) -> list[SensorReading]:
        if file_date is None:
            file_date = parse_date_from_filename(path.name)
        if file_date is None:
            raise ValueError(f"Не удалось определить дату из имени файла: {path.name!r}")

        try:
            df = pd.read_csv(path, sep=";", quotechar='"', dtype=str)
        except Exception:
            df = pd.read_csv(path, sep=",", quotechar='"', dtype=str)

        df.columns = [str(c).strip() for c in df.columns]
        col_map = _map_columns(df)

        pos_col = col_map.get("pos_id")
        if not pos_col:
            return []

        def get(row: pd.Series, field: str) -> Any:
            col = col_map.get(field)
            return row[col] if col and col in row.index else None

        readings: list[SensorReading] = []
        for _, row in df.iterrows():
            pos_id = str(row.get(pos_col, "") or "").strip()
            if not pos_id or not pos_id.lower().startswith("pos"):
                continue

            transfer_date, transfer_time = _parse_transfer(get(row, "last_transfer"))

            readings.append(SensorReading(
                pos_id=pos_id,
                date=file_date,
                district=str(get(row, "district") or "").strip() or None,
                network_pos=str(get(row, "network_pos") or "").strip() or None,
                address=str(get(row, "address") or "").strip() or None,
                temp_c=_parse_temp(get(row, "temp_raw")),
                noise=_parse_noise(get(row, "noise")),
                status=str(get(row, "status") or "").strip() or None,
                serial_no=str(get(row, "serial_no") or "").strip() or None,
                transfer_date=transfer_date,
                transfer_time=transfer_time,
                signal=_parse_signal(get(row, "signal")),
                audio=_parse_audio(get(row, "audio")),
            ))

        return readings

    def parse_uploaded(self, uploaded_file: Any) -> list[SensorReading]:
        """Parse a Streamlit UploadedFile object."""
        file_date = parse_date_from_filename(uploaded_file.name)
        if file_date is None:
            raise ValueError(f"Не удалось определить дату из имени файла: {uploaded_file.name!r}")
        suffix = Path(uploaded_file.name).suffix or ".csv"
        with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
            tmp.write(uploaded_file.getbuffer())
            tmp_path = Path(tmp.name)
        return self.parse_file(tmp_path, file_date=file_date)
