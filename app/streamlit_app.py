from datetime import date
from typing import Any

import pandas as pd
import streamlit as st

from src.processing.analyzer import (
    SensorAlert,
    SensorAnalyzer,
    Thresholds,
    base_district,
    build_combined_rows,
    summarize_by_district,
)
from src.processing.csv_parser import CsvParser
from src.processing.export import (
    build_combined_data_excel,
    build_normalized_excel,
    build_protocols_workbook,
)
from src.settings import (
    APP_MODE,
    NOISE_DROP_PCT,
    NOISE_RISE_PCT,
    TEMP_DROP_C,
    TEMP_HIGH_C,
    TEMP_RISE_C,
)

_MIME_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


class WebApp:
    def __init__(self) -> None:
        self.parser = CsvParser()
        self.analyzer = SensorAnalyzer()

    def _alerts_to_df(self, alerts: list[SensorAlert]) -> pd.DataFrame:
        return pd.DataFrame([
            {
                "Датчик": a.pos_id,
                "Район": a.district,
                "Позиция сети": a.network_pos,
                "Адрес": a.address,
                "1. График": a.noise_line,
                "3. Температура": a.temp_line,
            }
            for a in alerts
        ])

    def _threshold_inputs(self) -> Thresholds:
        with st.expander("Пороги отклонений", expanded=True):
            c1, c2 = st.columns(2)
            with c1:
                noise_rise = st.number_input(
                    "Рост шума (%)", value=float(NOISE_RISE_PCT), step=1.0, min_value=0.1,
                    help="Прирост уровня шума относительно предыдущего дня",
                )
                temp_rise = st.number_input(
                    "Рост температуры (°С)", value=float(TEMP_RISE_C), step=0.5, min_value=0.1,
                )
                temp_high = st.number_input(
                    "Высокая температура (°С)", value=float(TEMP_HIGH_C), step=1.0, min_value=1.0,
                    help="Датчик попадает в протокол при достижении этого значения, даже без заметной динамики",
                )
            with c2:
                noise_drop = st.number_input(
                    "Снижение шума (%)", value=float(NOISE_DROP_PCT), step=1.0, max_value=-0.1,
                )
                temp_drop = st.number_input(
                    "Снижение температуры (°С)", value=float(TEMP_DROP_C), step=0.5, max_value=-0.1,
                )
        return Thresholds(
            noise_rise_pct=noise_rise,
            noise_drop_pct=noise_drop,
            temp_rise_c=temp_rise,
            temp_drop_c=temp_drop,
            temp_high_c=temp_high,
        )

    def _run_analysis(
        self,
        uploaded_files: list[Any],
        thresholds: Thresholds,
    ) -> tuple[list[Any], list[SensorAlert]]:
        all_readings = []
        errors: list[str] = []
        for f in uploaded_files:
            try:
                readings = self.parser.parse_uploaded(f)
                all_readings.extend(readings)
            except Exception as exc:
                errors.append(f"{f.name}: {exc}")

        if errors:
            for e in errors:
                st.warning(e)

        alerts = self.analyzer.analyze(all_readings, thresholds=thresholds)
        return all_readings, alerts

    def _render_results(
        self,
        readings: list[Any],
        alerts: list[SensorAlert],
        protocol_date: date,
    ) -> None:
        all_dates = sorted({r.date for r in readings})
        if not all_dates:
            st.warning("Нет данных для анализа.")
            return

        date_range = (
            f"{all_dates[0].strftime('%d.%m.%Y')} → {all_dates[-1].strftime('%d.%m.%Y')}"
            if len(all_dates) > 1
            else all_dates[0].strftime('%d.%m.%Y')
        )

        st.divider()
        m1, m2, m3 = st.columns(3)
        m1.metric("Дней загружено", len(all_dates), help=date_range)
        m2.metric("Датчиков всего", len({r.pos_id for r in readings}))
        m3.metric("Датчиков с отклонениями", len(alerts))

        # ── 1. Normalised data ───────────────────────────────────────────────────
        st.divider()
        with st.spinner("Формирование нормализованных данных..."):
            norm_bytes = build_normalized_excel(readings)
        st.download_button(
            label="Скачать нормализованные данные (.xlsx)",
            data=norm_bytes,
            file_name=f"нормализованные_данные_{protocol_date.strftime('%d_%m_%Y')}.xlsx",
            mime=_MIME_XLSX,
        )

        # ── 2 & 3. Combined data + protocols workbook ────────────────────────────
        with st.spinner("Формирование сводных данных..."):
            combined_rows, target_date = build_combined_rows(readings)

        cols = st.columns([1] * len(all_dates) + [len(all_dates)], gap="small")
        with st.spinner("Формирование данных по всем..."):
            for i, d in enumerate(all_dates):
                day_rows, _ = build_combined_rows(readings, target_date=d)
                day_bytes = build_combined_data_excel(day_rows, d)
                with cols[i]:
                    st.download_button(
                        label=f"Данные по всем {d.strftime('%d.%m.%Y')}",
                        data=day_bytes,
                        file_name=f"данные_по_всем_{d.strftime('%d_%m_%Y')}.xlsx",
                        mime=_MIME_XLSX,
                        key=f"combined_{d.isoformat()}",
                    )

        district_summaries = summarize_by_district(combined_rows)
        alerts_by_district: dict[str, list[SensorAlert]] = {name: [] for name in district_summaries}
        for a in alerts:
            alerts_by_district.setdefault(base_district(a.district), []).append(a)

        with st.spinner("Формирование протоколов..."):
            protocols_bytes = build_protocols_workbook(alerts_by_district, combined_rows, protocol_date)
        st.download_button(
            label="Скачать протоколы (.xlsx)",
            data=protocols_bytes,
            file_name=f"протоколы_{protocol_date.strftime('%d_%m_%Y')}.xlsx",
            mime=_MIME_XLSX,
        )

        if not alerts:
            st.info("По заданным порогам отклонений не обнаружено.")
            return

        # ── Summary table ─────────────────────────────────────────────────────
        with st.expander("Сводная таблица всех отклонений"):
            st.dataframe(self._alerts_to_df(alerts), use_container_width=True)

        # ── Per-district tabs ──────────────────────────────────────────────────
        district_names = sorted(alerts_by_district.keys())
        tabs = st.tabs(district_names)
        for tab, name in zip(tabs, district_names):
            with tab:
                d_alerts = alerts_by_district[name]
                st.caption(f"Датчиков с отклонениями: {len(d_alerts)}")
                st.dataframe(self._alerts_to_df(d_alerts), use_container_width=True)

        if APP_MODE == "debug":
            st.divider()
            st.caption(f"Дата анализа: {all_dates[-1]}, загружено датчиков: {len(set(r.pos_id for r in readings))}")

    def run(self) -> None:
        st.set_page_config(page_title="Генератор протоколов мониторинга", layout="wide")
        st.title("Генератор протоколов мониторинга сетей")

        if APP_MODE == "debug":
            st.caption("Режим: debug")

        st.session_state.setdefault("readings", None)
        st.session_state.setdefault("alerts", None)
        st.session_state.setdefault("protocol_date", None)

        # ── Inputs ────────────────────────────────────────────────────────────
        uploaded_files = st.file_uploader(
            "Загрузите CSV файлы (один или несколько дней)",
            type=["csv"],
            accept_multiple_files=True,
        )

        left, right = st.columns([2, 1])
        with left:
            thresholds = self._threshold_inputs()
        with right:
            st.write("")
            protocol_date = st.date_input(
                "Дата протокола",
                value=date.today(),
                help="Используется в заголовке Excel-файлов",
            )

        if not uploaded_files:
            return

        if st.button("Запустить анализ", type="primary"):
            try:
                with st.spinner("Парсинг CSV..."):
                    readings, alerts = self._run_analysis(uploaded_files, thresholds)
                st.session_state["readings"] = readings
                st.session_state["alerts"] = alerts
                st.session_state["protocol_date"] = protocol_date
            except Exception as exc:
                st.error(str(exc))
                if APP_MODE == "debug":
                    import traceback
                    st.code(traceback.format_exc())

        readings = st.session_state.get("readings")
        alerts = st.session_state.get("alerts")
        saved_date = st.session_state.get("protocol_date") or protocol_date

        if readings is not None and alerts is not None:
            self._render_results(readings, alerts, saved_date)


def main() -> None:
    WebApp().run()


if __name__ == "__main__":
    main()
