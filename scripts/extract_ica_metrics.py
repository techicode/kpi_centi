"""Extracción y validación de KPIs de ICA (Salud y Seguridad) desde data/KPI.xlsx.

Replica exactamente las reglas DAX de `1  Sustentabilidad.tmdl` (`HTML_KPI_ICA` y medidas base)
en modo solo lectura sobre `data/KPI.xlsx`.
"""

from __future__ import annotations

import json
from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl

DEFAULT_EXCEL_PATH = Path("data/KPI.xlsx")
SHEET_SUSTENTABILIDAD = "1. Sustentabilidad"
SHEET_ICA_METAS = "4. ICA Seguridad - Salud"

MESES_ES = (
    "",
    "enero",
    "febrero",
    "marzo",
    "abril",
    "mayo",
    "junio",
    "julio",
    "agosto",
    "septiembre",
    "octubre",
    "noviembre",
    "diciembre",
)
MESES_ABR = (
    "",
    "ENE",
    "FEB",
    "MAR",
    "ABR",
    "MAY",
    "JUN",
    "JUL",
    "AGO",
    "SEP",
    "OCT",
    "NOV",
    "DIC",
)


@dataclass(frozen=True)
class MonthRow:
    """Fila mensual real extraída de 1. Sustentabilidad + metas de hoja 4."""

    fecha: datetime
    dotacion: float
    hh_mensual: float
    rep_seg_mes: float
    rep_sal_mes: float
    meta_salud: float
    meta_seguridad: float


def _to_float(value: Any, default: float = 0.0) -> float:
    if value is None:
        return default
    try:
        return float(value)
    except (TypeError, ValueError):
        return default


def _load_metas_by_month(wb: openpyxl.Workbook) -> dict[tuple[int, int], tuple[float, float]]:
    """Lee metas dinámicas de la hoja `4. ICA Seguridad - Salud` (cols A, D y H)."""
    ws = wb[SHEET_ICA_METAS]
    raw: list[tuple[tuple[int, int], float | None, float | None]] = []

    for row in ws.iter_rows(min_row=4, max_col=8, values_only=True):
        fecha = row[0]
        if not isinstance(fecha, datetime):
            continue
        meta_sal = _to_float(row[3]) if row[3] is not None else None
        meta_seg = _to_float(row[7]) if row[7] is not None else None
        raw.append(((fecha.year, fecha.month), meta_sal, meta_seg))

    # FillDown -> FillUp igual que en Power Query
    last_sal: float | None = None
    last_seg: float | None = None
    down: list[tuple[tuple[int, int], float | None, float | None]] = []
    for ym, m_sal, m_seg in raw:
        if m_sal is not None:
            last_sal = m_sal
        if m_seg is not None:
            last_seg = m_seg
        down.append((ym, last_sal, last_seg))

    next_sal = 0.0
    next_seg = 0.0
    result: dict[tuple[int, int], tuple[float, float]] = {}
    for ym, m_sal, m_seg in reversed(down):
        if m_sal is not None:
            next_sal = m_sal
        if m_seg is not None:
            next_seg = m_seg
        result[ym] = (next_sal, next_seg)
    return result


def load_real_months(excel_path: Path = DEFAULT_EXCEL_PATH) -> list[MonthRow]:
    """Carga los meses reales (HORAS_HOMBRE_Mensual > 0) desde data/KPI.xlsx."""
    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    try:
        metas = _load_metas_by_month(wb)
        ws = wb[SHEET_SUSTENTABILIDAD]
        rows: list[MonthRow] = []

        # En 1. Sustentabilidad: B=1, C=2 (Dotacion Mens), F=5 (HH Mens), AP=41 (Rep Seg), AR=43 (Rep Sal)
        for row in ws.iter_rows(min_row=8, max_col=45, values_only=True):
            fecha = row[1]
            if not isinstance(fecha, datetime):
                continue
            hh_mensual = _to_float(row[5], default=0.0)
            if hh_mensual <= 0:
                continue

            ym = (fecha.year, fecha.month)
            meta_sal, meta_seg = metas.get(ym, (0.0, 0.0))
            rows.append(
                MonthRow(
                    fecha=fecha,
                    dotacion=_to_float(row[2], default=0.0),
                    hh_mensual=hh_mensual,
                    rep_seg_mes=_to_float(row[41], default=0.0),
                    rep_sal_mes=_to_float(row[43], default=0.0),
                    meta_salud=meta_sal,
                    meta_seguridad=meta_seg,
                )
            )
    finally:
        wb.close()

    rows.sort(key=lambda r: r.fecha)
    return rows


def _calc_ica(reportes: float, hh: float) -> float | None:
    if hh <= 0:
        return None
    return (reportes * 1_000_000.0) / hh


def _build_indicator_summary(
    *,
    nombre: str,
    ica_acum: float | None,
    ica_mes: float | None,
    ica_mes_ant: float | None,
    meta: float,
    rep_acum: float,
    rep_mes: float,
    rep_tot_acum: float,
    meses_reales: int,
    dotacion_actual: float,
    serie_12m: list[dict[str, Any]],
) -> dict[str, Any]:
    brecha = (ica_acum - meta) if (ica_acum is not None and meta > 0) else None
    brecha_pct = (brecha / meta) if (brecha is not None and meta > 0) else None
    cumple = bool(ica_acum is not None and meta > 0 and ica_acum >= meta)
    cumple_mensual = bool(ica_mes is not None and meta > 0 and ica_mes >= meta)
    mom_diff = (ica_mes - ica_mes_ant) if (ica_mes is not None and ica_mes_ant is not None) else None
    vals_12m = [p["acumulado"] for p in serie_12m if p["acumulado"] is not None]

    return {
        "nombre": nombre,
        "ica_acumulado": round(ica_acum, 1) if ica_acum is not None else None,
        "ica_mensual": round(ica_mes, 1) if ica_mes is not None else None,
        "ica_mensual_anterior": round(ica_mes_ant, 1) if ica_mes_ant is not None else None,
        "mom_diff": round(mom_diff, 1) if mom_diff is not None else None,
        "meta_vigente": int(round(meta)),
        "brecha": round(brecha, 1) if brecha is not None else None,
        "brecha_pct": round(brecha_pct * 100.0, 1) if brecha_pct is not None else None,
        "cumple_acumulado": cumple,
        "cumple_mensual": cumple_mensual,
        "reportes_acumulados": int(round(rep_acum)),
        "reportes_mes": int(round(rep_mes)),
        "promedio_mensual_reportes": round(rep_acum / meses_reales, 1) if meses_reales > 0 else 0.0,
        "reportes_por_100_trab": round((rep_mes * 100.0) / dotacion_actual, 1) if dotacion_actual > 0 else None,
        "participacion_ica_pct": round((rep_acum / rep_tot_acum) * 100.0, 1) if rep_tot_acum > 0 else 0.0,
        "min_12m": round(min(vals_12m), 1) if vals_12m else None,
        "max_12m": round(max(vals_12m), 1) if vals_12m else None,
        "serie_12m": serie_12m,
    }


def extract_ica_payload(excel_path: Path = DEFAULT_EXCEL_PATH) -> dict[str, Any]:
    """Genera el payload completo de ICA para el último mes real disponible."""
    rows = load_real_months(excel_path)
    if not rows:
        raise ValueError("No se encontraron meses reales con HORAS_HOMBRE_Mensual > 0.")

    latest = rows[-1]
    prev = rows[-2] if len(rows) >= 2 else None
    meses_reales = len(rows)

    hh_acum_running = 0.0
    rep_sal_acum_running = 0.0
    rep_seg_acum_running = 0.0
    history: list[dict[str, Any]] = []

    for r in rows:
        hh_acum_running += r.hh_mensual
        rep_sal_acum_running += r.rep_sal_mes
        rep_seg_acum_running += r.rep_seg_mes
        ica_sal_m = _calc_ica(r.rep_sal_mes, r.hh_mensual)
        ica_sal_a = _calc_ica(rep_sal_acum_running, hh_acum_running)
        ica_seg_m = _calc_ica(r.rep_seg_mes, r.hh_mensual)
        ica_seg_a = _calc_ica(rep_seg_acum_running, hh_acum_running)

        history.append(
            {
                "fecha": r.fecha.strftime("%Y-%m-%d"),
                "mes_corto": f"{MESES_ABR[r.fecha.month]}-{str(r.fecha.year)[-2:]}",
                "salud_mensual": round(ica_sal_m, 1) if ica_sal_m is not None else None,
                "salud_acum": round(ica_sal_a, 1) if ica_sal_a is not None else None,
                "salud_meta": int(round(r.meta_salud)),
                "seg_mensual": round(ica_seg_m, 1) if ica_seg_m is not None else None,
                "seg_acum": round(ica_seg_a, 1) if ica_seg_a is not None else None,
                "seg_meta": int(round(r.meta_seguridad)),
                "rep_salud": int(round(r.rep_sal_mes)),
                "rep_seguridad": int(round(r.rep_seg_mes)),
                "hh_mensual": int(round(r.hh_mensual)),
                "dotacion": int(round(r.dotacion)),
            }
        )

    last_12 = history[-12:]
    serie_sal_12 = [
        {"mes": h["mes_corto"], "mensual": h["salud_mensual"], "acumulado": h["salud_acum"], "meta": h["salud_meta"]}
        for h in last_12
    ]
    serie_seg_12 = [
        {"mes": h["mes_corto"], "mensual": h["seg_mensual"], "acumulado": h["seg_acum"], "meta": h["seg_meta"]}
        for h in last_12
    ]

    rep_tot_acum = rep_sal_acum_running + rep_seg_acum_running
    ica_sal_acum = _calc_ica(rep_sal_acum_running, hh_acum_running)
    ica_seg_acum = _calc_ica(rep_seg_acum_running, hh_acum_running)
    ica_sal_mes = _calc_ica(latest.rep_sal_mes, latest.hh_mensual)
    ica_seg_mes = _calc_ica(latest.rep_seg_mes, latest.hh_mensual)
    ica_sal_prev = _calc_ica(prev.rep_sal_mes, prev.hh_mensual) if prev else None
    ica_seg_prev = _calc_ica(prev.rep_seg_mes, prev.hh_mensual) if prev else None

    # Detectar cambio reciente de meta (ej. sep-26)
    meta_sal_cambio = next(
        (h["mes_corto"] for i, h in enumerate(history) if i > 0 and h["salud_meta"] != history[i - 1]["salud_meta"]),
        None,
    )
    meta_seg_cambio = next(
        (h["mes_corto"] for i, h in enumerate(history) if i > 0 and h["seg_meta"] != history[i - 1]["seg_meta"]),
        None,
    )

    return {
        "periodo": {
            "fecha_iso": latest.fecha.strftime("%Y-%m-%d"),
            "mes_abr": f"{MESES_ABR[latest.fecha.month]}-{str(latest.fecha.year)[-2:]}",
            "mes_nombre_largo": f"{MESES_ES[latest.fecha.month]} de {latest.fecha.year}",
            "meses_reales": meses_reales,
            "dotacion_mes": int(round(latest.dotacion)),
            "hh_mensual": int(round(latest.hh_mensual)),
            "hh_acumulado": int(round(hh_acum_running)),
            "reportes_totales_mes": int(round(latest.rep_sal_mes + latest.rep_seg_mes)),
            "reportes_totales_acum": int(round(rep_tot_acum)),
            "cambio_meta_salud_desde": meta_sal_cambio,
            "cambio_meta_seguridad_desde": meta_seg_cambio,
        },
        "ica_salud": _build_indicator_summary(
            nombre="ICA Salud",
            ica_acum=ica_sal_acum,
            ica_mes=ica_sal_mes,
            ica_mes_ant=ica_sal_prev,
            meta=latest.meta_salud,
            rep_acum=rep_sal_acum_running,
            rep_mes=latest.rep_sal_mes,
            rep_tot_acum=rep_tot_acum,
            meses_reales=meses_reales,
            dotacion_actual=latest.dotacion,
            serie_12m=serie_sal_12,
        ),
        "ica_seguridad": _build_indicator_summary(
            nombre="ICA Seguridad",
            ica_acum=ica_seg_acum,
            ica_mes=ica_seg_mes,
            ica_mes_ant=ica_seg_prev,
            meta=latest.meta_seguridad,
            rep_acum=rep_seg_acum_running,
            rep_mes=latest.rep_seg_mes,
            rep_tot_acum=rep_tot_acum,
            meses_reales=meses_reales,
            dotacion_actual=latest.dotacion,
            serie_12m=serie_seg_12,
        ),
        "ultimo_registro_crudo": asdict(latest) | {"fecha": latest.fecha.strftime("%Y-%m-%d")},
    }


if __name__ == "__main__":
    payload = extract_ica_payload()
    print(json.dumps(payload, indent=2, ensure_ascii=False))
