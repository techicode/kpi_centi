"""Genera la plantilla HTML final lista para pegar en Power Automate.

Convierte todos los tokens `{{TOKEN}}` de `templates/correo_ica_infografia.html`
en expresiones nativas `@{outputs('Ejecutar_script')?['result']?['...']}`
(y `@{outputs('Compose_Reflexion')}` para el bloque opcional de reflexión).
"""

from __future__ import annotations

import re
from pathlib import Path

SOURCE_TEMPLATE = Path("templates/correo_ica_infografia.html")
POWER_AUTOMATE_TEMPLATE = Path("templates/correo_ica_power_automate.html")

TOKEN_TO_FIELD: dict[str, str] = {
    "MES_ABR": "mes_abr",
    "MES_TITULO": "mes_titulo",
    "DOTACION_MES": "dotacion_mes",
    "HH_MENSUAL": "hh_mensual",
    "HH_ACUMULADO": "hh_acumulado",
    "REP_TOTAL_MES": "rep_total_mes",
    "REP_TOTAL_ACUM": "rep_total_acum",
    "VEREDICTO_BADGE": "veredicto_badge",
    "VEREDICTO_BG": "veredicto_bg",
    "VEREDICTO_COLOR": "veredicto_color",
    "VEREDICTO_TEXTO": "veredicto_texto",
    "SAL_PILL_BG": "sal_pill_bg",
    "SAL_PILL_COLOR": "sal_pill_color",
    "SAL_PILL_TXT": "sal_pill_txt",
    "SAL_ACUM": "sal_acum",
    "SAL_MES": "sal_mes",
    "SAL_META": "sal_meta",
    "SAL_BRECHA_ABS": "sal_brecha_abs",
    "SAL_BRECHA_PCT": "sal_brecha_pct",
    "SAL_BRECHA_COLOR": "sal_brecha_color",
    "SAL_GAUGE_HTML": "sal_gauge_html",
    "SAL_MOM": "sal_mom",
    "SAL_MOM_COLOR": "sal_mom_color",
    "SAL_REP_ACUM": "sal_rep_acum",
    "SAL_REP_MES": "sal_rep_mes",
    "SAL_REP_PROM": "sal_rep_prom",
    "SAL_PART_PCT": "sal_part_pct",
    "SAL_PART_INT": "sal_part_int",
    "SEG_PILL_BG": "seg_pill_bg",
    "SEG_PILL_COLOR": "seg_pill_color",
    "SEG_PILL_TXT": "seg_pill_txt",
    "SEG_ACUM": "seg_acum",
    "SEG_MES": "seg_mes",
    "SEG_META": "seg_meta",
    "SEG_BRECHA_ABS": "seg_brecha_abs",
    "SEG_BRECHA_PCT": "seg_brecha_pct",
    "SEG_BRECHA_COLOR": "seg_brecha_color",
    "SEG_GAUGE_HTML": "seg_gauge_html",
    "SEG_MOM": "seg_mom",
    "SEG_MOM_COLOR": "seg_mom_color",
    "SEG_REP_ACUM": "seg_rep_acum",
    "SEG_REP_MES": "seg_rep_mes",
    "SEG_REP_X100": "seg_rep_x100",
    "SEG_PART_PCT": "seg_part_pct",
    "SEG_PART_INT": "seg_part_int",
    "HITO_META_LEYENDA": "hito_meta_leyenda",
    "FILAS_6M_HTML": "filas_6m_html",
    "ANALISIS_SALUD": "analisis_salud",
    "ANALISIS_SEGURIDAD": "analisis_seguridad",
}


def build_power_automate_html(
    source_path: Path = SOURCE_TEMPLATE,
    output_path: Path = POWER_AUTOMATE_TEMPLATE,
) -> Path:
    """Genera `templates/correo_ica_power_automate.html` a partir de la plantilla base."""
    content = source_path.read_text(encoding="utf-8")

    for token, field in TOKEN_TO_FIELD.items():
        expr = f"@{{outputs('Ejecutar_script')?['body/result']?['{field}']}}"
        content = content.replace(f"{{{{{token}}}}}", expr)

    content = content.replace(
        "{{BLOQUE_REFLEXION_HTML}}",
        "@{outputs('Compose_Reflexion')}",
    )

    leftover = re.findall(r"\{\{[A-Z0-9_]+\}\}", content)
    if leftover:
        raise ValueError(f"Quedaron tokens sin mapear: {leftover}")

    output_path.write_text(content, encoding="utf-8")
    return output_path


if __name__ == "__main__":
    out = build_power_automate_html()
    print(f"Plantilla Power Automate generada: {out.resolve()}")
