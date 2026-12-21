"""Generador local de vista previa del correo infográfico ICA.

Lee data/KPI.xlsx (solo lectura), aplica reglas de Business Analyst / Data Storytelling
y renderiza `templates/correo_ica_infografia.html` para inspección visual en navegador/Outlook.
"""

from __future__ import annotations

import argparse
import html
from pathlib import Path
from typing import Any

from extract_ica_metrics import DEFAULT_EXCEL_PATH, MESES_ES, extract_ica_payload

TEMPLATE_PATH = Path("templates/correo_ica_infografia.html")
DEFAULT_OUT_PATH = Path("output/preview_correo_ica.html")


def fmt_int(value: float | int) -> str:
    """Formatea enteros con separador de miles en estilo chileno (punto)."""
    return f"{int(round(value)):,}".replace(",", ".")


def fmt_dec(value: float, decimals: int = 1) -> str:
    """Formatea decimales en estilo chileno (punto miles, coma decimal)."""
    formatted = f"{value:,.{decimals}f}"
    return formatted.replace(",", "X").replace(".", ",").replace("X", ".")


def fmt_signed_dec(value: float, decimals: int = 1) -> str:
    sign = "+" if value > 0 else ("-" if value < 0 else "")
    return f"{sign}{fmt_dec(abs(value), decimals)}"


def _build_target_gauge_html(value: float, meta: float, accent_color: str) -> str:
    """Construye medidor HTML anclado a Meta=50% para que la relación vs meta sea inequívoca.

    - Mitad izquierda (0 -> 50%): progreso desde 0 hasta la meta vigente.
    - Marca central (2px oscuro): posición exacta de la Meta.
    - Mitad derecha (50% -> 100%): excedente sobre meta (escala hasta 2× meta).
    """
    if meta <= 0:
        return ""

    cumple = value >= meta
    fill_color = "#06A662" if cumple else "#E82D32"
    pct_vs_meta = value / meta  # 1.0 = justo en meta, 2.0 = doble de la meta

    if cumple:
        left_fill_w = 100
        # Mitad derecha: 1.0x -> 0%, 2.0x+ -> 100%
        surplus_ratio = min(1.0, max(0.06, pct_vs_meta - 1.0))
        right_fill_w = int(round(surplus_ratio * 100))
        right_rest_w = 100 - right_fill_w
        left_html = f'<td width="100%" height="8" bgcolor="{fill_color}" style="width: 100%; height: 8px; background-color: {fill_color}; font-size: 1px; line-height: 8px; mso-line-height-rule: exactly;">&nbsp;</td>'
        right_html = (
            f'<td width="{right_fill_w}%" height="8" bgcolor="{accent_color}" style="width: {right_fill_w}%; height: 8px; background-color: {accent_color}; font-size: 1px; line-height: 8px; mso-line-height-rule: exactly;">&nbsp;</td>'
            f'<td class="ica-bg-track" width="{right_rest_w}%" height="8" bgcolor="#E9EEF5" style="width: {right_rest_w}%; height: 8px; background-color: #E9EEF5; font-size: 1px; line-height: 8px; mso-line-height-rule: exactly;">&nbsp;</td>'
        )
    else:
        left_fill_w = max(4, min(98, int(round(pct_vs_meta * 100))))
        left_rest_w = 100 - left_fill_w
        left_html = (
            f'<td width="{left_fill_w}%" height="8" bgcolor="{fill_color}" style="width: {left_fill_w}%; height: 8px; background-color: {fill_color}; font-size: 1px; line-height: 8px; mso-line-height-rule: exactly;">&nbsp;</td>'
            f'<td class="ica-bg-track" width="{left_rest_w}%" height="8" bgcolor="#E9EEF5" style="width: {left_rest_w}%; height: 8px; background-color: #E9EEF5; font-size: 1px; line-height: 8px; mso-line-height-rule: exactly;">&nbsp;</td>'
        )
        right_html = '<td class="ica-bg-track" width="100%" height="8" bgcolor="#E9EEF5" style="width: 100%; height: 8px; background-color: #E9EEF5; font-size: 1px; line-height: 8px; mso-line-height-rule: exactly;">&nbsp;</td>'

    return f"""<table role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" style="width: 100%; border-collapse: collapse; margin-top: 10px;">
  <tr>
    <td width="49%" valign="middle" style="width: 49%; padding: 0;">
      <table role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" style="width: 100%; border-collapse: collapse;">
        <tr>{left_html}</tr>
      </table>
    </td>
    <td class="ica-bg-navy" width="2" height="12" bgcolor="#0A2B43" style="width: 2px; height: 12px; background-color: #0A2B43; font-size: 1px; line-height: 12px; mso-line-height-rule: exactly;">&nbsp;</td>
    <td width="49%" valign="middle" style="width: 49%; padding: 0;">
      <table role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" style="width: 100%; border-collapse: collapse;">
        <tr>{right_html}</tr>
      </table>
    </td>
  </tr>
</table>
<table role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" style="width: 100%; border-collapse: collapse;">
  <tr>
    <td class="ica-tx-muted" width="33%" style="font-family: Arial, Calibri, sans-serif; font-size: 10px; color: #475569; padding-top: 4px;">0</td>
    <td class="ica-tx-navy" width="34%" align="center" style="font-family: Arial, Calibri, sans-serif; font-size: 10px; font-weight: bold; color: #0A2B43; padding-top: 4px;">Meta: {fmt_int(meta)}</td>
    <td class="ica-tx-muted" width="33%" align="right" style="font-family: Arial, Calibri, sans-serif; font-size: 10px; color: #475569; padding-top: 4px;">2&times; ({fmt_int(meta * 2)})</td>
  </tr>
</table>"""


def _build_verdict(payload: dict[str, Any]) -> tuple[str, str, str, str]:
    sal = payload["ica_salud"]
    seg = payload["ica_seguridad"]
    mes_largo = payload["periodo"]["mes_nombre_largo"]

    if sal["cumple_acumulado"] and seg["cumple_acumulado"]:
        badge = "DESEMPEÑO SOBRE META EN AMBOS INDICADORES"
        bg, color = "#E6F6EE", "#06A662"
        texto = (
            f"En <strong>{mes_largo}</strong>, ambos indicadores proactivos superan las metas vigentes de Minera Centinela: "
            f"<strong>ICA Salud</strong> acumula <strong>{fmt_dec(sal['ica_acumulado'])}</strong> "
            f"({fmt_signed_dec(sal['brecha_pct'])}% sobre meta {sal['meta_vigente']}) e "
            f"<strong>ICA Seguridad</strong> alcanza <strong>{fmt_dec(seg['ica_acumulado'])}</strong> "
            f"({fmt_signed_dec(seg['brecha_pct'])}% sobre meta {seg['meta_vigente']})."
        )
    elif not sal["cumple_acumulado"] and not seg["cumple_acumulado"]:
        badge = "ALERTA: AMBOS INDICADORES BAJO META VIGENTE"
        bg, color = "#FDEAEA", "#E82D32"
        texto = (
            f"En <strong>{mes_largo}</strong>, tanto <strong>ICA Salud</strong> ({fmt_dec(sal['ica_acumulado'])} vs meta {sal['meta_vigente']}) "
            f"como <strong>ICA Seguridad</strong> ({fmt_dec(seg['ica_acumulado'])} vs meta {seg['meta_vigente']}) "
            f"se ubican bajo la meta exigida. Se requiere reforzar la reportabilidad preventiva y el cierre oportuno de tareas en SAP."
        )
    else:
        cumple = sal if sal["cumple_acumulado"] else seg
        alerta = seg if sal["cumple_acumulado"] else sal
        badge = f"ATENCIÓN: {alerta['nombre'].upper()} BAJO META"
        bg, color = "#FEF3C7", "#B45309"
        texto = (
            f"En <strong>{mes_largo}</strong>, <strong>{cumple['nombre']}</strong> cumple sobre la meta "
            f"({fmt_dec(cumple['ica_acumulado'])} vs {cumple['meta_vigente']}), mientras que "
            f"<strong>{alerta['nombre']}</strong> registra <strong>{fmt_dec(alerta['ica_acumulado'])}</strong> "
            f"({fmt_signed_dec(alerta['brecha_pct'])}% frente a meta {alerta['meta_vigente']})."
        )
    return badge, bg, color, texto


def _mom_color(ind: dict[str, Any]) -> str:
    mom = ind["mom_diff"]
    prev = ind["ica_mensual_anterior"]
    if mom is None or prev in (None, 0):
        return "#475569"
    pct_change = mom / prev
    if mom > 0 and pct_change >= 0.02:
        return "#06A662"
    if mom < 0 and (pct_change <= -0.05 or not ind["cumple_mensual"]):
        return "#B45309"
    return "#475569"


def _build_analysis(ind: dict[str, Any], is_salud: bool) -> str:
    acum = fmt_dec(ind["ica_acumulado"])
    mes = fmt_dec(ind["ica_mensual"])
    meta = fmt_int(ind["meta_vigente"])
    mom = ind["mom_diff"]
    mom_val = fmt_signed_dec(mom) if mom is not None else "0,0"

    if mom is not None and ind["ica_mensual_anterior"]:
        pct_change = mom / ind["ica_mensual_anterior"]
        if abs(pct_change) < 0.02:
            mom_desc = f"estable vs. mes anterior: {mom_val} pts"
        elif mom > 0:
            mom_desc = f"alza de {mom_val} pts vs. mes anterior"
        else:
            mom_desc = f"variaci&oacute;n de {mom_val} pts vs. mes anterior"
    else:
        mom_desc = "sin comparativo previo"

    if ind["cumple_acumulado"] and ind["cumple_mensual"]:
        return (
            f"Tanto el resultado mensual (<strong>{mes}</strong>, {mom_desc}) "
            f"como el acumulado (<strong>{acum}</strong>) superan ampliamente la meta vigente de <strong>{meta}</strong>, "
            f"evidenciando una participaci&oacute;n sostenida del contrato en "
            f"{'salud ocupacional' if is_salud else 'identificaci&oacute;n y control preventivo de riesgos'}."
        )
    if ind["cumple_acumulado"] and not ind["cumple_mensual"]:
        return (
            f"El acumulado (<strong>{acum}</strong>) se mantiene sobre la meta de <strong>{meta}</strong>, "
            f"aunque el mes cerr&oacute; en <strong>{mes}</strong> ({mom_desc}), "
            f"por lo que conviene reforzar el ritmo de reportes durante el pr&oacute;ximo per&iacute;odo."
        )
    return (
        f"El acumulado (<strong>{acum}</strong>) se sit&uacute;a bajo la meta de <strong>{meta}</strong> "
        f"(brecha {fmt_signed_dec(ind['brecha'])} pts) con un resultado mensual de <strong>{mes}</strong>. "
        f"Es prioritario activar inspecciones en terreno y carga oportuna de hallazgos en SAP."
    )


def _build_6m_rows_html(payload: dict[str, Any]) -> str:
    sal_6m = payload["ica_salud"]["serie_12m"][-6:]
    seg_6m = payload["ica_seguridad"]["serie_12m"][-6:]

    max_sal = max(max((p["mensual"] or 0, p["acumulado"] or 0, p["meta"] or 0) for p in sal_6m), default=1)
    max_seg = max(max((p["mensual"] or 0, p["acumulado"] or 0, p["meta"] or 0) for p in seg_6m), default=1)

    rows_html: list[str] = []
    for i, (ps, pg) in enumerate(zip(sal_6m, seg_6m)):
        is_latest = i == len(sal_6m) - 1
        meta_changed = (
            (i > 0 and (ps["meta"] != sal_6m[i - 1]["meta"] or pg["meta"] != seg_6m[i - 1]["meta"]))
            or ps["mes"] == payload["periodo"]["cambio_meta_salud_desde"]
        )
        row_bg = "#F1F7FC" if is_latest else ("#FFFBEB" if meta_changed else "#FFFFFF")
        row_cls = "ica-bg-latest" if is_latest else ("ica-bg-hito" if meta_changed else "ica-bg-white")
        border_bottom = "1px solid #EEF2F7" if i < len(sal_6m) - 1 else "none"

        sal_w = max(4, min(100, int(round(((ps["mensual"] or 0) / max_sal) * 100))))
        seg_w = max(4, min(100, int(round(((pg["mensual"] or 0) / max_seg) * 100))))
        sal_bar_col = "#007BC4" if (ps["mensual"] or 0) >= ps["meta"] else "#D97706"
        seg_bar_col = "#1C2C5C" if (pg["mensual"] or 0) >= pg["meta"] else "#D97706"

        tag_html = ""
        if meta_changed:
            tag_html = "<div class='ica-tx-amber' style='font-size: 9px; font-weight: bold; color: #B45309; margin-top: 2px;'>ALZA META</div>"
        elif is_latest:
            tag_html = "<div class='ica-tx-blue' style='font-size: 9px; font-weight: bold; color: #007BC4; margin-top: 2px;'>CIERRE</div>"

        rows_html.append(
            f"""<tr class="{row_cls}" bgcolor="{row_bg}" style="background-color: {row_bg};">
  <td class="ica-tx-navy" valign="middle" style="padding: 8px 4px; border-bottom: {border_bottom}; font-family: Arial, Calibri, sans-serif; font-size: 11px; font-weight: bold; color: #0A2B43;">
    {ps["mes"]}{tag_html}
  </td>
  <td valign="middle" style="padding: 8px 8px; border-bottom: {border_bottom};">
    <table role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" style="width: 100%; border-collapse: collapse;">
      <tr>
        <td class="ica-tx-navy" style="font-family: Arial, Calibri, sans-serif; font-size: 11px; color: #0A2B43; padding-bottom: 3px;">
          Acum: <strong>{fmt_dec(ps["acumulado"])}</strong> &middot; Mes: {fmt_dec(ps["mensual"])} <span class="ica-tx-muted" style="color: #475569;">(Meta {ps["meta"]})</span>
        </td>
      </tr>
      <tr>
        <td>
          <table class="ica-bg-track" role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" bgcolor="#E9EEF5" style="width: 100%; background-color: #E9EEF5; border-collapse: collapse;">
            <tr>
              <td width="{sal_w}%" height="5" bgcolor="{sal_bar_col}" style="width: {sal_w}%; height: 5px; background-color: {sal_bar_col}; font-size: 1px; line-height: 5px; mso-line-height-rule: exactly;">&nbsp;</td>
              <td height="5" style="height: 5px; font-size: 1px; line-height: 5px; mso-line-height-rule: exactly;">&nbsp;</td>
            </tr>
          </table>
        </td>
      </tr>
    </table>
  </td>
  <td valign="middle" style="padding: 8px 0 8px 12px; border-bottom: {border_bottom};">
    <table role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" style="width: 100%; border-collapse: collapse;">
      <tr>
        <td class="ica-tx-navy" style="font-family: Arial, Calibri, sans-serif; font-size: 11px; color: #0A2B43; padding-bottom: 3px;">
          Acum: <strong>{fmt_dec(pg["acumulado"])}</strong> &middot; Mes: {fmt_dec(pg["mensual"])} <span class="ica-tx-muted" style="color: #475569;">(Meta {pg["meta"]})</span>
        </td>
      </tr>
      <tr>
        <td>
          <table class="ica-bg-track" role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" bgcolor="#E9EEF5" style="width: 100%; background-color: #E9EEF5; border-collapse: collapse;">
            <tr>
              <td width="{seg_w}%" height="5" bgcolor="{seg_bar_col}" style="width: {seg_w}%; height: 5px; background-color: {seg_bar_col}; font-size: 1px; line-height: 5px; mso-line-height-rule: exactly;">&nbsp;</td>
              <td height="5" style="height: 5px; font-size: 1px; line-height: 5px; mso-line-height-rule: exactly;">&nbsp;</td>
            </tr>
          </table>
        </td>
      </tr>
    </table>
  </td>
</tr>"""
        )
    return "\n".join(rows_html)


def _build_reflexion_block(reflexion_texto: str | None) -> str:
    if not reflexion_texto or not reflexion_texto.strip():
        return ""
    safe_lines = "<br />".join(html.escape(line.strip()) for line in reflexion_texto.strip().splitlines() if line.strip())
    return f"""<tr>
  <td class="ica-bg-ref" bgcolor="#F6FAEE" style="padding: 14px 28px; background-color: #F6FAEE; border-top: 1px solid #D9E8BC;">
    <div class="ica-tx-ref" style="font-family: Arial, Calibri, sans-serif; font-size: 11px; font-weight: bold; color: #3E6B12; text-transform: uppercase; letter-spacing: 0.4px; margin-bottom: 5px;">
      Reflexi&oacute;n y L&iacute;neas de Acci&oacute;n del Per&iacute;odo
    </div>
    <div class="ica-tx-body" style="font-family: Arial, Calibri, sans-serif; font-size: 12px; line-height: 1.55; color: #1E293B;">
      {safe_lines}
    </div>
  </td>
</tr>"""


def _format_mes_titulo(fecha_iso: str) -> str:
    year, month, _ = fecha_iso.split("-")
    return f"{MESES_ES[int(month)].capitalize()} {year}"


def render_email_html(
    payload: dict[str, Any],
    reflexion_texto: str | None = None,
    template_path: Path = TEMPLATE_PATH,
) -> str:
    """Rellena `templates/correo_ica_infografia.html` con un payload de ICA."""
    p = payload["periodo"]
    sal = payload["ica_salud"]
    seg = payload["ica_seguridad"]

    ver_badge, ver_bg, ver_color, ver_texto = _build_verdict(payload)
    sal_ok = sal["cumple_acumulado"]
    seg_ok = seg["cumple_acumulado"]

    cambio_sal = p.get("cambio_meta_salud_desde")
    hito_leyenda = (
        f"Hito {cambio_sal}: Salud 20&rarr;60 &middot; Seg. 100&rarr;400"
        if cambio_sal
        else "Serie mensual reciente"
    )

    sal_part_int = max(1, min(99, int(round(sal["participacion_ica_pct"]))))
    seg_part_int = 100 - sal_part_int

    replacements = {
        "{{MES_ABR}}": p["mes_abr"],
        "{{MES_TITULO}}": _format_mes_titulo(p["fecha_iso"]),
        "{{DOTACION_MES}}": fmt_int(p["dotacion_mes"]),
        "{{HH_MENSUAL}}": fmt_int(p["hh_mensual"]),
        "{{HH_ACUMULADO}}": fmt_int(p["hh_acumulado"]),
        "{{REP_TOTAL_MES}}": fmt_int(p["reportes_totales_mes"]),
        "{{REP_TOTAL_ACUM}}": fmt_int(p["reportes_totales_acum"]),
        "{{VEREDICTO_BADGE}}": ver_badge,
        "{{VEREDICTO_BG}}": ver_bg,
        "{{VEREDICTO_COLOR}}": ver_color,
        "{{VEREDICTO_TEXTO}}": ver_texto,
        # ICA Salud
        "{{SAL_PILL_BG}}": "#E6F6EE" if sal_ok else "#FDEAEA",
        "{{SAL_PILL_COLOR}}": "#06A662" if sal_ok else "#E82D32",
        "{{SAL_PILL_TXT}}": f"{'CUMPLE' if sal_ok else 'BAJO META'} &middot; META {fmt_int(sal['meta_vigente'])}",
        "{{SAL_ACUM}}": fmt_dec(sal["ica_acumulado"]),
        "{{SAL_MES}}": fmt_dec(sal["ica_mensual"]),
        "{{SAL_META}}": fmt_int(sal["meta_vigente"]),
        "{{SAL_BRECHA_ABS}}": f"{fmt_signed_dec(sal['brecha'])} pts",
        "{{SAL_BRECHA_PCT}}": f"{fmt_signed_dec(sal['brecha_pct'])}%",
        "{{SAL_BRECHA_COLOR}}": "#06A662" if sal_ok else "#E82D32",
        "{{SAL_GAUGE_HTML}}": _build_target_gauge_html(sal["ica_acumulado"], sal["meta_vigente"], "#007BC4"),
        "{{SAL_MOM}}": f"{fmt_signed_dec(sal['mom_diff'])} pts" if sal["mom_diff"] is not None else "—",
        "{{SAL_MOM_COLOR}}": _mom_color(sal),
        "{{SAL_REP_ACUM}}": fmt_int(sal["reportes_acumulados"]),
        "{{SAL_REP_MES}}": fmt_int(sal["reportes_mes"]),
        "{{SAL_REP_PROM}}": fmt_dec(sal["promedio_mensual_reportes"]),
        "{{SAL_PART_PCT}}": f"{fmt_dec(sal['participacion_ica_pct'])}%",
        "{{SAL_PART_INT}}": str(sal_part_int),
        # ICA Seguridad
        "{{SEG_PILL_BG}}": "#E6F6EE" if seg_ok else "#FDEAEA",
        "{{SEG_PILL_COLOR}}": "#06A662" if seg_ok else "#E82D32",
        "{{SEG_PILL_TXT}}": f"{'CUMPLE' if seg_ok else 'BAJO META'} &middot; META {fmt_int(seg['meta_vigente'])}",
        "{{SEG_ACUM}}": fmt_dec(seg["ica_acumulado"]),
        "{{SEG_MES}}": fmt_dec(seg["ica_mensual"]),
        "{{SEG_META}}": fmt_int(seg["meta_vigente"]),
        "{{SEG_BRECHA_ABS}}": f"{fmt_signed_dec(seg['brecha'])} pts",
        "{{SEG_BRECHA_PCT}}": f"{fmt_signed_dec(seg['brecha_pct'])}%",
        "{{SEG_BRECHA_COLOR}}": "#06A662" if seg_ok else "#E82D32",
        "{{SEG_GAUGE_HTML}}": _build_target_gauge_html(seg["ica_acumulado"], seg["meta_vigente"], "#1C2C5C"),
        "{{SEG_MOM}}": f"{fmt_signed_dec(seg['mom_diff'])} pts" if seg["mom_diff"] is not None else "—",
        "{{SEG_MOM_COLOR}}": _mom_color(seg),
        "{{SEG_REP_ACUM}}": fmt_int(seg["reportes_acumulados"]),
        "{{SEG_REP_MES}}": fmt_int(seg["reportes_mes"]),
        "{{SEG_REP_X100}}": fmt_dec(seg["reportes_por_100_trab"]) if seg["reportes_por_100_trab"] is not None else "—",
        "{{SEG_PART_PCT}}": f"{fmt_dec(seg['participacion_ica_pct'])}%",
        "{{SEG_PART_INT}}": str(seg_part_int),
        # Evolucion y analisis
        "{{HITO_META_LEYENDA}}": hito_leyenda,
        "{{FILAS_6M_HTML}}": _build_6m_rows_html(payload),
        "{{ANALISIS_SALUD}}": _build_analysis(sal, is_salud=True),
        "{{ANALISIS_SEGURIDAD}}": _build_analysis(seg, is_salud=False),
        "{{BLOQUE_REFLEXION_HTML}}": _build_reflexion_block(reflexion_texto),
    }

    html_out = template_path.read_text(encoding="utf-8")
    for token, value in replacements.items():
        html_out = html_out.replace(token, value)
    return html_out


def main() -> None:
    parser = argparse.ArgumentParser(description="Genera vista previa HTML del correo infográfico ICA.")
    parser.add_argument("--excel", type=Path, default=DEFAULT_EXCEL_PATH, help="Ruta a KPI.xlsx")
    parser.add_argument("--out", type=Path, default=DEFAULT_OUT_PATH, help="Ruta de salida HTML")
    parser.add_argument("--reflexion", type=str, default=None, help="Texto opcional de reflexión/compromisos")
    args = parser.parse_args()

    payload = extract_ica_payload(args.excel)
    rendered = render_email_html(payload, reflexion_texto=args.reflexion)
    args.out.parent.mkdir(parents=True, exist_ok=True)
    args.out.write_text(rendered, encoding="utf-8")
    print(f"Vista previa generada: {args.out.resolve()}")


if __name__ == "__main__":
    main()
