/**
 * Office Script para Power Automate (Excel Online Business -> Ejecutar script).
 * Lee en modo solo lectura las hojas "1. Sustentabilidad" y "4. ICA Seguridad - Salud"
 * de "260601 - KPI Sustentabilidad Centinela 1.xlsx" y devuelve todas las métricas,
 * textos analíticos y bloques HTML de barras listos para la plantilla de correo.
 */
interface MonthData {
  year: number;
  month: number;
  mesAbr: string;
  mesTitulo: string;
  mesNombreLargo: string;
  dotacion: number;
  hhMensual: number;
  repSegMes: number;
  repSalMes: number;
  metaSalud: number;
  metaSeguridad: number;
}

interface IcaEmailPayload {
  valido: boolean;
  error_mensaje: string;
  mes_abr: string;
  mes_titulo: string;
  mes_nombre_largo: string;
  dotacion_mes: string;
  hh_mensual: string;
  hh_acumulado: string;
  rep_total_mes: string;
  rep_total_acum: string;
  veredicto_badge: string;
  veredicto_bg: string;
  veredicto_color: string;
  veredicto_texto: string;
  sal_pill_bg: string;
  sal_pill_color: string;
  sal_pill_txt: string;
  sal_acum: string;
  sal_mes: string;
  sal_meta: string;
  sal_brecha_abs: string;
  sal_brecha_pct: string;
  sal_brecha_color: string;
  sal_gauge_html: string;
  sal_mom: string;
  sal_mom_color: string;
  sal_rep_acum: string;
  sal_rep_mes: string;
  sal_rep_prom: string;
  sal_part_pct: string;
  sal_part_int: string;
  seg_pill_bg: string;
  seg_pill_color: string;
  seg_pill_txt: string;
  seg_acum: string;
  seg_mes: string;
  seg_meta: string;
  seg_brecha_abs: string;
  seg_brecha_pct: string;
  seg_brecha_color: string;
  seg_gauge_html: string;
  seg_mom: string;
  seg_mom_color: string;
  seg_rep_acum: string;
  seg_rep_mes: string;
  seg_rep_x100: string;
  seg_part_pct: string;
  seg_part_int: string;
  hito_meta_leyenda: string;
  filas_6m_html: string;
  analisis_salud: string;
  analisis_seguridad: string;
}

const MESES_ES = [
  "", "enero", "febrero", "marzo", "abril", "mayo", "junio",
  "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"
];

const MESES_ABR = [
  "", "ENE", "FEB", "MAR", "ABR", "MAY", "JUN",
  "JUL", "AGO", "SEP", "OCT", "NOV", "DIC"
];

function parseExcelDate(val: string | number | boolean): { year: number; month: number } | null {
  if (typeof val === "number" && val > 30000) {
    const dt = new Date(Math.round((val - 25569) * 86400 * 1000));
    return { year: dt.getUTCFullYear(), month: dt.getUTCMonth() + 1 };
  }
  if (typeof val === "string" && val.trim().length > 0) {
    const dt = new Date(val);
    if (!isNaN(dt.getTime())) {
      return { year: dt.getUTCFullYear(), month: dt.getUTCMonth() + 1 };
    }
  }
  return null;
}

function toNum(val: string | number | boolean | null | undefined, fallback = 0): number {
  if (typeof val === "number" && !isNaN(val)) return val;
  if (typeof val === "string" && val.trim() !== "") {
    const n = Number(val.replace(",", "."));
    if (!isNaN(n)) return n;
  }
  return fallback;
}

function fmtInt(val: number): string {
  const rounded = Math.round(val);
  const sign = rounded < 0 ? "-" : "";
  const digits = Math.abs(rounded).toString().replace(/\B(?=(\d{3})+(?!\d))/g, ".");
  return `${sign}${digits}`;
}

function fmtDec(val: number, decimals = 1): string {
  const fixed = Math.abs(val).toFixed(decimals);
  const parts = fixed.split(".");
  const intPart = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ".");
  const sign = val < 0 ? "-" : "";
  return parts.length > 1 ? `${sign}${intPart},${parts[1]}` : `${sign}${intPart}`;
}

function fmtSignedDec(val: number, decimals = 1): string {
  const rounded = Number(val.toFixed(decimals));
  if (rounded > 0) return `+${fmtDec(rounded, decimals)}`;
  if (rounded < 0) return `-${fmtDec(Math.abs(rounded), decimals)}`;
  return fmtDec(0, decimals);
}

function buildGaugeHtml(value: number, meta: number, accentColor: string): string {
  if (meta <= 0) return "";
  const cumple = value >= meta;
  const fillColor = cumple ? "#06A662" : "#E82D32";
  const ratio = value / meta;

  let leftHtml = "";
  let rightHtml = "";

  if (cumple) {
    const surplusRatio = Math.min(1, Math.max(0.06, ratio - 1));
    const rightFill = Math.round(surplusRatio * 100);
    const rightRest = 100 - rightFill;
    leftHtml = `<td width="100%" height="8" bgcolor="${fillColor}" style="width: 100%; height: 8px; background-color: ${fillColor}; font-size: 1px; line-height: 8px; mso-line-height-rule: exactly;">&nbsp;</td>`;
    rightHtml = `<td width="${rightFill}%" height="8" bgcolor="${accentColor}" style="width: ${rightFill}%; height: 8px; background-color: ${accentColor}; font-size: 1px; line-height: 8px; mso-line-height-rule: exactly;">&nbsp;</td><td class="ica-bg-track" width="${rightRest}%" height="8" bgcolor="#E9EEF5" style="width: ${rightRest}%; height: 8px; background-color: #E9EEF5; font-size: 1px; line-height: 8px; mso-line-height-rule: exactly;">&nbsp;</td>`;
  } else {
    const leftFill = Math.max(4, Math.min(98, Math.round(ratio * 100)));
    const leftRest = 100 - leftFill;
    leftHtml = `<td width="${leftFill}%" height="8" bgcolor="${fillColor}" style="width: ${leftFill}%; height: 8px; background-color: ${fillColor}; font-size: 1px; line-height: 8px; mso-line-height-rule: exactly;">&nbsp;</td><td class="ica-bg-track" width="${leftRest}%" height="8" bgcolor="#E9EEF5" style="width: ${leftRest}%; height: 8px; background-color: #E9EEF5; font-size: 1px; line-height: 8px; mso-line-height-rule: exactly;">&nbsp;</td>`;
    rightHtml = `<td class="ica-bg-track" width="100%" height="8" bgcolor="#E9EEF5" style="width: 100%; height: 8px; background-color: #E9EEF5; font-size: 1px; line-height: 8px; mso-line-height-rule: exactly;">&nbsp;</td>`;
  }

  return `<table role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" style="width: 100%; border-collapse: collapse; margin-top: 10px;">
  <tr>
    <td width="49%" valign="middle" style="width: 49%; padding: 0;">
      <table role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" style="width: 100%; border-collapse: collapse;"><tr>${leftHtml}</tr></table>
    </td>
    <td class="ica-bg-navy" width="2" height="12" bgcolor="#0A2B43" style="width: 2px; height: 12px; background-color: #0A2B43; font-size: 1px; line-height: 12px; mso-line-height-rule: exactly;">&nbsp;</td>
    <td width="49%" valign="middle" style="width: 49%; padding: 0;">
      <table role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" style="width: 100%; border-collapse: collapse;"><tr>${rightHtml}</tr></table>
    </td>
  </tr>
</table>
<table role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" style="width: 100%; border-collapse: collapse;">
  <tr>
    <td class="ica-tx-muted" width="33%" style="font-family: Arial, Calibri, sans-serif; font-size: 10px; color: #475569; padding-top: 4px;">0</td>
    <td class="ica-tx-navy" width="34%" align="center" style="font-family: Arial, Calibri, sans-serif; font-size: 10px; font-weight: bold; color: #0A2B43; padding-top: 4px;">Meta: ${fmtInt(meta)}</td>
    <td class="ica-tx-muted" width="33%" align="right" style="font-family: Arial, Calibri, sans-serif; font-size: 10px; color: #475569; padding-top: 4px;">2&times; (${fmtInt(meta * 2)})</td>
  </tr>
</table>`;
}

function main(workbook: ExcelScript.Workbook): IcaEmailPayload {
  const wsSust = workbook.getWorksheet("1. Sustentabilidad");
  const wsMetas = workbook.getWorksheet("4. ICA Seguridad - Salud");

  if (!wsSust || !wsMetas) {
    return {
      valido: false,
      error_mensaje: "No se encontraron las hojas '1. Sustentabilidad' o '4. ICA Seguridad - Salud'.",
    } as IcaEmailPayload;
  }

  // 1. Leer metas desde hoja 4 (A4:H...) con FillDown -> FillUp
  const metasRange = wsMetas.getUsedRange();
  const metasVals = metasRange ? metasRange.getValues() : [];
  const metasRaw: { ymKey: string; mSal: number | null; mSeg: number | null }[] = [];

  for (let r = 3; r < metasVals.length; r++) {
    const dt = parseExcelDate(metasVals[r][0]);
    if (!dt) continue;
    const ymKey = `${dt.year}-${dt.month}`;
    const rawSal = metasVals[r][3];
    const rawSeg = metasVals[r][7];
    metasRaw.push({
      ymKey,
      mSal: typeof rawSal === "number" && rawSal > 0 ? rawSal : null,
      mSeg: typeof rawSeg === "number" && rawSeg > 0 ? rawSeg : null,
    });
  }

  let lastSal: number | null = null;
  let lastSeg: number | null = null;
  for (const item of metasRaw) {
    if (item.mSal !== null) lastSal = item.mSal;
    else item.mSal = lastSal;
    if (item.mSeg !== null) lastSeg = item.mSeg;
    else item.mSeg = lastSeg;
  }

  let nextSal = 0;
  let nextSeg = 0;
  const metasMap = new Map<string, { sal: number; seg: number }>();
  for (let i = metasRaw.length - 1; i >= 0; i--) {
    const item = metasRaw[i];
    if (item.mSal !== null) nextSal = item.mSal;
    if (item.mSeg !== null) nextSeg = item.mSeg;
    metasMap.set(item.ymKey, { sal: nextSal, seg: nextSeg });
  }

  // 2. Leer meses reales (HH Mensual > 0) desde 1. Sustentabilidad (cols B..AS = 0-indexed 1..44)
  const sustRange = wsSust.getRange("A8:AS120");
  const sustVals = sustRange.getValues();
  const months: MonthData[] = [];

  for (let r = 0; r < sustVals.length; r++) {
    const row = sustVals[r];
    const dt = parseExcelDate(row[1]); // Col B
    if (!dt) continue;
    const hhMensual = toNum(row[5], 0); // Col F
    if (hhMensual <= 0) continue;

    const ymKey = `${dt.year}-${dt.month}`;
    const meta = metasMap.get(ymKey) ?? { sal: 0, seg: 0 };
    const abr = `${MESES_ABR[dt.month]}-${String(dt.year).slice(-2)}`;
    const mesCap = MESES_ES[dt.month].charAt(0).toUpperCase() + MESES_ES[dt.month].slice(1);

    months.push({
      year: dt.year,
      month: dt.month,
      mesAbr: abr,
      mesTitulo: `${mesCap} ${dt.year}`,
      mesNombreLargo: `${MESES_ES[dt.month]} de ${dt.year}`,
      dotacion: toNum(row[2], 0),    // Col C
      hhMensual,
      repSegMes: toNum(row[41], 0),  // Col AP
      repSalMes: toNum(row[43], 0),  // Col AR
      metaSalud: meta.sal,
      metaSeguridad: meta.seg,
    });
  }

  if (months.length === 0) {
    return {
      valido: false,
      error_mensaje: "No existen filas reales con Horas Hombre > 0.",
    } as IcaEmailPayload;
  }

  months.sort((a, b) => (a.year - b.year) || (a.month - b.month));

  // 3. Calcular acumulados históricos y serie 6M
  let hhAcum = 0;
  let repSalAcum = 0;
  let repSegAcum = 0;
  let cambioMetaDesde = "";

  const history = months.map((m, idx) => {
    hhAcum += m.hhMensual;
    repSalAcum += m.repSalMes;
    repSegAcum += m.repSegMes;
    if (idx > 0 && !cambioMetaDesde && (m.metaSalud !== months[idx - 1].metaSalud || m.metaSeguridad !== months[idx - 1].metaSeguridad)) {
      cambioMetaDesde = m.mesAbr;
    }
    return {
      mes: m.mesAbr,
      salMes: (m.repSalMes * 1_000_000) / m.hhMensual,
      salAcum: (repSalAcum * 1_000_000) / hhAcum,
      salMeta: m.metaSalud,
      segMes: (m.repSegMes * 1_000_000) / m.hhMensual,
      segAcum: (repSegAcum * 1_000_000) / hhAcum,
      segMeta: m.metaSeguridad,
    };
  });

  const latest = months[months.length - 1];
  const latestHist = history[history.length - 1];
  const prevHist = history.length >= 2 ? history[history.length - 2] : null;
  const repTotAcum = repSalAcum + repSegAcum;

  const salAcum = latestHist.salAcum;
  const salMes = latestHist.salMes;
  const salMeta = latest.metaSalud;
  const salBrecha = salAcum - salMeta;
  const salBrechaPct = salMeta > 0 ? (salBrecha / salMeta) * 100 : 0;
  const salOk = salMeta > 0 && salAcum >= salMeta;
  const salMom = prevHist ? salMes - prevHist.salMes : null;
  const salMomPct = prevHist && prevHist.salMes > 0 && salMom !== null ? salMom / prevHist.salMes : 0;

  const segAcum = latestHist.segAcum;
  const segMes = latestHist.segMes;
  const segMeta = latest.metaSeguridad;
  const segBrecha = segAcum - segMeta;
  const segBrechaPct = segMeta > 0 ? (segBrecha / segMeta) * 100 : 0;
  const segOk = segMeta > 0 && segAcum >= segMeta;
  const segMom = prevHist ? segMes - prevHist.segMes : null;
  const segMomPct = prevHist && prevHist.segMes > 0 && segMom !== null ? segMom / prevHist.segMes : 0;

  const salPartPct = repTotAcum > 0 ? (repSalAcum / repTotAcum) * 100 : 0;
  const segPartPct = repTotAcum > 0 ? (repSegAcum / repTotAcum) * 100 : 0;
  const salPartInt = Math.max(1, Math.min(99, Math.round(salPartPct)));
  const segPartInt = 100 - salPartInt;

  // Veredicto dinámico
  let verBadge = "";
  let verBg = "";
  let verColor = "";
  let verTexto = "";
  if (salOk && segOk) {
    verBadge = "DESEMPE&Ntilde;O SOBRE META EN AMBOS INDICADORES";
    verBg = "#E6F6EE";
    verColor = "#06A662";
    verTexto = `En <strong>${latest.mesNombreLargo}</strong>, ambos indicadores proactivos superan las metas vigentes de Minera Centinela: <strong>ICA Salud</strong> acumula <strong>${fmtDec(salAcum)}</strong> (${fmtSignedDec(salBrechaPct)}% sobre meta ${fmtInt(salMeta)}) e <strong>ICA Seguridad</strong> alcanza <strong>${fmtDec(segAcum)}</strong> (${fmtSignedDec(segBrechaPct)}% sobre meta ${fmtInt(segMeta)}).`;
  } else if (!salOk && !segOk) {
    verBadge = "ALERTA: AMBOS INDICADORES BAJO META VIGENTE";
    verBg = "#FDEAEA";
    verColor = "#E82D32";
    verTexto = `En <strong>${latest.mesNombreLargo}</strong>, tanto <strong>ICA Salud</strong> (${fmtDec(salAcum)} vs meta ${fmtInt(salMeta)}) como <strong>ICA Seguridad</strong> (${fmtDec(segAcum)} vs meta ${fmtInt(segMeta)}) se ubican bajo la meta exigida. Se requiere reforzar la reportabilidad preventiva y el cierre oportuno de tareas en SAP.`;
  } else {
    const cumpleNombre = salOk ? "ICA Salud" : "ICA Seguridad";
    const cumpleVal = salOk ? salAcum : segAcum;
    const cumpleMeta = salOk ? salMeta : segMeta;
    const alertaNombre = salOk ? "ICA Seguridad" : "ICA Salud";
    const alertaVal = salOk ? segAcum : salAcum;
    const alertaMeta = salOk ? segMeta : salMeta;
    const alertaBrechaPct = salOk ? segBrechaPct : salBrechaPct;
    verBadge = `ATENCI&Oacute;N: ${alertaNombre.toUpperCase()} BAJO META`;
    verBg = "#FEF3C7";
    verColor = "#B45309";
    verTexto = `En <strong>${latest.mesNombreLargo}</strong>, <strong>${cumpleNombre}</strong> cumple sobre la meta (${fmtDec(cumpleVal)} vs ${fmtInt(cumpleMeta)}), mientras que <strong>${alertaNombre}</strong> registra <strong>${fmtDec(alertaVal)}</strong> (${fmtSignedDec(alertaBrechaPct)}% frente a meta ${fmtInt(alertaMeta)}).`;
  }

  const momColor = (mom: number | null, pct: number, mesVal: number, meta: number): string => {
    if (mom === null) return "#475569";
    if (mom > 0 && pct >= 0.02) return "#06A662";
    if (mom < 0 && (pct <= -0.05 || mesVal < meta)) return "#B45309";
    return "#475569";
  };

  const buildAnalysis = (
    acum: number,
    mes: number,
    meta: number,
    brecha: number,
    mom: number | null,
    momPct: number,
    isSalud: boolean
  ): string => {
    const momVal = mom !== null ? fmtSignedDec(mom) : "0,0";
    let momDesc = "sin comparativo previo";
    if (mom !== null) {
      if (Math.abs(momPct) < 0.02) momDesc = `estable vs. mes anterior: ${momVal} pts`;
      else if (mom > 0) momDesc = `alza de ${momVal} pts vs. mes anterior`;
      else momDesc = `variaci&oacute;n de ${momVal} pts vs. mes anterior`;
    }
    if (acum >= meta && mes >= meta) {
      return `Tanto el resultado mensual (<strong>${fmtDec(mes)}</strong>, ${momDesc}) como el acumulado (<strong>${fmtDec(acum)}</strong>) superan ampliamente la meta vigente de <strong>${fmtInt(meta)}</strong>, evidenciando una participaci&oacute;n sostenida del contrato en ${isSalud ? "salud ocupacional" : "identificaci&oacute;n y control preventivo de riesgos"}.`;
    }
    if (acum >= meta && mes < meta) {
      return `El acumulado (<strong>${fmtDec(acum)}</strong>) se mantiene sobre la meta de <strong>${fmtInt(meta)}</strong>, aunque el mes cerr&oacute; en <strong>${fmtDec(mes)}</strong> (${momDesc}), por lo que conviene reforzar el ritmo de reportes durante el pr&oacute;ximo per&iacute;odo.`;
    }
    return `El acumulado (<strong>${fmtDec(acum)}</strong>) se sit&uacute;a bajo la meta de <strong>${fmtInt(meta)}</strong> (brecha ${fmtSignedDec(brecha)} pts) con un resultado mensual de <strong>${fmtDec(mes)}</strong>. Es prioritario activar inspecciones en terreno y carga oportuna de hallazgos en SAP.`;
  };

  // Filas últimos 6 meses
  const last6 = history.slice(-6);
  const maxSal6 = Math.max(1, ...last6.map((p) => Math.max(p.salMes, p.salAcum, p.salMeta)));
  const maxSeg6 = Math.max(1, ...last6.map((p) => Math.max(p.segMes, p.segAcum, p.segMeta)));

  const filas6mHtml = last6.map((p, idx) => {
    const isLatest = idx === last6.length - 1;
    const metaChanged = (idx > 0 && (p.salMeta !== last6[idx - 1].salMeta || p.segMeta !== last6[idx - 1].segMeta)) || (cambioMetaDesde !== "" && p.mes === cambioMetaDesde);
    const rowBg = isLatest ? "#F1F7FC" : (metaChanged ? "#FFFBEB" : "#FFFFFF");
    const rowCls = isLatest ? "ica-bg-latest" : (metaChanged ? "ica-bg-hito" : "ica-bg-white");
    const borderBottom = idx < last6.length - 1 ? "1px solid #EEF2F7" : "none";
    const salW = max(4, min(100, Math.round((p.salMes / maxSal6) * 100)));
    const segW = max(4, min(100, Math.round((p.segMes / maxSeg6) * 100)));
    const salCol = p.salMes >= p.salMeta ? "#007BC4" : "#D97706";
    const segCol = p.segMes >= p.segMeta ? "#1C2C5C" : "#D97706";

    let tagHtml = "";
    if (metaChanged) tagHtml = "<div class='ica-tx-amber' style='font-size: 9px; font-weight: bold; color: #B45309; margin-top: 2px;'>ALZA META</div>";
    else if (isLatest) tagHtml = "<div class='ica-tx-blue' style='font-size: 9px; font-weight: bold; color: #007BC4; margin-top: 2px;'>CIERRE</div>";

    return `<tr class="${rowCls}" bgcolor="${rowBg}" style="background-color: ${rowBg};">
  <td class="ica-tx-navy" valign="middle" style="padding: 8px 4px; border-bottom: ${borderBottom}; font-family: Arial, Calibri, sans-serif; font-size: 11px; font-weight: bold; color: #0A2B43;">${p.mes}${tagHtml}</td>
  <td valign="middle" style="padding: 8px 8px; border-bottom: ${borderBottom};">
    <table role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" style="width: 100%; border-collapse: collapse;">
      <tr><td class="ica-tx-navy" style="font-family: Arial, Calibri, sans-serif; font-size: 11px; color: #0A2B43; padding-bottom: 3px;">Acum: <strong>${fmtDec(p.salAcum)}</strong> &middot; Mes: ${fmtDec(p.salMes)} <span class="ica-tx-muted" style="color: #475569;">(Meta ${fmtInt(p.salMeta)})</span></td></tr>
      <tr><td><table class="ica-bg-track" role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" bgcolor="#E9EEF5" style="width: 100%; background-color: #E9EEF5; border-collapse: collapse;"><tr><td width="${salW}%" height="5" bgcolor="${salCol}" style="width: ${salW}%; height: 5px; background-color: ${salCol}; font-size: 1px; line-height: 5px; mso-line-height-rule: exactly;">&nbsp;</td><td height="5" style="height: 5px; font-size: 1px; line-height: 5px; mso-line-height-rule: exactly;">&nbsp;</td></tr></table></td></tr>
    </table>
  </td>
  <td valign="middle" style="padding: 8px 0 8px 12px; border-bottom: ${borderBottom};">
    <table role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" style="width: 100%; border-collapse: collapse;">
      <tr><td class="ica-tx-navy" style="font-family: Arial, Calibri, sans-serif; font-size: 11px; color: #0A2B43; padding-bottom: 3px;">Acum: <strong>${fmtDec(p.segAcum)}</strong> &middot; Mes: ${fmtDec(p.segMes)} <span class="ica-tx-muted" style="color: #475569;">(Meta ${fmtInt(p.segMeta)})</span></td></tr>
      <tr><td><table class="ica-bg-track" role="presentation" border="0" cellpadding="0" cellspacing="0" width="100%" bgcolor="#E9EEF5" style="width: 100%; background-color: #E9EEF5; border-collapse: collapse;"><tr><td width="${segW}%" height="5" bgcolor="${segCol}" style="width: ${segW}%; height: 5px; background-color: ${segCol}; font-size: 1px; line-height: 5px; mso-line-height-rule: exactly;">&nbsp;</td><td height="5" style="height: 5px; font-size: 1px; line-height: 5px; mso-line-height-rule: exactly;">&nbsp;</td></tr></table></td></tr>
    </table>
  </td>
</tr>`;
  }).join("\n");

  const hitoLeyenda = cambioMetaDesde
    ? `Hito ${cambioMetaDesde}: Salud 20&rarr;60 &middot; Seg. 100&rarr;400`
    : "Serie mensual reciente";

  return {
    valido: true,
    error_mensaje: "",
    mes_abr: latest.mesAbr,
    mes_titulo: latest.mesTitulo,
    mes_nombre_largo: latest.mesNombreLargo,
    dotacion_mes: fmtInt(latest.dotacion),
    hh_mensual: fmtInt(latest.hhMensual),
    hh_acumulado: fmtInt(hhAcum),
    rep_total_mes: fmtInt(latest.repSalMes + latest.repSegMes),
    rep_total_acum: fmtInt(repTotAcum),
    veredicto_badge: verBadge,
    veredicto_bg: verBg,
    veredicto_color: verColor,
    veredicto_texto: verTexto,
    sal_pill_bg: salOk ? "#E6F6EE" : "#FDEAEA",
    sal_pill_color: salOk ? "#06A662" : "#E82D32",
    sal_pill_txt: `${salOk ? "CUMPLE" : "BAJO META"} &middot; META ${fmtInt(salMeta)}`,
    sal_acum: fmtDec(salAcum),
    sal_mes: fmtDec(salMes),
    sal_meta: fmtInt(salMeta),
    sal_brecha_abs: `${fmtSignedDec(salBrecha)} pts`,
    sal_brecha_pct: `${fmtSignedDec(salBrechaPct)}%`,
    sal_brecha_color: salOk ? "#06A662" : "#E82D32",
    sal_gauge_html: buildGaugeHtml(salAcum, salMeta, "#007BC4"),
    sal_mom: salMom !== null ? `${fmtSignedDec(salMom)} pts` : "—",
    sal_mom_color: momColor(salMom, salMomPct, salMes, salMeta),
    sal_rep_acum: fmtInt(repSalAcum),
    sal_rep_mes: fmtInt(latest.repSalMes),
    sal_rep_prom: fmtDec(repSalAcum / months.length),
    sal_part_pct: `${fmtDec(salPartPct)}%`,
    sal_part_int: String(salPartInt),
    seg_pill_bg: segOk ? "#E6F6EE" : "#FDEAEA",
    seg_pill_color: segOk ? "#06A662" : "#E82D32",
    seg_pill_txt: `${segOk ? "CUMPLE" : "BAJO META"} &middot; META ${fmtInt(segMeta)}`,
    seg_acum: fmtDec(segAcum),
    seg_mes: fmtDec(segMes),
    seg_meta: fmtInt(segMeta),
    seg_brecha_abs: `${fmtSignedDec(segBrecha)} pts`,
    seg_brecha_pct: `${fmtSignedDec(segBrechaPct)}%`,
    seg_brecha_color: segOk ? "#06A662" : "#E82D32",
    seg_gauge_html: buildGaugeHtml(segAcum, segMeta, "#1C2C5C"),
    seg_mom: segMom !== null ? `${fmtSignedDec(segMom)} pts` : "—",
    seg_mom_color: momColor(segMom, segMomPct, segMes, segMeta),
    seg_rep_acum: fmtInt(repSegAcum),
    seg_rep_mes: fmtInt(latest.repSegMes),
    seg_rep_x100: latest.dotacion > 0 ? fmtDec((latest.repSegMes * 100) / latest.dotacion) : "—",
    seg_part_pct: `${fmtDec(segPartPct)}%`,
    seg_part_int: String(segPartInt),
    hito_meta_leyenda: hitoLeyenda,
    filas_6m_html: filas6mHtml,
    analisis_salud: buildAnalysis(salAcum, salMes, salMeta, salBrecha, salMom, salMomPct, true),
    analisis_seguridad: buildAnalysis(segAcum, segMes, segMeta, segBrecha, segMom, segMomPct, false),
  };
}
