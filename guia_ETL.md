# Guía Técnica de Implementación: ETL y Medidas DAX — Proyecto KPI Sustentabilidad

> **Propósito:** Manual técnico paso a paso para que **Gemini CLI** ejecute la limpieza y transformación de datos (**Etapa 1: ETL y Modelo**) y construya las medidas analíticas (**Etapa 2: Medidas DAX**) en Power BI Desktop a partir de **`KPI.xlsx`**.
>
> **Estado actual de la fuente de datos (ver [AGENTS.md](AGENTS.md)):** El proyecto Power BI en `powerbi/` ya está conectado al Excel **en línea en SharePoint** (`Web.Contents(...)`) y **no debe modificarse** para volver a ruta local. Los fragmentos M de esta guía que muestran `File.Contents("X:\kpi_centi\data\KPI.xlsx")` son referencia histórica de la implementación inicial; el código vigente está en los archivos `.tmdl`. Para consultas, cálculos y análisis locales se usa **`data/KPI.xlsx`**, que refleja los mismos datos.
>
> **Principio rector (Cero valores fijos / Cero intervención en reglas del área):**
> 1. Este Power BI se entregará al área de Prevención de Riesgos, quienes **solo actualizarán `KPI.xlsx` y presionarán "Actualizar" (Refresh)**. Ninguna meta ni fecha límite queda escrita manualmente (hardcodeada) en DAX: todos los datos y metas se leen directamente desde `KPI.xlsx`.
> 2. **No modificamos las reglas de negocio ni las metas del Excel:** cualquier cambio en metas o criterios de cálculo es responsabilidad exclusiva del área. Power BI únicamente recalcula tasas en DAX a partir de los conteos base (`CTP`, `Días Perdidos`, `Reportes`, `HH`) para que las agregaciones dinámicas por rango de fechas funcionen matemáticamente bien.

---

## 1. Contexto del Negocio, Marco Normativo y Glosario

El proyecto corresponde a un contrato de **Techint** para la minera **Centinela (Antofagasta Minerals)** en Chile. El tablero consolida 6 bloques de gestión: **Dotación/HH, Siniestralidad (IF/IG), ICA (Salud/Seguridad), RECCS, Protocolos MINSAL y ESO**.

### 1.1 Marco Normativo de Siniestralidad (Muy Importante)
* **Criterio oficial del proyecto (Legislación Chilena — DS N.° 44 / ISP / ANSI Z16.1):** Tanto el **IF** como el **IG** se calculan en **base `1.000.000` de Horas Hombre** y se evalúan de forma **acumulada** (criterio exigido para reportar a la minera).
* **Diferencia con metas corporativas Techint:** En el Excel aparecen `META_IF_Techint` (`0,55`) y `META_IG_Techint` (`0,02`), que provienen de la norma corporativa global (calculada sobre año móvil y base `1.000` HH para IG). Aunque el ETL las ingesta por si el área las actualiza a futuro, **no son representativas para la evaluación legal chilena**:
  * En **IF**, la referencia principal del contrato es **`META_IF_Centinela` (`0,90`)**.
  * En **IG**, **no se grafica `META_IG_Techint` (`0,02`)** contra el IG en base `1.000.000` (escala `0–300`), ya que están en unidades distintas.
* **Corrección automática en DAX:** En el Excel original, `IG Acumulado` tenía un error de denominador (`Días Perdidos Acum. / HH Mensuales`), generando picos artificiales (`8.751,9`). Al recalcular `DAX_IG_Acumulado` en DAX con los valores base (`Días Perdidos Acum. × 1.000.000 / HH Acum.`), Power BI entrega automáticamente el valor legal correcto (`265,5` en `oct-26`) sin alterar el Excel.

### 1.2 Glosario de Indicadores

| Término / Sigla | Significado exacto | Sentido | Interpretación y hallazgos clave en los datos |
|---|---|---|---|
| **Dotación** | Número de trabajadores activos | Neutro (Operativo) | Presenta un **ciclo trimestral con picos** (~350 personas) en **Feb, May, Ago y Nov** frente a una base de ~200. |
| **HH** | Horas Hombre trabajadas | Neutro (Exposición) | Denominador estándar para normalizar IF, IG e ICA. |
| **CTP** | Accidente **Con Tiempo Perdido** | Menor es mejor | Genera días perdidos. Impacta `IF`, `IG` y `Días Perdidos`. *(Nunca llamarlo "con licencia".)* |
| **STP** | Accidente **Sin Tiempo Perdido** | Menor es mejor | No genera días perdidos. Se incluye en `IF Total` y conteo de eventos. *(Nunca llamarlo "sin licencia".)* |
| **MTI** | Medical Treatment Injury | Menor es mejor | Lesión con tratamiento médico. |
| **Días Perdidos** | Días de incapacidad por CTP | Menor es mejor | Un evento CTP puede arrastrar días perdidos en meses posteriores sin nuevos accidentes. |
| **IF** | Índice de Frecuencia | Menor es mejor | `(CTP × 1.000.000) / HH`. |
| **IF Total** | Índice de Frecuencia Total | Menor es mejor | `(CTP + STP) × 1.000.000 / HH`. |
| **IG** | Índice de Gravedad (Ley Chile) | Menor es mejor | `(Días Perdidos × 1.000.000) / HH`. |
| **ICA (Salud / Seg.)** | Índice de Reportes de Alto Potencial | **Mayor es mejor** | Indicador proactivo: `(Reportes × 1.000.000) / HH`. En **`sep-26`** la minera subió las metas: Salud **`20 → 60`** y Seguridad **`100 → 400`**. Pese al alza, ambos cumplen. |
| **RECCS** | Reglamento Especial de Contratistas y Subcontratistas | **Mayor es mejor** | Evaluación porcentual mensual para **Techint** y subcontratista **Pullman Yuris**. Meta **`90%`**. Quiebres puntuales bajo meta: Techint `mar-26` (`87%`) y Pullman Yuris `oct-26` (`87%`). |
| **PGR (PTP)** | Programa de Gestión de Riesgos | **Mayor es mejor** | Seguimiento preventivo porcentual mensual. |
| **ESO** | Estándar de Salud Ocupacional | **Mayor es mejor** | Cumplimiento porcentual en salud ocupacional. Serie completamente plana en **`99%`** durante todo 2026 (`ene-26` a `oct-26`). |
| **Protocolos MINSAL** | Protocolos normativos de salud (SST) | **Mayor es mejor** | Foto actual (*snapshot* sin serie temporal, actualizado `16-09-2026`). 8 protocolos, promedio `72%`. Brechas críticas en **MMC (`25%`)** y **TMERT (`40%`)**. |

---

## 2. Diagnóstico del Archivo Fuente (`KPI.xlsx`) y Hojas que se Leen

El ETL lee **5 hojas** de `KPI.xlsx` (descarta hojas redundantes sin datos nuevos como `2. Dotacion`, `7. ESO`, `Hoja2`, `Hoja3`):

| Hoja del Excel | Qué aporta al modelo | Limpieza crítica que ejecuta el ETL |
|---|---|---|
| **`1. Sustentabilidad`** | **Tabla maestra mensual** (`B:AS`, 44 columnas). | • Salta 5 filas superiores y combina encabezados dobles (filas 6 y 7).<br>• Conserva filas futuras de plantilla (`nov-26` en adelante) para proyecciones.<br>• **Limpieza de ceros futuros:** Si `HORAS_HOMBRE_Mensual` es `null` o `0`, las columnas porcentuales (`RECSS_*`, `PGR_*`, `ESO_*`) se pasan a `null` para evitar que los `0%` futuros contaminen promedios. |
| **`3. Siniestralidad`** | Metas: `META_IF_Techint` (`G`), `META_IF_Centinela` (`H`), `META_IG_Techint` (`K`). | • Limpia texto basura (`"w"`), encabezados duplicados y aplica `FillDown` → `FillUp`. |
| **`4. ICA Seguridad - Salud`** | Metas: `META_ICA_Salud` (`D`), `META_ICA_Seguridad` (`H`). | • Salta 3 filas, omite columnas vacías `"META TECHINT"` y aplica `FillDown` → `FillUp` (captura automáticamente el salto `20→60` y `100→400` en `sep-26`). |
| **`5. RECCS`** | Metas: `META_RECSS_Techint` (`D`), `META_RECSS_Subcontrato` (`G`). | • Limpia textos colados (`"MENSUAL"`), normaliza a porcentaje decimal y aplica `FillDown` → `FillUp`. |
| **`6. Protocolos Minsal`** | Foto actual de 8 protocolos SST (`Protocolo`, `%`, `Observacion`, `Fecha_Actualizacion`). | • Detecta dinámicamente las 3 columnas no vacías, excluye filas `"EVALUACION GENERAL"` y `"FECHA ACTUALIZACION"` (extrayendo la fecha como columna) y convierte enteros (`25`) a porcentaje (`0,25`). |

---

# ETAPA 1 — ETL en Power Query y Modelo de Datos

> **Configuración previa en Power BI Desktop:**
> 1. Desactivar **Detectar automáticamente nuevos tipos de columna y encabezados** e **Inteligencia de tiempo automática**.
> 2. Configuración regional: **Español (Chile)** (`es-CL`).

## 1.1 Consulta M: Tabla `'1  Sustentabilidad'` (Datos + Metas desde Hojas 1, 3, 4 y 5)

> Mantener el nombre exacto **`1  Sustentabilidad`** (doble espacio) para compatibilidad directa con las medidas DAX.

```powerquery
let
    RutaArchivo = "X:\kpi_centi\data\KPI.xlsx",
    Source = Excel.Workbook(File.Contents(RutaArchivo), null, true),

    // =========================================================================
    // BLOQUE A: HOJA PRINCIPAL "1. Sustentabilidad" (44 columnas B..AS)
    // =========================================================================
    #"1. Sustentabilidad_Sheet" = Source{[Item="1. Sustentabilidad", Kind="Sheet"]}[Data],
    SinFilasSuperiores = Table.Skip(#"1. Sustentabilidad_Sheet", 5),
    ColumnasUtiles = Table.SelectColumns(
        SinFilasSuperiores,
        List.Transform({2..45}, each "Column" & Number.ToText(_))
    ),
    EncabezadosTranspuestos = Table.Transpose(Table.FirstN(ColumnasUtiles, 2)),
    EncabezadosRellenos = Table.FillDown(EncabezadosTranspuestos, {"Column1"}),
    EncabezadosCombinados = List.Transform(
        Table.ToRows(EncabezadosRellenos),
        each
            let
                h1 = if _{0} = null then "" else Text.Trim(Text.From(_{0})),
                h2 = if _{1} = null then "" else Text.Trim(Text.From(_{1}))
            in
                if h2 = "" then h1 else h1 & "_" & h2
    ),
    DatosSinEncabezados = Table.Skip(ColumnasUtiles, 2),
    ConEncabezadosCombinados = Table.RenameColumns(
        DatosSinEncabezados,
        List.Zip({Table.ColumnNames(DatosSinEncabezados), EncabezadosCombinados})
    ),
    EncabezadosEstandarizados = Table.RenameColumns(
        ConEncabezadosCombinados,
        {
            {"DOTACION_Mens.", "DOTACION_Mensual"},
            {"DOTACION_Acum.", "DOTACION_Acumulado"},
            {"DOTACION_Prom.", "DOTACION_Promedio"},
            {"HORAS HOMBRE_Mens.", "HORAS_HOMBRE_Mensual"},
            {"HORAS HOMBRE_Acum.", "HORAS_HOMBRE_Acumulado"},
            {"ACCIDENTES_Acum.", "ACCIDENTES_Acumulado"},
            {"DIAS PERDIDOS_Mens.", "DIAS_PERDIDOS_Mensual"},
            {"DIAS PERDIDOS_Acum.", "DIAS_PERDIDOS_Acumulado"},
            {"DIAS PERDIDOS_Anual", "DIAS_PERDIDOS_Anual"},
            {"1.1 IF_Mens.", "IF_Mensual"},
            {"1.1 IF_Acum.", "IF_Acumulado"},
            {"IF TOTAL_Mens.", "IF_TOTAL_Mensual"},
            {"IF TOTAL_Acum.", "IF_TOTAL_Acumulado"},
            {"1.2 IG_Mens.", "IG_Mensual"},
            {"1.2 IG_Acum.", "IG_Acumulado"},
            {"1.2 IG_Anual", "IG_Anual"},
            {"TASA DE ACC. %_Mens.", "TASA_ACC_PCT_Mensual"},
            {"TASA DE ACC. %_Acum.", "TASA_ACC_PCT_Acumulado"},
            {"1.3 AAP_Mens.", "AAP_Mensual"},
            {"1.3 AAP_Acum.", "AAP_Acumulado"},
            {"1.4.1 ICA (20) Salud_Mens.", "ICA_20_SALUD_Mensual"},
            {"1.4.1 ICA (20) Salud_Acum.", "ICA_20_SALUD_Acumulado"},
            {"1.4.2 ICA (100) Seguridad_Mens.", "ICA_100_SEGURIDAD_Mensual"},
            {"1.4.2 ICA (100) Seguridad_Acum.", "ICA_100_SEGURIDAD_Acumulado"},
            {"1.5.1 RECSS Techint_Mens.", "RECSS_TECHINT_Mensual"},
            {"1.5.1 RECSS Techint_Promedio", "RECSS_TECHINT_Promedio"},
            {"1.5.2 RECSS Pullman Yuris_Mens.", "RECSS_PULLMAN_YURIS_Mensual"},
            {"1.5.2 RECSS Pullman Yuris_Promedio", "RECSS_PULLMAN_YURIS_Promedio"},
            {"1.6 PGR (PTP)_Mens.", "PGR_PTP_Mensual"},
            {"1.6 PGR (PTP)_Prom.", "PGR_PTP_Promedio"},
            {"1.7 ESO_Mens.", "ESO_Mensual"},
            {"1.7 ESO_Promedio", "ESO_Promedio"},
            {"REPORTE ALTO POTENCIAL SEGURIDAD (ICA)_Mens.", "REPORTE_ALTO_POTENCIAL_SEGURIDAD_ICA_Mensual"},
            {"REPORTE ALTO POTENCIAL SEGURIDAD (ICA)_Acum.", "REPORTE_ALTO_POTENCIAL_SEGURIDAD_ICA_Acumulado"},
            {"REPORTE ALTO POTENCIAL SALUD (ICA)_Mens.", "REPORTE_ALTO_POTENCIAL_SALUD_ICA_Mensual"},
            {"REPORTE ALTO POTENCIAL SALUD (ICA)_Acum.", "REPORTE_ALTO_POTENCIAL_SALUD_ICA_Acumulado"}
        }
    ),
    FilasValidas = Table.SelectRows(
        EncabezadosEstandarizados,
        each [MES] <> null and (try Date.From([MES]) otherwise null) <> null
    ),
    BaseTipificada = Table.TransformColumnTypes(
        FilasValidas,
        {
            {"MES", type date},
            {"DOTACION_Mensual", Int64.Type},
            {"DOTACION_Acumulado", Int64.Type},
            {"DOTACION_Promedio", type number},
            {"HORAS_HOMBRE_Mensual", Int64.Type},
            {"HORAS_HOMBRE_Acumulado", Int64.Type},
            {"ACCIDENTES_CTP", Int64.Type},
            {"ACCIDENTES_STP", Int64.Type},
            {"ACCIDENTES_MTI", Int64.Type},
            {"ACCIDENTES_Total", Int64.Type},
            {"ACCIDENTES_Acumulado", Int64.Type},
            {"DIAS_PERDIDOS_Mensual", Int64.Type},
            {"DIAS_PERDIDOS_Acumulado", Int64.Type},
            {"DIAS_PERDIDOS_Anual", Int64.Type},
            {"IF_Mensual", type number},
            {"IF_Acumulado", type number},
            {"IF_TOTAL_Mensual", type number},
            {"IF_TOTAL_Acumulado", type number},
            {"IG_Mensual", type number},
            {"IG_Acumulado", type number},
            {"IG_Anual", type number},
            {"TASA_ACC_PCT_Mensual", type number},
            {"TASA_ACC_PCT_Acumulado", type number},
            {"OSHA_TRIFR", type number},
            {"OSHA_LTIF", type number},
            {"TRIR", type number},
            {"AAP_Mensual", Int64.Type},
            {"AAP_Acumulado", Int64.Type},
            {"ICA_20_SALUD_Mensual", type number},
            {"ICA_20_SALUD_Acumulado", type number},
            {"ICA_100_SEGURIDAD_Mensual", type number},
            {"ICA_100_SEGURIDAD_Acumulado", type number},
            {"RECSS_TECHINT_Mensual", Percentage.Type},
            {"RECSS_TECHINT_Promedio", Percentage.Type},
            {"RECSS_PULLMAN_YURIS_Mensual", Percentage.Type},
            {"RECSS_PULLMAN_YURIS_Promedio", Percentage.Type},
            {"PGR_PTP_Mensual", Percentage.Type},
            {"PGR_PTP_Promedio", Percentage.Type},
            {"ESO_Mensual", Percentage.Type},
            {"ESO_Promedio", Percentage.Type},
            {"REPORTE_ALTO_POTENCIAL_SEGURIDAD_ICA_Mensual", Int64.Type},
            {"REPORTE_ALTO_POTENCIAL_SEGURIDAD_ICA_Acumulado", Int64.Type},
            {"REPORTE_ALTO_POTENCIAL_SALUD_ICA_Mensual", Int64.Type},
            {"REPORTE_ALTO_POTENCIAL_SALUD_ICA_Acumulado", Int64.Type}
        }
    ),
    // Limpiar ceros futuros (0%) en meses sin HH cargadas para no contaminar promedios
    LimpiarCerosFuturos = Table.ReplaceValue(
        BaseTipificada,
        each [RECSS_TECHINT_Mensual],
        each if [HORAS_HOMBRE_Mensual] = null or [HORAS_HOMBRE_Mensual] = 0 then null else [RECSS_TECHINT_Mensual],
        Replacer.ReplaceValue,
        {"RECSS_TECHINT_Mensual"}
    ),
    LimpiarCerosFuturos2 = Table.ReplaceValue(
        LimpiarCerosFuturos,
        each [RECSS_PULLMAN_YURIS_Mensual],
        each if [HORAS_HOMBRE_Mensual] = null or [HORAS_HOMBRE_Mensual] = 0 then null else [RECSS_PULLMAN_YURIS_Mensual],
        Replacer.ReplaceValue,
        {"RECSS_PULLMAN_YURIS_Mensual"}
    ),
    LimpiarCerosFuturos3 = Table.ReplaceValue(
        LimpiarCerosFuturos2,
        each [ESO_Mensual],
        each if [HORAS_HOMBRE_Mensual] = null or [HORAS_HOMBRE_Mensual] = 0 then null else [ESO_Mensual],
        Replacer.ReplaceValue,
        {"ESO_Mensual"}
    ),

    // =========================================================================
    // BLOQUE B: METAS DINÁMICAS DESDE HOJAS 3, 4 Y 5 (Cero metas fijas en DAX)
    // =========================================================================
    HojaSin = Source{[Item="3. Siniestralidad", Kind="Sheet"]}[Data],
    SinDatos = Table.Skip(HojaSin, 2),
    MetasSinSel = Table.SelectColumns(SinDatos, {"Column1", "Column7", "Column8", "Column11"}),
    MetasSinRen = Table.RenameColumns(
        MetasSinSel,
        {
            {"Column1", "MES_Sin"},
            {"Column7", "META_IF_Techint"},
            {"Column8", "META_IF_Centinela"},
            {"Column11", "META_IG_Techint"}
        }
    ),
    MetasSinLimpias = Table.Distinct(
        Table.TransformColumns(
            Table.SelectRows(MetasSinRen, each [MES_Sin] <> null and (try Date.From([MES_Sin]) otherwise null) <> null),
            {
                {"MES_Sin", each Date.From(_), type date},
                {"META_IF_Techint", each try Number.From(_) otherwise null, type number},
                {"META_IF_Centinela", each try Number.From(_) otherwise null, type number},
                {"META_IG_Techint", each try Number.From(_) otherwise null, type number}
            }
        ),
        {"MES_Sin"}
    ),

    HojaICA = Source{[Item="4. ICA Seguridad - Salud", Kind="Sheet"]}[Data],
    ICADatos = Table.Skip(HojaICA, 3),
    MetasICASel = Table.SelectColumns(ICADatos, {"Column1", "Column4", "Column8"}),
    MetasICARen = Table.RenameColumns(
        MetasICASel,
        {
            {"Column1", "MES_ICA"},
            {"Column4", "META_ICA_Salud"},
            {"Column8", "META_ICA_Seguridad"}
        }
    ),
    MetasICALimpias = Table.Distinct(
        Table.TransformColumns(
            Table.SelectRows(MetasICARen, each [MES_ICA] <> null and (try Date.From([MES_ICA]) otherwise null) <> null),
            {
                {"MES_ICA", each Date.From(_), type date},
                {"META_ICA_Salud", each try Number.From(_) otherwise null, type number},
                {"META_ICA_Seguridad", each try Number.From(_) otherwise null, type number}
            }
        ),
        {"MES_ICA"}
    ),

    HojaRECSS = Source{[Item="5. RECCS", Kind="Sheet"]}[Data],
    RECSSDatos = Table.Skip(HojaRECSS, 3),
    MetasRECSSSel = Table.SelectColumns(RECSSDatos, {"Column1", "Column4", "Column7"}),
    MetasRECSSRen = Table.RenameColumns(
        MetasRECSSSel,
        {
            {"Column1", "MES_RECSS"},
            {"Column4", "META_RECSS_Techint"},
            {"Column7", "META_RECSS_Subcontrato"}
        }
    ),
    NormalizarPct = (x) =>
        let
            v = try Number.From(x) otherwise null
        in
            if v = null then null else if v > 1 then v / 100 else v,
    MetasRECSSLimpias = Table.Distinct(
        Table.TransformColumns(
            Table.SelectRows(MetasRECSSRen, each [MES_RECSS] <> null and (try Date.From([MES_RECSS]) otherwise null) <> null),
            {
                {"MES_RECSS", each Date.From(_), type date},
                {"META_RECSS_Techint", NormalizarPct, Percentage.Type},
                {"META_RECSS_Subcontrato", NormalizarPct, Percentage.Type}
            }
        ),
        {"MES_RECSS"}
    ),

    // =========================================================================
    // BLOQUE C: UNIÓN POR [MES] + RELLENO INTELIGENTE (FillDown -> FillUp)
    // =========================================================================
    JoinSin = Table.NestedJoin(LimpiarCerosFuturos3, {"MES"}, MetasSinLimpias, {"MES_Sin"}, "J_Sin", JoinKind.LeftOuter),
    ExpSin = Table.ExpandTableColumn(JoinSin, "J_Sin", {"META_IF_Techint", "META_IF_Centinela", "META_IG_Techint"}),

    JoinICA = Table.NestedJoin(ExpSin, {"MES"}, MetasICALimpias, {"MES_ICA"}, "J_ICA", JoinKind.LeftOuter),
    ExpICA = Table.ExpandTableColumn(JoinICA, "J_ICA", {"META_ICA_Salud", "META_ICA_Seguridad"}),

    JoinRECSS = Table.NestedJoin(ExpICA, {"MES"}, MetasRECSSLimpias, {"MES_RECSS"}, "J_RECSS", JoinKind.LeftOuter),
    ExpRECSS = Table.ExpandTableColumn(JoinRECSS, "J_RECSS", {"META_RECSS_Techint", "META_RECSS_Subcontrato"}),

    Ordenado = Table.Sort(ExpRECSS, {{"MES", Order.Ascending}}),
    ColsMeta = {
        "META_IF_Techint",
        "META_IF_Centinela",
        "META_IG_Techint",
        "META_ICA_Salud",
        "META_ICA_Seguridad",
        "META_RECSS_Techint",
        "META_RECSS_Subcontrato"
    },
    MetasRellenasAbajo = Table.FillDown(Ordenado, ColsMeta),
    MetasRellenasCompletas = Table.FillUp(MetasRellenasAbajo, ColsMeta),

    ResultadoFinal = Table.TransformColumnTypes(
        MetasRellenasCompletas,
        {
            {"META_IF_Techint", type number},
            {"META_IF_Centinela", type number},
            {"META_IG_Techint", type number},
            {"META_ICA_Salud", type number},
            {"META_ICA_Seguridad", type number},
            {"META_RECSS_Techint", Percentage.Type},
            {"META_RECSS_Subcontrato", Percentage.Type}
        }
    )
in
    ResultadoFinal
```

## 1.2 Consulta M: Tabla `'6  Protocolos Minsal'`

```powerquery
let
    RutaArchivo = "X:\kpi_centi\data\KPI.xlsx",
    Source = Excel.Workbook(File.Contents(RutaArchivo), null, true),
    HojaMinsal = Source{[Item="6. Protocolos Minsal", Kind="Sheet"]}[Data],
    ColumnasNoVacias = List.Select(
        Table.ColumnNames(HojaMinsal),
        (c) => List.NonNullCount(Table.Column(HojaMinsal, c)) > 0
    ),
    ColumnasUtiles = Table.SelectColumns(HojaMinsal, List.FirstN(ColumnasNoVacias, 3)),
    PrimeraCol = Table.ColumnNames(ColumnasUtiles){0},
    DesdeEncabezado = Table.Skip(
        ColumnasUtiles,
        each Record.Field(_, PrimeraCol) = null
            or not Text.Contains(Text.Upper(Text.Trim(Text.From(Record.Field(_, PrimeraCol)))), "DESCRIPCION")
    ),
    EncabezadosPromovidos = Table.PromoteHeaders(DesdeEncabezado, [PromoteAllScalars = true]),
    Renombradas = Table.RenameColumns(
        EncabezadosPromovidos,
        {
            {Table.ColumnNames(EncabezadosPromovidos){0}, "Protocolo"},
            {Table.ColumnNames(EncabezadosPromovidos){1}, "Cumplimiento_Raw"},
            {Table.ColumnNames(EncabezadosPromovidos){2}, "Observacion"}
        }
    ),
    FilaFecha = Table.SelectRows(
        Renombradas,
        each [Protocolo] <> null and Text.Contains(Text.Upper(Text.Trim(Text.From([Protocolo]))), "FECHA ACTUALIZACION")
    ),
    FechaActualizacion = if Table.RowCount(FilaFecha) > 0 then (try Date.From(FilaFecha{0}[Cumplimiento_Raw]) otherwise null) else null,
    SoloProtocolos = Table.SelectRows(
        Renombradas,
        each
            [Protocolo] <> null
            and Text.Trim(Text.From([Protocolo])) <> ""
            and not Text.Contains(Text.Upper(Text.From([Protocolo])), "EVALUACION GENERAL")
            and not Text.Contains(Text.Upper(Text.From([Protocolo])), "FECHA ACTUALIZACION")
    ),
    LimpioTexto = Table.TransformColumns(
        SoloProtocolos,
        {
            {"Protocolo", each Text.Trim(Text.From(_)), type text},
            {"Observacion", each if _ = null then "Sin observacion" else Text.Trim(Text.From(_)), type text}
        }
    ),
    ConPorcentaje = Table.AddColumn(
        LimpioTexto,
        "Cumplimiento_Pct",
        each
            let
                v = try Number.From([Cumplimiento_Raw]) otherwise null
            in
                if v = null then null else if v > 1 then v / 100 else v,
        Percentage.Type
    ),
    ConFecha = Table.AddColumn(ConPorcentaje, "Fecha_Actualizacion", each FechaActualizacion, type date),
    SeleccionFinal = Table.SelectColumns(ConFecha, {"Protocolo", "Cumplimiento_Pct", "Observacion", "Fecha_Actualizacion"})
in
    SeleccionFinal
```

## 1.3 Tablas Calculadas del Modelo (DAX)

### `DimFecha` (Calendario Maestro Dinámico)
```dax
DimFecha =
VAR FechaMin = DATE ( YEAR ( MIN ( '1  Sustentabilidad'[MES] ) ), 1, 1 )
VAR FechaMax = DATE ( YEAR ( MAX ( '1  Sustentabilidad'[MES] ) ) + 1, 12, 31 )
RETURN
ADDCOLUMNS (
    CALENDAR ( FechaMin, FechaMax ),
    "Anio", YEAR ( [Date] ),
    "MesNumero", MONTH ( [Date] ),
    "MesCorto", UPPER ( FORMAT ( [Date], "mmm" ) ),
    "InicioMes", DATE ( YEAR ( [Date] ), MONTH ( [Date] ), 1 ),
    "AnioMes", UPPER ( FORMAT ( [Date], "mmm-yy" ) ),
    "AnioMesOrden", YEAR ( [Date] ) * 100 + MONTH ( [Date] )
)
```
*Configuración:* Renombrar `[Date]` a `Fecha`, marcar como tabla de fechas, ordenar `MesCorto` por `MesNumero` y `AnioMes` por `AnioMesOrden`.

### `DimHorizonte` (Selector de Proyección 3 / 6 / 12 Meses)
```dax
DimHorizonte =
DATATABLE (
    "Horizonte", STRING,
    "Meses", INTEGER,
    "Orden", INTEGER,
    {
        { "Próximos 3 Meses", 3, 1 },
        { "Próximos 6 Meses", 6, 2 },
        { "Próximos 12 Meses", 12, 3 }
    }
)
```

## 1.4 Relaciones del Modelo
* `'1  Sustentabilidad'[MES]` (`*`) → `DimFecha[Fecha]` (`1`), filtro en dirección única.
* `'6  Protocolos Minsal'` y `DimHorizonte` quedan **sin relación**. *(En el reporte, desactivar interacciones del segmentador de fecha hacia los visuales de Protocolos MINSAL).*

---

# ETAPA 2 — Medidas DAX (100% Dinámicas y Orientadas a Storytelling)

> **Regla de oro:** Todas las tasas se recalculan en DAX desde los valores base y filtran meses con datos reales (`HORAS_HOMBRE_Mensual > 0`).

## 2.1 Medidas en `'1  Sustentabilidad'`

### Carpeta `01. Base` (6 medidas)
* `DAX_Dotacion_Promedio` (`#,0.0`): `CALCULATE( AVERAGE('1  Sustentabilidad'[DOTACION_Mensual]), '1  Sustentabilidad'[HORAS_HOMBRE_Mensual] > 0 )`
* `DAX_Horas_Hombre` (`#,0`): `VAR T = SUM('1  Sustentabilidad'[HORAS_HOMBRE_Mensual]) RETURN IF(T > 0, T, BLANK())`
* `DAX_Accidentes_CTP` (`0`): `CALCULATE( SUM('1  Sustentabilidad'[ACCIDENTES_CTP]), '1  Sustentabilidad'[HORAS_HOMBRE_Mensual] > 0 )`
* `DAX_Accidentes_STP` (`0`): `CALCULATE( SUM('1  Sustentabilidad'[ACCIDENTES_STP]), '1  Sustentabilidad'[HORAS_HOMBRE_Mensual] > 0 )`
* `DAX_Accidentes_Total` (`0`): `CALCULATE( SUM('1  Sustentabilidad'[ACCIDENTES_Total]), '1  Sustentabilidad'[HORAS_HOMBRE_Mensual] > 0 )`
* `DAX_Dias_Perdidos` (`0`): `CALCULATE( SUM('1  Sustentabilidad'[DIAS_PERDIDOS_Mensual]), '1  Sustentabilidad'[HORAS_HOMBRE_Mensual] > 0 )`

### Carpeta `02. Indicadores KPI` (7 medidas)
* `DAX_IF` (`#,0.0`): `IF( ISBLANK([DAX_Horas_Hombre]), BLANK(), DIVIDE( COALESCE([DAX_Accidentes_CTP], 0) * 1000000, [DAX_Horas_Hombre] ) )`
* `DAX_IG` (`#,0.0`): `IF( ISBLANK([DAX_Horas_Hombre]), BLANK(), DIVIDE( COALESCE([DAX_Dias_Perdidos], 0) * 1000000, [DAX_Horas_Hombre] ) )`
* `DAX_ICA_Seguridad` (`#,0.0`): `IF( ISBLANK([DAX_Horas_Hombre]), BLANK(), DIVIDE( COALESCE(SUM('1  Sustentabilidad'[REPORTE_ALTO_POTENCIAL_SEGURIDAD_ICA_Mensual]), 0) * 1000000, [DAX_Horas_Hombre] ) )`
* `DAX_ICA_Salud` (`#,0.0`): `IF( ISBLANK([DAX_Horas_Hombre]), BLANK(), DIVIDE( COALESCE(SUM('1  Sustentabilidad'[REPORTE_ALTO_POTENCIAL_SALUD_ICA_Mensual]), 0) * 1000000, [DAX_Horas_Hombre] ) )`
* `DAX_RECSS_Techint_Promedio` (`0.0%`): `CALCULATE( AVERAGE('1  Sustentabilidad'[RECSS_TECHINT_Mensual]), '1  Sustentabilidad'[HORAS_HOMBRE_Mensual] > 0 )`
* `DAX_RECSS_Pullman_Promedio` (`0.0%`): `CALCULATE( AVERAGE('1  Sustentabilidad'[RECSS_PULLMAN_YURIS_Mensual]), '1  Sustentabilidad'[HORAS_HOMBRE_Mensual] > 0 )`
* `DAX_ESO_Promedio` (`0.0%`): `CALCULATE( AVERAGE('1  Sustentabilidad'[ESO_Mensual]), '1  Sustentabilidad'[HORAS_HOMBRE_Mensual] > 0 )`

### Carpeta `03. Acumulados` (9 medidas)
*(Se mantienen las 9 medidas acumuladas del modelo original: `DAX_Dotacion_Promedio_Acumulado`, `DAX_Horas_Hombre_Acumulado`, `DAX_Dias_Perdidos_YTD`, `DAX_IF_Acumulado`, `DAX_IG_Acumulado`, `DAX_ICA_Salud_Acumulado`, `DAX_ICA_Seguridad_Acumulado`, `DAX_RECSS_Techint_Promedio_Acumulado`, `DAX_RECSS_Pullman_Promedio_Acumulado` — todas en base `1.000.000` para IF/IG/ICA y protegidas con `NOT ISBLANK([DAX_Horas_Hombre])`).*

### Carpeta `04. Variaciones MoM` (4 medidas)
*(Se mantienen: `DAX_Horas_Hombre_MoM_Pct`, `DAX_Dotacion_MoM_Pct`, `DAX_IF_MoM_Diff`, `DAX_IG_MoM_Diff`).*

### Carpeta `05. Metas` (7 medidas — 100% desde Excel)
*(Se mantienen: `DAX_Meta_IF_Techint`, `DAX_Meta_IF_Centinela`, `DAX_Meta_IG_Techint`, `DAX_Meta_ICA_Salud`, `DAX_Meta_ICA_Seguridad`, `DAX_Meta_RECSS_Techint`, `DAX_Meta_RECSS_Subcontrato` usando `LASTNONBLANKVALUE`).*

### Carpeta `06. Tendencias y Proyecciones` (Opcional / Vista Proyectada)
*(Se mantienen las medidas controladas por `DimHorizonte`: `DAX_Horizonte_Meses`, `DAX_Ultimo_Mes_Real`, `DAX_Corte_Real_Ventana`, `DAX_Dotacion_Proyectada`, `DAX_HH_Proyectadas`, `DAX_HH_Horizonte_Total`, `DAX_IF_Acum_Tendencia_Proyectada`, `DAX_IF_Acum_Escenario_Cero_Acc`, `DAX_IG_Acum_Tendencia_Proyectada`, `DAX_IG_Acum_Escenario_Cero_Acc`, y las metas `*_Proy`).*

### Carpeta `07. Storytelling y Banderas Visuales (Deneb / HTML5)` — NUEVO
Medidas ligeras diseñadas específicamente para alimentar resaltados, colores condicionales y líneas de anotación estilo *Storytelling with Data* en **Deneb** y **HTML5/SVG**:

```dax
// 1. Flag para resaltar barras de Dotación en meses pico (>300 trabajadores o ciclo trimestral)
DAX_Flag_Dotacion_Pico =
IF ( [DAX_Dotacion_Promedio] >= 300, 1, 0 )

// 2. Flag para marcar puntos rojos en Deneb cuando hay CTP en el mes
DAX_Flag_Mes_Con_CTP =
IF ( COALESCE ( [DAX_Accidentes_CTP], 0 ) > 0, 1, 0 )

// 3. Flag para detectar automáticamente el mes donde cambia la meta de ICA (ej. sep-26)
DAX_Flag_Cambio_Meta_ICA =
VAR FechaActual = MAX ( DimFecha[InicioMes] )
VAR FechaAnterior = IF ( NOT ISBLANK ( FechaActual ), EDATE ( FechaActual, -1 ) )
VAR MetaAct = [DAX_Meta_ICA_Seguridad]
VAR MetaAnt =
    CALCULATE (
        [DAX_Meta_ICA_Seguridad],
        FILTER ( ALL ( DimFecha ), DimFecha[InicioMes] = FechaAnterior ),
        REMOVEFILTERS ( '1  Sustentabilidad'[MES] )
    )
RETURN
    IF ( NOT ISBLANK ( MetaAct ) && NOT ISBLANK ( MetaAnt ) && MetaAct <> MetaAnt, 1, 0 )

// 4. Flags para pintar marcadores rojos en Deneb cuando RECSS cae bajo la meta (<90%)
DAX_Flag_RECSS_Techint_Bajo_Meta =
IF ( NOT ISBLANK ( [DAX_RECSS_Techint_Promedio] ) && [DAX_RECSS_Techint_Promedio] < [DAX_Meta_RECSS_Techint], 1, 0 )

DAX_Flag_RECSS_Pullman_Bajo_Meta =
IF ( NOT ISBLANK ( [DAX_RECSS_Pullman_Promedio] ) && [DAX_RECSS_Pullman_Promedio] < [DAX_Meta_RECSS_Subcontrato], 1, 0 )

// 5. Conteo de meses con ESO cargado (para tarjeta compacta HTML5 de bloques mensuales)
DAX_ESO_Meses_Evaluados =
CALCULATE (
    COUNTROWS ( '1  Sustentabilidad' ),
    NOT ISBLANK ( '1  Sustentabilidad'[ESO_Mensual] ),
    '1  Sustentabilidad'[HORAS_HOMBRE_Mensual] > 0
)
```

### Carpeta `08. Análisis Cruzado`
*(Se mantienen: `DAX_HH_por_Trabajador`, `DAX_IF_Total`, `DAX_Tasa_Accidentabilidad_Pct`, `DAX_Reportes_Seguridad`, `DAX_Reportes_Salud`, `DAX_Reportes_Total`, `DAX_Brecha_RECSS`, `DAX_Estado_Accidente_Mes`).*

---

## 2.2 Medidas en `'6  Protocolos Minsal'` (5 medidas)

* `DAX_Minsal_Cumplimiento_Promedio` (`0.0%`): `AVERAGE('6  Protocolos Minsal'[Cumplimiento_Pct])`
* `DAX_Minsal_Total_Protocolos` (`0`): `COUNTROWS('6  Protocolos Minsal')`
* `DAX_Minsal_Protocolos_Cerrados` (`0`): `CALCULATE( COUNTROWS('6  Protocolos Minsal'), '6  Protocolos Minsal'[Observacion] = "Cerrado" )`
* `DAX_Minsal_Protocolos_Criticos` (`0`) *(NUEVO — para KPI HTML5)*:
  ```dax
  DAX_Minsal_Protocolos_Criticos =
  COALESCE (
      CALCULATE (
          COUNTROWS ( '6  Protocolos Minsal' ),
          '6  Protocolos Minsal'[Cumplimiento_Pct] < 0.5
      ),
      0
  )
  ```
* `DAX_Minsal_Fecha_Actualizacion` (`dd-mm-yyyy`): `MAX('6  Protocolos Minsal'[Fecha_Actualizacion])`

---

## 3. Mapa de Arquitectura Visual (Para Referencia de Construcción)

| Bloque | Herramienta sugerida | Medidas principales | Enfoque *Storytelling with Data* |
|---|---|---|---|
| **1. Dotación y HH** | **Deneb** (Dotación) + **Nativo** (HH) | `DAX_Dotacion_Promedio`, `DAX_Flag_Dotacion_Pico`, `DAX_Horas_Hombre_Acumulado` | Resaltar barras pico (>300) en color acento y dejar meses base en gris. |
| **2. Siniestralidad (IF / IG)** | **Deneb** + **HTML5** (KPIs CTP/STP) | `DAX_IF_Acumulado`, `DAX_Meta_IF_Centinela`, `DAX_IG_Acumulado`, `DAX_Flag_Mes_Con_CTP` | **No incluir `META_IG_Techint (0,02)` en IG.** Marcar meses con CTP en rojo. |
| **3. ICA (Salud / Seg.)** | **Deneb** (2 gráficos gemelos) | `DAX_ICA_Salud`, `DAX_ICA_Salud_Acumulado`, `DAX_Meta_ICA_Salud`, `DAX_Flag_Cambio_Meta_ICA` (y par Seguridad) | Línea de meta escalonada (*stepped*) + línea vertical anotada en `sep-26` (*"Alza meta minera"*). |
| **4. RECCS** | **Deneb** | `DAX_RECSS_Techint_Promedio`, `DAX_RECSS_Pullman_Promedio`, `DAX_Meta_RECSS_Techint`, `DAX_Flag_RECSS_*` | Eje Y acotado `80%–100%`, etiquetas al final de cada línea, puntos rojos y anotación en quiebres `< 90%` (`mar-26`, `oct-26`). |
| **5. Protocolos MINSAL** | **HTML5 / CSS** | `Protocolo`, `Cumplimiento_Pct`, `Observacion`, `DAX_Minsal_Cumplimiento_Promedio`, `DAX_Minsal_Fecha_Actualizacion` | Lista ordenada de menor a mayor con barra de progreso y *badge* de estado (destaca MMC `25%` y TMERT `40%`). |
| **6. ESO** | **HTML5 / SVG** | `DAX_ESO_Promedio`, `DAX_ESO_Meses_Evaluados` | Tarjeta KPI compacta (`99%`) con fila de bloques mensuales (evita desperdiciar espacio en un gráfico plano). |

---

## 4. Cifras de Control (Validación Post-Carga)

Con el corte actual (`jun-24` a `oct-26`, 29 meses reales, sin filtros):

| Medida | Valor esperado | Nota |
|---|---:|---|
| `DAX_Ultimo_Mes_Real` | `oct-26` | Último mes con HH > 0 |
| `DAX_Horas_Hombre` | `839.967` | Acumulado real |
| `DAX_Accidentes_CTP` / `STP` | `4` / `2` | Total eventos: `6` |
| `DAX_Dias_Perdidos` | `223` | Acumulado real |
| `DAX_IF_Acumulado` | `4,8` (`4,76`) | Base `1.000.000` HH |
| `DAX_IG_Acumulado` | `265,5` | Base `1.000.000` HH (corrige el `8.751,9` del Excel) |
| `DAX_RECSS_Techint_Promedio` / `Pullman` | `93,7%` / `92,5%` | Sin contaminación de ceros futuros |
| `DAX_Meta_IF_Centinela` | `0,90` | Referencia principal de IF |
| `DAX_Meta_ICA_Salud` / `Seguridad` | `60` / `400` | `20` / `100` en meses `<= ago-26` |
| `DAX_Minsal_Cumplimiento_Promedio` | `71,8%` (`72%`) | 8 protocolos (`2` críticos < 50%) |