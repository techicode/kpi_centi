# Arquitectura de Contenido, Datos y Storytelling — Correo Infográfico ICA

> **Track:** `ica-email-infografia_20261221` (Fase 1 — Tasks 1.1, 1.2 y 1.3)  
> **Skills aplicadas:** `business-analyst`, `data-storytelling`, dirección anti-monotonía `impeccable`.

---

## 1. Hallazgos Técnicos de `data/KPI.xlsx` y Modelo Power BI

### 1.1 Estructura real del Excel (crucial para Power Automate sin conectores Premium)
- Hojas leídas para ICA: `1. Sustentabilidad` y `4. ICA Seguridad - Salud`.
- **No existen Tablas de Excel (`ListObject`) ni Nombres Definidos (`DefinedNames`)** en el libro (`tables: []`, `defined_names: []`).
- Además, `1. Sustentabilidad` tiene encabezados dobles combinados en filas 6 y 7 (`B6:AS7`).
- **Implicación directa para Power Automate (sin Premium):** La acción clásica `Enumerar filas de una tabla` (`Excel Online (Business)`) no funciona sin una Tabla Excel previa. La ruta estándar limpia es **`Excel Online (Business) → Ejecutar script` (Office Script)** (conector **Estándar** M365), que lee ambas hojas por rango sin alterar el Excel maestro ni su estructura de encabezados, o alternativamente `Power BI → Run a query against a dataset` si el modelo está publicado con Pro y API habilitada.

### 1.2 Reglas exactas de cálculo (Paridad 1:1 con `1  Sustentabilidad.tmdl`)
- **Filtro de meses reales:** Filas de `1. Sustentabilidad` (`B8:AS...`) donde `HORAS_HOMBRE_Mensual (col F) > 0`. En el corte actual son **30 meses** (`jun-24` a `nov-26`).
- **Columnas base utilizadas:**
  - `B` (`MES`), `C` (`DOTACION Mens.`), `F` (`HORAS HOMBRE Mens.`), `AP` (`REPORTE ALTO POTENCIAL SEGURIDAD (ICA) Mens.`), `AR` (`REPORTE ALTO POTENCIAL SALUD (ICA) Mens.`).
  - Metas dinámicas desde `4. ICA Seguridad - Salud`: `A` (`MES`), `D` (`META` Salud), `H` (`META` Seguridad), aplicando `FillDown -> FillUp` (captura el alza de `sep-26`: Salud `20 → 60` y Seguridad `100 → 400`).
- **Fórmulas oficiales:**
  - `ICA_Mensual = (Reportes_Mes * 1.000.000) / HH_Mensual`
  - `ICA_Acumulado = (SUM(Reportes_Reales) * 1.000.000) / SUM(HH_Reales)` *(recalculado desde conteos base, igual que `DAX_ICA_*_Acumulado`)*
  - `Brecha = ICA_Acumulado - Meta_Vigente` y `Brecha_% = Brecha / Meta_Vigente`
  - `Reportes_por_100_Trab = (Reportes_Mes * 100) / Dotacion_Mes`
  - `Participacion_ICA_% = Reportes_Acum / (Rep_Salud_Acum + Rep_Seguridad_Acum)`
- **Validación lograda (`scripts/extract_ica_metrics.py` vs `referencia/ref_kpi_ICA.jpg` en `NOV-26`):**
  - **ICA Salud:** Acum. `103,9` · Mensual `265,3` · Meta `60` · Brecha `+43,9 (+73,1%)` · Reportes Acum. `90` (`7` en el mes, prom. `3,0/mes`, `17,7%` del total).
  - **ICA Seguridad:** Acum. `482,5` · Mensual `1.137,1` · Meta `400` · Brecha `+82,5 (+20,6%)` · Reportes Acum. `418` (`30` en el mes, `14,9` por 100 trab., `82,3%` del total).

---

## 2. Arquitectura Narrativa y Visual del Correo (*Storytelling with Data*)

Comparado con el correo manual actual (`referencia/correo.pdf`), pasamos de listas de texto + dos capturas pequeñas de Excel a una **infografía ejecutiva de lectura en 15 segundos** con 5 capas diferenciadas (evitando cajas repetitivas):

| Orden | Bloque en la Infografía | Contenido dinámico | Rol narrativo (*Data Storytelling*) |
|---|---|---|---|
| **1** | **Encabezado Ejecutivo + Cinta de Contexto** | Título *Reporte de Reportabilidad Preventiva (ICA)* · Período (`NOV-26` / `noviembre de 2026`) · Contrato `Techint E&C · Minera Centinela` · Referencia Comité RECSS · **Cinta de exposición:** `Dotación` (`201`) · `HH Mes` (`26.382`) · `Reportes Mes` (`37`) · `Reportes Acum.` (`508`) | **Setup:** Ubica al lector al instante en el período cerrado y la escala operativa detrás de los índices. |
| **2** | **Veredicto Ejecutivo (Titular dinámico)** | Frase automática según el estado real (4 casos: ambos cumplen / solo Salud cumple / solo Seguridad cumple / ambos bajo meta) resumiendo la brecha porcentual. | **Hook / Clímax:** Responde de inmediato "¿cómo nos fue este mes frente a la meta?". |
| **3** | **Comparativo Dual Protagonista: ICA Salud & ICA Seguridad** | Dos columnas con identidad de acento propia (`#007BC4` Salud · `#1A2849` Seguridad): Pill de estado (`CUMPLE · META 60` / `BAJO META`), **ICA Acumulado** protagonista, **ICA Mensual** + variación MoM, **Brecha** (`+43,9 / +73,1%`), **barra HTML comparativa contra Meta**, y sub-bloque de **Reportes** (acumulados, del mes, promedio o tasa por 100 trab., y `%` participación). | **Evidencia central:** Replica la página 3 de Power BI (`ref_kpi_ICA.jpg`) en versión nativa Outlook sin imágenes externas frágiles. |
| **4** | **Evolución Reciente (Últimos 6 meses) + Hito de Meta** | Tabla infográfica de barras HTML comparativas (`JUN-26` a `NOV-26`) para Salud y Seguridad mostrando el salto de exigencia en `SEP-26` (`20→60` y `100→400`) y la tendencia mensual/acumulada. | **Rising Action / Contexto:** Reemplaza los gráficos ilegibles del PDF con una lectura limpia del cambio de meta y consistencia reciente. |
| **5** | **Análisis Interpretativo, Compromisos (opcional) y Marco Normativo** | (a) Análisis automático por indicador según cumplimiento y tendencia; (b) **Bloque condicional "Reflexión y Líneas de Acción"** (solo aparece si el encargado ingresa notas en el visto bueno); (c) Pie técnico con fórmula `ICA = (CAP + HAP) × 1.000.000 / HH`, regla SAP y Estándar Minera Centinela. | **Resolución & Gobernanza:** Cierra con significado de negocio, trazabilidad normativa y espacio opcional para compromisos ejecutivos. |
