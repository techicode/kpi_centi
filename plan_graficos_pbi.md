# Plan de Visualización y Data Storytelling — Tablero KPI Sustentabilidad

> **Propósito:** Especificación funcional y visual para que **Gemini CLI** construya y configure las páginas, visuales y componentes personalizados sobre el proyecto `.pbip` (formato PBIR), alimentándose del modelo semántico ya cargado.
>
> **Principio de diseño:** Aplicar los principios de ***Storytelling with Data*** (jerarquía visual clara, eliminación de ruido/grillas innecesarias, uso intencional del color para resaltar excepciones, etiquetas directas al final de las líneas y anotaciones contextuales sobre los quiebres).
>
> **Regla de mantenimiento:** Todo visual debe ser **100% dinámico**. No se escriben textos, fechas de corte ni metas fijas dentro del código de los gráficos (Deneb o HTML/SVG); todo debe responder automáticamente a los filtros de fecha/horizonte y actualizarse al refrescar `KPI.xlsx`.

---

## 1. Arquitectura de Herramientas Visuales

En lugar de replicar los 11 gráficos estáticos del Excel con visuales estándar, cada bloque utiliza la herramienta que mejor resuelve su historia:

| Tecnología | Uso en el tablero | Justificación técnica |
| :--- | :--- | :--- |
| **Deneb (Vega-Lite)** | Gráficos analíticos de series de tiempo (`Dotación`, `IF`, `IG`, `ICA Salud`, `ICA Seguridad`, `RECCS`). | Permite superponer capas (*layers*): líneas de tendencia, proyecciones punteadas, marcadores condicionales de alerta, etiquetas directas al final de cada serie y anotaciones dinámicas ancladas a fechas clave. |
| **HTML5 / CSS / SVG** | Fila superior de tarjetas KPI, bloque de **Protocolos MINSAL** y bloque de **ESO**. | Permite integrar en un solo bloque compacto métricas, variaciones MoM, barras de progreso horizontales, píldoras (*badges*) de estado y micro-indicadores mensuales sin desperdiciar espacio. |
| **Visuales Nativos PBIR** | Segmentadores de filtro (`Año`, `Mes`, `Horizonte de Proyección`) y gráfico combinado de `Horas Hombre`. | Interactividad nativa fluida, ligero y estándar para controles de usuario. |

---

## 2. Estructura del Reporte (Propuesta de Distribución)

Se recomienda estructurar el tablero en **2 páginas** limpias y escaneables (evitando sobrecargar una sola pantalla con 11 gráficos):

1. **Página 1 — Operación y Siniestralidad (Vista Ejecutiva):**
   * Encabezado con título dinámico, fecha de corte real y segmentadores (`Año`, `Mes`, `Horizonte de Proyección: 3 / 6 / 12 meses`).
   * **Fila superior (HTML5/SVG):** 5 tarjetas KPI ejecutivas (`Dotación Promedio`, `Horas Hombre`, `Índice de Frecuencia Acum.`, `Índice de Gravedad Acum.`, `Cumplimiento RECCS`).
   * **Cuerpo principal (2x2):**
     * *Superior Izquierda:* Evolución de Dotación y ciclos trimestrales (Deneb).
     * *Superior Derecha:* Horas Hombre Mensuales y Curva Acumulada (Nativo combinado).
     * *Inferior Izquierda:* Índice de Frecuencia (IF) Acumulado + Proyección + Metas (Deneb).
     * *Inferior Derecha:* Índice de Gravedad (IG) Acumulado + Proyección (Deneb).

2. **Página 2 — Gestión Preventiva y Salud Ocupacional:**
   * Encabezado consistente con filtros de `Año`, `Mes` y `Horizonte`.
   * **Fila superior (HTML5/SVG):** 4 tarjetas KPI (`ICA Salud`, `ICA Seguridad`, `RECCS Techint vs. Subcontrato`, `Cumplimiento ESO`).
   * **Cuerpo principal:**
     * *Columna Izquierda (2 gráficos gemelos en Deneb):* `ICA Salud` e `ICA Seguridad` con meta escalonada y proyección.
     * *Centro Superior (Deneb):* Comparativo `RECCS Techint vs. Pullman Yuris` con anotación de quiebres.
     * *Centro Inferior (HTML5/SVG):* Indicador de estabilidad `ESO` (bloque compacto mensual).
     * *Columna Derecha (HTML5/CSS):* Panel integral de `Protocolos MINSAL` ordenado por criticidad.

---

## 3. Especificación Detallada por Bloque (Origen, Historia y Diseño)

### Bloque 1: Dotación y Horas Hombre
* **Origen de los datos:** Hoja maestra `1. Sustentabilidad` (series mensuales reales + proyección estacional calculada en el modelo).
* **Historia principal:** La dotación opera sobre una base de ~200 trabajadores con **picos trimestrales recurrentes (~350 personas)** en **Febrero, Mayo, Agosto y Noviembre**, lo que impulsa proporcionalmente las Horas Hombre.
* **Implementación visual:**
  * **Gráfico de Dotación (Deneb):** Gráfico de barras verticales para la dotación mensual + línea suave para el promedio acumulado + línea punteada para la proyección futura.
    * *Regla de color:* Barras normales en gris azulado neutro; barras correspondientes a meses pico (`Feb, May, Ago, Nov` o dotación sobre umbral) resaltadas en azul corporativo oscuro, con etiqueta de valor visible solo en los picos y en el último mes real.
  * **Gráfico de Horas Hombre (Nativo combinado):** Columnas mensuales de HH en color neutro suave + línea de HH acumuladas en eje secundario + serie proyectada punteada.

---

### Bloque 2: Siniestralidad — Índice de Frecuencia (IF) e Índice de Gravedad (IG)
* **Origen de los datos:** Conteos base (`ACCIDENTES_CTP`, `ACCIDENTES_STP`, `DIAS_PERDIDOS_Mensual`, `HORAS_HOMBRE_Mensual`) de `1. Sustentabilidad` + metas dinámicas desde `3. Siniestralidad`.
* **Reglas normativas críticas (Legislación Chilena — DS N.° 44 / ANSI Z16.1):**
  * Ambos indicadores se evalúan en **base `1.000.000` HH** y de forma **acumulada**.
  * **En IF:** La referencia contractual principal es la **Meta Centinela (`0,90`)** (se puede incluir la meta corporativa Techint `0,55` como segunda línea de referencia más tenue si el área la mantiene en Excel).
  * **En IG:** Se grafica **únicamente** el `IG Acumulado` recalculado en DAX (escala `0–300`) y su proyección. **No se debe graficar la meta corporativa `0,02`** en este visual, ya que pertenece a otra unidad de medida (base 1.000) y aplastaría el eje Y.
* **Historia principal:** Mostrar cómo cada accidente `CTP` genera un escalón al alza en el IF/IG acumulado y cómo el volumen de Horas Hombre sin accidentes permite amortiguar la curva en el tiempo (comparando tendencia actual vs. escenario ideal de 0 accidentes).
* **Implementación visual (Deneb — 2 gráficos independientes):**
  * **Gráfico IF:** Línea principal sólida para `IF Acumulado` + dos líneas punteadas divergentes a partir del último mes real (`Tendencia actual` en ámbar y `Escenario 0 CTP` en verde) + línea horizontal punteada para `Meta Centinela`.
    * *Storytelling:* Colocar puntos rojos destacados sobre la curva en los meses exactos donde ocurrió un accidente `CTP`, con etiqueta de valor directa al cierre del último mes real y al final de las proyecciones.
  * **Gráfico IG:** Línea principal sólida para `IG Acumulado` + líneas punteadas de proyección (`Tendencia` vs. `Escenario 0 Días Perdidos`).
    * *Storytelling:* Resaltar en rojo los meses con `CTP` y en naranja suave los meses donde solo hubo arrastre de días perdidos sin nuevos eventos, con anotación directa en el pico máximo.

---

### Bloque 3: Gestión Proactiva — ICA Salud e ICA Seguridad
* **Origen de los datos:** Reportes mensuales de alto potencial (`Salud` y `Seguridad`) y `HH` de `1. Sustentabilidad` + metas dinámicas escalonadas desde `4. ICA Seguridad - Salud`.
* **Sentido del indicador:** **Mayor es mejor** (mide cultura preventiva y detección temprana).
* **Historia principal:** En **`septiembre de 2026`**, la minera aumentó drásticamente la exigencia: la meta de `ICA Salud` subió de **`20` a `60`** (3x) y la de `ICA Seguridad` subió de **`100` a `400`** (4x). A pesar de este salto, ambos indicadores acumulados se mantienen cumpliendo sobre la meta.
* **Implementación visual (Deneb — 2 gráficos gemelos lado a lado):**
  * **Capas por gráfico:**
    1. Barras de fondo muy tenues (gris claro) para el `ICA Mensual` (permite ver picos de reportabilidad puntual sin ensuciar la lectura).
    2. Línea sólida principal (azul/verde) para el `ICA Acumulado` + tramo punteado de proyección.
    3. **Línea de Meta escalonada (*stepped line*)** en gris oscuro punteado que refleje el salto exacto en `sep-26`.
  * *Storytelling:* Dibujar una **línea vertical de referencia en `sep-26`** con una anotación de texto dentro del gráfico: *"Alza de meta minera (20→60 / 100→400)"*, y etiquetar el valor acumulado al cierre real.

---

### Bloque 4: Cumplimiento de Contratistas — RECCS (Techint vs. Pullman Yuris)
* **Origen de los datos:** Cumplimiento porcentual mensual de ambas empresas desde `1. Sustentabilidad` + metas dinámicas desde `5. RECCS` (`90%`).
* **Sentido del indicador:** **Mayor es mejor**.
* **Historia principal:** Ambas empresas mantienen promedios históricos saludables sobre el `90%` (`~94%` Techint y `~92%` Pullman Yuris), pero presentan **dos quiebres puntuales bajo la meta**: Techint en **`mar-26` (`87%`)** y Pullman Yuris en **`oct-26` (`87%`)**.
* **Implementación visual (Deneb — Gráfico comparativo unificado estilo *Storytelling with Data*):**
  * **Eje Y acotado dinámicamente entre `80%` y `100%`** (en gráficos de líneas esto evita que la variación entre `87%` y `100%` parezca una línea plana).
  * **Dos series de líneas:** Techint (azul oscuro) y Pullman Yuris (gris medio/celeste) + línea horizontal punteada de meta en **`90%`**.
  * **Etiquetas directas al final de cada línea** (*"Techint 92%"*, *"Pullman Yuris 87%"*) eliminando la leyenda tradicional arriba del gráfico.
  * **Alertas de excepción:** Pintar en **rojo intenso** únicamente los puntos que caigan bajo la meta (`< 90%`) con su etiqueta porcentual visible (`87%`), acompañados de una línea vertical sutil y anotación descriptiva señalando los quiebres de `mar-26` y `oct-26`.

---

### Bloque 5: Protocolos Legales — Protocolos MINSAL
* **Origen de los datos:** Tabla independiente `6. Protocolos Minsal` (8 protocolos, `% Cumplimiento`, `Observacion` y `Fecha_Actualizacion`).
* **Historia principal:** El cumplimiento promedio general es de **`71,8%`**, pero esconde brechas críticas en ergonomía que requieren atención inmediata: **`MMC` (`25%`)** y **`TMERT` (`40%`)**, mientras que `Ruido`, `Sílice` y `RUV Solar` ya alcanzan el `100%`.
* **Implementación visual (Tarjeta/Lista integral en HTML5 + CSS):**
  * **Interacción:** Desactivar el filtro cruzado desde los segmentadores de `Año` y `Mes` hacia este visual (ya que es una foto vigente a la `Fecha_Actualizacion` y no una serie mensual).
  * **Estructura del componente:**
    * *Encabezado:* Título *"Cumplimiento Protocolos MINSAL"*, KPI de promedio general (`71,8%`) y etiqueta discreta con la fecha de actualización (`Act: 16-09-2026`).
    * *Cuerpo (lista ordenada de **menor a mayor cumplimiento**):* Cada fila muestra el nombre completo del protocolo (sin truncar), una **barra de progreso horizontal** (escala `0%–100%`, coloreada en rojo si `< 50%`, ámbar si `50%–89%` y verde si `100%`), el porcentaje exacto y una **píldora (*badge*) de color** con su estado (`Cerrado`, `En implementacion`, `No evaluado`).

---

### Bloque 6: Salud Ocupacional — Cumplimiento ESO
* **Origen de los datos:** Serie mensual `ESO_Mensual` desde `1. Sustentabilidad`.
* **Historia principal:** Estabilidad operacional total: **`99%` sostenido** durante todos los meses evaluados de 2026 (`Ene–Oct`), sin caídas ni variabilidad.
* **Implementación visual (Tarjeta de Estabilidad en HTML5/SVG — reemplaza al gráfico de líneas del Excel):**
  * Un gráfico de líneas grande para una serie plana en `99%` desperdicia espacio visual. En su lugar, implementar un **componente compacto** que muestre:
    * Valor principal **`99,0%`** y subtítulo *"Cumplimiento sostenido (Ene–Oct 2026)"*.
    * Una fila horizontal de **12 bloques/puntos mensuales (`E F M A M J J A S O N D`)**: los meses evaluados en verde (`99%`), los meses futuros aún sin datos en gris claro punteado (`Sin datos`), y regla condicional para pintar en rojo cualquier mes futuro que baje de la meta.

---

## 4. Mejoras de Diseño Transversales y Pulido Visual (PBIR)

Para asegurar consistencia estética en todo el archivo `.pbip`:

1. **Paleta semántica estricta:**
   * **Datos reales principales:** Azul pizarra oscuro (`#1E3A5F` / `#0F294A`).
   * **Series secundarias / contexto / meses futuros:** Grises neutros (`#64748B`, `#CBD5E1`).
   * **Alertas / quiebres bajo meta / accidentes CTP:** Rojo coral (`#DC2626`).
   * **Cumplimiento / escenario favorable:** Verde esmeralda (`#16A34A`).
2. **Higiene visual (*Decluttering*):**
   * Eliminar líneas de grilla verticales en todos los gráficos; dejar solo líneas horizontales muy sutiles (`#E2E8F0`) o etiquetas directas.
   * Eliminar bordes y sombras pesadas de los contenedores; usar tarjetas blancas (`#FFFFFF`) con bordes sutiles (`1px solid #E2E8F0`) sobre un lienzo gris muy claro (`#F8FAFC`).
3. **Tarjetas KPI HTML5/SVG unificadas:**
   * Todas las tarjetas KPI de la fila superior de ambas páginas deben compartir exactamente la misma anatomía: *Título superior en mayúsculas pequeñas*, *Cifra principal grande*, *Badge de variación MoM o estado vs. meta* y *micro-sparkline* de los últimos 6–12 meses reales.
4. **Orden de ejecución sugerido para el CLI:**
   * **Paso 1:** Configurar tema global del reporte (`theme.json` en PBIR) con la paleta semántica y tipografía limpia (`Segoe UI`).
   * **Paso 2:** Construir las tarjetas KPI superiores (HTML5/SVG) y segmentadores en ambas páginas.
   * **Paso 3:** Implementar los bloques HTML5/CSS de `Protocolos MINSAL` y `ESO` en la Página 2.
   * **Paso 4:** Implementar las especificaciones Vega-Lite en los visuales `Deneb` (`Dotación`, `IF`, `IG`, `ICA Salud`, `ICA Seguridad` y `RECCS`).