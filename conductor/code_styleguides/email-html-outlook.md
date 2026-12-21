# Guía de Estilo: Correos HTML Estilo Infografía Compatibles con Outlook y Power Automate

> Unifica las convenciones de [tema_techint_update.json](../../tema_techint_update.json), [referencia/ref_kpi_ICA.jpg](../../referencia/ref_kpi_ICA.jpg) y [referencia/estilo_correo.txt](../../referencia/estilo_correo.txt) con las restricciones de renderizado de Outlook 365 / Outlook clásico (motor Word) y Power Automate.

## 1. Estructura y maquetación segura para Outlook

* **Usar exclusivamente tablas (`<table>`, `<tr>`, `<td>`)** con `border="0" cellpadding="0" cellspacing="0"` y `role="presentation"` para maquetar columnas y tarjetas.
* **Evitar propiedades no soportadas o inconsistentes en Outlook clásico:**
  * No usar `display: flex`, `display: grid`, `position: absolute/relative`, `float` complejos ni CSS variables (`var(--...)`).
  * No depender de bloques `<style>` en el `<head>` para estilos críticos: **todo estilo visual debe ir inline** en el atributo `style="..."`.
  * No usar `<svg>` embebido ni `<canvas>` para gráficos dentro del correo (Outlook los bloquea o oculta). Para barras de progreso, comparativas de meta o indicadores visuales estilo infografía, usar **tablas HTML con `width` porcentual + color de fondo**, bloques tipográficos/KPIs o imágenes renderizadas/enlazadas compatibles si el flujo las genera.
  * Evitar depender de `box-shadow` (Outlook lo ignora; usar `border: 1px solid #E2E8F0` + contraste sobre fondo `#F1F3F6` para dar sensación de tarjeta).
* **Contenedor principal:**
  * Fondo exterior: `#F1F3F6` (alineado al fondo de página de Power BI) o `#F5F5F5`.
  * Tarjeta central: `background-color: #FFFFFF`, `width: 100%`, `max-width: 760px` a `800px`, centrada (`align="center"` en tabla contenedora).

## 2. Identidad visual Techint + Power BI

* **Tipografía:** `font-family: Arial, Calibri, sans-serif;` (Arial es la fuente base de `tema_techint_update.json` y Calibri la del correo de referencia; ambas están disponibles en Windows/Outlook).
* **Paleta de colores corporativa y semáforos:**
  * **Azul marino primario (títulos / header):** `#0A2B43` / `#1C2C5C`
  * **Azul corporativo secundario (acentos / etiquetas):** `#2166AC`
  * **Verde Techint / Cumplimiento:** `#8CC83C` (acento marca Techint de `estilo_correo.txt`) y `#38B64B` / `#EBF8ED` (badge "Cumple" en Power BI)
  * **Rojo Alerta / Incumplimiento:** `#EE1C25` / `#FDECEC`
  * **Neutros de tarjeta y texto secundario:** `#FFFFFF` (tarjeta), `#F8F9FA` (bloque destacado con `border-left: 4px solid ...`), `#E2E8F0` (bordes), `#5B6F83` / `#64748B` (subtítulos y metadatos)
* **Componentes estilo infografía (inspirados en [ref_kpi_ICA.jpg](../../referencia/ref_kpi_ICA.jpg)):**
  * **Encabezado tipo banner:** Banda superior oscura (`#0A2B43` o `#1C2C5C`) con título del reporte, período dinámico (`@{...}`) y etiqueta del contrato (`Techint E&C · Minera Centinela`).
  * **Tarjetas KPI duales (2 columnas en tabla `50%` / `50%`):** Número protagonista grande (`28px–34px`, negrita), badge de estado (`Cumple Meta` / `Bajo Meta`), desglose compacto (Mensual, Meta vigente, Brecha en valor y `%`, Reportes acumulados) y barra visual HTML de cumplimiento frente a meta.
  * **Bloques narrativos y compromisos:** Caja con borde lateral (`border-left: 4px solid #2166AC` o `#8CC83C`) para análisis interpretativo, fórmula normativa y líneas de acción/compromisos RECSS.

## 3. Convenciones para Power Automate

* Mantener expresiones dinámicas en formato estándar Power Automate (`@{variables('...')}` o `@{outputs('...')}`) claramente documentadas y separadas del HTML estático.
* No dejar valores numéricos, meses o metas fijos dentro de la plantilla final: todo dato cambiante debe provenir de un parámetro o variable del flujo.
* Escapar correctamente entidades HTML (`&amp;`, `&aacute;`, etc. o UTF-8 consistente) y usar comillas simples/dobles sin romper expresiones `@{...}` cuando se pegue en la acción **Redactar (Compose)** o **Enviar correo (V2)**.
