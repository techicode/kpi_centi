# Specification: Automatización de Correo Infográfico Mensual ICA (Power Automate)

**Track ID:** `ica-email-infografia_20261221`
**Type:** Feature
**Created:** 2026-12-21
**Status:** Approved

## Summary

Flujo semiautomático en Microsoft Power Automate (con conectores estándar M365) que lee los datos actualizados de **ICA Salud** e **ICA Seguridad** desde SharePoint/Excel Online, construye un correo HTML estilo infografía alineado visualmente a la página 3 del tablero Power BI y la paleta corporativa Techint, envía primero una vista previa / solicitud de visto bueno al encargado del área y, solo tras su aprobación, ejecuta el despacho masivo a gerencia Techint y Minera Centinela.

## Context

Forma parte del ecosistema **KPI Sustentabilidad Centinela (`kpi_centi`)**. El tablero Power BI ya está finalizado y conectado al archivo maestro en SharePoint (`260601 - KPI Sustentabilidad Centinela 1.xlsx`). Sin embargo, el envío mensual de **Reporte Estatus de Reportabilidad Preventiva (ICA)** aún se redacta manualmente en Outlook (`referencia/correo.pdf`), con gráficos estáticos y formato plano. Este track eleva la comunicación mensual a un formato ejecutivo tipo infografía HTML, reutilizando la lógica normativa y visual del tablero (`referencia/ref_kpi_ICA.jpg` + `referencia/estilo_correo.txt` + `tema_techint_update.json`) sin alterar el proyecto Power BI.

## User Story

Como **encargado / equipo MASS (HSE) de Techint**, quiero **generar automáticamente un correo mensual estilo infografía con los resultados de ICA Salud e ICA Seguridad y aprobarlo con un visto bueno previo**, para **enviar un reporte ejecutivo atractivo, consistente con el Power BI y libre de errores manuales a la gerencia de Techint y a Minera Centinela**.

## Acceptance Criteria

- [ ] **Datos y lógica 100% dinámicos:** Todos los indicadores de **ICA Salud** e **ICA Seguridad** (mensual, acumulado, meta vigente, brecha en valor y `%`, reportes acumulados/mensuales, estado de cumplimiento y textos analíticos dinámicos) se obtienen sin valores ni metas hardcodeadas, con paridad exacta respecto al modelo Power BI validada localmente contra `data/KPI.xlsx`.
- [ ] **Diseño HTML estilo infografía compatible con Outlook:** Plantilla HTML5 + CSS inline basada en tablas (`conductor/code_styleguides/email-html-outlook.md`), alineada visualmente a la página 3 del Power BI (`referencia/ref_kpi_ICA.jpg`) y paleta Techint (`tema_techint_update.json` + `referencia/estilo_correo.txt`), incorporando fórmula normativa, contexto RECSS y visualización gráfica/tabular segura en Outlook escritorio y web.
- [ ] **Flujo semiautomático sin conectores Premium:** Arquitectura y guía completa de implementación en Power Automate usando únicamente conectores estándar M365 (SharePoint / Excel Online Business + Approvals estándar / correo con opciones + Office 365 Outlook) con etapa previa de visto bueno antes del envío masivo (destinatarios configurables).
- [ ] **Iteración visual y validación previa:** Generador/prototipo local en Python que renderiza la infografía HTML con datos reales de `data/KPI.xlsx` para iterar diseño (`impeccable`, `business-analyst`, `data-storytelling`) hasta obtener aprobación final del usuario.
- [ ] **Integridad de fuentes existentes:** El proyecto `powerbi/` (y su conexión `Web.Contents` a SharePoint) y `data/KPI.xlsx` permanecen intactos.

## Dependencies

- **Fuente productiva (Power Automate):** Excel en SharePoint `P__CL_CENTINELA-MASS` (`260601 - KPI Sustentabilidad Centinela 1.xlsx`) vía conectores estándar Excel Online (Business) / SharePoint.
- **Fuente local de análisis y pruebas:** `data/KPI.xlsx` (hojas `1. Sustentabilidad` y `4. ICA Seguridad - Salud`) y definiciones DAX/M en `guia_ETL.md` / `powerbi/kpi_centi.SemanticModel/definition/tables/1  Sustentabilidad.tmdl`.
- **Referencias visuales y de contenido:** `referencia/correo.pdf`, `referencia/estilo_correo.txt`, `referencia/ref_kpi_ICA.jpg` y `tema_techint_update.json`.
- **Licenciamiento M365:** Exclusivamente conectores estándar de Power Automate (sin conectores Premium ni HTTP).

## Out of Scope

- Modificar `powerbi/` o su conexión en línea a SharePoint.
- Alterar la estructura o reglas de cálculo de `data/KPI.xlsx` o del Excel maestro en SharePoint (salvo evaluar en Fase 1 la forma de lectura desde Power Automate sin conectores Premium).
- Automatizar correos de otros bloques del tablero (Dotación, Siniestralidad IF/IG, RECCS, MINSAL o ESO).
- Despliegue directo dentro del tenant Microsoft 365 sin acceso directo del agente (se entregará la plantilla, expresiones y guía exacta paso a paso).

## Technical Notes

- **Restricción clave:** Solo conectores estándar M365 en Power Automate. En Fase 1 se validará la estructura real de las hojas `1. Sustentabilidad` y `4. ICA Seguridad - Salud` en `data/KPI.xlsx` para definir la forma más robusta de leer los datos sin Premium (tablas de Excel vs. rangos/índices o estrategia de lectura en flujo).
- **Compatibilidad Outlook:** Evitar `flex`, `grid`, `<svg>` complejo o `<style>` dependiente de `<head>`; usar tablas anidadas, estilos inline y barras/tarjetas HTML puras (o imágenes compatibles si aplica).
- **Skills de apoyo:** `business-analyst` y `data-storytelling` para definir qué métricas e historia del PDF + página 3 de Power BI aportan mayor valor ejecutivo; `impeccable` para dirección visual, jerarquía y pulido de la infografía.

---

_Generated by Conductor. Review and edit as needed._
