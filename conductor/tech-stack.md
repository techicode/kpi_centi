# Stack Tecnológico

## Componentes y lenguajes

| Capa | Tecnología | Detalle en el proyecto |
|---|---|---|
| **BI y Modelado** | Power BI Desktop (`PBIP` / `PBIR` / `TMDL`) | Modelo semántico en `powerbi/kpi_centi.SemanticModel/` (`M` + `DAX`) y reporte en `powerbi/kpi_centi.Report/` (Deneb/Vega-Lite + HTML5/CSS/SVG + visuales nativos). **Ya finalizado y conectado a SharePoint.** |
| **Automatización** | Microsoft Power Automate (Cloud) | Orquestación de lectura de datos en SharePoint, generación de vista previa, flujo de aprobación/visto bueno y envío masivo vía Office 365 Outlook. |
| **Plantillas de Correo** | HTML5 + CSS inline (basado en `<table>`) | Correos ejecutivos estilo infografía compatibles con clientes Outlook (escritorio y web) usando expresiones dinámicas `@{...}` de Power Automate. |
| **Análisis y Prototipado Local** | Python 3.12+ | Scripts locales auxiliares para consultar `data/KPI.xlsx`, validar cálculos y previsualizar/renderizar plantillas HTML antes de llevarlas a Power Automate. |

## Fuentes de datos y almacenamiento

* **Fuente productiva (Power BI y Power Automate):** Excel en línea en SharePoint `P__CL_CENTINELA-MASS` (`260601 - KPI Sustentabilidad Centinela 1.xlsx`), leído por Power BI mediante `Web.Contents(...)`. **No modificar ni revertir esta conexión.**
* **Fuente local para agentes y scripts:** [data/KPI.xlsx](../data/KPI.xlsx), copia local espejada con los mismos datos actuales. Contiene 9 hojas; las 5 principales del modelo son `1. Sustentabilidad`, `3. Siniestralidad`, `4. ICA Seguridad - Salud`, `5. RECCS` y `6. Protocolos Minsal`.

## Infraestructura y despliegue

* **Ecosistema Microsoft 365 Techint:** SharePoint Online (`P__CL_CENTINELA-MASS`), Power BI Desktop/Service, Power Automate Cloud y Office 365 Outlook.
* **Control de versiones:** Git + GitHub privado (`https://github.com/techicode/kpi_centi.git`, rama `main`). Ignora archivos locales/caché de Power BI (`localSettings.json`, `cache.abf`) y entornos locales (`.venv/`, `.env`).
