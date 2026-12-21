# AGENTS.md — Contexto y Reglas del Proyecto `kpi_centi`

> **Leer antes de realizar cualquier cambio o consulta en este repositorio.**

## 1. Regla crítica: Fuente en línea (Power BI) vs. Excel local (análisis)

* **Power BI (`powerbi/`) está conectado al Excel en línea en SharePoint** mediante `Web.Contents(...)` en:
  * [1  Sustentabilidad.tmdl](powerbi/kpi_centi.SemanticModel/definition/tables/1%20%20Sustentabilidad.tmdl)
  * [6  Protocolos Minsal.tmdl](powerbi/kpi_centi.SemanticModel/definition/tables/6%20%20Protocolos%20Minsal.tmdl)
  * Archivo remoto: `260601 - KPI Sustentabilidad Centinela 1.xlsx` (SharePoint `P__CL_CENTINELA-MASS`).
  * **NO modificar** esta conexión en línea (`RutaArchivo` / `Web.Contents`) ni revertirla a `File.Contents(...)`.
* **Excel local ([data/KPI.xlsx](data/KPI.xlsx)):**
  * Es una copia local que **actualmente contiene exactamente los mismos datos** que el Excel en línea.
  * **Todas las consultas, análisis, validaciones, scripts y cálculos** realizados por agentes deben usar `data/KPI.xlsx` (nunca intentar acceder a SharePoint ni cambiar la conexión de Power BI).
  * No modificar `data/KPI.xlsx` salvo petición explícita del usuario.

## 2. Estructura del repositorio

| Ruta | Contenido | Notas |
|---|---|---|
| `powerbi/kpi_centi.pbip` | Punto de entrada del proyecto Power BI (PBIP) | Referencia a `kpi_centi.Report` |
| `powerbi/kpi_centi.Report/` | Reporte en formato PBIR (`definition/`, `StaticResources/`) | `activePageName` y `landingPageName`: `1738a47d82a3949b4ecf` |
| `powerbi/kpi_centi.SemanticModel/` | Modelo semántico en formato TMDL (`definition/`) | Tablas: `'1  Sustentabilidad'`, `'6  Protocolos Minsal'`, `DimFecha`, `DimHorizonte`, `UltimaActualizacion` *(mantener doble espacio en las dos primeras)* |
| `data/KPI.xlsx` | Copia local del Excel de KPIs (9 hojas) | Hojas leídas por el modelo: `1. Sustentabilidad`, `3. Siniestralidad`, `4. ICA Seguridad - Salud`, `5. RECCS`, `6. Protocolos Minsal`. Otras hojas presentes: `2. Dotacion`, `7. ESO`, `Hoja2`, `Hoja3`. |
| `iconos/` | Iconos PNG fuente (`*_blanco.png`, `*_gris.png`) | Copias registradas en `StaticResources/RegisteredResources/` |
| `guia_ETL.md` | Documentación de negocio, glosario, ETL y DAX | **Nota:** sus ejemplos M aún muestran `File.Contents`; el estado real del ETL está en los `.tmdl` (conectados a SharePoint). |
| `plan_graficos_pbi.md` | Especificación de visuales dinámicos | Referencia de diseño del tablero |
| `tema_techint_update.json` | Tema visual JSON de Power BI | Paleta y estilos Techint |
| `.agents/skills/` | Skills de agente versionadas | Disponibles para análisis, diseño KPI, Python, etc. |

## 3. Git y `.gitignore`

* **Remoto:** `https://github.com/techicode/kpi_centi.git` (repositorio privado, rama principal `main`).
* **Archivos ignorados en [.gitignore](.gitignore):**
  * `**/.pbi/localSettings.json` (contiene `securityBindingsSignature` cifrada por usuario/equipo).
  * `**/.pbi/cache.abf` (caché binaria VertiPaq, se regenera al actualizar).
  * `**/.pbi/unappliedChanges.json`, `**/.pbi/*.tmp`, `**/.pbi/*.bak`.
  * Temporales de Office (`~$*.xlsx`, etc.), Python (`__pycache__/`, `.venv/`), `.env` y archivos del SO (`Thumbs.db`, `Desktop.ini`, `.DS_Store`).
* **Versionado intencional:** `data/KPI.xlsx`, `.agents/skills/` y `powerbi/kpi_centi.SemanticModel/.pbi/editorSettings.json` se mantienen bajo control de versiones.
* **Metadatos `.platform`:** Los `logicalId` actuales (`kpi_centi.Report` y `kpi_centi.SemanticModel`) corresponden al proyecto PBIP actualizado desde el archivo en línea; no regenerarlos salvo reemplazo completo.
* **Commits y pushes:** No ejecutar `git push` sin que el usuario lo pida explícitamente.

## 4. Verificaciones útiles antes de confirmar cambios en `powerbi/`

* Validar que todos los `*.json`, `*.pbip`, `*.pbir` y `*.pbism` sigan siendo JSON válidos.
* Confirmar que no se hayan reintroducido `File.Contents` ni rutas locales (`C:\Users`, `KPI.xlsx`) en los `.tmdl`.
* Verificar con `git status --ignored` que `localSettings.json` y `cache.abf` sigan sin incluirse en commits.
