# Guía de Estilo: Scripts Python Locales (`data/KPI.xlsx`)

> Complementa la skill `.agents/skills/python-pro/SKILL.md` y las reglas de [AGENTS.md](../../AGENTS.md).

## 1. Acceso a datos

* Leer únicamente la copia local `data/KPI.xlsx` en modo solo lectura (`openpyxl` con `data_only=True, read_only=True` o `pandas.read_excel`).
* **Nunca modificar `data/KPI.xlsx`** desde scripts de consulta, cálculo o validación salvo instrucción explícita del usuario.
* **Nunca intentar conectarse a SharePoint** ni modificar los archivos `.tmdl` de `powerbi/` para cambiar la fuente en línea.

## 2. Convenciones de código

* Usar Python 3.12+ con tipado explícito (`type hints`) y funciones pequeñas de responsabilidad única.
* Centralizar rutas y nombres de hojas (`1. Sustentabilidad`, `3. Siniestralidad`, `4. ICA Seguridad - Salud`, `5. RECCS`, `6. Protocolos Minsal`) como constantes al inicio del script.
* Replicar exactamente las fórmulas normativas documentadas en [guia_ETL.md](../../guia_ETL.md) (por ejemplo, `ICA = (Reportes * 1_000_000) / HH`) evitando divisiones por cero (`None` / `0` en `HH`).
* Guardar scripts temporales o pruebas exploratorias en el directorio scratch cuando no formen parte de entregables versionados del repositorio.
