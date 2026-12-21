# Flujo de Trabajo (`workflow.md`)

## Política de pruebas y validación (TDD Flexible)

- **Lógica de datos y cálculos (Python / Power Automate):** Validar siempre cualquier transformación, agregación o regla de negocio contra los datos reales de [data/KPI.xlsx](../data/KPI.xlsx) mediante scripts reproducibles antes de implementar expresiones en Power Automate.
- **Plantillas HTML de correo:** Probar visualmente las plantillas con datos reales extraídos de `data/KPI.xlsx` en navegador y revisar compatibilidad con Outlook (tablas anidadas, estilos inline, anchos fijos/máximos, ausencia de CSS no soportado).
- **Integridad de Power BI:** No modificar `powerbi/` salvo requerimiento explícito. Si alguna vez se edita, verificar sintaxis JSON/PBIP/PBIR y confirmar que las conexiones `Web.Contents(...)` a SharePoint sigan intactas.

## Estrategia de commits

- **Conventional Commits en español:**
  - `feat:` nueva funcionalidad o automatización (por ejemplo, `feat: diseñar plantilla html infografia para reporte ICA`)
  - `fix:` corrección de cálculos, formato o flujo
  - `docs:` documentación, Conductor o guías
  - `chore:` mantenimiento, `.gitignore`, configuración
- **Push explícito:** No ejecutar `git push` sin solicitud expresa del usuario.

## Revisión y puntos de verificación

- **Revisión obligatoria en cambios no triviales:** Validar diseño visual de correos (infografía HTML), fórmulas de KPIs y lógica de aprobación antes de pasar a producción en Power Automate.
- **Checkpoints manuales por fase:** Al cierre de cada fase de un track (y en cada iteración visual del correo HTML) se presenta el avance al usuario para validación y ajustes iterativos.

## Ciclo de vida de tareas en Conductor

1. `[ ]` Pendiente
2. `[~]` En progreso
3. `[x]` Completada (solo tras pasar la verificación de la tarea/fase)
