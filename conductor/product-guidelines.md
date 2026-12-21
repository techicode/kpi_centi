# Lineamientos del Producto

## Voz y tono

- **Profesional, ejecutivo y orientado a datos:** Español corporativo Techint / minería en Chile, directo, claro y sin relleno.
- **Fidelidad normativa y terminológica (ver [guia_ETL.md](../guia_ETL.md)):**
  - Usar siempre **CTP** (*Con Tiempo Perdido*) y **STP** (*Sin Tiempo Perdido*), nunca "con licencia" / "sin licencia".
  - Dejar explícito el sentido de cada indicador (por ejemplo, en **ICA** mayor es mejor; en **IF/IG** menor es mejor) y las brechas frente a meta vigente.
  - Todo análisis o texto automático debe contextualizar si el resultado mensual y acumulado cumplen o no con la meta vigente sin alterar las reglas del área.

## Principios de diseño

1. **Consistencia visual Techint y alineación con el tablero Power BI:**
   - Replicar la estética limpia de tarjetas, jerarquía tipográfica y semáforos de [referencia/ref_kpi_ICA.jpg](../referencia/ref_kpi_ICA.jpg) y [tema_techint_update.json](../tema_techint_update.json).
   - Paleta base del proyecto:
     - Azul marino oscuro (encabezados / títulos / activo): `#0A2B43` y `#1C2C5C`
     - Azul acento corporativo: `#2166AC`
     - Verde cumplimiento / marca Techint: `#38B64B` (semáforo Power BI), `#5C945C` (serie tema) y `#8CC83C` (verde institucional de [referencia/estilo_correo.txt](../referencia/estilo_correo.txt))
     - Neutros y fondos: `#F1F3F6` / `#F5F5F5` (lienzo), `#FFFFFF` (tarjetas), `#F8F9FA` (bloques destacados), `#949599` / `#B4BAC9` (etiquetas secundarias)
     - Alerta / incumplimiento: `#EE1C25`
2. **Cero valores fijos (hardcodeados):** Metas, fechas de corte, brechas y resultados deben venir dinámicamente de la fuente de datos (`KPI.xlsx` en SharePoint), nunca escritos a mano en plantillas o medidas.
3. **Claridad tipo *Storytelling with Data*:** Priorizar el número protagonista, su comparación contra meta (`Brecha`) y la tendencia/contexto accionable, eliminando ruido visual.
4. **Control humano en comunicaciones externas (Human-in-the-loop):** Todo envío masivo hacia gerencia y cliente (Minera Centinela) requiere aprobación/visto bueno explícito del encargado del área antes de despacharse.
