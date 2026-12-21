# Definición del Producto: KPI Sustentabilidad Centinela (`kpi_centi`)

## Descripción

Plataforma de reportería ejecutiva y automatización comunicacional de KPIs de Sustentabilidad/HSE (**Dotación**, **Siniestralidad**, **ICA**, **RECCS**, **Protocolos MINSAL** y **ESO**) para el contrato **Techint – Minera Centinela**, combinando Power BI conectado a SharePoint y flujos semiautomáticos en Power Automate.

## Problema que resuelve

Elimina el armado manual de reportes y correos mensuales (propensos a errores de cálculo, gráficos estáticos pegados como imagen y formato plano), entregando indicadores normativos confiables en Power BI y comunicaciones ejecutivas en HTML estilo infografía con aprobación humana previa antes del envío masivo.

## Usuarios principales

- **Área de Prevención de Riesgos / MASS (HSE) de Techint:** mantiene el Excel maestro en SharePoint, valida las cifras y da el visto bueno previo al envío de los correos.
- **Gerencia de Proyecto Techint:** consume el tablero ejecutivo y los reportes mensuales de avance y compromisos.
- **Contrapartes y administradores de Minera Centinela:** reciben los reportes mensuales formales (por ejemplo, estatus de Reportabilidad Preventiva / ICA acorde al Comité RECSS).

## Estado actual y metas clave

1. **Tablero Power BI (completado al 100%):** Proyecto `.pbip` dinámico conectado al Excel oficial en SharePoint (`Web.Contents`), con 6 bloques HSE bajo criterio *Storytelling with Data* y legislación chilena (DS N.° 44 / base `1.000.000` HH).
2. **Automatización de comunicaciones mensuales:** Construir flujos semiautomáticos en Power Automate con aprobación previa del encargado del área antes del envío masivo.
3. **Calidad visual y consistencia:** Elevar los correos informativos a un formato **HTML estilo infografía** alineado visualmente al tablero Power BI y a la identidad Techint, manteniendo cero metas o cifras fijas hardcodeadas.
