# Arquitectura del Flujo Semiautomático en Power Automate (ICA)

> **Track:** `ica-email-infografia_20261221` (Fase 2 — Tasks 2.1, 2.2 y 2.3)  
> **Restricción cumplida:** 100% conectores **Estándar** de Microsoft 365 (sin conectores Premium ni HTTP).

---

## 1. Diagrama de Flujo (Mermaid)

```mermaid
flowchart TD
    A["Disparador: Manual o Programado Mensual<br/>(Inputs opcionales: ModoPrueba, ReflexionInicial)"] --> B["Scope_Principal"]
    B --> C["Excel Online (Business): Ejecutar script (Office Script)<br/>Lee 1. Sustentabilidad y 4. ICA Seguridad - Salud"]
    C --> D{"Validar datos<br/>HH_Mensual > 0 y mes valido?"}
    D -- "No" --> ERR["Notificar error al administrador HSE<br/>(Fin sin envio)"]
    D -- "Si" --> E["Compose: Armar HTML Infografia Base<br/>(Tarjetas Salud/Seguridad + Serie 6M + Analisis)"]
    E --> F["Office 365 Outlook: Enviar Vista Previa<br/>al Encargado HSE (Asunto: VISTA PREVIA)"]
    F --> G["Approvals: Iniciar y esperar aprobacion<br/>(First to respond, timeout 7 dias)"]
    G --> H{"Resultado == Approve?"}
    H -- "No / Timeout" --> R["Office 365 Outlook: Notificar rechazo/expiracion<br/>(No se envia correo masivo)"]
    H -- "Si" --> I{"Comentarios de aprobacion<br/>no vacios?"}
    I -- "Si" --> J["Insertar bloque HTML:<br/>Reflexion y Lineas de Accion"]
    I -- "No" --> K["Omitir bloque opcional<br/>(HTML limpio)"]
    J --> L{"ModoPrueba == true?"}
    K --> L
    L -- "Si" --> M["Destinatarios = Solo correo prueba<br/>Asunto: [PRUEBA] Reporte Estatus..."]
    L -- "No" --> N["SharePoint: Get items (Config_Destinatarios_ICA)<br/>Filtrar Activo eq true -> armar To y CC"]
    M --> O["Office 365 Outlook: Enviar correo masivo (V2)<br/>Cuerpo: HTML Infografia Final"]
    N --> O
    O --> P["Registrar envio en historial / Notificar confirmacion"]
```

---

## 2. Detalle por Bloque del Flujo (Conectores Estándar M365)

### 2.1 Lectura dinámica y cálculo (`Task 2.1`)
- **Conector:** `Excel Online (Business)` → **`Ejecutar script` (`Run script`)** *(Estándar M365)*.
- **Archivo:** SharePoint `P__CL_CENTINELA-MASS` → `260601 - KPI Sustentabilidad Centinela 1.xlsx`.
- **Ventaja:** Lee directamente las hojas `1. Sustentabilidad` y `4. ICA Seguridad - Salud` por rango sin modificar el archivo ni exigir Tablas Excel (`ListObject`), y sin romper encabezados dobles.
- **Salida JSON del Office Script hacia Power Automate:**
  - `periodo`: `mes_abr` (`NOV-26`), `mes_nombre_largo` (`noviembre de 2026`), `dotacion_mes`, `hh_mensual`, `hh_acumulado`, `reportes_totales_mes`, `reportes_totales_acum`.
  - `ica_salud` e `ica_seguridad`: `ica_acumulado`, `ica_mensual`, `mom_diff`, `meta_vigente`, `brecha`, `brecha_pct`, `cumple_acumulado`, `cumple_mensual`, `reportes_acumulados`, `reportes_mes`, `promedio_mensual_reportes`, `reportes_por_100_trab`, `participacion_ica_pct`, `barra_pct` (calculado para barra HTML), `analisis_texto` (generado según reglas condicionales de cumplimiento).
  - `serie_6m_html_filas`: filas prearmadas/datos de los últimos 6 meses (`JUN-26`..`NOV-26`) para renderizar el bloque visual comparativo de tendencia sin bucles complejos en Power Automate.

### 2.2 Mecanismo de Visto Bueno Semiautomático (`Task 2.2`)
Dado que las tarjetas nativas de `Approvals` solo soportan Markdown (no HTML rico estilo infografía), el flujo usa un patrón de **2 pasos coordinados**:
1. **Envío de Vista Previa Real:** `Office 365 Outlook → Enviar un correo electrónico (V2)` dirigido al Encargado del Área (ej. Project HSE Manager) con el **HTML exacto de la infografía** y asunto `[VISTA PREVIA · VISTO BUENO] Reporte Estatus de Reportabilidad Preventiva (@{outputs('Script')?['periodo']?['mes_nombre_largo']})`. Así valida cómo se ve exactamente en Outlook.
2. **Aprobación con Reflexión Opcional:** `Approvals → Iniciar y esperar una aprobación` (`Approve/Reject - First to respond`, timeout `P7D`):
   - Si **Aprueba**: el campo **`Comentarios`** del aprobador alimenta opcionalmente el bloque **"Reflexión y Líneas de Acción"** (si queda vacío, la plantilla reemplaza el marcador por `""` y no deja huecos).
   - Si **Rechaza** o **Expira**: el flujo se detiene de forma segura y envía un correo interno informando el motivo/estado sin despachar nada a los destinatarios finales.

### 2.3 Gestión de Destinatarios y Modo Seguro (`Task 2.3`)
- **Lista de SharePoint `Config_Destinatarios_ICA` (Conector SharePoint Estándar):**
  - Columnas sugeridas: `Title` (Nombre), `Correo` (Texto), `Rol` (Elección: `Para` | `CC` | `Aprobador` | `Prueba` — evitando `Tipo` por ser nombre reservado en SharePoint español), `Organizacion` (`Techint` | `Centinela`), `Activo` (`Sí/No`).
  - Se arma `Dest_Para`, `Dest_CC`, `Dest_Aprobador` y `Dest_Prueba` filtrando `item()?['Rol/Value']` y concatenando con `;` mediante `Filter array` + `Select` + `join(union(...), ';')`, permitiendo actualizar destinatarios sin tocar jamás el flujo.
  - Lista inicial de referencia tomada de [referencia/correo.pdf](../../../referencia/correo.pdf) (verificada como lista sugerida configurable en SharePoint).
- **Bandera `ModoPrueba` (`true` / `false`):**
  - Cuando `ModoPrueba = true`, el despacho final **solo** se envía a los correos marcados como `Prueba` y agrega `[PRUEBA] ` al asunto, evitando envíos accidentales a Minera Centinela durante iteraciones.
- **Manejo de errores (`Scope_Error`):**
  - `Configure run after` (`has failed`, `has timed out`) sobre `Scope_Principal` para alertar de inmediato si el Excel estuviera bloqueado, movido o con datos faltantes.
