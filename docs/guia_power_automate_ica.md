# Guía de Implementación en Power Automate — Reporte Mensual ICA

> **Track:** `ica-email-infografia_20261221`  
> **Licenciamiento:** 100% conectores **Estándar** de Microsoft 365 (sin conectores Premium).

---

## 1. Artefactos de este entregable

| Archivo | Para qué sirve |
|---|---|
| [office_script_ica.ts](../power_automate/office_script_ica.ts) | Script de Office que lee `1. Sustentabilidad` y `4. ICA Seguridad - Salud` directamente de SharePoint sin requerir Tablas Excel, calcula todas las métricas ICA y devuelve un JSON listo al flujo. |
| [correo_ica_power_automate.html](../templates/correo_ica_power_automate.html) | Plantilla HTML estilo infografía con las expresiones exactas `@{outputs('Ejecutar_script')?['result']?['...']}` lista para pegar en **Vista de código (`</>`)** en Power Automate. |
| [correo_ica_infografia.html](../templates/correo_ica_infografia.html) | Plantilla base legible para iteraciones locales con [preview_correo_ica.py](../scripts/preview_correo_ica.py). |

---

## 2. Preparación previa en Microsoft 365 (única vez)

### 2.1 Guardar el Office Script
1. Abre en el navegador el Excel oficial en SharePoint: `260601 - KPI Sustentabilidad Centinela 1.xlsx` (o cualquier libro de trabajo en tu cuenta M365).
2. Ve a la pestaña **Automatizar (Automate)** → **Nuevo script (New Script)**.
3. Pega el contenido completo de [office_script_ica.ts](../power_automate/office_script_ica.ts) y guárdalo con el nombre **`Extraer_ICA_Correo`**.

### 2.2 Crear lista de SharePoint `Config_Destinatarios_ICA`
En el sitio SharePoint `P__CL_CENTINELA-MASS`, crea una lista llamada **`Config_Destinatarios_ICA`** con estas columnas:

| Columna | Tipo | Valores / Uso |
|---|---|---|
| `Title` | Texto | Nombre completo (ej. `Eduardo González`) |
| `Correo` | Texto | Correo electrónico corporativo |
| `Tipo` | Elección | `Para` · `CC` · `Aprobador` · `Prueba` |
| `Organizacion` | Elección | `Techint` · `Centinela` |
| `Activo` | Sí/No | `Sí` para incluir en el envío |

> **Carga inicial sugerida (referencia de [correo.pdf](../referencia/correo.pdf)):**
> - **Aprobador:** `egonzalezahumada@techint.com`
> - **Para:** `onavas@techint.com`, `hferrari@techint.com`, `rolando.chay@techint.com`, `mcavalli@techint.com`, `mpinto@techint.com`
> - **CC (Techint):** `nmesamontalvan@techint.com`, `yesenia.arancibia@techint.com`, `carojo@techint.com`, `miguelgomez@techint.com`, `giovanni.carrillo@techint.com`
> - **CC (Minera Centinela):** `cmirandas@mineracentinela.cl`, `hordenes@mineracentinela.cl`, `khernandez@mineracentinela.cl`, `rbruna@mineracentinela.cl`, `harriagada@mineracentinela.cl`, `jvalenzuela@mineracentinela.cl`, `eayca@mineracentinela.cl`
> - **Prueba:** tu correo personal corporativo (ej. `luis.saez@techint.com`)

---

## 3. Construcción del flujo en Power Automate paso a paso

Crea un **Flujo de nube instantáneo** (o **Programado** mensual, ej. día 2 de cada mes a las 09:00) llamado **`KPI Centinela - Envío Semiautomático ICA`**.

### Paso 1: Disparador (Trigger)
Si usas **Desencadenar manualmente un flujo**, agrega 2 entradas opcionales:
- `ModoPrueba` (Sí/No — dejar en **Sí** durante las pruebas).
- `ReflexionInicial` (Texto — opcional, por si quieres precargar una nota antes del visto bueno).

### Paso 2: `Scope_Principal` (Manejo de errores)
Agrega un control **Ámbito (Scope)** llamado `Scope_Principal` y dentro coloca los pasos 3 a 10:

### Paso 3: Leer KPIs con `Ejecutar_script`
- Acción: **Excel Online (Business) → Ejecutar script (`Run script`)**
- **Importante:** renombra la acción exactamente a **`Ejecutar_script`** (así coinciden todas las expresiones de [correo_ica_power_automate.html](../templates/correo_ica_power_automate.html) sin editarlas).
- Parámetros:
  - **Ubicación:** Sitio SharePoint `P__CL_CENTINELA-MASS`
  - **Biblioteca de documentos:** `Documentos compartidos`
  - **Archivo:** `MASS/1. Gestión Centinela/Gestión 2026/06. Reportabilidad/1. Reporte Mensual/260601 - KPI Sustentabilidad Centinela 1.xlsx`
  - **Script:** `Extraer_ICA_Correo`

### Paso 4: Validar que existan datos reales (`Condition`)
- Condición: `@{outputs('Ejecutar_script')?['result']?['valido']}` **es igual a** `true`
- Si es **No**: enviar correo de alerta interno al administrador con `@{outputs('Ejecutar_script')?['result']?['error_mensaje']}` y usar acción **Finalizar (Terminate)** como *Failed*.

### Paso 5: `Compose_Reflexion_Inicial` (para la Vista Previa)
- Acción: **Operaciones de datos → Redactar (Compose)** llamada `Compose_Reflexion_Inicial`.
- Por defecto pon vacío (`""`), o si usas entrada manual `ReflexionInicial`, usa la misma fórmula del Paso 8 sustituyendo el origen por `triggerBody()?['text']`.

### Paso 6: Enviar Vista Previa Real al Aprobador
- Acción: **Office 365 Outlook → Enviar un correo electrónico (V2)**
- **Para:** correo del aprobador (`egonzalezahumada@techint.com` o tu correo si `ModoPrueba` es `Sí`)
- **Asunto:** `[VISTA PREVIA · VISTO BUENO] Reporte Estatus de Reportabilidad Preventiva (@{outputs('Ejecutar_script')?['result']?['mes_nombre_largo']})`
- **Cuerpo:** haz clic en **`</>` (Vista de código)**, pega todo [correo_ica_power_automate.html](../templates/correo_ica_power_automate.html) y en el único lugar donde dice `@{outputs('Compose_Reflexion')}` déjalo vacío en la vista previa (o apunta a `Compose_Reflexion_Inicial`).

### Paso 7: Solicitar Visto Bueno (`Approvals`)
- Acción: **Aprobaciones → Iniciar y esperar una aprobación (`Start and wait for an approval`)**
- Renombra la acción exactamente a **`Iniciar_y_esperar_una_aprobacion`**.
- **Tipo:** `Approve/Reject - First to respond`
- **Título:** `Visto bueno envío Reporte ICA — @{outputs('Ejecutar_script')?['result']?['mes_abr']}`
- **Asignado a:** correo del aprobador (o tu correo durante pruebas)
- **Detalles:**
  ```text
  Se envió a tu bandeja la vista previa HTML del Reporte ICA (@{outputs('Ejecutar_script')?['result']?['mes_nombre_largo']}).
  • ICA Salud Acum.: @{outputs('Ejecutar_script')?['result']?['sal_acum']} (Meta: @{outputs('Ejecutar_script')?['result']?['sal_meta']})
  • ICA Seguridad Acum.: @{outputs('Ejecutar_script')?['result']?['seg_acum']} (Meta: @{outputs('Ejecutar_script')?['result']?['seg_meta']})

  Si apruebas, el correo se despachará a la lista configurada.
  (Opcional) Escribe en Comentarios el texto para incluir en "Reflexión y Líneas de Acción"; déjalo vacío si no aplica.
  ```
- *(Recomendado en Configuración de la acción → Tiempo de espera / Timeout: `P7D`.)*

### Paso 8: Evaluar respuesta (`Condition`)
- Condición: `@{outputs('Iniciar_y_esperar_una_aprobacion')?['body/outcome']}` **es igual a** `Approve`
- Si es **No**: enviar correo al solicitante indicando que el envío masivo fue cancelado/rechazado (`@{outputs('Iniciar_y_esperar_una_aprobacion')?['body/responses']?[0]?['comments']}`).
- Si es **Sí**, continuar al Paso 9:

### Paso 9: `Compose_Reflexion` (Bloque opcional si escribió comentarios)
- Acción: **Operaciones de datos → Redactar (Compose)** llamada exactamente **`Compose_Reflexion`**.
- Expresión (pegar en la pestaña *Expresión*):
```text
if(
  empty(trim(coalesce(outputs('Iniciar_y_esperar_una_aprobacion')?['body/responses']?[0]?['comments'], ''))),
  '',
  concat(
    '<tr><td style="padding: 14px 28px; background-color: #F6FAEE; border-top: 1px solid #D9E8BC;"><div style="font-family: Arial, Calibri, sans-serif; font-size: 11px; font-weight: bold; color: #3E6B12; text-transform: uppercase; letter-spacing: 0.4px; margin-bottom: 5px;">Reflexi&oacute;n y L&iacute;neas de Acci&oacute;n del Per&iacute;odo</div><div style="font-family: Arial, Calibri, sans-serif; font-size: 12px; line-height: 1.55; color: #1E293B;">',
    replace(replace(replace(trim(outputs('Iniciar_y_esperar_una_aprobacion')?['body/responses']?[0]?['comments']), '&', '&amp;'), '<', '&lt;'), decodeUriComponent('%0A'), '<br />'),
    '</div></td></tr>'
  )
)
```

### Paso 10: Destinatarios y Envío Masivo Final
1. **SharePoint → Obtener elementos (`Get items`)** sobre `Config_Destinatarios_ICA` con **Consulta de filtro (Filter Query)**: `Activo eq 1`.
2. **Condición `ModoPrueba`:**
   - **Si `ModoPrueba = true`:** filtrar `Tipo eq 'Prueba'` → `Select` (`Correo`) → `join(..., ';')` en `Para`, `CC` vacío, y enviar con asunto:
     `[PRUEBA] Reporte Estatus de Reportabilidad Preventiva (@{outputs('Ejecutar_script')?['result']?['mes_nombre_largo']})`
   - **Si `ModoPrueba = false`:** filtrar `Tipo eq 'Para'` para `To` y `Tipo eq 'CC'` para `CC` (unidos con `;`), y enviar con asunto:
     `Reporte Estatus de Reportabilidad Preventiva (@{outputs('Ejecutar_script')?['result']?['mes_nombre_largo']})`
3. En **Office 365 Outlook → Enviar un correo electrónico (V2)**, activa **`</>` (Vista de código)** y pega el contenido íntegro de [correo_ica_power_automate.html](../templates/correo_ica_power_automate.html).

### Paso 11: `Scope_Error` (Fuera de `Scope_Principal`)
- Agrega otro **Ámbito** llamado `Scope_Error`.
- Haz clic en `...` → **Configurar ejecución posterior (`Configure run after`)** → marca **`ha tenido errores`** y **`se ha agotado el tiempo de espera`** respecto a `Scope_Principal`.
- Dentro, envía una alerta interna al administrador HSE con el enlace de la ejecución fallida.

---

## 4. Checklist de validación antes de pasar a producción

1. Ejecutar la primera corrida con **`ModoPrueba = Sí`** y aprobador apuntando a tu propio correo.
2. Verificar en tu bandeja (Outlook web y Outlook escritorio) que el logo Techint, las barras HTML, las cifras de `NOV-26` y la tabla de 6 meses se renderizan alineadas.
3. Probar una corrida aprobando **sin comentarios** (no debe aparecer la caja verde de Reflexión) y otra **con comentarios** multilínea (debe aparecer limpia con `<br />`).
4. Recién validado lo anterior, cambiar el aprobador al encargado del área y ejecutar con `ModoPrueba = No`.
