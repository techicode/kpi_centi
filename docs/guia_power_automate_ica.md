# Guía de Implementación en Power Automate — Reporte Mensual ICA

> **Track:** `ica-email-infografia_20261221`  
> **Licenciamiento:** 100% conectores **Estándar** de Microsoft 365 (sin conectores Premium).

---

## 1. Artefactos de este entregable

| Archivo | Para qué sirve |
|---|---|
| [kpi_centi_ica_email_flow_v2.zip](../power_automate/kpi_centi_ica_email_flow_v2.zip) | **Paquete v2 recomendado (logo inline vía HTTP Graph):** basado en el flujo v1 probado, reemplaza `SendEmailV2` en los correos infográficos por **Office 365 Outlook → Enviar una solicitud HTTP** (`POST /v1.0/me/messages` + `/send`) con `isInline: true` y `cid:techint_logo` para que el logo Techint renderice en New Outlook / OWA sin aparecer como adjunto. |
| [kpi_centi_ica_email_flow.zip](../power_automate/kpi_centi_ica_email_flow.zip) | **Paquete v1 sincronizado:** refleja exactamente el flujo funcional probado (lista SharePoint `18e367e7-39fe-4835-9d6d-96c001f69511`, `shared_excelonlinebusiness_1`, `Retraso` de 1 min, `DeleteFile` con reintentos exponenciales y `SendEmailV2`). |
| [office_script_ica.ts](../power_automate/office_script_ica.ts) | Script de Office que lee `1. Sustentabilidad` y `4. ICA Seguridad - Salud` directamente de SharePoint sin requerir Tablas Excel, calcula todas las métricas ICA y devuelve el JSON listo al flujo. |
| [correo_ica_power_automate_v2.html](../templates/correo_ica_power_automate_v2.html) | Plantilla HTML v2 con `src="cid:techint_logo"` incrustada en `v2`. |
| [correo_ica_power_automate.html](../templates/correo_ica_power_automate.html) | Plantilla HTML v1 con `data:image/jpeg;base64,...` incrustada en `v1`. |
| [correo_ica_infografia.html](../templates/correo_ica_infografia.html) | Plantilla base legible para iteraciones locales con [preview_correo_ica.py](../scripts/preview_correo_ica.py). |

---

## 2. Preparación previa en Microsoft 365 (única vez)

### 2.1 Guardar el Office Script
1. Abre en el navegador el Excel oficial en SharePoint: `260601 - KPI Sustentabilidad Centinela 1.xlsx`.
2. Ve a la pestaña **Automatizar (Automate)** → **Nuevo script (New Script)**.
3. Pega el contenido completo de [office_script_ica.ts](../power_automate/office_script_ica.ts) y guárdalo con el nombre **`Extraer_ICA_Correo`**.

### 2.2 Crear lista de SharePoint `Config_Destinatarios_ICA`
En tu sitio SharePoint (ajusta la URL si usas `P__CL_CENTINELA` o `P__CL_CENTINELA-MASS`), crea una lista llamada **`Config_Destinatarios_ICA`** con estas columnas:

| Columna | Tipo | Valores / Uso |
|---|---|---|
| `Title` | Texto | Nombre completo (ej. `Eduardo González`) |
| `Correo` | Texto | Correo electrónico corporativo |
| `Rol` | Elección | `Para` · `CC` · `Aprobador` · `Prueba` *(no usar `Tipo` porque SharePoint en español lo reserva)* |
| `Organizacion` | Elección | `Techint` · `Centinela` |
| `Activo` | Sí/No | `Sí` para incluir en el envío |

> **Carga inicial sugerida (referencia de [correo.pdf](../referencia/correo.pdf)):**
> - **Aprobador:** `egonzalezahumada@techint.com`
> - **Para:** `onavas@techint.com`, `hferrari@techint.com`, `rolando.chay@techint.com`, `mcavalli@techint.com`, `mpinto@techint.com`
> - **CC (Techint):** `nmesamontalvan@techint.com`, `yesenia.arancibia@techint.com`, `carojo@techint.com`, `miguelgomez@techint.com`, `giovanni.carrillo@techint.com`
> - **CC (Minera Centinela):** `cmirandas@mineracentinela.cl`, `hordenes@mineracentinela.cl`, `khernandez@mineracentinela.cl`, `rbruna@mineracentinela.cl`, `harriagada@mineracentinela.cl`, `jvalenzuela@mineracentinela.cl`, `eayca@mineracentinela.cl`
> - **Prueba:** tu correo personal corporativo (ej. `luis.saez@techint.com`)

---

## 3. Importar el paquete `.zip` en Power Automate (heredado)

1. Entra a **Power Automate** → **Mis flujos** → **Importar** → **Importar paquete (heredado)**.
2. Sube [kpi_centi_ica_email_flow_v2.zip](../power_automate/kpi_centi_ica_email_flow_v2.zip) (para probar el logo Techint inline vía HTTP Graph) o [kpi_centi_ica_email_flow.zip](../power_automate/kpi_centi_ica_email_flow.zip) (versión v1 con `SendEmailV2`).
3. En **Recursos relacionados**, asigna tus 5 conexiones existentes:
   - `SharePoint` → tu cuenta (`luis.saez@techint.com`)
   - `Aprobaciones estándar` → conexión estándar de aprobaciones
   - `Office 365 Outlook` → tu cuenta (`luis.saez@techint.com`)
   - `OneDrive para la Empresa` → tu cuenta (`luis.saez@techint.com`)
   - `Excel Online (Business)` → tu cuenta (`luis.saez@techint.com`)
4. Haz clic en **Importar** y abre el flujo importado (`KPI_Centinela_Reporte_ICA_v1`).
5. **Ajustes tras importar (al no tener permiso de escritura en el Excel de SharePoint):**
   - El flujo lee el Excel en modo solo lectura (`Obtener_archivo_KPI_SharePoint`), crea una copia temporal en tu OneDrive (`/Temp_KPI_ICA`), ejecuta el script desde `/Documents/Scripts de Office/Extraer_ICA_Correo.osts` y borra la copia temporal.
   - En `Obtener_Destinatarios`: confirma el **Sitio de SharePoint** donde creaste `Config_Destinatarios_ICA`.
   - En `Ejecutar_script`: si aparece aviso en la tarjeta por ID de biblioteca OneDrive, selecciona en los desplegables:
     - **Ubicación de libro:** `OneDrive for Business` · **Biblioteca:** `Documentos` · **Libro:** contenido dinámico `Id` de `Crear_copia_temp_OneDrive`
     - **Ubicación del script:** `OneDrive for Business` · **Biblioteca:** `Documentos` · **Script:** `/Documents/Scripts de Office/Extraer_ICA_Correo.osts`

*(Si prefieres armarlo o revisarlo acción por acción manualmente, abajo queda el detalle completo de los pasos incluidos en el `.zip`.)*

---

## 4. Referencia paso a paso de la lógica interna del flujo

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
- Condición: `@{outputs('Ejecutar_script')?['body/result']?['valido']}` **es igual a** `true`
- Si es **No**: terminar el flujo como *Failed* con `@{outputs('Ejecutar_script')?['body/result']?['error_mensaje']}`.

### Paso 5: `Compose_Reflexion_Inicial` (para la Vista Previa)
- Acción: **Operaciones de datos → Redactar (Compose)** llamada `Compose_Reflexion_Inicial`.
- Toma opcionalmente `triggerBody()?['text']` y, si no está vacío, genera el bloque verde de Reflexión; si está vacío, devuelve `''`.

### Paso 6: Enviar Vista Previa Real al Aprobador
- Acción: **Office 365 Outlook → Enviar un correo electrónico (V2)**
- **Para:** correo del aprobador (`Dest_Aprobador`, o `Dest_Prueba` si `ModoPrueba` es `Sí`)
- **Asunto:** `[VISTA PREVIA · VISTO BUENO] Reportabilidad Preventiva ICA (@{outputs('Ejecutar_script')?['body/result']?['mes_nombre_largo']})`
- **Cuerpo:** `@outputs('Compose_HTML_Preview')`.

### Paso 7: Solicitar Visto Bueno (`Approvals`)
- Acción: **Aprobaciones → Iniciar y esperar una aprobación (`Start and wait for an approval`)**
- Renombra la acción exactamente a **`Iniciar_y_esperar_una_aprobacion`**.
- **Tipo:** `Approve/Reject - First to respond` (`Basic`)
- **Título:** `Visto bueno envio Reporte ICA - @{outputs('Ejecutar_script')?['body/result']?['mes_abr']}`
- **Asignado a:** `Dest_Aprobador` (o `Dest_Prueba` si `ModoPrueba` es `Sí`)
- *(Configuración recomendada: Tiempo de espera `P7D`.)*

### Paso 8: Evaluar respuesta (`Condition`)
- Condición: `@{outputs('Iniciar_y_esperar_una_aprobacion')?['body/outcome']}` **es igual a** `Approve`
- Si es **No**: notifica internamente el rechazo con `@{outputs('Iniciar_y_esperar_una_aprobacion')?['body/responses']?[0]?['comments']}` y no envía el correo masivo.

### Paso 9: `Compose_Reflexion` (Bloque opcional si escribió comentarios)
- Si el aprobador escribió comentarios al aprobar, inserta la tarjeta verde **"Reflexión y Líneas de Acción del Período"**; si lo dejó vacío, conserva `Compose_Reflexion_Inicial` (o vacío si tampoco hubo texto inicial).

### Paso 10: Destinatarios y Envío Masivo Final
1. **SharePoint → Obtener elementos (`Get items`)** sobre `Config_Destinatarios_ICA` con **Consulta de filtro (Filter Query)**: `Activo eq 1`.
2. **Resolver destinatarios:** `Filter array` por `item()?['Rol/Value']` (`Para`, `CC`, `Aprobador`, `Prueba`) → `Select` (`toLower(trim(item()?['Correo']))`) → `join(union(...), ';')`.
3. **Condición `ModoPrueba`:**
   - **Si `ModoPrueba = true`:** envía solo a `Dest_Prueba` con prefijo `[PRUEBA]` en el asunto.
   - **Si `ModoPrueba = false`:** envía a `Dest_Para` con copia `Dest_CC`.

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
