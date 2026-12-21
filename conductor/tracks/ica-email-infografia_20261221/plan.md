# Implementation Plan: Automatización de Correo Infográfico Mensual ICA (Power Automate)

**Track ID:** `ica-email-infografia_20261221`
**Spec:** [spec.md](./spec.md)
**Created:** 2026-12-21
**Status:** [~] In Progress

## Overview

Implementaremos el entregable en 4 fases iterativas: primero validaremos los datos, fórmulas DAX y estructura física del Excel (`data/KPI.xlsx`) para definir qué información cuenta la mejor historia ejecutiva (*Business Analyst + Data Storytelling*); luego diseñaremos la arquitectura del flujo semiautomático en Power Automate usando únicamente conectores estándar M365; después construiremos e iteraremos el correo HTML estilo infografía con previsualización real en Python (`impeccable` + guía Outlook); y finalmente empaquetaremos las expresiones, guía paso a paso y pruebas de escenarios límite.

## Phase 1: Análisis de Datos, Estructura Excel y Arquitectura de Contenido

Definir qué métricas e historia comunican mejor el desempeño de ICA (Salud y Seguridad) uniendo el correo manual (`referencia/correo.pdf`) con la página 3 del Power BI (`referencia/ref_kpi_ICA.jpg`), y verificar cómo leer los datos desde SharePoint/Excel sin conectores Premium.

### Tasks

- [x] Task 1.1: Inspeccionar `data/KPI.xlsx` (hojas `1. Sustentabilidad` y `4. ICA Seguridad - Salud`) y las medidas DAX de `1  Sustentabilidad.tmdl` para inventariar columnas exactas, reglas de cálculo, último mes real y presencia o ausencia de Tablas nombradas de Excel.
- [x] Task 1.2: Definir la arquitectura de contenido y *storytelling* del correo (`business-analyst` + `data-storytelling`): qué KPIs destacar (ICA Mensual, Acumulado, Meta vigente, Brecha, Reportes acumulados/mensuales, tasa por 100 trab., participación %, tendencia reciente, narrativa condicional automática, fórmula `ICA` y sección de Reflexión/Compromisos).
- [x] Task 1.3: Crear script local de lectura/cálculo en Python sobre `data/KPI.xlsx` (solo lectura) para reproducir las cifras exactas de ICA y verificar paridad 1:1 con `ref_kpi_ICA.jpg`.

### Verification

- [x] Ejecutar el script contra `data/KPI.xlsx` y comprobar que las cifras de ICA Salud e ICA Seguridad coincidan exactamente con el modelo Power BI.
- [x] Checkpoint con el usuario: aprobar la estructura de contenido y el mecanismo de lectura de Excel antes de diseñar el flujo y la maqueta HTML.

## Phase 2: Diseño del Flujo Semiautomático en Power Automate (Conectores Estándar M365)

Diseñar el flujo completo con conectores estándar (SharePoint / Excel Online Business, Approvals o correo con opciones, y Office 365 Outlook), garantizando visto bueno humano previo antes del despacho masivo.

### Tasks

- [x] Task 2.1: Diseñar el diagrama de flujo y la estrategia de lectura/filtrado dinámico del último mes cerrado + cálculo de acumulados y metas escalonadas en Power Automate (sin hardcodear meses ni metas).
- [x] Task 2.2: Definir el mecanismo de **visto bueno semiautomático** (envío de borrador HTML previo al encargado del área + aprobación con opción de comentario/reflexión editable o rechazo con notificación).
- [x] Task 2.3: Definir la gestión dinámica de destinatarios (Para / CC internos Techint y contrapartes Minera Centinela, más lista de prueba vs. producción) y manejo de errores.

### Verification

- [x] Revisar con el usuario el diagrama de flujo (Mermaid) y confirmar el comportamiento de aprobación y destinatarios.

## Phase 3: Diseño e Iteración de la Infografía HTML Compatible con Outlook

Construir y pulir iterativamente la plantilla HTML estilo infografía alineada al estilo de Power BI (`tema_techint_update.json` + `ref_kpi_ICA.jpg` + `estilo_correo.txt`) usando la skill `impeccable` y cumpliendo `conductor/code_styleguides/email-html-outlook.md`.

### Tasks

- [x] Task 3.1: Diseñar la maqueta HTML5 + CSS inline basada en `<table>` (banner Techint/Centinela, tarjetas KPI duales ICA Salud / ICA Seguridad con badges y barras HTML de meta, bloque de tendencia/comparativo mensual, análisis dinámico, fórmula normativa y bloque de Reflexión/Compromisos).
- [x] Task 3.2: Crear generador de vista previa local en Python (`data/KPI.xlsx` -> HTML renderizado) para iterar visualmente sobre datos reales.
- [x] Task 3.3: Realizar rondas de iteración y refinamiento visual con el usuario (`impeccable` + `ui-visual-validator`) ajustando jerarquía, espaciado, colores de alerta/cumplimiento y legibilidad hasta aprobación visual final.

### Verification

- [x] Verificar auditoría técnica de compatibilidad Outlook (sin `grid`, `flex`, `position`, `<svg>` ni clases CSS dependientes de `<style>`).
- [x] Validación visual en navegador (y prueba real en Outlook por parte del usuario si lo desea) hasta dar el OK al diseño.

## Phase 4: Plantilla Final Power Automate, Pruebas de Escenarios y Documentación

Adaptar el HTML aprobado a expresiones nativas de Power Automate, probar escenarios de datos extremos y dejar la guía lista para implementar paso a paso en Microsoft 365.

### Tasks

- [ ] Task 4.1: Generar la plantilla final lista para Power Automate (con placeholders/expresiones `@{...}` documentadas) y las fórmulas de cada acción (`Compose` / `Variables` / `Condition`).
- [ ] Task 4.2: Probar mediante script de validación distintos escenarios de datos (cumplimiento holgado `#38B64B`/`#8CC83C`, bajo meta `#EE1C25`, cambio de meta escalonada, mes sin reportes o `HH = 0`).
- [ ] Task 4.3: Redactar guía paso a paso de implementación y pruebas en Power Automate + verificar que `powerbi/` y `data/KPI.xlsx` no hayan sido modificados.

### Verification

- [ ] Todos los escenarios de prueba pasan sin errores HTML ni divisiones por cero.
- [ ] Confirmar `git status` limpio respecto a `powerbi/` y `data/KPI.xlsx` y validar cumplimiento de los 5 Criterios de Aceptación.

---

_Generated by Conductor. Tasks will be marked [~] in progress and [x] complete._
