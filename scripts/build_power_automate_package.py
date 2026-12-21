"""Genera el paquete importable (.zip heredado) para Microsoft Power Automate.

Construye la estructura estándar:
- manifest.json
- Microsoft.Flow/flows/manifest.json
- Microsoft.Flow/flows/<flow_guid>/apisMap.json
- Microsoft.Flow/flows/<flow_guid>/connectionsMap.json
- Microsoft.Flow/flows/<flow_guid>/definition.json

Incluye lectura de solo lectura desde SharePoint -> copia temporal en OneDrive for Business
-> ejecucion de Office Script V2 (/Documents/Scripts de Office/Extraer_ICA_Correo.osts)
-> limpieza automatica del temporal en OneDrive.
"""

from __future__ import annotations

import json
import zipfile
from pathlib import Path
from typing import Any

from build_power_automate_template import POWER_AUTOMATE_TEMPLATE, build_power_automate_html

PACKAGE_DIR = Path("power_automate/kpi_centi_ica_email_flow")
PACKAGE_ZIP = Path("power_automate/kpi_centi_ica_email_flow.zip")

FLOW_GUID = "7c4e91a2-3b8d-4f10-9e62-8a1d5c3e7b20"
PACKAGE_TELEMETRY_ID = "a92b41d0-6f3e-4c88-8b15-1d9e2c7a4f01"

API_SHAREPOINT_GUID = "3009ee6a-aa10-4165-8f10-ff115acc8344"
CONN_SHAREPOINT_GUID = "04d31469-baf2-47c0-87e7-453f47ee7f93"

API_APPROVALS_GUID = "a6d72a4b-93d9-4c54-9af1-2a125b1c196e"
CONN_APPROVALS_GUID = "8ee2d398-0bf1-48af-af3c-654a0c74c29a"

API_OFFICE365_GUID = "51ee8fc7-6f8e-4e1a-9d2c-3d8c77a76c26"
CONN_OFFICE365_GUID = "381f4cc5-69ae-4337-888c-acd754e1dd0e"

API_ONEDRIVE_GUID = "873f7579-b9cd-4004-a26c-b343a79dc085"
CONN_ONEDRIVE_GUID = "20943b80-a7e6-461e-9d8d-2d0fb868fff2"

API_EXCEL_GUID = "c4b18a20-7d3e-4c91-a210-6f4b8e9c1d30"
CONN_EXCEL_GUID = "d8f29b31-8e4f-4d02-b321-7a5c9f0d2e41"

SHAREPOINT_CONFIG_SITE = "https://techintingenieria.sharepoint.com/sites/P__CL_CENTINELA"
SHAREPOINT_EXCEL_SITE = "https://techintingenieria.sharepoint.com/sites/P__CL_CENTINELA-MASS"
SHAREPOINT_EXCEL_PATH = (
    "/Documentos compartidos/MASS/1. Gestión Centinela/Gestión 2026/"
    "06. Reportabilidad/1. Reporte Mensual/260601 - KPI Sustentabilidad Centinela 1.xlsx"
)
SHAREPOINT_LIST = "Config_Destinatarios_ICA"
OFFICE_SCRIPT_PATH = "/Documents/Scripts de Office/Extraer_ICA_Correo.osts"
CREATED_ISO = "2026-12-21T14:30:00.0000000Z"


def _build_root_manifest() -> dict[str, Any]:
    return {
        "schema": "1.0",
        "details": {
            "displayName": "KPI Centinela - Envio Semiautomatico ICA",
            "description": (
                "Flujo semiautomatico mensual de Reportabilidad Preventiva (ICA Salud y Seguridad): "
                "copia Excel de solo lectura desde SharePoint a OneDrive temporal, ejecuta Office Script, "
                "envia vista previa HTML estilo infografia al aprobador y despacha masivamente tras visto bueno."
            ),
            "createdTime": CREATED_ISO,
            "packageTelemetryId": PACKAGE_TELEMETRY_ID,
            "creator": "N/D",
            "sourceEnvironment": "",
        },
        "resources": {
            FLOW_GUID: {
                "type": "Microsoft.Flow/flows",
                "suggestedCreationType": "New",
                "creationType": "Existing, New, Update",
                "details": {"displayName": "KPI_Centinela_Reporte_ICA_v1"},
                "configurableBy": "User",
                "hierarchy": "Root",
                "dependsOn": [
                    API_SHAREPOINT_GUID,
                    CONN_SHAREPOINT_GUID,
                    API_APPROVALS_GUID,
                    CONN_APPROVALS_GUID,
                    API_OFFICE365_GUID,
                    CONN_OFFICE365_GUID,
                    API_ONEDRIVE_GUID,
                    CONN_ONEDRIVE_GUID,
                    API_EXCEL_GUID,
                    CONN_EXCEL_GUID,
                ],
            },
            API_SHAREPOINT_GUID: {
                "id": "/providers/Microsoft.PowerApps/apis/shared_sharepointonline",
                "name": "shared_sharepointonline",
                "type": "Microsoft.PowerApps/apis",
                "suggestedCreationType": "Existing",
                "details": {
                    "displayName": "SharePoint",
                    "iconUri": "https://static.powerapps.com/resource/ppcr/releases/v1.0.1834/1.0.1834.5089/sharepointonline/icon.png",
                },
                "configurableBy": "System",
                "hierarchy": "Child",
                "dependsOn": [],
            },
            CONN_SHAREPOINT_GUID: {
                "type": "Microsoft.PowerApps/apis/connections",
                "suggestedCreationType": "Existing",
                "creationType": "Existing",
                "details": {
                    "displayName": "luis.saez@techint.com",
                    "iconUri": "https://static.powerapps.com/resource/ppcr/releases/v1.0.1834/1.0.1834.5089/sharepointonline/icon.png",
                },
                "configurableBy": "User",
                "hierarchy": "Child",
                "dependsOn": [API_SHAREPOINT_GUID],
            },
            API_APPROVALS_GUID: {
                "id": "/providers/Microsoft.PowerApps/apis/shared_approvals",
                "name": "shared_approvals",
                "type": "Microsoft.PowerApps/apis",
                "suggestedCreationType": "Existing",
                "details": {
                    "displayName": "Aprobaciones estándar",
                    "iconUri": "https://static.powerapps.com/resource/ppcr/releases/v1.0.1826/1.0.1826.4893/approvals/icon.png",
                },
                "configurableBy": "System",
                "hierarchy": "Child",
                "dependsOn": [],
            },
            CONN_APPROVALS_GUID: {
                "type": "Microsoft.PowerApps/apis/connections",
                "suggestedCreationType": "Existing",
                "creationType": "Existing",
                "details": {
                    "displayName": "Standard approvals",
                    "iconUri": "https://static.powerapps.com/resource/ppcr/releases/v1.0.1826/1.0.1826.4893/approvals/icon.png",
                },
                "configurableBy": "User",
                "hierarchy": "Child",
                "dependsOn": [API_APPROVALS_GUID],
            },
            API_OFFICE365_GUID: {
                "id": "/providers/Microsoft.PowerApps/apis/shared_office365",
                "name": "shared_office365",
                "type": "Microsoft.PowerApps/apis",
                "suggestedCreationType": "Existing",
                "details": {
                    "displayName": "Office 365 Outlook",
                    "iconUri": "https://static.powerapps.com/resource/ppcr/releases/v1.0.1831/1.0.1831.5113/office365/icon.png",
                },
                "configurableBy": "System",
                "hierarchy": "Child",
                "dependsOn": [],
            },
            CONN_OFFICE365_GUID: {
                "type": "Microsoft.PowerApps/apis/connections",
                "suggestedCreationType": "Existing",
                "creationType": "Existing",
                "details": {
                    "displayName": "luis.saez@techint.com",
                    "iconUri": "https://static.powerapps.com/resource/ppcr/releases/v1.0.1831/1.0.1831.5113/office365/icon.png",
                },
                "configurableBy": "User",
                "hierarchy": "Child",
                "dependsOn": [API_OFFICE365_GUID],
            },
            API_ONEDRIVE_GUID: {
                "id": "/providers/Microsoft.PowerApps/apis/shared_onedriveforbusiness",
                "name": "shared_onedriveforbusiness",
                "type": "Microsoft.PowerApps/apis",
                "suggestedCreationType": "Existing",
                "details": {
                    "displayName": "OneDrive para la Empresa",
                    "iconUri": "https://static.powerapps.com/resource/ppcr/releases/v1.0.1827/1.0.1827.4902/onedriveforbusiness/icon.png",
                },
                "configurableBy": "System",
                "hierarchy": "Child",
                "dependsOn": [],
            },
            CONN_ONEDRIVE_GUID: {
                "type": "Microsoft.PowerApps/apis/connections",
                "suggestedCreationType": "Existing",
                "creationType": "Existing",
                "details": {
                    "displayName": "luis.saez@techint.com",
                    "iconUri": "https://static.powerapps.com/resource/ppcr/releases/v1.0.1827/1.0.1827.4902/onedriveforbusiness/icon.png",
                },
                "configurableBy": "User",
                "hierarchy": "Child",
                "dependsOn": [API_ONEDRIVE_GUID],
            },
            API_EXCEL_GUID: {
                "id": "/providers/Microsoft.PowerApps/apis/shared_excelonlinebusiness",
                "name": "shared_excelonlinebusiness",
                "type": "Microsoft.PowerApps/apis",
                "suggestedCreationType": "Existing",
                "details": {
                    "displayName": "Excel Online (Business)",
                    "iconUri": "https://static.powerapps.com/resource/ppcr/releases/v1.0.1831/1.0.1831.5113/excelonlinebusiness/icon.png",
                },
                "configurableBy": "System",
                "hierarchy": "Child",
                "dependsOn": [],
            },
            CONN_EXCEL_GUID: {
                "type": "Microsoft.PowerApps/apis/connections",
                "suggestedCreationType": "Existing",
                "creationType": "Existing",
                "details": {
                    "displayName": "luis.saez@techint.com",
                    "iconUri": "https://static.powerapps.com/resource/ppcr/releases/v1.0.1831/1.0.1831.5113/excelonlinebusiness/icon.png",
                },
                "configurableBy": "User",
                "hierarchy": "Child",
                "dependsOn": [API_EXCEL_GUID],
            },
        },
    }


def _role_resolver_actions(rol: str) -> dict[str, Any]:
    return {
        f"Filtrar_Dest_{rol}": {
            "runAfter": {},
            "type": "Query",
            "inputs": {
                "from": "@outputs('Obtener_Destinatarios')?['body/value']",
                "where": f"@and(equals(item()?['Rol/Value'], '{rol}'), not(empty(item()?['Correo'])))",
            },
        },
        f"Select_Dest_{rol}": {
            "runAfter": {f"Filtrar_Dest_{rol}": ["Succeeded"]},
            "type": "Select",
            "inputs": {
                "from": f"@body('Filtrar_Dest_{rol}')",
                "select": "@toLower(trim(item()?['Correo']))",
            },
        },
        f"Dest_{rol}": {
            "runAfter": {f"Select_Dest_{rol}": ["Succeeded"]},
            "type": "Compose",
            "inputs": f"@join(union(body('Select_Dest_{rol}'), body('Select_Dest_{rol}')), ';')",
        },
    }


def _build_definition(html_body_pa: str) -> dict[str, Any]:
    html_preview = html_body_pa.replace(
        "@{outputs('Compose_Reflexion')}",
        "@{outputs('Compose_Reflexion_Inicial')}",
    )
    html_final = html_body_pa

    resolver_actions: dict[str, Any] = {}
    for rol in ("Para", "CC", "Aprobador", "Prueba"):
        resolver_actions.update(_role_resolver_actions(rol))

    reflexion_card_prefix = (
        '<tr><td style="padding: 14px 28px; background-color: #F6FAEE; border-top: 1px solid #D9E8BC;">'
        '<div style="font-family: Arial, Calibri, sans-serif; font-size: 11px; font-weight: bold; '
        'color: #3E6B12; text-transform: uppercase; letter-spacing: 0.4px; margin-bottom: 5px;">'
        'Reflexi&oacute;n y L&iacute;neas de Acci&oacute;n del Per&iacute;odo</div>'
        '<div style="font-family: Arial, Calibri, sans-serif; font-size: 12px; line-height: 1.55; color: #1E293B;">'
    )
    reflexion_card_suffix = "</div></td></tr>"

    compose_reflexion_inicial_expr = (
        f"@if(empty(trim(coalesce(triggerBody()?['text'], ''))), '', "
        f"concat('{reflexion_card_prefix}', "
        f"replace(replace(replace(trim(coalesce(triggerBody()?['text'], '')), '&', '&amp;'), '<', '&lt;'), decodeUriComponent('%0A'), '<br />'), "
        f"'{reflexion_card_suffix}'))"
    )

    compose_reflexion_final_expr = (
        f"@if(empty(trim(coalesce(outputs('Iniciar_y_esperar_una_aprobacion')?['body/responses']?[0]?['comments'], ''))), "
        f"outputs('Compose_Reflexion_Inicial'), "
        f"concat('{reflexion_card_prefix}', "
        f"replace(replace(replace(trim(outputs('Iniciar_y_esperar_una_aprobacion')?['body/responses']?[0]?['comments']), '&', '&amp;'), '<', '&lt;'), decodeUriComponent('%0A'), '<br />'), "
        f"'{reflexion_card_suffix}'))"
    )

    return {
        "name": FLOW_GUID,
        "id": f"/providers/Microsoft.Flow/flows/{FLOW_GUID}",
        "type": "Microsoft.Flow/flows",
        "properties": {
            "apiId": "/providers/Microsoft.PowerApps/apis/shared_logicflows",
            "displayName": "KPI_Centinela_Reporte_ICA_v1",
            "definition": {
                "metadata": {
                    "workflowEntityId": None,
                    "processAdvisorMetadata": None,
                    "flowChargedByPaygo": None,
                    "flowclientsuspensionreason": "None",
                    "flowclientsuspensiontime": None,
                    "flowclientsuspensionreasondetails": None,
                    "creator": {
                        "id": "5755d397-4ef3-46e9-a0c8-6527f5072485",
                        "type": "User",
                        "tenantId": "4bcc43e4-aa52-413f-b308-6d2c7d119d8c",
                    },
                    "provisioningMethod": "FromDefinition",
                    "failureAlertSubscription": True,
                    "clientLastModifiedTime": CREATED_ISO,
                    "lastModifiedBy": "5755d397-4ef3-46e9-a0c8-6527f5072485",
                    "connectionKeySavedTimeKey": CREATED_ISO,
                    "creationSource": "Portal",
                    "modifiedSources": "Portal",
                },
                "$schema": "https://schema.management.azure.com/providers/Microsoft.Logic/schemas/2016-06-01/workflowdefinition.json#",
                "contentVersion": "1.0.0.0",
                "parameters": {
                    "$authentication": {"defaultValue": {}, "type": "SecureObject"},
                    "$connections": {"defaultValue": {}, "type": "Object"},
                },
                "triggers": {
                    "manual": {
                        "type": "Request",
                        "kind": "Button",
                        "inputs": {
                            "schema": {
                                "type": "object",
                                "properties": {
                                    "boolean": {
                                        "title": "ModoPrueba",
                                        "type": "boolean",
                                        "description": "Si = envia solo a correos con Rol Prueba. No = envia a Para y CC reales.",
                                        "x-ms-dynamically-added": True,
                                        "x-ms-content-hint": "BOOLEAN",
                                    },
                                    "text": {
                                        "title": "ReflexionInicial",
                                        "type": "string",
                                        "description": "Texto opcional para Reflexion y Lineas de Accion (dejar vacio si no aplica).",
                                        "x-ms-dynamically-added": True,
                                        "x-ms-content-hint": "TEXT",
                                    },
                                },
                                "required": ["boolean"],
                            }
                        },
                    }
                },
                "actions": {
                    "Scope_Principal": {
                        "runAfter": {},
                        "type": "Scope",
                        "actions": {
                            "Obtener_Destinatarios": {
                                "runAfter": {},
                                "type": "OpenApiConnection",
                                "inputs": {
                                    "parameters": {
                                        "dataset": SHAREPOINT_CONFIG_SITE,
                                        "table": SHAREPOINT_LIST,
                                        "$filter": "Activo eq 1",
                                    },
                                    "host": {
                                        "apiId": "/providers/Microsoft.PowerApps/apis/shared_sharepointonline",
                                        "connectionName": "shared_sharepointonline",
                                        "operationId": "GetItems",
                                    },
                                    "authentication": "@parameters('$authentication')",
                                },
                            },
                            "Resolver_Destinatarios": {
                                "runAfter": {"Obtener_Destinatarios": ["Succeeded"]},
                                "type": "Scope",
                                "actions": resolver_actions,
                            },
                            "Obtener_archivo_KPI_SharePoint": {
                                "runAfter": {"Resolver_Destinatarios": ["Succeeded"]},
                                "type": "OpenApiConnection",
                                "inputs": {
                                    "parameters": {
                                        "dataset": SHAREPOINT_EXCEL_SITE,
                                        "path": SHAREPOINT_EXCEL_PATH,
                                    },
                                    "host": {
                                        "apiId": "/providers/Microsoft.PowerApps/apis/shared_sharepointonline",
                                        "connectionName": "shared_sharepointonline",
                                        "operationId": "GetFileContentByPath",
                                    },
                                    "authentication": "@parameters('$authentication')",
                                },
                            },
                            "Crear_copia_temp_OneDrive": {
                                "runAfter": {"Obtener_archivo_KPI_SharePoint": ["Succeeded"]},
                                "type": "OpenApiConnection",
                                "inputs": {
                                    "parameters": {
                                        "folderPath": "/Temp_KPI_ICA",
                                        "name": "KPI_ICA_@{utcNow('yyyyMMddHHmmss')}.xlsx",
                                        "body": "@body('Obtener_archivo_KPI_SharePoint')",
                                    },
                                    "host": {
                                        "apiId": "/providers/Microsoft.PowerApps/apis/shared_onedriveforbusiness",
                                        "connectionName": "shared_onedriveforbusiness",
                                        "operationId": "CreateFile",
                                    },
                                    "authentication": "@parameters('$authentication')",
                                },
                                "runtimeConfiguration": {
                                    "contentTransfer": {"transferMode": "Chunked"}
                                },
                            },
                            "Ejecutar_script": {
                                "runAfter": {"Crear_copia_temp_OneDrive": ["Succeeded"]},
                                "type": "OpenApiConnection",
                                "inputs": {
                                    "parameters": {
                                        "source": "me",
                                        "drive": "me",
                                        "file": "@outputs('Crear_copia_temp_OneDrive')?['body/Id']",
                                        "scriptSource": "me",
                                        "scriptDrive": "me",
                                        "scriptId": OFFICE_SCRIPT_PATH,
                                    },
                                    "host": {
                                        "apiId": "/providers/Microsoft.PowerApps/apis/shared_excelonlinebusiness",
                                        "connectionName": "shared_excelonlinebusiness",
                                        "operationId": "RunScriptProdV2",
                                    },
                                    "authentication": "@parameters('$authentication')",
                                },
                            },
                            "Esperar_desbloqueo_Excel": {
                                "runAfter": {
                                    "Ejecutar_script": ["Succeeded", "Failed", "TimedOut"]
                                },
                                "type": "Wait",
                                "inputs": {
                                    "interval": {
                                        "count": 45,
                                        "unit": "Second",
                                    }
                                },
                            },
                            "Eliminar_copia_temp_OneDrive": {
                                "runAfter": {"Esperar_desbloqueo_Excel": ["Succeeded"]},
                                "type": "OpenApiConnection",
                                "inputs": {
                                    "parameters": {
                                        "id": "@outputs('Crear_copia_temp_OneDrive')?['body/Id']"
                                    },
                                    "host": {
                                        "apiId": "/providers/Microsoft.PowerApps/apis/shared_onedriveforbusiness",
                                        "connectionName": "shared_onedriveforbusiness",
                                        "operationId": "DeleteFile",
                                    },
                                    "authentication": "@parameters('$authentication')",
                                    "retryPolicy": {
                                        "type": "exponential",
                                        "count": 4,
                                        "interval": "PT30S",
                                    },
                                },
                            },
                            "Validar_Datos_ICA": {
                                "runAfter": {"Ejecutar_script": ["Succeeded"]},
                                "type": "If",
                                "expression": {
                                    "and": [
                                        {
                                            "equals": [
                                                "@outputs('Ejecutar_script')?['body/result']?['valido']",
                                                True,
                                            ]
                                        }
                                    ]
                                },
                                "actions": {
                                    "Compose_Reflexion_Inicial": {
                                        "runAfter": {},
                                        "type": "Compose",
                                        "inputs": compose_reflexion_inicial_expr,
                                    },
                                    "Compose_HTML_Preview": {
                                        "runAfter": {"Compose_Reflexion_Inicial": ["Succeeded"]},
                                        "type": "Compose",
                                        "inputs": html_preview,
                                    },
                                    "Enviar_Vista_Previa": {
                                        "runAfter": {"Compose_HTML_Preview": ["Succeeded"]},
                                        "type": "OpenApiConnection",
                                        "inputs": {
                                            "parameters": {
                                                "emailMessage/To": "@if(equals(triggerBody()?['boolean'], true), outputs('Dest_Prueba'), outputs('Dest_Aprobador'))",
                                                "emailMessage/Subject": "[VISTA PREVIA · VISTO BUENO] Reporte Estatus de Reportabilidad Preventiva (@{outputs('Ejecutar_script')?['body/result']?['mes_nombre_largo']})",
                                                "emailMessage/Body": "@outputs('Compose_HTML_Preview')",
                                                "emailMessage/Importance": "Normal",
                                            },
                                            "host": {
                                                "apiId": "/providers/Microsoft.PowerApps/apis/shared_office365",
                                                "connectionName": "shared_office365",
                                                "operationId": "SendEmailV2",
                                            },
                                            "authentication": "@parameters('$authentication')",
                                        },
                                    },
                                    "Iniciar_y_esperar_una_aprobacion": {
                                        "runAfter": {"Enviar_Vista_Previa": ["Succeeded"]},
                                        "limit": {"timeout": "P7D"},
                                        "type": "OpenApiConnectionWebhook",
                                        "inputs": {
                                            "parameters": {
                                                "approvalType": "Basic",
                                                "WebhookApprovalCreationInput/title": "Visto bueno envio Reporte ICA - @{outputs('Ejecutar_script')?['body/result']?['mes_abr']}",
                                                "WebhookApprovalCreationInput/assignedTo": "@if(equals(triggerBody()?['boolean'], true), outputs('Dest_Prueba'), outputs('Dest_Aprobador'))",
                                                "WebhookApprovalCreationInput/details": (
                                                    "Se envio a tu bandeja la vista previa HTML del Reporte ICA "
                                                    "(@{outputs('Ejecutar_script')?['body/result']?['mes_nombre_largo']}).\n\n"
                                                    "* **ICA Salud Acum.:** @{outputs('Ejecutar_script')?['body/result']?['sal_acum']} "
                                                    "(Meta: @{outputs('Ejecutar_script')?['body/result']?['sal_meta']})\n"
                                                    "* **ICA Seguridad Acum.:** @{outputs('Ejecutar_script')?['body/result']?['seg_acum']} "
                                                    "(Meta: @{outputs('Ejecutar_script')?['body/result']?['seg_meta']})\n\n"
                                                    "Si apruebas, el correo se despachara a la lista configurada.\n"
                                                    "(Opcional) Escribe en Comentarios el texto para incluir en 'Reflexion y Lineas de Accion'; "
                                                    "dejalo vacio si no aplica."
                                                ),
                                                "WebhookApprovalCreationInput/enableNotifications": True,
                                                "WebhookApprovalCreationInput/enableReassignment": False,
                                            },
                                            "host": {
                                                "apiId": "/providers/Microsoft.PowerApps/apis/shared_approvals",
                                                "connectionName": "shared_approvals",
                                                "operationId": "StartAndWaitForAnApproval",
                                            },
                                            "authentication": "@parameters('$authentication')",
                                        },
                                    },
                                    "Condicion_Aprobacion": {
                                        "runAfter": {"Iniciar_y_esperar_una_aprobacion": ["Succeeded"]},
                                        "type": "If",
                                        "expression": {
                                            "and": [
                                                {
                                                    "equals": [
                                                        "@outputs('Iniciar_y_esperar_una_aprobacion')?['body/outcome']",
                                                        "Approve",
                                                    ]
                                                }
                                            ]
                                        },
                                        "actions": {
                                            "Compose_Reflexion": {
                                                "runAfter": {},
                                                "type": "Compose",
                                                "inputs": compose_reflexion_final_expr,
                                            },
                                            "Compose_HTML_Final": {
                                                "runAfter": {"Compose_Reflexion": ["Succeeded"]},
                                                "type": "Compose",
                                                "inputs": html_final,
                                            },
                                            "Condicion_ModoPrueba": {
                                                "runAfter": {"Compose_HTML_Final": ["Succeeded"]},
                                                "type": "If",
                                                "expression": {
                                                    "and": [
                                                        {"equals": ["@triggerBody()?['boolean']", True]}
                                                    ]
                                                },
                                                "actions": {
                                                    "Enviar_Masivo_Prueba": {
                                                        "runAfter": {},
                                                        "type": "OpenApiConnection",
                                                        "inputs": {
                                                            "parameters": {
                                                                "emailMessage/To": "@outputs('Dest_Prueba')",
                                                                "emailMessage/Subject": "[PRUEBA] Reporte Estatus de Reportabilidad Preventiva (@{outputs('Ejecutar_script')?['body/result']?['mes_nombre_largo']})",
                                                                "emailMessage/Body": "@outputs('Compose_HTML_Final')",
                                                                "emailMessage/Importance": "Normal",
                                                            },
                                                            "host": {
                                                                "apiId": "/providers/Microsoft.PowerApps/apis/shared_office365",
                                                                "connectionName": "shared_office365",
                                                                "operationId": "SendEmailV2",
                                                            },
                                                            "authentication": "@parameters('$authentication')",
                                                        },
                                                    }
                                                },
                                                "else": {
                                                    "actions": {
                                                        "Enviar_Masivo_Produccion": {
                                                            "runAfter": {},
                                                            "type": "OpenApiConnection",
                                                            "inputs": {
                                                                "parameters": {
                                                                    "emailMessage/To": "@outputs('Dest_Para')",
                                                                    "emailMessage/Cc": "@outputs('Dest_CC')",
                                                                    "emailMessage/Subject": "Reporte Estatus de Reportabilidad Preventiva (@{outputs('Ejecutar_script')?['body/result']?['mes_nombre_largo']})",
                                                                    "emailMessage/Body": "@outputs('Compose_HTML_Final')",
                                                                    "emailMessage/Importance": "Normal",
                                                                },
                                                                "host": {
                                                                    "apiId": "/providers/Microsoft.PowerApps/apis/shared_office365",
                                                                    "connectionName": "shared_office365",
                                                                    "operationId": "SendEmailV2",
                                                                },
                                                                "authentication": "@parameters('$authentication')",
                                                            },
                                                        }
                                                    }
                                                },
                                            },
                                        },
                                        "else": {
                                            "actions": {
                                                "Notificar_Rechazo": {
                                                    "runAfter": {},
                                                    "type": "OpenApiConnection",
                                                    "inputs": {
                                                        "parameters": {
                                                            "emailMessage/To": "@if(equals(triggerBody()?['boolean'], true), outputs('Dest_Prueba'), outputs('Dest_Aprobador'))",
                                                            "emailMessage/Subject": "Cancelado: Envio Reporte ICA (@{outputs('Ejecutar_script')?['body/result']?['mes_abr']}) no aprobado",
                                                            "emailMessage/Body": (
                                                                "<p>El envio masivo del Reporte ICA (@{outputs('Ejecutar_script')?['body/result']?['mes_nombre_largo']}) "
                                                                "fue <strong>rechazado</strong> y no se despacho a los destinatarios.</p>"
                                                                "<p><strong>Comentarios:</strong> @{coalesce(outputs('Iniciar_y_esperar_una_aprobacion')?['body/responses']?[0]?['comments'], 'Sin comentarios')}</p>"
                                                            ),
                                                            "emailMessage/Importance": "Normal",
                                                        },
                                                        "host": {
                                                            "apiId": "/providers/Microsoft.PowerApps/apis/shared_office365",
                                                            "connectionName": "shared_office365",
                                                            "operationId": "SendEmailV2",
                                                        },
                                                        "authentication": "@parameters('$authentication')",
                                                    },
                                                }
                                            }
                                        },
                                    },
                                },
                                "else": {
                                    "actions": {
                                        "Terminar_sin_datos": {
                                            "runAfter": {},
                                            "type": "Terminate",
                                            "inputs": {
                                                "runStatus": "Failed",
                                                "runError": {
                                                    "code": "INVALID_ICA_DATA",
                                                    "message": "@coalesce(outputs('Ejecutar_script')?['body/result']?['error_mensaje'], 'No se pudieron leer datos validos de ICA.')",
                                                },
                                            },
                                        }
                                    }
                                },
                            },
                        },
                    },
                    "Scope_Error": {
                        "runAfter": {"Scope_Principal": ["Failed", "TimedOut"]},
                        "type": "Scope",
                        "actions": {
                            "Notificar_Error_Flujo": {
                                "runAfter": {},
                                "type": "OpenApiConnection",
                                "inputs": {
                                    "parameters": {
                                        "emailMessage/To": "luis.saez@techint.com",
                                        "emailMessage/Subject": "ERROR en flujo Reporte Mensual ICA",
                                        "emailMessage/Body": "<p>El flujo <strong>KPI_Centinela_Reporte_ICA_v1</strong> fallo o agoto el tiempo de espera. Revise el historial en Power Automate.</p>",
                                        "emailMessage/Importance": "High",
                                    },
                                    "host": {
                                        "apiId": "/providers/Microsoft.PowerApps/apis/shared_office365",
                                        "connectionName": "shared_office365",
                                        "operationId": "SendEmailV2",
                                    },
                                    "authentication": "@parameters('$authentication')",
                                },
                            }
                        },
                    },
                },
                "outputs": {},
            },
            "connectionReferences": {
                "shared_sharepointonline": {
                    "connectionName": "4601808a8f7e45548e5b2bdd03142ea7",
                    "source": "Embedded",
                    "id": "/providers/Microsoft.PowerApps/apis/shared_sharepointonline",
                    "tier": "NotSpecified",
                    "apiName": "sharepointonline",
                    "isProcessSimpleApiReferenceConversionAlreadyDone": False,
                },
                "shared_approvals": {
                    "connectionName": "shared-approvals-12f26132-3365-454d-838f-f289ab91beaf",
                    "source": "Embedded",
                    "id": "/providers/Microsoft.PowerApps/apis/shared_approvals",
                    "tier": "NotSpecified",
                    "apiName": "approvals",
                    "isProcessSimpleApiReferenceConversionAlreadyDone": False,
                },
                "shared_office365": {
                    "connectionName": "shared-office365-daa3fd63-c497-4ce0-96f0-d253400378fd",
                    "source": "Embedded",
                    "id": "/providers/Microsoft.PowerApps/apis/shared_office365",
                    "tier": "NotSpecified",
                    "apiName": "office365",
                    "isProcessSimpleApiReferenceConversionAlreadyDone": False,
                },
                "shared_onedriveforbusiness": {
                    "connectionName": "shared-onedriveforbu-5d802cbf-1e1d-4a7a-9124-1b5314b3ce65",
                    "source": "Embedded",
                    "id": "/providers/Microsoft.PowerApps/apis/shared_onedriveforbusiness",
                    "tier": "NotSpecified",
                    "apiName": "onedriveforbusiness",
                    "isProcessSimpleApiReferenceConversionAlreadyDone": False,
                },
                "shared_excelonlinebusiness": {
                    "connectionName": "shared-excelonlinebu-9b1c4a2e-7f01-4d32-8a5c-112233445566",
                    "source": "Embedded",
                    "id": "/providers/Microsoft.PowerApps/apis/shared_excelonlinebusiness",
                    "tier": "NotSpecified",
                    "apiName": "excelonlinebusiness",
                    "isProcessSimpleApiReferenceConversionAlreadyDone": False,
                },
            },
            "flowFailureAlertSubscribed": False,
            "isManaged": False,
        },
    }


def build_package(
    package_dir: Path = PACKAGE_DIR,
    zip_path: Path = PACKAGE_ZIP,
) -> Path:
    """Genera los JSON del paquete y el .zip listo para Power Automate (heredado)."""
    build_power_automate_html()
    html_body_pa = POWER_AUTOMATE_TEMPLATE.read_text(encoding="utf-8")

    flow_dir = package_dir / "Microsoft.Flow" / "flows" / FLOW_GUID
    flow_dir.mkdir(parents=True, exist_ok=True)

    files: dict[Path, Any] = {
        package_dir / "manifest.json": _build_root_manifest(),
        package_dir / "Microsoft.Flow" / "flows" / "manifest.json": {
            "packageSchemaVersion": "1.0",
            "flowAssets": {"assetPaths": [FLOW_GUID]},
        },
        flow_dir / "apisMap.json": {
            "shared_sharepointonline": API_SHAREPOINT_GUID,
            "shared_approvals": API_APPROVALS_GUID,
            "shared_office365": API_OFFICE365_GUID,
            "shared_onedriveforbusiness": API_ONEDRIVE_GUID,
            "shared_excelonlinebusiness": API_EXCEL_GUID,
        },
        flow_dir / "connectionsMap.json": {
            "shared_sharepointonline": CONN_SHAREPOINT_GUID,
            "shared_approvals": CONN_APPROVALS_GUID,
            "shared_office365": CONN_OFFICE365_GUID,
            "shared_onedriveforbusiness": CONN_ONEDRIVE_GUID,
            "shared_excelonlinebusiness": CONN_EXCEL_GUID,
        },
        flow_dir / "definition.json": _build_definition(html_body_pa),
    }

    for path, data in files.items():
        path.write_text(
            json.dumps(data, ensure_ascii=False, separators=(",", ":")),
            encoding="utf-8",
        )

    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for path in sorted(files):
            arcname = path.relative_to(package_dir).as_posix()
            zf.write(path, arcname=arcname)

    return zip_path


if __name__ == "__main__":
    out_zip = build_package()
    print(f"Paquete Power Automate generado: {out_zip.resolve()} ({out_zip.stat().st_size} bytes)")
