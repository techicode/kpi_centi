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

from build_power_automate_template import (
    INLINE_LOGO_CID,
    POWER_AUTOMATE_TEMPLATE,
    POWER_AUTOMATE_TEMPLATE_V2,
    build_power_automate_html,
    extract_logo_info,
)

PACKAGE_DIR = Path("power_automate/kpi_centi_ica_email_flow")
PACKAGE_ZIP = Path("power_automate/kpi_centi_ica_email_flow.zip")
PACKAGE_DIR_V2 = Path("power_automate/kpi_centi_ica_email_flow_v2")
PACKAGE_ZIP_V2 = Path("power_automate/kpi_centi_ica_email_flow_v2.zip")

FLOW_GUID = "7c4e91a2-3b8d-4f10-9e62-8a1d5c3e7b20"
PACKAGE_TELEMETRY_ID = "a92b41d0-6f3e-4c88-8b15-1d9e2c7a4f01"

FLOW_GUID_V2 = "8d5f02b3-4c9e-4e21-af73-9b2e6d4f8c31"
PACKAGE_TELEMETRY_ID_V2 = "b03c52e1-7a4f-4d99-9c26-2e0f3d8b5a12"

API_SHAREPOINT_GUID = "3009ee6a-aa10-4165-8f10-ff115acc8344"
CONN_SHAREPOINT_GUID = "04d31469-baf2-47c0-87e7-453f47ee7f93"

API_APPROVALS_GUID = "a6d72a4b-93d9-4c54-9af1-2a125b1c196e"
CONN_APPROVALS_GUID = "8ee2d398-0bf1-48af-af3c-654a0c74c29a"

API_OFFICE365_GUID = "51ee8fc7-6f8e-4e1a-9d2c-3d8c77a76c26"
CONN_OFFICE365_GUID = "381f4cc5-69ae-4337-888c-acd754e1dd0e"

API_ONEDRIVE_GUID = "873f7579-b9cd-4004-a26c-b343a79dc085"
CONN_ONEDRIVE_GUID = "20943b80-a7e6-461e-9d8d-2d0fb868fff2"

API_EXCEL_GUID = "ce5ca1e7-dc66-41fb-a1fe-994a6a2c643b"
CONN_EXCEL_GUID = "76cb356d-555c-42d6-91b5-ad7eefff0e11"
EXCEL_CONNECTION_KEY = "shared_excelonlinebusiness_1"

SHAREPOINT_CONFIG_SITE = "https://techintingenieria.sharepoint.com/sites/P__CL_CENTINELA"
SHAREPOINT_EXCEL_SITE = "https://techintingenieria.sharepoint.com/sites/P__CL_CENTINELA-MASS"
SHAREPOINT_EXCEL_PATH = (
    "/Documentos compartidos/MASS/1. Gestión Centinela/Gestión 2026/"
    "06. Reportabilidad/1. Reporte Mensual/260601 - KPI Sustentabilidad Centinela 1.xlsx"
)
SHAREPOINT_LIST_ID = "18e367e7-39fe-4835-9d6d-96c001f69511"
ONEDRIVE_DRIVE_ID = "b!Ety1rcT-REKuDUNUau3bzaOzgeYMIOlDiX9n6F2vnFgyb1hL9vfkQ7tnt-ndZ1mo"
OFFICE_SCRIPT_ID = "01PYVL4PYINXE33XVS7NAYKFH3HN5I5HUB"
OFFICE_SCRIPT_PATH = "/Documents/Scripts de Office/Extraer_ICA_Correo.osts"
CREATED_ISO = "2026-12-21T20:34:44.3098037Z"


def _build_root_manifest(
    *,
    flow_guid: str = FLOW_GUID,
    telemetry_id: str = PACKAGE_TELEMETRY_ID,
    flow_display_name: str = "KPI_Centinela_Reporte_ICA_v1",
    package_display_name: str = "KPI Centinela - Envio Semiautomatico ICA",
) -> dict[str, Any]:
    return {
        "schema": "1.0",
        "details": {
            "displayName": package_display_name,
            "description": (
                "Flujo semiautomatico mensual de Reportabilidad Preventiva (ICA Salud y Seguridad): "
                "copia Excel de solo lectura desde SharePoint a OneDrive temporal, ejecuta Office Script, "
                "envia vista previa HTML estilo infografia al aprobador y despacha masivamente tras visto bueno."
            ),
            "createdTime": CREATED_ISO,
            "packageTelemetryId": telemetry_id,
            "creator": "N/D",
            "sourceEnvironment": "",
        },
        "resources": {
            flow_guid: {
                "type": "Microsoft.Flow/flows",
                "suggestedCreationType": "New",
                "creationType": "Existing, New, Update",
                "details": {"displayName": flow_display_name},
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
                    "displayName": "Excel Online (Empresas)",
                    "iconUri": "https://static.powerapps.com/resource/ppcr/v1.0.1826/1.0.1826.5000/excelonlinebusiness/icon.png",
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
                    "iconUri": "https://static.powerapps.com/resource/ppcr/v1.0.1826/1.0.1826.5000/excelonlinebusiness/icon.png",
                },
                "configurableBy": "User",
                "hierarchy": "Child",
                "dependsOn": [API_EXCEL_GUID],
            },
        },
    }


def _role_resolver_actions(rol: str, *, include_graph_recipients: bool = False) -> dict[str, Any]:
    actions: dict[str, Any] = {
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
    if include_graph_recipients:
        actions[f"Select_Graph_{rol}"] = {
            "runAfter": {f"Select_Dest_{rol}": ["Succeeded"]},
            "type": "Select",
            "inputs": {
                "from": f"@union(body('Select_Dest_{rol}'), body('Select_Dest_{rol}'))",
                "select": {"emailAddress": {"address": "@item()"}},
            },
        }
    return actions


def _send_email_v2_action(
    *,
    subject_expr: str,
    html_compose_name: str,
    to_expr: str,
    cc_expr: str | None = None,
    run_after: dict[str, list[str]] | None = None,
) -> dict[str, Any]:
    params: dict[str, Any] = {"emailMessage/To": to_expr}
    if cc_expr is not None:
        params["emailMessage/Cc"] = cc_expr
    params.update(
        {
            "emailMessage/Subject": subject_expr,
            "emailMessage/Body": f"@outputs('{html_compose_name}')",
            "emailMessage/Importance": "Normal",
        }
    )
    return {
        "runAfter": run_after or {},
        "type": "OpenApiConnection",
        "inputs": {
            "parameters": params,
            "host": {
                "apiId": "/providers/Microsoft.PowerApps/apis/shared_office365",
                "connectionName": "shared_office365",
                "operationId": "SendEmailV2",
            },
            "authentication": "@parameters('$authentication')",
        },
    }


def _http_inline_email_actions(
    *,
    compose_name: str,
    draft_name: str,
    send_name: str,
    subject_expr: str,
    html_compose_name: str,
    to_recipients_expr: str,
    cc_recipients_expr: str | None = None,
    run_after: dict[str, list[str]] | None = None,
) -> dict[str, Any]:
    """Construye Compose + Crear borrador Graph + Enviar borrador via Office 365 HttpRequest."""
    payload: dict[str, Any] = {
        "subject": subject_expr,
        "importance": "Normal",
        "body": {
            "contentType": "HTML",
            "content": f"@outputs('{html_compose_name}')",
        },
        "toRecipients": to_recipients_expr,
        "attachments": ["@outputs('Compose_Logo_Inline')"],
    }
    if cc_recipients_expr is not None:
        payload["ccRecipients"] = cc_recipients_expr

    return {
        compose_name: {
            "runAfter": run_after or {},
            "type": "Compose",
            "inputs": payload,
        },
        draft_name: {
            "runAfter": {compose_name: ["Succeeded"]},
            "type": "OpenApiConnection",
            "inputs": {
                "parameters": {
                    "Uri": "https://graph.microsoft.com/v1.0/me/messages",
                    "Method": "POST",
                    "ContentType": "application/json",
                    "Body": f"@string(outputs('{compose_name}'))",
                },
                "host": {
                    "apiId": "/providers/Microsoft.PowerApps/apis/shared_office365",
                    "connectionName": "shared_office365",
                    "operationId": "HttpRequest",
                },
                "authentication": "@parameters('$authentication')",
            },
        },
        send_name: {
            "runAfter": {draft_name: ["Succeeded"]},
            "type": "OpenApiConnection",
            "inputs": {
                "parameters": {
                    "Uri": f"https://graph.microsoft.com/v1.0/me/messages/@{{body('{draft_name}')?['id']}}/send",
                    "Method": "POST",
                    "ContentType": "application/json",
                },
                "host": {
                    "apiId": "/providers/Microsoft.PowerApps/apis/shared_office365",
                    "connectionName": "shared_office365",
                    "operationId": "HttpRequest",
                },
                "authentication": "@parameters('$authentication')",
            },
        },
    }


def _build_definition(
    html_body_pa: str,
    *,
    flow_guid: str = FLOW_GUID,
    display_name: str = "KPI_Centinela_Reporte_ICA_v1",
    use_http_inline: bool = False,
    logo_mime: str = "image/png",
    logo_filename: str = "techint_logo.png",
    logo_base64: str | None = None,
) -> dict[str, Any]:
    html_preview = html_body_pa.replace(
        "@{outputs('Compose_Reflexion')}",
        "@{outputs('Compose_Reflexion_Inicial')}",
    )
    html_final = html_body_pa

    resolver_actions: dict[str, Any] = {}
    for rol in ("Para", "CC", "Aprobador", "Prueba"):
        resolver_actions.update(
            _role_resolver_actions(rol, include_graph_recipients=use_http_inline)
        )

    subject_preview = (
        "[VISTA PREVIA · VISTO BUENO] Reportabilidad Preventiva ICA "
        "(@{outputs('Ejecutar_script')?['body/result']?['mes_nombre_largo']})"
    )
    subject_prueba = (
        "[PRUEBA] Reportabilidad Preventiva ICA "
        "(@{outputs('Ejecutar_script')?['body/result']?['mes_nombre_largo']})"
    )
    subject_prod = (
        "Reportabilidad Preventiva ICA "
        "(@{outputs('Ejecutar_script')?['body/result']?['mes_nombre_largo']})"
    )

    if use_http_inline:
        if not logo_base64:
            raise ValueError("logo_base64 es obligatorio cuando use_http_inline=True")
        logo_setup_actions: dict[str, Any] = {
            "Compose_Logo_Meta": {
                "runAfter": {},
                "type": "Compose",
                "inputs": {
                    "name": logo_filename,
                    "contentType": logo_mime,
                    "isInline": True,
                    "contentId": INLINE_LOGO_CID,
                    "contentBytes": logo_base64,
                },
            },
            "Compose_Logo_Inline": {
                "runAfter": {"Compose_Logo_Meta": ["Succeeded"]},
                "type": "Compose",
                "inputs": "@json(replace(string(addProperty(outputs('Compose_Logo_Meta'), '@odatatype', '#microsoft.graph.fileAttachment')), '@odatatype', '@odata.type'))",
            },
        }
        preview_actions = _http_inline_email_actions(
            compose_name="Compose_Graph_Preview",
            draft_name="Crear_Borrador_Vista_Previa",
            send_name="Enviar_Vista_Previa",
            subject_expr=subject_preview,
            html_compose_name="Compose_HTML_Preview",
            to_recipients_expr="@if(equals(triggerBody()?['boolean'], true), body('Select_Graph_Prueba'), body('Select_Graph_Aprobador'))",
            run_after={
                "Compose_HTML_Preview": ["Succeeded"],
                "Compose_Logo_Inline": ["Succeeded"],
            },
        )
        prueba_actions = _http_inline_email_actions(
            compose_name="Compose_Graph_Prueba",
            draft_name="Crear_Borrador_Prueba",
            send_name="Enviar_Masivo_Prueba",
            subject_expr=subject_prueba,
            html_compose_name="Compose_HTML_Final",
            to_recipients_expr="@body('Select_Graph_Prueba')",
        )
        prod_actions = _http_inline_email_actions(
            compose_name="Compose_Graph_Produccion",
            draft_name="Crear_Borrador_Produccion",
            send_name="Enviar_Masivo_Produccion",
            subject_expr=subject_prod,
            html_compose_name="Compose_HTML_Final",
            to_recipients_expr="@body('Select_Graph_Para')",
            cc_recipients_expr="@body('Select_Graph_CC')",
        )
    else:
        logo_setup_actions = {}
        preview_actions = {
            "Enviar_Vista_Previa": _send_email_v2_action(
                subject_expr=subject_preview,
                html_compose_name="Compose_HTML_Preview",
                to_expr="@if(equals(triggerBody()?['boolean'], true), outputs('Dest_Prueba'), outputs('Dest_Aprobador'))",
                run_after={"Compose_HTML_Preview": ["Succeeded"]},
            )
        }
        prueba_actions = {
            "Enviar_Masivo_Prueba": _send_email_v2_action(
                subject_expr=subject_prueba,
                html_compose_name="Compose_HTML_Final",
                to_expr="@outputs('Dest_Prueba')",
            )
        }
        prod_actions = {
            "Enviar_Masivo_Produccion": _send_email_v2_action(
                subject_expr=subject_prod,
                html_compose_name="Compose_HTML_Final",
                to_expr="@outputs('Dest_Para')",
                cc_expr="@outputs('Dest_CC')",
            )
        }

    reflexion_card_prefix = (
        '<tr><td class="ica-bg-ref" bgcolor="#F6FAEE" style="padding: 14px 28px; background-color: #F6FAEE; border-top: 1px solid #D9E8BC;">'
        '<div class="ica-tx-ref" style="font-family: Arial, Calibri, sans-serif; font-size: 11px; font-weight: bold; '
        'color: #3E6B12; text-transform: uppercase; letter-spacing: 0.4px; margin-bottom: 5px;">'
        'Reflexi&oacute;n y L&iacute;neas de Acci&oacute;n del Per&iacute;odo</div>'
        '<div class="ica-tx-body" style="font-family: Arial, Calibri, sans-serif; font-size: 12px; line-height: 1.55; color: #1E293B;">'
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
        "name": flow_guid,
        "id": f"/providers/Microsoft.Flow/flows/{flow_guid}",
        "type": "Microsoft.Flow/flows",
        "properties": {
            "apiId": "/providers/Microsoft.PowerApps/apis/shared_logicflows",
            "displayName": display_name,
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
                    "creationSource": None,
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
                                        "table": SHAREPOINT_LIST_ID,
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
                                "metadata": {
                                    OFFICE_SCRIPT_ID: OFFICE_SCRIPT_PATH,
                                    "tableId": None,
                                },
                                "type": "OpenApiConnection",
                                "inputs": {
                                    "parameters": {
                                        "source": "me",
                                        "drive": ONEDRIVE_DRIVE_ID,
                                        "file": "@outputs('Crear_copia_temp_OneDrive')?['body/Id']",
                                        "scriptSource": "me",
                                        "scriptDrive": ONEDRIVE_DRIVE_ID,
                                        "scriptId": OFFICE_SCRIPT_ID,
                                    },
                                    "host": {
                                        "apiId": "/providers/Microsoft.PowerApps/apis/shared_excelonlinebusiness",
                                        "connectionName": EXCEL_CONNECTION_KEY,
                                        "operationId": "RunScriptProdV2",
                                    },
                                    "authentication": {
                                        "value": "@json(decodeBase64(triggerOutputs().headers['X-MS-APIM-Tokens']))['$ConnectionKey']",
                                        "type": "Raw",
                                    },
                                },
                            },
                            "Retraso": {
                                "runAfter": {
                                    "Ejecutar_script": ["Succeeded", "Failed", "TimedOut"]
                                },
                                "type": "Wait",
                                "inputs": {
                                    "interval": {
                                        "count": 1,
                                        "unit": "Minute",
                                    }
                                },
                            },
                            "Eliminar_copia_temp_OneDrive": {
                                "runAfter": {"Retraso": ["Succeeded"]},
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
                                        "minimumInterval": "PT20S",
                                        "maximumInterval": "PT2M",
                                    },
                                },
                            },
                            "Validar_Datos_ICA": {
                                "runAfter": {"Eliminar_copia_temp_OneDrive": ["Succeeded", "Failed"]},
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
                                    **logo_setup_actions,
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
                                    **preview_actions,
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
                                                "actions": prueba_actions,
                                                "else": {
                                                    "actions": prod_actions,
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
                                        "emailMessage/Body": f"<p>El flujo <strong>{display_name}</strong> fallo o agoto el tiempo de espera. Revise el historial en Power Automate.</p>",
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
                EXCEL_CONNECTION_KEY: {
                    "connectionName": "shared-excelonlinebu-ac7a8085-7734-462a-a4a7-b1d290181a04",
                    "source": "Invoker",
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


def _write_flow_package(
    *,
    package_dir: Path,
    zip_path: Path,
    flow_guid: str,
    telemetry_id: str,
    flow_display_name: str,
    package_display_name: str,
    html_body_pa: str,
    use_http_inline: bool,
    logo_mime: str = "image/png",
    logo_filename: str = "techint_logo.png",
    logo_base64: str | None = None,
) -> Path:
    flow_dir = package_dir / "Microsoft.Flow" / "flows" / flow_guid
    flow_dir.mkdir(parents=True, exist_ok=True)

    files: dict[Path, Any] = {
        package_dir / "manifest.json": _build_root_manifest(
            flow_guid=flow_guid,
            telemetry_id=telemetry_id,
            flow_display_name=flow_display_name,
            package_display_name=package_display_name,
        ),
        package_dir / "Microsoft.Flow" / "flows" / "manifest.json": {
            "packageSchemaVersion": "1.0",
            "flowAssets": {"assetPaths": [flow_guid]},
        },
        flow_dir / "apisMap.json": {
            "shared_sharepointonline": API_SHAREPOINT_GUID,
            "shared_approvals": API_APPROVALS_GUID,
            "shared_office365": API_OFFICE365_GUID,
            "shared_onedriveforbusiness": API_ONEDRIVE_GUID,
            EXCEL_CONNECTION_KEY: API_EXCEL_GUID,
        },
        flow_dir / "connectionsMap.json": {
            "shared_sharepointonline": CONN_SHAREPOINT_GUID,
            "shared_approvals": CONN_APPROVALS_GUID,
            "shared_office365": CONN_OFFICE365_GUID,
            "shared_onedriveforbusiness": CONN_ONEDRIVE_GUID,
            EXCEL_CONNECTION_KEY: CONN_EXCEL_GUID,
        },
        flow_dir / "definition.json": _build_definition(
            html_body_pa,
            flow_guid=flow_guid,
            display_name=flow_display_name,
            use_http_inline=use_http_inline,
            logo_mime=logo_mime,
            logo_filename=logo_filename,
            logo_base64=logo_base64,
        ),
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


def build_package(
    package_dir: Path = PACKAGE_DIR,
    zip_path: Path = PACKAGE_ZIP,
) -> Path:
    """Genera el paquete v1 sincronizado con el flujo funcional exportado."""
    build_power_automate_html()
    html_body_pa = POWER_AUTOMATE_TEMPLATE.read_text(encoding="utf-8")
    return _write_flow_package(
        package_dir=package_dir,
        zip_path=zip_path,
        flow_guid=FLOW_GUID,
        telemetry_id=PACKAGE_TELEMETRY_ID,
        flow_display_name="KPI_Centinela_Reporte_ICA_v1",
        package_display_name="KPI Centinela - Envio Semiautomatico ICA",
        html_body_pa=html_body_pa,
        use_http_inline=False,
    )


def build_package_v2(
    package_dir: Path = PACKAGE_DIR_V2,
    zip_path: Path = PACKAGE_ZIP_V2,
) -> Path:
    """Genera el paquete v2 usando Office 365 Outlook HttpRequest + logo inline cid."""
    build_power_automate_html(
        output_path=POWER_AUTOMATE_TEMPLATE_V2,
        inline_cid=INLINE_LOGO_CID,
    )
    html_body_pa_v2 = POWER_AUTOMATE_TEMPLATE_V2.read_text(encoding="utf-8")
    logo_mime, logo_filename, logo_b64 = extract_logo_info()
    return _write_flow_package(
        package_dir=package_dir,
        zip_path=zip_path,
        flow_guid=FLOW_GUID_V2,
        telemetry_id=PACKAGE_TELEMETRY_ID_V2,
        flow_display_name="KPI_Centinela_Reporte_ICA_v2",
        package_display_name="KPI Centinela - Envio Semiautomatico ICA v2 (Logo Inline HTTP)",
        html_body_pa=html_body_pa_v2,
        use_http_inline=True,
        logo_mime=logo_mime,
        logo_filename=logo_filename,
        logo_base64=logo_b64,
    )


if __name__ == "__main__":
    out_v1 = build_package()
    out_v2 = build_package_v2()
    print(f"Paquete Power Automate v1 generado: {out_v1.resolve()} ({out_v1.stat().st_size} bytes)")
    print(f"Paquete Power Automate v2 generado: {out_v2.resolve()} ({out_v2.stat().st_size} bytes)")
