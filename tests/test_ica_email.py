"""Pruebas de validación de datos, escenarios extremos e integridad de plantillas ICA."""

from __future__ import annotations

import copy
import json
import re
import sys
import unittest
import zipfile
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = ROOT_DIR / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from build_power_automate_package import (
    FLOW_GUID,
    FLOW_GUID_V2,
    OFFICE_SCRIPT_ID,
    SHAREPOINT_LIST_ID,
    build_package,
    build_package_v2,
)
from build_power_automate_template import (
    INLINE_LOGO_CID,
    POWER_AUTOMATE_TEMPLATE_V2,
    TOKEN_TO_FIELD,
    build_power_automate_html,
    extract_logo_base64,
)
from extract_ica_metrics import _calc_ica, extract_ica_payload
from preview_correo_ica import _build_target_gauge_html, render_email_html


class TestIcaEmailPipeline(unittest.TestCase):
    """Valida extracción real, escenarios de cumplimiento/alerta y plantillas HTML."""

    @classmethod
    def setUpClass(cls) -> None:
        cls.real_payload = extract_ica_payload(ROOT_DIR / "data" / "KPI.xlsx")

    def test_real_excel_parity_nov26(self) -> None:
        p = self.real_payload["periodo"]
        sal = self.real_payload["ica_salud"]
        seg = self.real_payload["ica_seguridad"]

        self.assertEqual(p["mes_abr"], "NOV-26")
        self.assertEqual(p["meses_reales"], 30)
        self.assertEqual(p["dotacion_mes"], 201)
        self.assertEqual(p["hh_mensual"], 26382)
        self.assertEqual(p["hh_acumulado"], 866349)

        self.assertEqual(sal["ica_acumulado"], 103.9)
        self.assertEqual(sal["ica_mensual"], 265.3)
        self.assertEqual(sal["meta_vigente"], 60)
        self.assertEqual(sal["brecha"], 43.9)
        self.assertEqual(sal["brecha_pct"], 73.1)
        self.assertEqual(sal["reportes_acumulados"], 90)
        self.assertTrue(sal["cumple_acumulado"])

        self.assertEqual(seg["ica_acumulado"], 482.5)
        self.assertEqual(seg["ica_mensual"], 1137.1)
        self.assertEqual(seg["meta_vigente"], 400)
        self.assertEqual(seg["brecha"], 82.5)
        self.assertEqual(seg["brecha_pct"], 20.6)
        self.assertEqual(seg["reportes_acumulados"], 418)
        self.assertEqual(seg["reportes_por_100_trab"], 14.9)
        self.assertTrue(seg["cumple_acumulado"])

    def test_render_cumple_with_and_without_reflexion(self) -> None:
        html_no_ref = render_email_html(
            self.real_payload,
            reflexion_texto=None,
            template_path=ROOT_DIR / "templates" / "correo_ica_infografia.html",
        )
        self.assertNotIn("Reflexi&oacute;n y L&iacute;neas de Acci&oacute;n", html_no_ref)
        self.assertNotIn("{{", html_no_ref)
        self.assertIn("data:image/png;base64,", html_no_ref)

        html_with_ref = render_email_html(
            self.real_payload,
            reflexion_texto="Acción 1 <script>alert(1)</script>\nAcción 2",
            template_path=ROOT_DIR / "templates" / "correo_ica_infografia.html",
        )
        self.assertIn("Reflexi&oacute;n y L&iacute;neas de Acci&oacute;n", html_with_ref)
        self.assertNotIn("<script>", html_with_ref)
        self.assertIn("&lt;script&gt;alert(1)&lt;/script&gt;", html_with_ref)

    def test_render_ambos_bajo_meta(self) -> None:
        payload = copy.deepcopy(self.real_payload)
        payload["ica_salud"].update(
            {
                "ica_acumulado": 42.0,
                "ica_mensual": 35.0,
                "brecha": -18.0,
                "brecha_pct": -30.0,
                "cumple_acumulado": False,
                "cumple_mensual": False,
            }
        )
        payload["ica_seguridad"].update(
            {
                "ica_acumulado": 310.0,
                "ica_mensual": 280.0,
                "brecha": -90.0,
                "brecha_pct": -22.5,
                "cumple_acumulado": False,
                "cumple_mensual": False,
            }
        )
        html_alert = render_email_html(
            payload,
            template_path=ROOT_DIR / "templates" / "correo_ica_infografia.html",
        )
        self.assertIn("ALERTA: AMBOS INDICADORES BAJO META VIGENTE", html_alert)
        self.assertIn("#E82D32", html_alert)
        self.assertIn("BAJO META &middot; META 60", html_alert)
        self.assertIn("BAJO META &middot; META 400", html_alert)

    def test_render_cumplimiento_mixto(self) -> None:
        payload = copy.deepcopy(self.real_payload)
        payload["ica_salud"].update(
            {
                "ica_acumulado": 48.0,
                "ica_mensual": 40.0,
                "brecha": -12.0,
                "brecha_pct": -20.0,
                "cumple_acumulado": False,
                "cumple_mensual": False,
            }
        )
        html_mix = render_email_html(
            payload,
            template_path=ROOT_DIR / "templates" / "correo_ica_infografia.html",
        )
        self.assertIn("ATENCIÓN: ICA SALUD BAJO META", html_mix)
        self.assertIn("#FEF3C7", html_mix)
        self.assertIn("CUMPLE &middot; META 400", html_mix)

    def test_edge_cases_zero_division_guards(self) -> None:
        self.assertIsNone(_calc_ica(10, 0))
        self.assertIsNone(_calc_ica(0, 0))
        self.assertEqual(_build_target_gauge_html(50, 0, "#007BC4"), "")
        gauge_zero = _build_target_gauge_html(0, 60, "#007BC4")
        self.assertIn("#E82D32", gauge_zero)

    def test_outlook_compatibility_audit(self) -> None:
        rendered = render_email_html(
            self.real_payload,
            reflexion_texto="Compromiso de prueba",
            template_path=ROOT_DIR / "templates" / "correo_ica_infografia.html",
        )
        self.assertEqual(re.findall(r"display\s*:\s*(?:flex|grid|inline-grid)", rendered, re.I), [])
        self.assertEqual(re.findall(r"position\s*:\s*(?:absolute|fixed|relative)", rendered, re.I), [])
        self.assertEqual(re.findall(r"<svg", rendered, re.I), [])
        self.assertIn("[data-ogsb] .ica-card", rendered)
        self.assertIn("[data-ogsc] .ica-tx-navy", rendered)
        self.assertIn("@media (prefers-color-scheme: dark)", rendered)
        self.assertNotIn(":root", rendered)
        self.assertNotIn("[data-ogsb*=", rendered)
        self.assertEqual(re.findall(r"var\(--", rendered, re.I), [])

    def test_power_automate_template_and_office_script_sync(self) -> None:
        pa_path = build_power_automate_html(
            source_path=ROOT_DIR / "templates" / "correo_ica_infografia.html",
            output_path=ROOT_DIR / "templates" / "correo_ica_power_automate.html",
        )
        pa_v2_path = build_power_automate_html(
            source_path=ROOT_DIR / "templates" / "correo_ica_infografia.html",
            output_path=ROOT_DIR / "templates" / "correo_ica_power_automate_v2.html",
            inline_cid=INLINE_LOGO_CID,
        )
        pa_html = pa_path.read_text(encoding="utf-8")
        pa_v2_html = pa_v2_path.read_text(encoding="utf-8")
        ts_src = (ROOT_DIR / "power_automate" / "office_script_ica.ts").read_text(encoding="utf-8")

        self.assertEqual(re.findall(r"\{\{[A-Z0-9_]+\}\}", pa_html), [])
        self.assertEqual(re.findall(r"\{\{[A-Z0-9_]+\}\}", pa_v2_html), [])
        self.assertIn("@{outputs('Compose_Reflexion')}", pa_html)
        self.assertIn("data:image/png;base64,", pa_html)
        self.assertIn(f'src="cid:{INLINE_LOGO_CID}"', pa_v2_html)
        self.assertNotIn("data:image/png;base64,", pa_v2_html)
        self.assertNotIn("data:image/jpeg;base64,", pa_v2_html)
        self.assertGreater(len(extract_logo_base64()), 1000)

        for field in TOKEN_TO_FIELD.values():
            self.assertIn(f"@{{outputs('Ejecutar_script')?['body/result']?['{field}']}}", pa_html)
            self.assertIn(f"@{{outputs('Ejecutar_script')?['body/result']?['{field}']}}", pa_v2_html)
            self.assertIn(f"{field}:", ts_src)

    def test_power_automate_zip_package_valid(self) -> None:
        zip_path = build_package(
            package_dir=ROOT_DIR / "power_automate" / "kpi_centi_ica_email_flow",
            zip_path=ROOT_DIR / "power_automate" / "kpi_centi_ica_email_flow.zip",
        )
        self.assertTrue(zip_path.exists())
        expected_entries = {
            "manifest.json",
            "Microsoft.Flow/flows/manifest.json",
            f"Microsoft.Flow/flows/{FLOW_GUID}/apisMap.json",
            f"Microsoft.Flow/flows/{FLOW_GUID}/connectionsMap.json",
            f"Microsoft.Flow/flows/{FLOW_GUID}/definition.json",
        }
        with zipfile.ZipFile(zip_path, "r") as zf:
            names = set(zf.namelist())
            self.assertEqual(names, expected_entries)
            for name in names:
                parsed = json.loads(zf.read(name).decode("utf-8"))
                self.assertIsInstance(parsed, dict)

            defn = json.loads(zf.read(f"Microsoft.Flow/flows/{FLOW_GUID}/definition.json").decode("utf-8"))
            defn_txt = json.dumps(defn, ensure_ascii=False)
            self.assertIn("Rol/Value", defn_txt)
            self.assertIn(SHAREPOINT_LIST_ID, defn_txt)
            self.assertIn(OFFICE_SCRIPT_ID, defn_txt)
            self.assertIn("GetFileContentByPath", defn_txt)
            self.assertIn("RunScriptProdV2", defn_txt)
            self.assertIn('"Retraso"', defn_txt)
            self.assertIn("PT20S", defn_txt)
            self.assertIn("StartAndWaitForAnApproval", defn_txt)
            self.assertIn("SendEmailV2", defn_txt)
            self.assertEqual(re.findall(r"\{\{[A-Z0-9_]+\}\}", defn_txt), [])

    def test_power_automate_v2_http_inline_package_valid(self) -> None:
        zip_path = build_package_v2(
            package_dir=ROOT_DIR / "power_automate" / "kpi_centi_ica_email_flow_v2",
            zip_path=ROOT_DIR / "power_automate" / "kpi_centi_ica_email_flow_v2.zip",
        )
        self.assertTrue(zip_path.exists())
        expected_entries = {
            "manifest.json",
            "Microsoft.Flow/flows/manifest.json",
            f"Microsoft.Flow/flows/{FLOW_GUID_V2}/apisMap.json",
            f"Microsoft.Flow/flows/{FLOW_GUID_V2}/connectionsMap.json",
            f"Microsoft.Flow/flows/{FLOW_GUID_V2}/definition.json",
        }
        with zipfile.ZipFile(zip_path, "r") as zf:
            names = set(zf.namelist())
            self.assertEqual(names, expected_entries)
            for name in names:
                parsed = json.loads(zf.read(name).decode("utf-8"))
                self.assertIsInstance(parsed, dict)

            defn = json.loads(zf.read(f"Microsoft.Flow/flows/{FLOW_GUID_V2}/definition.json").decode("utf-8"))
            defn_txt = json.dumps(defn, ensure_ascii=False)
            self.assertIn('"operationId": "HttpRequest"', defn_txt)
            self.assertIn("https://graph.microsoft.com/v1.0/me/messages", defn_txt)
            self.assertIn("#microsoft.graph.fileAttachment", defn_txt)
            self.assertIn("'@odatatype', '@odata.type'", defn_txt)
            self.assertNotIn("addProperty(outputs('Compose_Logo_Meta'), '@odata.type'", defn_txt)
            self.assertIn(f'"contentId": "{INLINE_LOGO_CID}"', defn_txt)
            self.assertIn('"isInline": true', defn_txt)
            self.assertIn('"contentType": "image/png"', defn_txt)
            self.assertIn('"name": "techint_logo.png"', defn_txt)
            self.assertIn(f'src=\\"cid:{INLINE_LOGO_CID}\\"', defn_txt)
            self.assertIn("Reportabilidad Preventiva - ICA", defn_txt)
            self.assertIn("Reportabilidad Preventiva ICA (", defn_txt)
            self.assertNotIn("Reporte de Reportabilidad Preventiva", defn_txt)
            self.assertNotIn("data:image/png;base64,", defn_txt)
            self.assertNotIn("data:image/jpeg;base64,", defn_txt)
            self.assertIn("Select_Graph_Para", defn_txt)
            self.assertEqual(re.findall(r"\{\{[A-Z0-9_]+\}\}", defn_txt), [])

    def test_powerbi_sharepoint_connection_untouched(self) -> None:
        for rel in (
            "powerbi/kpi_centi.SemanticModel/definition/tables/1  Sustentabilidad.tmdl",
            "powerbi/kpi_centi.SemanticModel/definition/tables/6  Protocolos Minsal.tmdl",
        ):
            tmdl = (ROOT_DIR / rel).read_text(encoding="utf-8")
            self.assertIn("Web.Contents(", tmdl)
            self.assertNotIn("File.Contents(", tmdl)


if __name__ == "__main__":
    unittest.main(verbosity=2)
