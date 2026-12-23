"""
Suite de pruebas automatizadas de aceptación para el Reporte NOTAMs ANS (CTNAV y flujo PIB).
Cubre todos los casos mínimos de aceptación de PENDIENTES_DEL_CODIGO.md e INSTRUCCIONES_GENERACION.md.
"""

import json
import sys
import tempfile
import unittest
from datetime import date, datetime, timezone
from pathlib import Path

from reportlab.pdfgen import canvas as rl_canvas

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

import generar_reporte_unificado as core
from pib.generar_planos_pib import generate_pib_edition


class TestNotamAcceptanceRules(unittest.TestCase):
    def setUp(self):
        self.cutoff = datetime(2026, 12, 23, 14, 0, 0, tzinfo=timezone.utc)

    def test_01_validity_expired_perm_est_and_scheduled_future(self):
        """Vencido minutos antes excluido; PERM preservado; EST visible; B futuro marcado PROGRAMADO."""
        expired_obj = {
            "notamNumber": "A1000/26",
            "facilityDesignator": "SPJC",
            "startDate": "2026-12-20 12:00:00",
            "endDate": "2026-12-23 13:59:00",
            "icaoMessage": "A1000/26 NOTAMN A) SPJC B) 2612201200 C) 2612231359 E) RWY 16L CLSD",
        }
        end_dt = core.parse_utc(expired_obj["endDate"])
        self.assertLessEqual(end_dt, self.cutoff)

        perm_obj = {
            "notamNumber": "C3814/25",
            "facilityDesignator": "SPAS",
            "startDate": "2025-10-17 19:25:00",
            "endDate": "PERM",
            "icaoMessage": "C3814/25 NOTAMN A) SPAS B) 2510171925 E) AD ANDOAS CLSD",
        }
        self.assertTrue(core.is_perm_notam(perm_obj))
        self.assertEqual(core.fmt_local("PERM", include_est=True, n_obj=perm_obj), "PERM")

        est_obj = {
            "notamNumber": "C9001/26",
            "facilityDesignator": "SPHY",
            "startDate": "2026-12-20 12:00:00",
            "endDate": "2026-12-30 18:00:00",
            "icaoMessage": "C9001/26 NOTAMN\nA) SPHY\nB) 2612201200\nC) 2612301800 EST\nE) APAPI RWY 21 INOP",
        }
        self.assertTrue(core.has_est_flag(est_obj))
        self.assertTrue(core.fmt_local(est_obj["endDate"], include_est=True, n_obj=est_obj).endswith("EST"))
        self.assertTrue(core.fmt_utc(est_obj["endDate"], include_est=True, n_obj=est_obj).endswith("EST"))

        future_obj = {
            "notamNumber": "A4157/26",
            "facilityDesignator": "SPSO",
            "startDate": "2027-01-06 05:01:00",
            "endDate": "2027-03-06 05:01:00",
            "icaoMessage": "A4157/26 NOTAMN A) SPSO B) 2701060501 C) 2703060501 E) TWY E CLSD BTN TWY C AND TWY D DUE TO WIP. TWY C AND D AVBL",
        }
        self.assertTrue(core.is_scheduled_future(future_obj, self.cutoff))
        summary = core.translate_icao_to_spanish(future_obj, cutoff_utc=self.cutoff, for_table=True)
        self.assertIn("[PROGRAMADO]", summary)
        ini, dias, _ = core.resolve_notam_history("A4157/26", future_obj, {"A4157/26": future_obj}, date(2026, 12, 23), self.cutoff)
        self.assertEqual(dias, "Prog.")

    def test_02_block_intersections_day_only_night_only_and_both_distinct_windows(self):
        """Aviso solo DÍA, solo NOCHE y uno que intersecta ambos bloques con horas distintas."""
        only_day = {
            "notamNumber": "A4052/26",
            "facilityDesignator": "SPJC",
            "startDate": "2026-12-14 14:00:00",
            "endDate": "2026-12-31 23:00:00",
            "icaoMessage": "A4052/26 NOTAMN A) SPJC B) 2612141400 C) 2612312300 D) 1200-2300 E) TAXI LANE T BLUE BTN ACFT STAND 601 AND ACFT STAND 202 LTD DUE WIP. PILOTS CTN TAX.",
        }
        s_day = core.evaluate_notam_schedule(only_day, cutoff_utc=self.cutoff)
        self.assertTrue(s_day["intersects_day"])
        self.assertFalse(s_day["intersects_night"])
        self.assertEqual(s_day["day_windows_utc"], "12:00–23:00 UTC")

        only_night = {
            "notamNumber": "A3911/26",
            "facilityDesignator": "SPJC",
            "startDate": "2026-12-04 05:00:00",
            "endDate": "2027-03-04 11:00:00",
            "icaoMessage": "A3911/26 NOTAMN A) SPJC B) 2612040500 C) 2703041100 D) 0500-1100 E) RWY 16L NOT AVBL DUE TO OPERATIONAL REASONS, EXC EMERG FLT",
        }
        s_night = core.evaluate_notam_schedule(only_night, cutoff_utc=self.cutoff)
        self.assertFalse(s_night["intersects_day"])
        self.assertTrue(s_night["intersects_night"])
        self.assertEqual(s_night["night_windows_utc"], "05:00–11:00 UTC")

        both_blocks = {
            "notamNumber": "A3921/26",
            "facilityDesignator": "SPJC",
            "startDate": "2026-12-04 20:01:00",
            "endDate": "2027-03-03 10:59:00",
            "icaoMessage": "A3921/26 NOTAMN A) SPJC B) 2612042001 C) 2703031059 D) 2301-1059 E) WHEN RWY 16L/34R IN USE UNIDIRECTIONAL (WEST TO EAST) TWY L5 AND TWY D - TAX ACFT SHALL HOLD SHORT OF CAT I MARKING AND WAIT FOR ATC INSTRUCTIONS, TAX ACFT MUST ENSURE TO CROSS CAT I MARKINGS/SIGNS BFR REP RWY VACATED",
        }
        s_both = core.evaluate_notam_schedule(both_blocks, cutoff_utc=self.cutoff)
        self.assertTrue(s_both["intersects_day"])
        self.assertTrue(s_both["intersects_night"])
        self.assertEqual(s_both["day_windows_utc"], "23:01–00:00 UTC")
        self.assertEqual(s_both["night_windows_utc"], "00:00–10:59 UTC")

    def test_03_calendars_midnight_weekdays_year_rollover_no_d_and_unparseable_d(self):
        """Cruce de medianoche, días concretos, lunes-viernes, cambio de mes/año, sin D) y D) no interpretable."""
        year_rollover = {
            "notamNumber": "A4063/26",
            "facilityDesignator": "SPJC",
            "startDate": "2026-12-15 17:42:00",
            "endDate": "2027-01-25 04:59:00",
            "icaoMessage": "A4063/26 NOTAMN A) SPJC B) 2612151742 C) 2701250459 D) DEC 15-19 1100-1659 2301-0459 20-31 1100-0459 JAN 01-25 1100-0459 E) RWY 16R AVBL LDG ONLY AND RWY 16L AVBL TKOF ONLY, EXC HEAD, MEDEVAC AND MEDICAL TRANSPORTATION FLT",
        }
        s_roll = core.evaluate_notam_schedule(year_rollover, cutoff_utc=self.cutoff)
        self.assertTrue(s_roll["parsed_ok"])
        self.assertTrue(s_roll["intersects_day"])
        self.assertTrue(s_roll["intersects_night"])
        self.assertEqual(s_roll["day_windows_utc"], "12:00–00:00 UTC")
        self.assertIn("00:00–04:59", s_roll["night_windows_utc"])
        self.assertIn("11:00–12:00", s_roll["night_windows_utc"])
        self.assertIn("enero", s_roll["card_schedule_utc"])

        weekdays = {
            "notamNumber": "A9002/26",
            "facilityDesignator": "SPJC",
            "startDate": "2026-12-21 00:00:00",
            "endDate": "2027-01-10 23:59:00",
            "icaoMessage": "A9002/26 NOTAMN A) SPJC B) 2612210000 C) 2701102359 D) MON-FRI 1300-1700 E) WIP STRIP RWY 16R",
        }
        s_wd = core.evaluate_notam_schedule(weekdays, cutoff_utc=self.cutoff)
        self.assertTrue(s_wd["parsed_ok"])
        self.assertTrue(s_wd["intersects_day"])
        self.assertFalse(s_wd["intersects_night"])
        self.assertIn("lunes a viernes", s_wd["card_schedule_utc"])
        # Sábado 2026-12-26 no debe activar MON-FRI
        s_sat = core.evaluate_notam_schedule(weekdays, cutoff_utc=self.cutoff, target_date_utc=date(2026, 12, 26))
        self.assertFalse(s_sat["active_on_target_date"])

        short_no_d = {
            "notamNumber": "A9003/26",
            "facilityDesignator": "SPJC",
            "startDate": "2026-12-24 06:30:00",
            "endDate": "2026-12-24 09:30:00",
            "icaoMessage": "A9003/26 NOTAMN A) SPJC B) 2612240630 C) 2612240930 E) TWY M CLSD DUE TO WIP",
        }
        s_nod = core.evaluate_notam_schedule(short_no_d, cutoff_utc=self.cutoff)
        self.assertFalse(s_nod["intersects_day"])
        self.assertTrue(s_nod["intersects_night"])
        self.assertEqual(s_nod["night_windows_utc"], "06:30–09:30 UTC")

        unparsed_d = {
            "notamNumber": "A9004/26",
            "facilityDesignator": "SPJC",
            "startDate": "2026-12-20 00:00:00",
            "endDate": "2026-12-30 23:59:00",
            "icaoMessage": "A9004/26 NOTAMN A) SPJC B) 2612200000 C) 2612302359 D) SR-SS EXC HOL E) WIP STRIP RWY 16R",
        }
        s_unp = core.evaluate_notam_schedule(unparsed_d, cutoff_utc=self.cutoff)
        self.assertFalse(s_unp["parsed_ok"])
        self.assertIn("SR-SS EXC HOL", s_unp["card_schedule_utc"])
        self.assertIn("Pendiente de revisión", s_unp["card_schedule_utc"])

    def test_04_symbols_only_closures_have_strokes_gates_works_procedures_are_points(self):
        """Solo cierres llevan trazo rojo; puertas cerradas punto rojo; obras/limitaciones punto ámbar; procedimientos punto azul."""
        proc_n = {
            "notamNumber": "A3905/26",
            "facilityDesignator": "SPJC",
            "startDate": "2026-12-04 02:36:00",
            "endDate": "2027-01-31 23:59:00",
            "icaoMessage": "A3905/26 NOTAMN A) SPJC B) 2612040236 C) 2701312359 D) 1101-0459 E) RWY 16L AVBL FOR LDG FOR ALL FLT DEST MIL OR POLICE APN",
        }
        r_proc = core.classify_surface_record(proc_n, cutoff_utc=self.cutoff)
        self.assertEqual(r_proc["tone"], "blue")
        self.assertEqual(r_proc["segments"], [])
        self.assertTrue(len(r_proc["points"]) >= 1)

        limit_n = {
            "notamNumber": "A3881/26",
            "facilityDesignator": "SPJC",
            "startDate": "2026-12-02 12:55:00",
            "endDate": "2027-03-02 23:59:00",
            "icaoMessage": "A3881/26 NOTAMN A) SPJC B) 2612021255 C) 2703022359 E) TWY L BTN TWY L5 AND TWY L7 NOT AVBL FOR TAX CAT D AND CAT E ACFT. RWY 34R AVBL FOR CAT D AND CAT E ACFT VIA TWY F.",
        }
        r_lim = core.classify_surface_record(limit_n, cutoff_utc=self.cutoff)
        self.assertEqual(r_lim["tone"], "amber")
        self.assertEqual(r_lim["segments"], [])
        self.assertTrue(len(r_lim["points"]) == 1)

        gate_n = {
            "notamNumber": "A9005/26",
            "facilityDesignator": "SPJC",
            "startDate": "2026-12-23 06:30:00",
            "endDate": "2026-12-25 09:30:00",
            "icaoMessage": "A9005/26 NOTAMN A) SPJC B) 2612230630 C) 2612250930 D) 0630-0930 E) GATE TRANSFER M2 CLSD DUE TO WIP",
        }
        r_gate = core.classify_surface_record(gate_n, cutoff_utc=self.cutoff)
        self.assertEqual(r_gate["tone"], "red")
        self.assertEqual(r_gate["segments"], [])
        self.assertEqual(len(r_gate["points"]), 1)

        v3_v5_n = {
            "notamNumber": "A9006/26",
            "facilityDesignator": "SPJC",
            "startDate": "2026-12-23 06:30:00",
            "endDate": "2026-12-25 09:30:00",
            "icaoMessage": "A9006/26 NOTAMN A) SPJC B) 2612230630 C) 2612250930 D) 0630-0930 E) TWY U BTN TWY Q AND U1 CLSD, GATE TRANSFER U1 NOT AVBL AND TWY V5 CLSD AND TWY V3 CLSD",
        }
        r_v35 = core.classify_surface_record(v3_v5_n, cutoff_utc=self.cutoff)
        self.assertEqual(r_v35["tone"], "red")
        lbl_texts = [x[2] for x in r_v35["extra_labels"]]
        self.assertTrue(any("V3" in t for t in lbl_texts))
        self.assertTrue(any("V5" in t for t in lbl_texts))

        svg = core._render_record_svg_elements([r_proc, r_lim, r_gate, r_v35])
        # Ninguna línea (<line>) debe tener color distinto a COLOR_CLOSURE (#c53929)
        import re as _re
        line_strokes = _re.findall(r'<line\b[^>]*stroke="([^"]+)"', svg)
        self.assertTrue(len(line_strokes) > 0)
        for st in line_strokes:
            self.assertEqual(st.lower(), core.COLOR_CLOSURE.lower())

    def test_05_unknown_geometry_and_notamr_history_verification(self):
        """Geometría desconocida informada expresamente; NOTAMR sin historial no inventa origen."""
        unk = {
            "notamNumber": "A9010/26",
            "facilityDesignator": "SPJC",
            "startDate": "2026-12-23 12:00:00",
            "endDate": "2026-12-26 18:00:00",
            "icaoMessage": "A9010/26 NOTAMN A) SPJC B) 2612231200 C) 2612261800 E) TWY Z9 CLSD DUE TO WIP",
        }
        r_unk = core.classify_surface_record(unk, cutoff_utc=self.cutoff)
        self.assertFalse(r_unk["geometry_known"])
        self.assertIn("no disponible", r_unk["geometry_note"])

        notamr = {
            "notamNumber": "A9020/26",
            "facilityDesignator": "SPHI",
            "startDate": "2026-12-20 12:00:00",
            "endDate": "2026-12-30 12:00:00",
            "icaoMessage": "A9020/26 NOTAMR A8500/26 A) SPHI B) 2612201200 C) 2612301200 E) VOR/DME U/S",
        }
        # Sin eslabón A8500/26 en el historial -> debe marcar (s/v) y 's/v', nunca inventar antigüedad
        ini, dias, unv = core.resolve_notam_history(
            "A9020/26", notamr, {"A9020/26": notamr}, date(2026, 12, 23), self.cutoff,
            history_fetcher=lambda _nid, _cache: None,
        )
        self.assertTrue(unv)
        self.assertIn("s/v", ini)
        self.assertEqual(dias, "s/v")

        # Con cadena completa A9020/26 -> A8500/26 (NOTAMR A8000/26) -> A8000/26 (NOTAMN del 2026-12-03)
        hist_db = {
            "A8500/26": {
                "notamNumber": "A8500/26",
                "startDate": "2026-12-10 12:00:00",
                "icaoMessage": "A8500/26 NOTAMR A8000/26 A) SPHI B) 2612101200 C) 2612201200 E) VOR/DME U/S",
            },
            "A8000/26": {
                "notamNumber": "A8000/26",
                "startDate": "2026-12-03 15:00:00",
                "icaoMessage": "A8000/26 NOTAMN A) SPHI B) 2612031500 C) 2612101200 E) VOR/DME U/S",
            },
        }
        ini2, dias2, unv2 = core.resolve_notam_history(
            "A9020/26", notamr, {"A9020/26": notamr}, date(2026, 12, 23), self.cutoff,
            history_fetcher=lambda nid, _cache: hist_db.get(nid),
        )
        self.assertFalse(unv2)
        self.assertEqual(ini2, "A8000/26")
        self.assertEqual(dias2, "20")

    def test_06_pib_end_to_end_extraction_and_two_page_pdf_plus_pngs(self):
        """Flujo por PIB: extracción trazable por sección (sin contaminar por menciones), PDF 2 páginas y PNGs."""
        with tempfile.TemporaryDirectory(prefix="pib_test_") as tmpdir:
            tmp = Path(tmpdir)
            pib_pdf = tmp / "PIB_SINTETICO_PRUEBA.pdf"
            c = rl_canvas.Canvas(str(pib_pdf), pagesize=(595, 842))
            lines = [
                "CORPAC S.A. - AIS PERU",
                "Boletin al 23/12/2026 14:00:00",
                "Se encontraron 5 Mensajes",
                "PERU - SPJC - LIMA / JORGE CHAVEZ",
                "A3523/26 | NOTAMN B) 2611030115 C) 2701312359 E) ALL ACFT TKOF FM RWY 16L MUST FLW NEXT INSTRUCTION:",
                "DO NOT CONSIDER TWY L1 AS HLDG POINT. HLDG POINT RWY 16L IS LOCATED ON TWY L. ALL ACFT DO NOT PASS HLDG POINT WO PREVIOUS AUTH FM ATC.",
                "A4052/26 | NOTAMN B) 2612141400 C) 2612312300 D) 1200-2300 E) TAXI LANE T BLUE BTN ACFT STAND 601 AND ACFT STAND 202 LTD DUE WIP. PILOTS CTN TAX.",
                "A3911/26 | NOTAMN B) 2612040500 C) 2703041100 D) 0500-1100 E) RWY 16L NOT AVBL DUE TO OPERATIONAL REASONS, EXC EMERG FLT",
                "PERU - SPZO - CUSCO / VELASCO ASTETE",
                "A4156/26 | NOTAMN B) 2612222045 C) 2703221300 E) 180 DEG TURN ON RWY 10/28 IS NOT ALLOWED IN ORDER TO AVOID ASPHALTIC LAYER DETERIORATION",
                "PERU - SPJR - CAJAMARCA",
                "C3975/26 | NOTAMN B) 2611251000 C) 2702252359 E) TODO FPL SPJR-SPJC CONSIGNAR RTE VATES UT350 ATATU. REF AMDT AIP 35/2026",
                "***FIN DE REPORTE***",
            ]
            y = 800
            c.setFont("Helvetica", 9)
            for ln in lines:
                c.drawString(36, y, ln)
                y -= 16
            c.showPage()
            c.save()

            out_root = tmp / "output" / "pdf"
            trace = generate_pib_edition(
                pib_pdf_path=pib_pdf,
                output_root=out_root,
                assets_dir=REPO_ROOT / "assets",
                cutoff_utc=self.cutoff,
                dpi_scale=2.0,
            )
            self.assertEqual(trace["declared_message_count"], 5)
            self.assertEqual(trace["extracted_message_count"], 5)
            # C3975/26 menciona SPJC pero pertenece a sección SPJR: NO debe entrar en SPJC
            spjc_ids = {r["id"] for r in trace["spjc_included"]}
            self.assertEqual(spjc_ids, {"A3523/26", "A4052/26", "A3911/26"})
            spzo_ids = {r["id"] for r in trace["spzo_included"]}
            self.assertEqual(spzo_ids, {"A4156/26"})
            self.assertEqual(trace["pdf_pages"], 2)
            self.assertTrue(Path(trace["pdf_output"]).is_file())
            for png_p in trace["png_outputs"]:
                self.assertTrue(Path(png_p).is_file())

    def test_07_drive_oauth_cleanup_only_trashes_daily_reports_older_than_7_days(self):
        """Limpieza OAuth (>7 días) envía a papelera solo YYMMDD REPORTE NOTAMS... vencidos y preserva maestros y recientes."""
        import io
        trashed_ids = []

        sample_files = [
            {"id": "old_1", "name": "261202 REPORTE NOTAMS ANS.pdf"},
            {"id": "old_2", "name": "261215 REPORTE NOTAMS ANS.pdf"},
            {"id": "border_keep", "name": "261216 REPORTE NOTAMS ANS.pdf"},
            {"id": "today_keep", "name": "261223 REPORTE NOTAMS ANS.pdf"},
            {"id": "master_xlsx", "name": "REPORTE NOTAMS ANS.xlsx"},
            {"id": "backup_xlsx", "name": "REPORTE NOTAMS ANS_backup_261019.xlsx"},
            {"id": "catalog_xlsx", "name": "Indicadores de Lugar CTNAV.xlsx"},
        ]

        class FakeResp:
            def __init__(self, obj):
                self._buf = io.BytesIO(json.dumps(obj).encode("utf-8"))
            def read(self, *a):
                return self._buf.read(*a)
            def __enter__(self):
                return self
            def __exit__(self, *a):
                return False

        def fake_opener(req, timeout=30):
            if req.get_method() == "GET":
                return FakeResp({"files": sample_files})
            if req.get_method() == "PATCH":
                fid = req.full_url.split("/files/")[1].split("?")[0]
                body = json.loads(req.data.decode("utf-8"))
                self.assertEqual(body, {"trashed": True})
                trashed_ids.append(fid)
                return FakeResp({"id": fid, "trashed": True})
            raise AssertionError(f"Unexpected method {req.get_method()}")

        count = core.limpiar_archivos_antiguos_drive_api(
            {"Authorization": "Bearer test"}, "folder123", date(2026, 12, 23), dias_retencion=7, opener=fake_opener
        )
        self.assertEqual(count, 2)
        self.assertEqual(trashed_ids, ["old_1", "old_2"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
