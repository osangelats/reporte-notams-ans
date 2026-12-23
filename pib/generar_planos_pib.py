"""
Generador trazable de planos de superficie (SPJC y SPZO) a partir de un PIB PDF oficial.
- Fuente primaria exclusiva: el archivo PIB PDF proporcionado (nunca consulta CTNAV ni
  reutiliza un PIB anterior en silencio).
- Ejecuta extraer_pib.extract(), verifica el conteo declarado vs extraído y conserva
  inventario.json, texto_original.txt y trazabilidad_pib.json.
- Selecciona estrictamente por sección SPJC y SPZO (una mención en otra sección no cambia
  su pertenencia).
- Genera en output/pdf/AAAA-MM-DD_HHMM/ (sin sobrescribir ediciones previas):
    * Planos_Superficies_SPJC_SPZO.pdf (PDF conjunto de 2 páginas: Lima y Cusco)
    * SPJC_Lima.png (PNG de alta resolución ~300 DPI)
    * SPZO_Cusco.png (PNG de alta resolución ~300 DPI)
"""

import argparse
import html
import json
import os
import re
import sys
from datetime import date, datetime, time, timedelta, timezone
from pathlib import Path

import pypdfium2 as pdfium

REPO_ROOT = Path(__file__).resolve().parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

import generar_reporte_unificado as core
from pib.extraer_pib import extract as extract_pib


def parse_pib_record_to_notam(record):
    """
    Convierte un registro crudo de extraer_pib.py a un diccionario NOTAM normalizado
    conservando texto original, B), C), D), E), PERM, EST y relaciones NOTAMR/NOTAMC.
    """
    nid = str(record["id"]).strip().upper()
    aerodrome = str(record["aerodrome"] or "").strip().upper()
    raw_text = str(record["raw_text"])

    # Quitar el prefijo 'A1234/26 | ' de la primera línea manteniendo el texto OACI íntegro
    cleaned_icao = re.sub(r"^([A-Z]\d{4}/\d{2})\s*\|\s*", r"\1 ", raw_text, count=1)
    if f"A) {aerodrome}" not in cleaned_icao.upper() and not re.search(r"\bA\)\s*[A-Z]{4}\b", cleaned_icao):
        # Algunos formatos tabulares de PIB omiten 'A) SPJC' porque ya figura en el encabezado de sección
        cleaned_icao = re.sub(
            r"^([A-Z]\d{4}/\d{2}(?:\s+NOTAM[NRC](?:\s+[A-Z]\d{4}/\d{2})?)?)",
            rf"\1 A) {aerodrome}",
            cleaned_icao,
            count=1,
        )

    b_raw = core.extract_item_b_raw(cleaned_icao)
    c_raw = core.extract_item_c_raw(cleaned_icao)

    # Soportar también fechas impresas en formato DD/MM/YYYY HH:MM o YYYY-MM-DD HH:MM si el PIB las trae así
    b_dt = core.parse_utc(b_raw)
    if b_dt is None:
        m_b_alt = re.search(r"\bB\)\s*(\d{2}/\d{2}/\d{4}\s+\d{2}:\d{2}|\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}(?::\d{2})?)", cleaned_icao)
        if m_b_alt:
            val = m_b_alt.group(1)
            for fmt in ("%d/%m/%Y %H:%M", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
                try:
                    b_dt = datetime.strptime(val, fmt).replace(tzinfo=timezone.utc)
                    break
                except ValueError:
                    pass

    is_perm = bool(re.search(r"\bC\)\s*PERM\b|\bPERM\b", c_raw or "", re.I)) or (
        not c_raw and bool(re.search(r"\bPERM\b", cleaned_icao.split("E)")[0]))
    )
    has_est = bool(re.search(r"\bEST\b", c_raw or "", re.I))

    c_dt = None if is_perm else core.parse_utc(c_raw)
    if c_dt is None and not is_perm:
        m_c_alt = re.search(
            r"\bC\)\s*(\d{2}/\d{2}/\d{4}\s+\d{2}:\d{2}|\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}(?::\d{2})?)(\s*EST)?",
            cleaned_icao,
            re.I,
        )
        if m_c_alt:
            val = m_c_alt.group(1)
            has_est = has_est or bool(m_c_alt.group(2))
            for fmt in ("%d/%m/%Y %H:%M", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M"):
                try:
                    c_dt = datetime.strptime(val, fmt).replace(tzinfo=timezone.utc)
                    break
                except ValueError:
                    pass

    start_str = b_dt.strftime("%Y-%m-%d %H:%M:%S") if b_dt else b_raw
    if is_perm:
        end_str = "PERM"
    elif c_dt:
        end_str = c_dt.strftime("%Y-%m-%d %H:%M:%S") + (" EST" if has_est else "")
    else:
        end_str = c_raw or "PERM"

    return {
        "notamNumber": nid,
        "facilityDesignator": aerodrome,
        "section_name": record.get("section_name"),
        "page_start": record.get("page_start"),
        "startDate": start_str,
        "endDate": end_str,
        "issueDate": "",
        "icaoMessage": cleaned_icao,
        "raw_pib_text": raw_text,
    }


def allocate_edition_dir(base_out_dir: Path, stamp_local: datetime) -> Path:
    base_out_dir.mkdir(parents=True, exist_ok=True)
    stem = stamp_local.strftime("%Y-%m-%d_%H%M")
    candidate = base_out_dir / stem
    if not candidate.exists():
        candidate.mkdir(parents=True, exist_ok=False)
        return candidate
    sec_candidate = base_out_dir / stamp_local.strftime("%Y-%m-%d_%H%M%S")
    if not sec_candidate.exists():
        sec_candidate.mkdir(parents=True, exist_ok=False)
        return sec_candidate
    idx = 2
    while True:
        numbered = base_out_dir / f"{stem}_{idx}"
        if not numbered.exists():
            numbered.mkdir(parents=True, exist_ok=False)
            return numbered
        idx += 1


def generate_pib_edition(
    pib_pdf_path: Path,
    output_root: Path = None,
    assets_dir: Path = None,
    cutoff_utc: datetime = None,
    target_date_utc: date = None,
    dpi_scale: float = 4.17,
):
    pib_pdf_path = Path(pib_pdf_path)
    if not pib_pdf_path.is_file():
        raise FileNotFoundError(
            f"Falta el PIB adjunto en '{pib_pdf_path}'. No se reutiliza un PIB antiguo ni se consulta CTNAV."
        )

    data, whole_text = extract_pib(pib_pdf_path)
    if data["declared_message_count"] is not None and data["declared_message_count"] != data["extracted_message_count"]:
        raise RuntimeError(
            f"Conteo extraído ({data['extracted_message_count']}) difiere del declarado en el PIB "
            f"({data['declared_message_count']}). Generación detenida para revisión."
        )

    now_utc = cutoff_utc or datetime.now(timezone.utc)
    now_local = now_utc.astimezone(core.LIMA_TZ)
    today_date = now_local.date()
    days_back = 3 if today_date.weekday() == 0 else 1
    cutoff_local_dt = datetime.combine(today_date - timedelta(days=days_back), time(18, 0), tzinfo=core.LIMA_TZ)

    out_root = Path(output_root) if output_root else (REPO_ROOT / "output" / "pdf")
    edition_dir = allocate_edition_dir(out_root, now_local)
    assets_path = Path(assets_dir) if assets_dir else (REPO_ROOT / "assets")

    # Guardar trazabilidad primaria obligatoria del PIB
    (edition_dir / "inventario.json").write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    (edition_dir / "texto_original.txt").write_text(whole_text, encoding="utf-8")

    # Seleccionar EXCLUSIVAMENTE por sección SPJC y SPZO
    target_raw = [r for r in data["records"] if r.get("aerodrome") in ("SPJC", "SPZO")]
    parsed_targets = [parse_pib_record_to_notam(r) for r in target_raw]

    canceled_ids = set()
    replaced_ids = set()
    for n in parsed_targets:
        kind, target_id = core.extract_notam_kind_and_target(n["icaoMessage"])
        if kind == "NOTAMC" and target_id:
            canceled_ids.add((n["facilityDesignator"], target_id))
        elif kind == "NOTAMR" and target_id:
            replaced_ids.add((n["facilityDesignator"], target_id))

    spjc_records = []
    spzo_records = []
    excluded_expired = []
    excluded_non_surface = []

    for n in parsed_targets:
        nid = n["notamNumber"]
        icao = n["facilityDesignator"]
        kind, _ = core.extract_notam_kind_and_target(n["icaoMessage"])
        if kind == "NOTAMC" or (icao, nid) in canceled_ids or (icao, nid) in replaced_ids:
            excluded_expired.append({"id": nid, "aerodrome": icao, "reason": "cancelado_o_reemplazado_en_pib"})
            continue

        if not core.is_perm_notam(n):
            end_dt = core.parse_utc(n["endDate"])
            if end_dt is not None and end_dt <= now_utc:
                excluded_expired.append({"id": nid, "aerodrome": icao, "endDate": n["endDate"], "reason": "vencido_frente_a_corte_utc"})
                continue

        item_e = core.extract_item_e(n["icaoMessage"])
        if not core.is_surface_notice_spjc_spzo(icao, item_e):
            excluded_non_surface.append({"id": nid, "aerodrome": icao, "item_e": item_e[:180]})
            continue

        rec = core.classify_surface_record(n, cutoff_utc=now_utc, target_date_utc=target_date_utc)
        if target_date_utc is not None and not rec["schedule"]["active_on_target_date"]:
            excluded_expired.append({"id": nid, "aerodrome": icao, "reason": f"fuera_de_fecha_objetivo_{target_date_utc}"})
            continue

        if icao == "SPJC":
            spjc_records.append(rec)
        else:
            spzo_records.append(rec)

    logo_uri = core.img_to_data_uri(str(assets_path / "logo_dgac.png"))
    spjc_bg_uri = core.img_to_data_uri(str(assets_path / "spjc_map_bg.png"))
    spzo_bg_uri = core.img_to_data_uri(str(assets_path / "spzo_map_bg.png"))

    bulletin_ts = data["bulletin_timestamp_as_printed"] or pib_pdf_path.name
    source_label = f"PIB oficial ({bulletin_ts} · SHA256 {data['sha256'][:12]})"
    fecha_ddmmyy = now_local.strftime("%d/%m/%y")
    fecha_larga = f"{today_date.day:02d} de {core.MESES_ES[today_date.month]} del {today_date.year}"
    corte_label = f"{now_utc.strftime('%d/%m/%y %H:%M')} UTC"

    # Si hay >12 tarjetas en SPJC, compactar levemente tipografía para garantizar 2 páginas exactas (Lima p.1, Cusco p.2)
    extra_compact_css = ""
    if len(spjc_records) > 12:
        extra_compact_css = """
        .spjc-map-grid .canvas-svg { max-height: 70mm !important; }
        .mcard { padding: 1.8px 3.5px; line-height: 1.1; }
        .mcard-head { font-size: 6.2px; }
        .mcard-body { font-size: 5.8px; }
        .mcard-sched { font-size: 5.5px; }
        """

    maps_html = core.build_maps_pages_html(
        spjc_records=spjc_records,
        spzo_records=spzo_records,
        logo_uri=logo_uri,
        spjc_bg_uri=spjc_bg_uri,
        spzo_bg_uri=spzo_bg_uri,
        fecha_larga=fecha_larga,
        fecha_ddmmyy=fecha_ddmmyy,
        corte_label=corte_label,
        source_label=source_label,
        today_date=today_date,
        cutoff_local_dt=cutoff_local_dt,
        link_to_annex=False,
    )

    html_doc = f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<title>Restricciones en Superficie SPJC y SPZO - PIB {html.escape(bulletin_ts)}</title>
<style>
  {core.build_common_css()}
  {extra_compact_css}
</style>
</head>
<body>
{maps_html}
</body>
</html>
"""

    html_path = edition_dir / "planos_pib.html"
    html_path.write_text(html_doc, encoding="utf-8")

    pdf_path = edition_dir / "Planos_Superficies_SPJC_SPZO.pdf"
    core.render_html_to_pdf(str(html_path), str(pdf_path))

    doc = pdfium.PdfDocument(str(pdf_path))
    page_count = len(doc)
    spjc_png = edition_dir / "SPJC_Lima.png"
    spzo_png = edition_dir / "SPZO_Cusco.png"

    if page_count < 2:
        raise RuntimeError(f"El PDF de planos PIB generó {page_count} página(s); se esperaban al menos 2 (Lima y Cusco).")

    # Página 1: Lima SPJC; última página: Cusco SPZO (exactamente 2 páginas en condiciones normales)
    doc[0].render(scale=dpi_scale).to_pil().save(spjc_png)
    doc[page_count - 1].render(scale=dpi_scale).to_pil().save(spzo_png)
    extra_pngs = []
    if page_count > 2:
        for idx in range(1, page_count - 1):
            extra_p = edition_dir / f"SPJC_Lima_continuacion_{idx+1}.png"
            doc[idx].render(scale=dpi_scale).to_pil().save(extra_p)
            extra_pngs.append(str(extra_p))

    trace = {
        "product": "Edición de planos de superficie por PIB",
        "source_file": data["source_file"],
        "source_sha256": data["sha256"],
        "bulletin_timestamp_as_printed": data["bulletin_timestamp_as_printed"],
        "declared_message_count": data["declared_message_count"],
        "extracted_message_count": data["extracted_message_count"],
        "cutoff_utc": now_utc.isoformat(),
        "target_date_utc": target_date_utc.isoformat() if target_date_utc else None,
        "pdf_output": str(pdf_path),
        "pdf_pages": page_count,
        "png_outputs": [str(spjc_png), *extra_pngs, str(spzo_png)],
        "spjc_surface_count": len(spjc_records),
        "spjc_day_count": sum(1 for r in spjc_records if r["schedule"]["intersects_day"] or not r["schedule"]["parsed_ok"]),
        "spjc_night_count": sum(1 for r in spjc_records if r["schedule"]["intersects_night"] or not r["schedule"]["parsed_ok"]),
        "spzo_surface_count": len(spzo_records),
        "spjc_included": [
            {
                "id": r["id"],
                "page_start": r["raw"].get("page_start"),
                "tone": r["tone"],
                "kind": r["kind"],
                "title": r["title"],
                "geometry_known": r["geometry_known"],
                "geometry_note": r["geometry_note"],
                "schedule_parsed_ok": r["schedule"]["parsed_ok"],
                "is_scheduled_future": r["schedule"]["is_scheduled"],
                "intersects_day": r["schedule"]["intersects_day"],
                "intersects_night": r["schedule"]["intersects_night"],
                "day_windows_utc": r["schedule"]["day_windows_utc"],
                "night_windows_utc": r["schedule"]["night_windows_utc"],
            }
            for r in spjc_records
        ],
        "spzo_included": [
            {
                "id": r["id"],
                "page_start": r["raw"].get("page_start"),
                "tone": r["tone"],
                "kind": r["kind"],
                "title": r["title"],
                "geometry_known": r["geometry_known"],
                "geometry_note": r["geometry_note"],
                "schedule_parsed_ok": r["schedule"]["parsed_ok"],
                "is_scheduled_future": r["schedule"]["is_scheduled"],
            }
            for r in spzo_records
        ],
        "excluded_expired_or_canceled": excluded_expired,
        "excluded_non_surface": excluded_non_surface,
    }
    (edition_dir / "trazabilidad_pib.json").write_text(
        json.dumps(trace, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return trace


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("pib_pdf", type=Path, help="Ruta al archivo PDF del PIB más reciente")
    ap.add_argument("--output-root", type=Path, default=REPO_ROOT / "output" / "pdf")
    ap.add_argument("--cutoff-utc", type=str, default="", help="Corte UTC opcional ISO (ej. 2026-12-23T14:00:00Z)")
    ap.add_argument("--target-date", type=str, default="", help="Filtro adicional opcional de fecha UTC (YYYY-MM-DD)")
    args = ap.parse_args()

    cutoff_dt = None
    if args.cutoff_utc:
        s = args.cutoff_utc.strip().replace("Z", "+00:00")
        cutoff_dt = datetime.fromisoformat(s).astimezone(timezone.utc)

    t_date = date.fromisoformat(args.target_date.strip()) if args.target_date else None
    result = generate_pib_edition(
        args.pib_pdf,
        output_root=args.output_root,
        cutoff_utc=cutoff_dt,
        target_date_utc=t_date,
    )
    print(json.dumps({
        "edition_pdf": result["pdf_output"],
        "pdf_pages": result["pdf_pages"],
        "png_outputs": result["png_outputs"],
        "spjc_surface_count": result["spjc_surface_count"],
        "spzo_surface_count": result["spzo_surface_count"],
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
