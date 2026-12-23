"""Extrae registros de un PIB PDF oficial sin alterar sus textos ni horarios operacionales."""
import argparse
import hashlib
import json
import re
from pathlib import Path
from pypdf import PdfReader

ROOT = Path(__file__).resolve().parent.parent


def extract(path: Path):
    path = Path(path)
    if not path.is_file():
        raise FileNotFoundError(
            f"No existe el archivo PIB '{path}'. Proporcione el PIB más reciente; no se reutiliza uno anterior ni CTNAV."
        )
    raw = path.read_bytes()
    reader = PdfReader(str(path))
    records = []
    current = None
    airport = None
    airport_name = None
    all_text = []

    def flush():
        nonlocal current
        if current:
            current["raw_text"] = "\n".join(current.pop("_lines")).strip()
            records.append(current)
            current = None

    for page_num, page in enumerate(reader.pages, 1):
        content = page.extract_text() or ""
        all_text.append(content)
        for line in content.splitlines():
            stripped = line.strip()
            section = re.match(r"^PERU\s*-\s*([A-Z]{4})\s*-\s*(.+)$", stripped)
            entry = re.match(r"^([A-Z]\d{4}/\d{2})\s*\|\s*(.*)$", stripped)
            if section:
                flush()
                airport, airport_name = section.groups()
            elif entry:
                flush()
                current = {
                    "id": entry.group(1),
                    "aerodrome": airport,
                    "section_name": airport_name,
                    "page_start": page_num,
                    "_lines": [stripped],
                }
            elif current and stripped and not stripped.startswith("***FIN DE REPORTE"):
                current["_lines"].append(stripped)
    flush()

    whole = "\n\n".join(all_text)
    bulletin = re.search(r"Boletin al\s+(\d{2}/\d{2}/\d{4})\s+(\d{2}:\d{2}:\d{2})", whole, re.I)
    declared = re.search(r"Se encontraron\s+(\d+)\s+Mensaje", whole, re.I)
    data = {
        "source_file": str(path.resolve()),
        "sha256": hashlib.sha256(raw).hexdigest(),
        "pages": len(reader.pages),
        "bulletin_timestamp_as_printed": " ".join(bulletin.groups()) if bulletin else None,
        "timestamp_timezone": "not specified by extractor; preserve as printed",
        "declared_message_count": int(declared.group(1)) if declared else None,
        "extracted_message_count": len(records),
        "records": records,
        "target_records": [r for r in records if r["aerodrome"] in ("SPJC", "SPZO")],
    }
    return data, whole


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("pdf", type=Path, help="Ruta al PDF del PIB más reciente")
    ap.add_argument("--output-dir", type=Path, default=ROOT / "output" / "pib")
    args = ap.parse_args()
    data, text = extract(args.pdf)
    stamp = (
        (data["bulletin_timestamp_as_printed"] or args.pdf.stem)
        .replace("/", "-")
        .replace(":", "")
        .replace(" ", "_")
    )
    dest = args.output_dir / stamp
    dest.mkdir(parents=True, exist_ok=True)
    (dest / "inventario.json").write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    (dest / "texto_original.txt").write_text(text, encoding="utf-8")
    print(
        json.dumps(
            {
                "pages": data["pages"],
                "declared": data["declared_message_count"],
                "extracted": data["extracted_message_count"],
                "SPJC": sum(r["aerodrome"] == "SPJC" for r in data["records"]),
                "SPZO": sum(r["aerodrome"] == "SPZO" for r in data["records"]),
                "output": str(dest),
            },
            ensure_ascii=False,
        )
    )
    if data["declared_message_count"] is not None and data["declared_message_count"] != data["extracted_message_count"]:
        raise SystemExit("Conteo distinto al declarado: revisar extracción antes de generar el informe.")


if __name__ == "__main__":
    main()
