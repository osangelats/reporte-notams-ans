"""
Generador Unificado de Reporte Diario de NOTAMs ANS (DGAC / CTNAV)
- Consulta en vivo https://ctnav.pe/notam/api.php?limit=9999 y valida vigencia exacta en UTC.
- Genera el PDF unificado (YYMMDD REPORTE NOTAMS ANS.pdf) con paginación variable:
    * LIMA (SPJC): lienzo único con bloques DÍA (12:00-00:00 UTC / 07:00-19:00 HL) y
      NOCHE (00:00-12:00 UTC / 19:00-07:00 HL), más banda inferior de fichas de
      cierres, obras, limitaciones y procedimientos con vigencia y horario UTC.
    * CUSCO (SPZO): vista completa de pista y calles de rodaje más fichas inferiores.
    * Tabla ANS en cuatro bloques (LIMA, CUSCO, AEROPUERTOS INTERNACIONALES,
      AEROPUERTOS NACIONALES) con ocho columnas en hora local (UTC-5), novedades en
      rojo editorial (#C53929), avisos futuros marcados PROGRAMADO y cadena NOTAMR
      verificada contra el historial de CTNAV (sin inventar antigüedad de serie).
    * Anexo OACI con texto íntegro original y vínculos clicables bidireccionales.
- Nota de alcance: este generador produce y sincroniza únicamente el PDF unificado
  (no modifica libros Excel ni genera resúmenes de texto para WhatsApp).
"""

import base64
import calendar
import html
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import urllib.parse
import urllib.request
from datetime import date, datetime, time, timedelta, timezone
from uuid import uuid4

import openpyxl

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ASSETS_DIR = os.path.join(BASE_DIR, "assets")
LOCAL_OUT_DIR = os.path.join(BASE_DIR, "REPORTE NOTAMS")
DRIVE_OUT_DIR = os.environ.get("NOTAM_DRIVE_LOCAL_DIR", r"H:\Mi unidad\DGAC\REPORTE NOTAMS")
CHROME_EXE = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
CHROME_X86_EXE = r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe"
EDGE_EXE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
EDGE_X64_EXE = r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"
MAC_CHROME_EXE = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
MAC_EDGE_EXE = "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge"

# Aeródromos sin dependencia ATS/AFIS en el catálogo Indicadores de Lugar CTNAV
# heredados de la operación CTNAV (parametrizable vía NOTAM_EXCLUDED_ICAOS).
DEFAULT_EXCLUDED_ICAOS = {"SPEP", "SPID"}
EXCLUDED_REPORT_ICAOS = (
    {c.strip().upper() for c in os.environ["NOTAM_EXCLUDED_ICAOS"].split(",") if c.strip()}
    if "NOTAM_EXCLUDED_ICAOS" in os.environ
    else set(DEFAULT_EXCLUDED_ICAOS)
)

LIMA_TZ = timezone(timedelta(hours=-5))

COLOR_CLOSURE = "#c53929"
COLOR_AMBER = "#d97706"
COLOR_PROCEDURE = "#1d4ed8"

REVIEW_PENDING = "Resumen en español pendiente de revisión. Consulte el aviso original en el anexo OACI."

INTL_ICAOS = {"SPHI", "SPCL", "SPTU", "SPQU", "SPUR", "SPQT", "SPTN", "SPRU", "SPJL"}
LIMA_ICAOS = {"SPJC", "SPIM", "SPLP"}
CUSCO_ICAOS = {"SPZO"}

AIRPORT_DISPLAY = {
    "SPJC": "LIMA AEROPUERTO",
    "SPIM": "LIMA ACC",
    "SPLP": "LAS PALMAS",
    "SPZO": "CUSCO",
    "SPHI": "CHICLAYO",
    "SPCL": "PUCALLPA",
    "SPTU": "PUERTO MALDONADO",
    "SPST": "TARAPOTO",
    "SPAS": "ANDOAS",
    "SPHY": "ANDAHUAYLAS",
    "SPGM": "TINGO MARÍA",
    "SPNC": "HUÁNUCO",
    "SPHO": "AYACUCHO",
    "SPQU": "AREQUIPA",
    "SPUR": "PIURA",
    "SPQT": "IQUITOS",
    "SPTN": "TACNA",
    "SPRU": "TRUJILLO",
    "SPJL": "JULIACA",
    "SPJA": "RIOJA",
    "SPJE": "JAÉN",
    "SPJR": "CAJAMARCA",
    "SPHZ": "ANTA / HUARAZ",
    "SPJI": "JUANJUÍ",
    "SPME": "TUMBES",
    "SPSO": "PISCO",
    "SPJJ": "JAUJA",
    "SPYL": "TALARA",
    "SPLO": "ILO",
    "SPHU": "HUÁNUCO",
    "SPMS": "YURIMAGUAS",
    "SPWT": "LAS MALVINAS",
    "SPLH": "LAS DUNAS / ICA",
    "SPPY": "CHACHAPOYAS",
    "SPEO": "CHIMBOTE",
    "SPAY": "ATALAYA",
    "SPZA": "NASCA",
    "SPLN": "RODRÍGUEZ DE MENDOZA",
}

MESES_ES = [
    "", "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre",
]

MONTH_TOKEN_MAP = {
    "JAN": 1, "ENE": 1,
    "FEB": 2,
    "MAR": 3,
    "APR": 4, "ABR": 4,
    "MAY": 5,
    "JUN": 6,
    "JUL": 7,
    "AUG": 8, "AGO": 8,
    "SEP": 9, "SET": 9,
    "OCT": 10,
    "NOV": 11,
    "DEC": 12, "DIC": 12,
}

WEEKDAY_TOKEN_MAP = {
    "MON": 0, "LUN": 0,
    "TUE": 1, "MAR_WD": 1,
    "WED": 2, "MIE": 2, "MIÉ": 2,
    "THU": 3, "JUE": 3,
    "FRI": 4, "VIE": 4,
    "SAT": 5, "SAB": 5, "SÁB": 5,
    "SUN": 6, "DOM": 6,
}

WEEKDAY_NAMES_ES = ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"]


def find_browser_exe():
    candidates = [
        os.environ.get("NOTAM_BROWSER_EXE", "").strip(),
        CHROME_EXE,
        CHROME_X86_EXE,
        EDGE_EXE,
        EDGE_X64_EXE,
        MAC_CHROME_EXE,
        MAC_EDGE_EXE,
        shutil.which("google-chrome"),
        shutil.which("google-chrome-stable"),
        shutil.which("chromium"),
        shutil.which("chromium-browser"),
        shutil.which("msedge"),
    ]
    for candidate in candidates:
        if candidate and os.path.exists(candidate):
            return candidate
    raise RuntimeError("No se encontró Google Chrome, Chromium ni Microsoft Edge para renderizar el PDF.")


def render_html_to_pdf(html_path, pdf_path):
    """Renderiza un archivo HTML local a PDF usando un perfil temporal aislado."""
    browser = find_browser_exe()
    os.makedirs(os.path.dirname(os.path.abspath(pdf_path)), exist_ok=True)
    file_uri = "file:///" + os.path.abspath(html_path).replace("\\", "/").lstrip("/").replace(" ", "%20")

    flag_sets = []
    if sys.platform.startswith("linux"):
        flag_sets.append(["--headless=new", "--disable-gpu", "--no-sandbox"])
        flag_sets.append(["--headless", "--disable-gpu", "--no-sandbox"])
    else:
        flag_sets.append(["--headless=new", "--disable-gpu"])
        flag_sets.append(["--headless", "--disable-gpu"])
        flag_sets.append(["--headless=new", "--disable-gpu", "--no-sandbox"])

    last_err = ""
    for extra_flags in flag_sets:
        if os.path.exists(pdf_path):
            try:
                os.remove(pdf_path)
            except OSError:
                pass
        with tempfile.TemporaryDirectory(prefix="notam_browser_") as tmp_profile:
            cmd = [
                browser,
                *extra_flags,
                f"--user-data-dir={tmp_profile}",
                "--no-first-run",
                "--no-default-browser-check",
                "--print-to-pdf-no-header",
                f"--print-to-pdf={pdf_path}",
                file_uri,
            ]
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=90)
            if os.path.isfile(pdf_path):
                with open(pdf_path, "rb") as f:
                    header = f.read(5)
                if header == b"%PDF-":
                    return pdf_path
            last_err = f"rc={proc.returncode} stderr={proc.stderr.strip()[:300]}"
    raise RuntimeError(f"El navegador ({browser}) no generó un PDF válido en '{pdf_path}'. Detalle: {last_err}")


def img_to_data_uri(path):
    with open(path, "rb") as f:
        b64 = base64.b64encode(f.read()).decode("ascii")
    return f"data:image/png;base64,{b64}"


def safe_sync(src, dst):
    if not dst or not os.path.isdir(os.path.dirname(dst)):
        return False
    try:
        shutil.copy2(src, dst)
        return True
    except PermissionError:
        print(f"  [AVISO] No se pudo sobrescribir '{dst}' porque está abierto en otro programa. Ciérralo para sincronizar.")
        return False


def upload_via_apps_script_webhook(file_paths):
    """Si existe DRIVE_WEBHOOK_URL (ej. en GitHub Actions), sube los archivos directo a Google Drive."""
    webhook_url = os.environ.get("DRIVE_WEBHOOK_URL", "").strip()
    if not webhook_url:
        return False
    secret = os.environ.get("DRIVE_WEBHOOK_SECRET", "").strip()
    if not secret:
        raise RuntimeError("Falta DRIVE_WEBHOOK_SECRET para guardar el PDF mediante Apps Script.")
    payload_files = []
    for path, mime in file_paths:
        with open(path, "rb") as f:
            payload_files.append({
                "name": os.path.basename(path),
                "mimeType": mime,
                "content_b64": base64.b64encode(f.read()).decode("ascii"),
            })
    body = json.dumps({
        "secret": secret,
        "action": "sync_report",
        "files": payload_files,
    }).encode("utf-8")
    req = urllib.request.Request(
        webhook_url,
        data=body,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=60) as resp:
        res_txt = resp.read().decode("utf-8", errors="replace")
        print(f"Sincronización en la nube (Apps Script): {resp.status} -> {res_txt[:200]}")
        res_json = json.loads(res_txt)
        if not res_json.get("ok"):
            raise RuntimeError(f"Error al subir a Google Drive: {res_txt}")
    return True


def limpiar_archivos_antiguos_drive_api(headers, folder_id, today_date, dias_retencion=7, opener=urllib.request.urlopen):
    """
    Envía a la papelera de Google Drive (trashed=true) los reportes diarios (YYMMDD REPORTE NOTAMS...)
    con más de `dias_retencion` días en la carpeta destino cuando se usa la ruta OAuth.
    Nunca toca archivos maestros (.xlsx, .py, .gs, .md, .json) ni detiene la subida si un archivo
    histórico ajeno al cliente OAuth devuelve permisos insuficientes.
    """
    cutoff_date = today_date - timedelta(days=dias_retencion)
    pat_report = re.compile(r"^(\d{6})\s+REPORTE NOTAMS.*\.(pdf|txt|gdoc)$", re.IGNORECASE)
    eliminados = 0
    page_token = None

    while True:
        params = {
            "q": f"'{folder_id}' in parents and name contains 'REPORTE NOTAMS' and trashed = false",
            "fields": "files(id,name),nextPageToken",
            "pageSize": 100,
            "supportsAllDrives": "true",
            "includeItemsFromAllDrives": "true",
        }
        if page_token:
            params["pageToken"] = page_token
        query = urllib.parse.urlencode(params)
        req = urllib.request.Request(f"https://www.googleapis.com/drive/v3/files?{query}", headers=headers)
        with opener(req, timeout=30) as response:
            payload = json.load(response)

        for item in payload.get("files", []):
            fname = str(item.get("name", "")).strip()
            m = pat_report.match(fname)
            if not m:
                continue
            try:
                fdate = datetime.strptime(m.group(1), "%y%m%d").date()
            except ValueError:
                continue
            if fdate < cutoff_date:
                fid = urllib.parse.quote(str(item["id"]), safe="")
                trash_req = urllib.request.Request(
                    f"https://www.googleapis.com/drive/v3/files/{fid}?supportsAllDrives=true&fields=id,trashed",
                    data=json.dumps({"trashed": True}).encode("utf-8"),
                    headers={**headers, "Content-Type": "application/json; charset=UTF-8"},
                    method="PATCH",
                )
                try:
                    with opener(trash_req, timeout=30) as tr_resp:
                        tr_json = json.load(tr_resp)
                        if tr_json.get("trashed"):
                            eliminados += 1
                except Exception as exc:
                    print(f"  [AVISO] No se pudo enviar a papelera '{fname}' en Drive: {exc}")

        page_token = payload.get("nextPageToken")
        if not page_token:
            break

    print(f"Limpieza en Google Drive OAuth (> {dias_retencion} días, corte < {cutoff_date}): {eliminados} reporte(s) enviado(s) a papelera.")
    return eliminados


def upload_via_drive_api(pdf_path, oauth_config, today_date=None):
    """Actualiza el PDF del día en su carpeta de Drive mediante OAuth y limpia reportes > 7 días."""
    credentials = json.loads(oauth_config)
    folder_id = os.environ.get("DRIVE_FOLDER_ID", "1nKkR6gJD0jCdrYrsA2M1KYnCkifTZnWK").strip()
    token_data = urllib.parse.urlencode({
        "grant_type": "refresh_token",
        "client_id": credentials["client_id"],
        "client_secret": credentials["client_secret"],
        "refresh_token": credentials["refresh_token"],
    }).encode()
    token_req = urllib.request.Request("https://oauth2.googleapis.com/token", data=token_data)
    with urllib.request.urlopen(token_req, timeout=30) as response:
        token = json.load(response)["access_token"]

    headers = {"Authorization": f"Bearer {token}"}
    name = os.path.basename(pdf_path)
    query = urllib.parse.urlencode({
        "q": f"'{folder_id}' in parents and name = '{name}' and trashed = false",
        "fields": "files(id),nextPageToken",
        "pageSize": 2,
        "supportsAllDrives": "true",
        "includeItemsFromAllDrives": "true",
    })
    req = urllib.request.Request(f"https://www.googleapis.com/drive/v3/files?{query}", headers=headers)
    with urllib.request.urlopen(req, timeout=30) as response:
        matches = json.load(response)
    files = matches["files"]
    if len(files) > 1 or matches.get("nextPageToken"):
        raise RuntimeError("Drive contiene más de un PDF con el mismo nombre diario.")

    with open(pdf_path, "rb") as pdf_file:
        pdf = pdf_file.read()
    if not pdf.startswith(b"%PDF-"):
        raise RuntimeError("El archivo generado no es un PDF válido.")
    url = "https://www.googleapis.com/upload/drive/v3/files"
    if files:
        file_id = urllib.parse.quote(files[0]["id"], safe="")
        req = urllib.request.Request(
            f"{url}/{file_id}?uploadType=media&supportsAllDrives=true&fields=id",
            data=pdf, headers={**headers, "Content-Type": "application/pdf"}, method="PATCH",
        )
    else:
        boundary = uuid4().hex
        metadata = json.dumps({"name": name, "parents": [folder_id], "mimeType": "application/pdf"})
        body = (
            f"--{boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n"
            f"{metadata}\r\n--{boundary}\r\nContent-Type: application/pdf\r\n\r\n"
        ).encode() + pdf + f"\r\n--{boundary}--\r\n".encode()
        req = urllib.request.Request(
            f"{url}?uploadType=multipart&supportsAllDrives=true&fields=id",
            data=body, headers={**headers, "Content-Type": f"multipart/related; boundary={boundary}"},
            method="POST",
        )

    with urllib.request.urlopen(req, timeout=90) as response:
        if not json.load(response).get("id"):
            raise RuntimeError("Drive API no confirmó el archivo guardado.")
    print(f"Google Drive confirmó la subida directa de {name}")

    ref_date = today_date or datetime.now(LIMA_TZ).date()
    try:
        limpiar_archivos_antiguos_drive_api(headers, folder_id, ref_date, dias_retencion=7)
    except Exception as exc:
        print(f"  [AVISO] La limpieza OAuth posterior a la subida no pudo completarse: {exc}")


def limpiar_archivos_antiguos(today_date, dias_retencion=7):
    """
    Elimina automáticamente archivos diarios de reporte con más de `dias_retencion` días
    desde su fecha de emisión (YYMMDD) en las carpetas local, Drive y HTML temporal.
    Nunca toca archivos maestros (.xlsx, .py, .gs, .md, .json, assets).
    """
    cutoff_date = today_date - timedelta(days=dias_retencion)
    pat_report = re.compile(r"^(\d{6})\s+REPORTE NOTAMS.*\.(pdf|txt|gdoc)$", re.IGNORECASE)
    pat_html = re.compile(r"^(\d{6})_reporte_unificado\.html$", re.IGNORECASE)
    eliminados = 0

    for folder, pat in [(LOCAL_OUT_DIR, pat_report), (DRIVE_OUT_DIR, pat_report), (BASE_DIR, pat_html)]:
        if not folder or not os.path.isdir(folder):
            continue
        for fname in os.listdir(folder):
            m = pat.match(fname)
            if not m:
                continue
            try:
                fdate = datetime.strptime(m.group(1), "%y%m%d").date()
            except ValueError:
                continue
            if fdate < cutoff_date:
                fpath = os.path.join(folder, fname)
                try:
                    os.remove(fpath)
                    eliminados += 1
                except Exception as e:
                    print(f"  [AVISO] No se pudo eliminar '{fpath}': {e}")

    print(f"Limpieza automática (> {dias_retencion} días, corte < {cutoff_date}): {eliminados} archivos eliminados.")
    return eliminados


# =============================================================================
# LECTURA DE FECHAS, PERM, EST, PROGRAMADO Y EXTRACTORES OACI
# =============================================================================

def parse_utc(s):
    """Convierte cadena ISO UTC ('YYYY-MM-DD HH:MM[:SS]') o código OACI YYMMDDHHMM a datetime UTC.
    Devuelve None si es PERM o vacío. Soporta sufijo EST.
    """
    if s is None:
        return None
    raw = str(s).strip().upper()
    if not raw or raw == "PERM":
        return None
    raw_clean = re.sub(r"\s+EST\b.*$", "", raw).strip()
    if raw_clean == "PERM":
        return None
    for fmt, slc in (
        ("%Y-%m-%d %H:%M:%S", 19),
        ("%Y-%m-%dT%H:%M:%S", 19),
        ("%Y-%m-%d %H:%M", 16),
    ):
        try:
            return datetime.strptime(raw_clean[:slc], fmt).replace(tzinfo=timezone.utc)
        except ValueError:
            pass
    m10 = re.match(r"^(\d{2})(\d{2})(\d{2})(\d{2})(\d{2})$", raw_clean)
    if m10:
        yy, mo, dd, hh, mi = (int(x) for x in m10.groups())
        if hh == 24 and mi == 0:
            base = datetime(2000 + yy, mo, dd, 0, 0, tzinfo=timezone.utc) + timedelta(days=1) - timedelta(minutes=1)
            return base
        return datetime(2000 + yy, mo, dd, hh, mi, tzinfo=timezone.utc)
    return None


def has_est_flag(n_obj):
    end_raw = str(n_obj.get("endDate", "")).strip().upper()
    if end_raw.endswith("EST") or " EST" in end_raw:
        return True
    msg = str(n_obj.get("icaoMessage", ""))
    return bool(re.search(r"\bC\)\s*(?:\d{10}|\d{4}-\d{2}-\d{2}[^\n]*?)\s*EST\b", msg, re.IGNORECASE))


def is_perm_notam(n_obj):
    end_raw = str(n_obj.get("endDate", "")).strip().upper()
    if end_raw == "PERM":
        return True
    msg = str(n_obj.get("icaoMessage", ""))
    if re.search(r"\bC\)\s*PERM\b", msg, re.IGNORECASE):
        return True
    if not end_raw and not re.search(r"\bC\)\s*\d", msg):
        return True
    return False


def is_scheduled_future(n_obj, cutoff_utc):
    st = parse_utc(n_obj.get("startDate"))
    if st is None:
        m_b = re.search(r"\bB\)\s*(\d{10})\b", str(n_obj.get("icaoMessage", "")))
        if m_b:
            st = parse_utc(m_b.group(1))
    return bool(st and cutoff_utc and st > cutoff_utc)


def extract_item_b_raw(icao_msg):
    m = re.search(r"\bB\)\s*([0-9]{10})\b", str(icao_msg))
    return m.group(1) if m else ""


def extract_item_c_raw(icao_msg):
    m = re.search(r"\bC\)\s*(PERM|\d{10}(?:\s*EST)?)\b", str(icao_msg), re.IGNORECASE)
    return re.sub(r"\s+", " ", m.group(1).strip().upper()) if m else ""


def extract_item_d(icao_msg):
    m = re.search(r"\bD\)\s*(.*?)(?=\s*\bE\)|$)", str(icao_msg), re.DOTALL)
    if m:
        return re.sub(r"\s+", " ", m.group(1)).strip()
    return ""


def extract_item_e(icao_msg):
    m = re.search(r"\bE\)\s*(.*?)(?=\s*\b[FG]\)|$)", str(icao_msg), re.DOTALL)
    if m:
        return re.sub(r"\s+", " ", m.group(1)).strip()
    return re.sub(r"\s+", " ", str(icao_msg)).strip()


def extract_notam_kind_and_target(icao_msg):
    m = re.search(r"\b(NOTAM[NRC])\b(?:\s+([A-Z]\d{4}/\d{2}))?", str(icao_msg).upper())
    if not m:
        return ("NOTAMN", None)
    return (m.group(1), m.group(2))


def extract_replaced_notam(icao_msg):
    kind, target = extract_notam_kind_and_target(icao_msg)
    return target if kind == "NOTAMR" else None


def fmt_local(utc_str, include_est=False, n_obj=None):
    if n_obj is not None and is_perm_notam(n_obj) and (not utc_str or str(utc_str).strip().upper() == "PERM"):
        return "PERM"
    dt = parse_utc(utc_str)
    if dt is None:
        return "PERM" if (not utc_str or str(utc_str).strip().upper() == "PERM") else str(utc_str)
    out = dt.astimezone(LIMA_TZ).strftime("%d/%m/%y %H:%M")
    if include_est and n_obj is not None and has_est_flag(n_obj):
        out += " EST"
    return out


def fmt_utc(utc_str, include_est=False, n_obj=None):
    if n_obj is not None and is_perm_notam(n_obj) and (not utc_str or str(utc_str).strip().upper() == "PERM"):
        return "PERM"
    dt = parse_utc(utc_str)
    if dt is None:
        return "PERM" if (not utc_str or str(utc_str).strip().upper() == "PERM") else str(utc_str)
    out = dt.astimezone(timezone.utc).strftime("%d/%m/%y %H:%M UTC")
    if include_est and n_obj is not None and has_est_flag(n_obj):
        out += " EST"
    return out


def fmt_local_short(utc_str):
    dt = parse_utc(utc_str)
    if dt is None:
        return "PERM"
    return dt.astimezone(LIMA_TZ).strftime("%d/%m %H:%M")


def fetch_strictly_active_notams(cutoff_utc=None):
    """Descarga NOTAMs desde CTNAV API y filtra estrictamente los vencidos frente al corte UTC real."""
    req = urllib.request.Request(
        "https://ctnav.pe/notam/api.php?limit=9999",
        headers={"User-Agent": "Mozilla/5.0"},
    )
    with urllib.request.urlopen(req, timeout=30) as resp:
        data = json.loads(resp.read().decode("utf-8"))

    now_utc = cutoff_utc or datetime.now(timezone.utc)
    active = {}
    filtered_expired = []
    canceled_ids = set()

    raw_list = data.get("notams", [])
    for n in raw_list:
        kind, target = extract_notam_kind_and_target(n.get("icaoMessage", ""))
        if kind == "NOTAMC" and target:
            canceled_ids.add(target)

    for n in raw_list:
        nid = str(n.get("notamNumber", "")).strip()
        if not nid:
            continue
        kind, _ = extract_notam_kind_and_target(n.get("icaoMessage", ""))
        if kind == "NOTAMC" or nid in canceled_ids:
            filtered_expired.append((nid, "CANCELADO"))
            continue

        msg = str(n.get("icaoMessage", ""))
        if not n.get("startDate"):
            b_raw = extract_item_b_raw(msg)
            b_dt = parse_utc(b_raw)
            if b_dt:
                n["startDate"] = b_dt.strftime("%Y-%m-%d %H:%M:%S")

        end_str = str(n.get("endDate", "")).strip()
        c_raw = extract_item_c_raw(msg)
        if not end_str and c_raw:
            end_str = c_raw
            n["endDate"] = c_raw

        if not is_perm_notam(n):
            end_dt = parse_utc(end_str) or parse_utc(c_raw)
            if end_dt is not None and end_dt <= now_utc:
                filtered_expired.append((nid, end_str))
                continue
        active[nid] = n

    return active, now_utc, data.get("last_sync", ""), filtered_expired


def fetch_ctnav_history_notam(nid, cache=None):
    """Consulta un código NOTAM puntual en el archivo histórico de CTNAV para verificar cadenas NOTAMR."""
    if cache is not None and nid in cache:
        return cache[nid]
    url = "https://ctnav.pe/notam/api.php?mode=history&q=" + urllib.parse.quote(nid) + "&limit=10"
    found = None
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=10) as resp:
            payload = json.loads(resp.read().decode("utf-8"))
        for item in payload.get("notams", []):
            if str(item.get("notamNumber", "")).strip().upper() == nid.upper():
                found = item
                break
    except Exception:
        found = None
    if cache is not None:
        cache[nid] = found
    return found


def resolve_notam_history(nid, n_obj, active_map, today_local_date, cutoff_utc, history_fetcher=None, history_cache=None):
    """
    Resuelve NOTAM INICIAL y DÍAS solo con evidencia verificable:
    - Si B) es futuro respecto al corte UTC: retorna (nid o raíz verificada, 'Prog.', is_unverified=False).
    - Si es NOTAMN (sin NOTAMR): el inicio verificable del aviso es su propio B) (o issueDate si falta B).
    - Si es NOTAMR <prev>: recorre la cadena explícita NOTAMR usando `active_map` y `history_fetcher`.
      Si alcanza el NOTAMN raíz, devuelve ese código y días reales desde su inicio.
      Si algún eslabón no existe o no puede comprobarse, devuelve '<último_conocido> (s/v)' y 's/v'
      sin inventar el origen de toda la serie.
    """
    if history_cache is None:
        history_cache = {}

    visited = [nid]
    curr_id = nid
    curr_obj = n_obj
    unverified_chain = False

    for _ in range(30):
        replaced = extract_replaced_notam(curr_obj.get("icaoMessage", ""))
        if not replaced or replaced in visited:
            break
        prev_obj = active_map.get(replaced)
        if prev_obj is None and history_fetcher is not None:
            prev_obj = history_fetcher(replaced, history_cache)
        visited.append(replaced)
        curr_id = replaced
        if prev_obj is None:
            unverified_chain = True
            break
        curr_obj = prev_obj
    else:
        unverified_chain = True

    if is_scheduled_future(n_obj, cutoff_utc) and len(visited) == 1:
        return (nid, "Prog.", False)

    if unverified_chain:
        return (f"{curr_id} (s/v)", "s/v", True)

    root_start = parse_utc(curr_obj.get("startDate")) or parse_utc(extract_item_b_raw(curr_obj.get("icaoMessage", "")))
    if root_start is not None:
        root_date = root_start.astimezone(LIMA_TZ).date()
    else:
        iss_str = str(curr_obj.get("issueDate", ""))[:10]
        try:
            root_date = datetime.strptime(iss_str, "%Y-%m-%d").date()
        except ValueError:
            return (curr_id, "s/v", True)

    if root_date > today_local_date:
        return (curr_id, "Prog.", False)
    dias = max(0, (today_local_date - root_date).days)
    return (curr_id, str(dias), False)


# =============================================================================
# MOTOR DE CALENDARIOS E INTERSECCIÓN DE VENTANAS D) CON B)-C) Y BLOQUES UTC
# =============================================================================

def compactar_dias_consecutivos(dias_por_mes):
    """Resume días consecutivos con el formato 'del XX al XX' por mes sin alterar cobertura."""
    bloques_mes = []
    for mes, dias in dias_por_mes.items():
        ordenados = sorted(set(dias))
        if not ordenados:
            continue
        rangos = []
        inicio = prev = ordenados[0]
        for d in ordenados[1:]:
            if d == prev + 1:
                prev = d
            else:
                rangos.append((inicio, prev))
                inicio = prev = d
        rangos.append((inicio, prev))

        partes = [f"del {a} al {b}" if b > a else str(a) for a, b in rangos]
        if len(partes) == 1:
            txt_dias = partes[0]
        else:
            txt_dias = ", ".join(partes[:-1]) + " y " + partes[-1]
        bloques_mes.append(f"{mes}: {txt_dias}")
    return "; ".join(bloques_mes)


def _minutes_to_hhmm(mins):
    if mins == 1440:
        return "00:00"
    return f"{(mins // 60) % 24:02d}:{mins % 60:02d}"


def _merge_minute_intervals(intervals):
    cleaned = sorted((a, b) for a, b in intervals if a < b)
    if not cleaned:
        return []
    merged = [cleaned[0]]
    for a, b in cleaned[1:]:
        pa, pb = merged[-1]
        if a <= pb + 1 and pb in (a, a - 1) and (pb == 1439 or a == pb):
            # Solo fusionar intervalos contiguos exactos (no saltar minutos reales como 1659 -> 2301)
            if a <= pb:
                merged[-1] = (pa, max(pb, b))
            else:
                merged.append((a, b))
        elif a <= pb:
            merged[-1] = (pa, max(pb, b))
        else:
            merged.append((a, b))
    return merged


def _format_minute_intervals(intervals, suffix="UTC"):
    merged = _merge_minute_intervals(intervals)
    if not merged:
        return ""
    if merged == [(0, 720)] or merged == [(720, 1440)] or merged == [(0, 1440)]:
        pass
    parts = [f"{_minutes_to_hhmm(a)}–{_minutes_to_hhmm(b)}" for a, b in merged]
    return ", ".join(parts) + (f" {suffix}" if suffix else "")


def _parse_hhmm_pair(token):
    m = re.fullmatch(r"(\d{4})-(\d{4})", token)
    if not m:
        return None
    a, b = m.groups()
    h1, m1 = int(a[:2]), int(a[2:])
    h2, m2 = int(b[:2]), int(b[2:])
    if m1 > 59 or m2 > 59:
        return None
    t1 = 1440 if (h1 == 24 and m1 == 0) else (h1 * 60 + m1 if h1 < 24 else -1)
    t2 = 1440 if (h2 == 24 and m2 == 0) else (h2 * 60 + m2 if h2 < 24 else -1)
    if t1 < 0 or t2 < 0:
        return None
    return (t1, t2)


def _tokenize_d_field(d_raw):
    s = d_raw.upper().strip()
    s = re.sub(r"\s*[,;]\s*", " ", s)
    s = re.sub(r"(\d{4})\s*-\s*(\d{4})", r"\1-\2", s)
    s = re.sub(r"\b([A-ZÁÉÍÓÚ]{3})\s*-\s*([A-ZÁÉÍÓÚ]{3})\b", r"\1-\2", s)
    s = re.sub(r"(?<!\d)(\d{1,2})\s*-\s*(\d{1,2})(?!\d)", r"\1-\2", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s.split(" ") if s else []


def _weekday_code(tok):
    # 'MAR' es ambiguo entre marzo y martes: solo tratar 'MAR' como martes dentro de un rango de días de semana
    if tok in WEEKDAY_TOKEN_MAP:
        return WEEKDAY_TOKEN_MAP[tok]
    return None


def parse_d_clauses(d_raw):
    """
    Interpreta el campo D) en una lista de cláusulas (selectors, time_pairs).
    Si algún token no se puede interpretar con certeza, retorna (None, razon)
    para conservar D) literalmente y marcarlo pendiente de revisión.
    """
    tokens = _tokenize_d_field(d_raw)
    if not tokens:
        return ([], None)

    clauses = []
    cur_selectors = []
    cur_times = []
    cur_month = None

    i = 0
    while i < len(tokens):
        tok = tokens[i]
        i += 1
        if tok in ("DAILY", "DLY", "EVERY", "DAY", "DIARIO", "AND", "Y", "AL", "TO"):
            continue

        tpair = _parse_hhmm_pair(tok)
        if tpair is not None:
            cur_times.append(tpair)
            continue

        # Si ya teníamos horas acumuladas, un nuevo selector abre nueva cláusula
        if cur_times:
            clauses.append((cur_selectors, cur_times))
            cur_selectors = []
            cur_times = []

        # Rango de días de semana (ej. MON-FRI, LUN-VIE, LUN-MAR)
        m_wd_rng = re.fullmatch(r"([A-ZÁÉÍÓÚ]{3})-([A-ZÁÉÍÓÚ]{3})", tok)
        if m_wd_rng:
            w1_t, w2_t = m_wd_rng.groups()
            w1 = 1 if w1_t == "MAR" else _weekday_code(w1_t)
            w2 = 1 if w2_t == "MAR" else _weekday_code(w2_t)
            if w1 is not None and w2 is not None:
                days = []
                d = w1
                for _ in range(8):
                    days.append(d)
                    if d == w2:
                        break
                    d = (d + 1) % 7
                cur_selectors.append(("weekdays", set(days)))
                continue
            return (None, f"Rango no reconocido en D): {tok}")

        # Día de semana individual (MON, TUE, WED, THU, FRI, SAT, SUN, LUN, MIE, JUE, VIE, SAB, DOM)
        wd_single = _weekday_code(tok)
        if wd_single is not None:
            cur_selectors.append(("weekdays", {wd_single}))
            continue

        # Mes explícito (JAN/ENE .. DEC/DIC)
        if tok in MONTH_TOKEN_MAP:
            cur_month = MONTH_TOKEN_MAP[tok]
            # Si el mes viene seguido de días, el mes actúa como contexto
            continue

        # Rango de días del mes (ej. 07-31, 15-19)
        m_day_rng = re.fullmatch(r"(\d{1,2})-(\d{1,2})", tok)
        if m_day_rng:
            d1, d2 = int(m_day_rng.group(1)), int(m_day_rng.group(2))
            if 1 <= d1 <= 31 and 1 <= d2 <= 31 and d1 <= d2:
                cur_selectors.append(("month_days", cur_month, list(range(d1, d2 + 1))))
                continue
            return (None, f"Rango de días inválido en D): {tok}")

        # Día individual del mes (ej. 04, 17, 31)
        if re.fullmatch(r"\d{1,2}", tok):
            d1 = int(tok)
            if 1 <= d1 <= 31:
                cur_selectors.append(("month_days", cur_month, [d1]))
                continue
            return (None, f"Día inválido en D): {tok}")

        return (None, f"Token no interpretable en D): {tok}")

    if cur_times:
        clauses.append((cur_selectors, cur_times))
    elif cur_selectors:
        # Selectores sin rango horario (ej. fechas sueltas de 24 h: MON-FRI o DEC 24 25)
        clauses.append((cur_selectors, [(0, 1440)]))

    if not clauses:
        return (None, "Sin cláusulas válidas en D)")
    return (clauses, None)


def evaluate_notam_schedule(n_obj, cutoff_utc=None, target_date_utc=None):
    """
    Evalúa B), C) y D) en UTC con exactitud matemática:
    - Retorna un diccionario con:
        'parsed_ok': bool (False si D) tiene sintaxis no interpretable)
        'd_raw': texto original de D)
        'is_perm': bool
        'has_est': bool
        'is_scheduled': bool (B > cutoff_utc)
        'intersects_day': bool (12:00-00:00 UTC)
        'intersects_night': bool (00:00-12:00 UTC)
        'day_windows_utc': str (ej. '12:00–23:00 UTC')
        'night_windows_utc': str (ej. '00:00–04:59, 11:00–12:00 UTC')
        'card_schedule_utc': str (resumen UTC claro para ficha de plano)
        'table_schedule_local': str (resumen en hora local UTC-5 con 'del XX al XX' para tabla ANS)
        'active_on_target_date': bool
    """
    now_utc = cutoff_utc or datetime.now(timezone.utc)
    msg = str(n_obj.get("icaoMessage", ""))
    d_raw = extract_item_d(msg).strip()
    perm = is_perm_notam(n_obj)
    est = has_est_flag(n_obj)

    start_dt = parse_utc(n_obj.get("startDate")) or parse_utc(extract_item_b_raw(msg))
    end_dt = None if perm else (parse_utc(n_obj.get("endDate")) or parse_utc(extract_item_c_raw(msg)))
    scheduled = bool(start_dt and start_dt > now_utc)

    # Horizonte de evaluación acotado para avisos PERM o de muy larga duración
    eval_start = start_dt or (now_utc - timedelta(days=1))
    if not scheduled and eval_start < now_utc - timedelta(days=2):
        # Para ventanas recurrentes activas basta evaluar desde 2 días antes del corte hasta fin (o +60 días si PERM)
        horizon_start = now_utc - timedelta(days=2)
    else:
        horizon_start = eval_start

    if end_dt is not None:
        horizon_end = min(end_dt, horizon_start + timedelta(days=400))
    else:
        horizon_end = horizon_start + timedelta(days=45)

    eff_start = start_dt or horizon_start
    eff_end = end_dt or (horizon_end + timedelta(days=3650))

    # Caso 1: Sin campo D) -> intervalo continuo B)-C), sin inventar recurrencia diaria
    if not d_raw:
        clip_start = max(eff_start, now_utc) if not scheduled else eff_start
        clip_end = eff_end
        if target_date_utc is not None:
            td_start = datetime.combine(target_date_utc, time(0, 0), tzinfo=timezone.utc)
            td_end = td_start + timedelta(days=1)
            clip_start = max(eff_start, td_start)
            clip_end = min(eff_end, td_end)
            if clip_start >= clip_end:
                return {
                    "parsed_ok": True, "d_raw": "", "is_perm": perm, "has_est": est,
                    "is_scheduled": scheduled, "intersects_day": False, "intersects_night": False,
                    "day_windows_utc": "", "night_windows_utc": "",
                    "card_schedule_utc": "", "table_schedule_local": "",
                    "active_on_target_date": False,
                }

        dur_sec = (clip_end - clip_start).total_seconds()
        day_ivs = []
        night_ivs = []
        if dur_sec >= 86400:
            day_ivs = [(720, 1440)]
            night_ivs = [(0, 720)]
        elif dur_sec > 0:
            cur_day = clip_start.replace(hour=0, minute=0, second=0, microsecond=0)
            while cur_day < clip_end:
                lo = max(0, int((clip_start - cur_day).total_seconds() // 60))
                hi = min(1440, int(((clip_end - cur_day).total_seconds() + 59) // 60))
                if lo < hi:
                    if max(lo, 0) < min(hi, 720):
                        night_ivs.append((max(lo, 0), min(hi, 720)))
                    if max(lo, 720) < min(hi, 1440):
                        day_ivs.append((max(lo, 720), min(hi, 1440)))
                cur_day += timedelta(days=1)

        day_str = (
            "Continuo en B)–C) (12:00–00:00 UTC)"
            if _merge_minute_intervals(day_ivs) == [(720, 1440)] and dur_sec >= 86400
            else _format_minute_intervals(day_ivs, "UTC")
        )
        night_str = (
            "Continuo en B)–C) (00:00–12:00 UTC)"
            if _merge_minute_intervals(night_ivs) == [(0, 720)] and dur_sec >= 86400
            else _format_minute_intervals(night_ivs, "UTC")
        )
        if dur_sec >= 86400:
            card_sched = "Sin D): continuo 24 h dentro de B)–C)"
        else:
            card_sched = f"Sin D): intervalo continuo {fmt_utc(eff_start.strftime('%Y-%m-%d %H:%M:%S'))} → {fmt_utc(eff_end.strftime('%Y-%m-%d %H:%M:%S'))}"

        return {
            "parsed_ok": True,
            "d_raw": "",
            "is_perm": perm,
            "has_est": est,
            "is_scheduled": scheduled,
            "intersects_day": bool(day_ivs),
            "intersects_night": bool(night_ivs),
            "day_windows_utc": day_str,
            "night_windows_utc": night_str,
            "card_schedule_utc": card_sched,
            "table_schedule_local": "",
            "active_on_target_date": True,
        }

    # Caso 2: Con campo D) -> parsear cláusulas e intersectar
    clauses, parse_err = parse_d_clauses(d_raw)
    if clauses is None:
        literal_note = f"D) {d_raw} · Pendiente de revisión manual"
        return {
            "parsed_ok": False,
            "parse_error": parse_err,
            "d_raw": d_raw,
            "is_perm": perm,
            "has_est": est,
            "is_scheduled": scheduled,
            "intersects_day": False,
            "intersects_night": False,
            "day_windows_utc": "",
            "night_windows_utc": "",
            "card_schedule_utc": literal_note,
            "table_schedule_local": f"según horario del campo D ({d_raw}; pendiente de revisión)",
            "active_on_target_date": True,
        }

    # Expandir ocurrencias reales sobre los días candidatos desde eff_start-1 día hasta horizon_end
    scan_start_date = (eff_start - timedelta(days=1)).date()
    scan_end_date = horizon_end.date()
    # Si hay cláusulas con meses explícitos, escanear todo B)-C) (hasta 400 días) para capturar fechas programadas completas
    has_dated_selectors = any(
        any(sel[0] == "month_days" for sel in sels)
        for sels, _ in clauses
    )
    has_weekday_selectors = any(
        any(sel[0] == "weekdays" for sel in sels)
        for sels, _ in clauses
    )
    if has_dated_selectors and end_dt is not None and (end_dt.date() - scan_start_date).days <= 400:
        scan_start_date = (eff_start - timedelta(days=1)).date()
        scan_end_date = end_dt.date()
    else:
        scan_start_date = max(scan_start_date, (horizon_start - timedelta(days=1)).date())

    occurrences = []
    cur_d = scan_start_date
    while cur_d <= scan_end_date:
        day_origin = datetime(cur_d.year, cur_d.month, cur_d.day, 0, 0, tzinfo=timezone.utc)
        for sels, tpairs in clauses:
            if not sels:
                matched = True
            else:
                matched_wd = True
                matched_md = True
                wd_sels = [s[1] for s in sels if s[0] == "weekdays"]
                md_sels = [(s[1], s[2]) for s in sels if s[0] == "month_days"]
                if wd_sels:
                    all_wds = set().union(*wd_sels)
                    matched_wd = cur_d.weekday() in all_wds
                if md_sels:
                    matched_md = False
                    for m_num, d_list in md_sels:
                        if (m_num is None or cur_d.month == m_num) and cur_d.day in d_list:
                            # Si m_num es None (días sin nombre de mes), validar que el mes esté dentro de B)-C)
                            if m_num is None:
                                b_ym = (eff_start.year, eff_start.month)
                                c_ym = (eff_end.year, eff_end.month)
                                if not (b_ym <= (cur_d.year, cur_d.month) <= c_ym):
                                    continue
                            matched_md = True
                            break
                matched = matched_wd and matched_md
            if not matched:
                continue
            for t1, t2 in tpairs:
                if t2 > t1:
                    w_start = day_origin + timedelta(minutes=t1)
                    w_end = day_origin + timedelta(minutes=t2)
                elif t2 < t1:
                    w_start = day_origin + timedelta(minutes=t1)
                    w_end = day_origin + timedelta(days=1, minutes=t2)
                else:
                    w_start = day_origin
                    w_end = day_origin + timedelta(days=1)
                c_lo = max(w_start, eff_start)
                c_hi = min(w_end, eff_end)
                if c_lo < c_hi:
                    occurrences.append((c_lo, c_hi))
        cur_d += timedelta(days=1)

    occurrences.sort()
    # Fusionar ocurrencias solapadas
    merged_occ = []
    for a, b in occurrences:
        if merged_occ and a <= merged_occ[-1][1]:
            merged_occ[-1] = (merged_occ[-1][0], max(merged_occ[-1][1], b))
        else:
            merged_occ.append((a, b))

    # Filtrar ocurrencias vigentes/futuras respecto al corte (o fecha objetivo)
    if target_date_utc is not None:
        td_lo = datetime.combine(target_date_utc, time(0, 0), tzinfo=timezone.utc)
        td_hi = td_lo + timedelta(days=1)
        relevant_occ = [(max(a, td_lo), min(b, td_hi)) for a, b in merged_occ if max(a, td_lo) < min(b, td_hi)]
    else:
        relevant_occ = [
            (a, b) for a, b in merged_occ
            if b > now_utc
        ]

    day_ivs = []
    night_ivs = []
    for a, b in relevant_occ:
        d_cur = a.replace(hour=0, minute=0, second=0, microsecond=0)
        while d_cur < b:
            lo = max(0, int((a - d_cur).total_seconds() // 60))
            hi = min(1440, int(((b - d_cur).total_seconds() + 59) // 60))
            if lo < hi:
                if max(lo, 0) < min(hi, 720):
                    night_ivs.append((max(lo, 0), min(hi, 720)))
                if max(lo, 720) < min(hi, 1440):
                    day_ivs.append((max(lo, 720), min(hi, 1440)))
            d_cur += timedelta(days=1)

    day_str = _format_minute_intervals(day_ivs, "UTC")
    night_str = _format_minute_intervals(night_ivs, "UTC")

    # Construir etiqueta UTC para ficha del plano y etiqueta en Hora Local (UTC-5) para Tabla ANS
    all_tpairs = []
    for _, tps in clauses:
        for tp in tps:
            if tp not in all_tpairs:
                all_tpairs.append(tp)

    # Fechas restantes en UTC y en Hora Local (inicio de cada ventana local)
    utc_days_by_month = {}
    local_days_by_month = {}
    local_time_labels = []
    utc_time_labels = []
    for a, b in relevant_occ:
        m_utc = MESES_ES[a.month]
        utc_days_by_month.setdefault(m_utc, []).append(a.day)
        a_loc = a.astimezone(LIMA_TZ)
        b_loc = b.astimezone(LIMA_TZ)
        m_loc = MESES_ES[a_loc.month]
        local_days_by_month.setdefault(m_loc, []).append(a_loc.day)
        lt = f"de {a_loc.strftime('%H:%M')} a {b_loc.strftime('%H:%M')}"
        if lt not in local_time_labels:
            local_time_labels.append(lt)
        ut = f"{a.strftime('%H:%M')}–{b.strftime('%H:%M')} UTC"
        if ut not in utc_time_labels:
            utc_time_labels.append(ut)

    # Si las cláusulas originales tenían horas fijas limpias, formatear directamente esas ventanas
    clause_local_ranges = [
        f"de {_minutes_to_hhmm((t1 - 300) % 1440)} a {_minutes_to_hhmm((t2 - 300) % 1440)}"
        for t1, t2 in all_tpairs
    ]
    clause_utc_ranges = [
        f"{_minutes_to_hhmm(t1)}–{_minutes_to_hhmm(t2)}"
        for t1, t2 in all_tpairs
    ]

    wd_names = []
    if has_weekday_selectors and not has_dated_selectors:
        wds = sorted({w for sels, _ in clauses for s in sels if s[0] == "weekdays" for w in s[1]})
        if wds == [0, 1, 2, 3, 4]:
            wd_txt = "lunes a viernes"
        elif wds == [0, 1, 2, 3, 4, 5]:
            wd_txt = "lunes a sábado"
        else:
            wd_txt = ", ".join(WEEKDAY_NAMES_ES[w] for w in wds)
        wd_names.append(wd_txt)

    if not relevant_occ:
        card_sched = f"D) {d_raw} (sin ventanas restantes tras el corte)"
        table_sched = f"según horario publicado ({d_raw})"
    else:
        if len(set(clause_utc_ranges)) == 1:
            base_utc_txt = f"{clause_utc_ranges[0]} UTC"
            base_loc_txt = clause_local_ranges[0]
        elif len(utc_time_labels) <= 3:
            base_utc_txt = ", ".join(utc_time_labels)
            base_loc_txt = " y ".join(local_time_labels)
        else:
            base_utc_txt = "; ".join(dict.fromkeys(clause_utc_ranges)) + " UTC"
            base_loc_txt = ", ".join(dict.fromkeys(clause_local_ranges))

        if has_dated_selectors:
            fechas_utc = compactar_dias_consecutivos(utc_days_by_month)
            fechas_loc = compactar_dias_consecutivos(local_days_by_month)
            card_sched = f"D) {base_utc_txt} ({fechas_utc})"
            table_sched = f"{base_loc_txt} en fechas programadas ({fechas_loc})"
        elif wd_names:
            card_sched = f"D) {base_utc_txt} ({', '.join(wd_names)})"
            table_sched = f"{base_loc_txt} ({', '.join(wd_names)})"
        else:
            card_sched = f"D) {base_utc_txt}"
            table_sched = base_loc_txt

    return {
        "parsed_ok": True,
        "d_raw": d_raw,
        "is_perm": perm,
        "has_est": est,
        "is_scheduled": scheduled,
        "intersects_day": bool(day_ivs),
        "intersects_night": bool(night_ivs),
        "day_windows_utc": day_str,
        "night_windows_utc": night_str,
        "card_schedule_utc": card_sched,
        "table_schedule_local": table_sched,
        "active_on_target_date": bool(relevant_occ),
    }


# =============================================================================
# REDACCIÓN EN ESPAÑOL Y FILTROS ANS / SUPERFICIES
# =============================================================================

def is_red_notam(n_obj, today_local_date, cutoff_local_dt):
    """
    Rojo editorial de novedades en tabla (#C53929):
    - Publicado desde el corte anterior (ayer 18:00 local, o viernes 18:00 si hoy es lunes),
    - Inicia hoy (en hora local), O
    - Vence hoy (en hora local).
    """
    iss_str = str(n_obj.get("issueDate", "")).strip()
    if iss_str:
        try:
            iss_dt = datetime.strptime(iss_str[:19], "%Y-%m-%d %H:%M:%S").replace(tzinfo=LIMA_TZ)
            if iss_dt >= cutoff_local_dt:
                return True
        except ValueError:
            pass

    start_dt = parse_utc(n_obj.get("startDate")) or parse_utc(extract_item_b_raw(n_obj.get("icaoMessage", "")))
    if start_dt and start_dt.astimezone(LIMA_TZ).date() == today_local_date:
        return True

    if not is_perm_notam(n_obj):
        end_dt = parse_utc(n_obj.get("endDate")) or parse_utc(extract_item_c_raw(n_obj.get("icaoMessage", "")))
        if end_dt and end_dt.astimezone(LIMA_TZ).date() == today_local_date:
            return True

    return False


def anchor_id(nid):
    return "notam-" + str(nid).replace("/", "-")


def load_indicadores_ctnav():
    """Carga el catálogo oficial Indicadores de Lugar CTNAV.xlsx -> {icao: (nombre, distintivo)}."""
    candidates = [
        os.path.join(LOCAL_OUT_DIR, "Indicadores de Lugar CTNAV.xlsx"),
        os.path.join(BASE_DIR, "REPORTE NOTAMS", "Indicadores de Lugar CTNAV.xlsx"),
    ]
    indicadores = {}
    path = next((p for p in candidates if os.path.exists(p)), None)
    if not path:
        return indicadores
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    for row in ws.iter_rows(min_row=6, values_only=True):
        if not row or len(row) < 5:
            continue
        icao = str(row[2] or "").strip().upper()
        distintivo = str(row[3] or "").strip()
        nombre = str(row[4] or "").strip()
        if len(icao) == 4 and icao.startswith("SP"):
            indicadores[icao] = (nombre, distintivo)
    wb.close()
    return indicadores


def has_ats_service(icao, indicadores):
    if icao in LIMA_ICAOS or icao in CUSCO_ICAOS or icao in INTL_ICAOS or icao in AIRPORT_DISPLAY:
        return True
    _, distintivo = indicadores.get(icao, ("", ""))
    return bool(distintivo)


def is_surface_notice_spjc_spzo(icao, msg_e):
    """
    Determina si un aviso de SPJC o SPZO afecta superficies representadas en los planos:
    pistas, franjas, calles de rodaje, accesos/puertas de transferencia, plataformas,
    puestos/taxilanes (TXL/APN/STAND) y procedimientos en superficie.
    IMPORTANTE: la exclusión de puestos/PEA y TXL de la tabla ANS NO se aplica a los planos.
    Excluye RPAS, tiro, globos, obstáculos externos, radioayudas, frecuencias y horarios SER.
    """
    if icao not in ("SPJC", "SPZO"):
        return False
    u = msg_e.upper().strip()
    # Exclusiones expresas del plano (actividades aéreas/externas/administrativas)
    if any(k in u for k in (
        "121.5", "EMERGENCY FREQ", "CLIMB GRADIENT", "GRADIENTE", "DRILL RIGS", "CONST CRANES",
        "SPR91", "SPR68", "SPR46", "AIR DISPLAY", "PARACHUTE", "PJE", "TSA ", "TRA ",
        "GUN FIRING", "GUN-FIRING", "A-CDM", "ACDM", "GNSS", "AERODEPORTIVA", "PARAPENTE",
        "PARATRIKE", "PARAMOTOR", "ALA DELTA", "COSTA VERDE", "RPAS", "DRONE",
        "PROBE BALLOON", "GLOBO SONDA", "RADIOSONDA", "HR SER", "SER HR", "AVBL O/R",
        "HTTPS://", "NEW PCR", "NUEVO PCR", "RFFS", "FIRE FIGHTING", "SEI ",
        "VOR", "DME", "ILS", "NDB", "PAPI", "APAPI", "SEQUENCED FLG LGT", "ALS ",
        "IAC ", "IAP ", "SID ", "STAR ", "AMENDMENT DA(H)",
    )):
        return False
    return bool(re.search(
        r"\b(RWY|TWY|TXL|TAXI\s+LANE|GATE\s+TRANSFER|APN|APRON|ACFT\s+STAND|PARKING\s+STAND|STAND\s+NR|PEA|STRIP|TORA|ASDA|LDA)\b",
        u,
    ))


def is_excluded_non_ans_table(e_txt, icao, indicadores):
    """
    Filtros de exclusión exclusivos para la TABLA ANS (resumen de navegación aérea):
    - Horarios de atención/operación (HR SER / AVBL O/R).
    - Actividades aerodeportivas Costa Verde.
    - SEI/RFFS sin afectación directa ANS.
    - Puestos/PEA y TXL de gestión interna de plataforma (solo tabla; NO planos SPJC/SPZO).
    - Enmiendas permanentes de PCR/PCN, combustible, pistola de señales, RCR rutinarios,
      globos sonda, RPAS, corte de césped, helipuertos y aeródromos privados sin distintivo ATS.
    """
    u = e_txt.upper().strip()
    if not has_ats_service(icao, indicadores):
        return True
    if any(k in u for k in ("HR SER", "SER HR", "AVBL O/R", "OPR HR", "AD HR", "ATS HR", "TWR HR")):
        return True
    if any(k in u for k in ("COSTA VERDE", "PARAPENTE", "PARATRIKE", "PARAMOTOR", "ALA DELTA", "AERODEPORTIVA")):
        return True
    if any(k in u for k in ("RFFS", "FIRE FIGHTING", "RESCUE AND FIRE", "SEI ")) and not re.search(
        r"\b(RWY|TWY|ILS|VOR|DME|ATS|TWR)\b", u
    ):
        return True
    if any(k in u for k in ("ACFT STAND", "PARKING STAND", "PEA ", "STANDS ", "TXL ", "TAXI LANE")):
        return True
    if any(k in u for k in (
        "CHECKLIST", "TRIGGER NOTAM", "AIRAC NIL", "HTTPS://", "NEW PCR", "NUEVO PCR",
        "NUEVOS VALORES DE PCR", "PCR ACTUALIZADO", "INDICE DE CLASIFICACION DE PAVIMENTOS", "PCN ",
        "JET A1", "TURBO A1", "PISTOLA DE SENALES", "SE AUTH FUNCIONAMIENTO",
        "NEW COORD:", "VFR PROC AVBL FOR NGT OPS",
    )):
        return True
    if re.match(r"^(?:PAPI|APAPI)\s+RWY\s+[0-9/LRC]+\s+AVBL\.?$", u):
        return True
    if re.match(r"^RCR\s+\d{2}\b", u):
        return True
    if re.search(r"(MAKE HAND AMENDMENT|AMENDMENT DA\(H\)|ENMIENDESE DA\(H\)|CORRESPOND TO OCA\(H\))", u):
        return True
    if any(k in u for k in ("RPAS", "DRONE", "PROBE BALLOON", "GLOBO SONDA", "RADIOSONDA", "GRASS CUTTING", "VIRAJE LENTO")):
        return True
    if u.startswith("HLP ") or "HELIPUERTO" in u:
        return True
    if u.startswith("OBST ") and not re.search(r"\b(RWY|GRADIENT)\b", u):
        return True
    if ("AD CLSD" in u or "AD CERRADO" in u or "SUSPENDEN LAS OPERACIONES" in u) and (
        icao not in INTL_ICAOS and icao not in LIMA_ICAOS and icao not in CUSCO_ICAOS
    ):
        _, distintivo = indicadores.get(icao, ("", ""))
        if not distintivo:
            return True
    if icao == "SPLP" and not re.search(r"\b(AD CLSD|RWY)\b", u):
        return True
    return False


def is_ans_reportable(n_obj, indicadores):
    """Evalúa si un NOTAM vigente (sin corte fijo de fecha de emisión) es reportable en la Tabla ANS."""
    icao = str(n_obj.get("facilityDesignator", "")).strip().upper()
    msg = str(n_obj.get("icaoMessage", ""))
    e_txt = extract_item_e(msg).upper()

    if is_excluded_non_ans_table(e_txt, icao, indicadores):
        return False

    return bool(re.search(
        r"\b(RWY|TWY|APN\s+CLSD|ILS|VOR|DME|NDB|MSSR|SSR|RADAR|GNSS|CPDLC|FANS|FREQ|VHF|"
        r"ALS|APAPI|PAPI|FLG\s+LGT|BIRD\s+HAZARD|VENTEO\s+DE\s+GAS|TSA|TRA|PJE|PARACHUTE|"
        r"AIR\s+DISPLAY|GUN\s+FIRING|GUN-FIRING|IAC|IAP|SID|STAR|FPL|RTE|TMA|CTR|FIR|"
        r"GRADIENT|A-CDM|ACDM|TWR\s+WO\s+VIS|AD\s+CLSD|AD\s+[A-Z0-9]+\s+CLSD|"
        r"AVBL\s+SOLO\s+OPS|CHECKPOINT\s+VOR)\b",
        e_txt,
    ))


ACRONYM_TOKENS = [
    "A-CDM", "ACDM", "APAPI", "PAPI", "DME", "DVOR", "VOR", "ILS", "NDB", "GNSS",
    "MSSR", "SSR", "CPDLC", "FANS-1/A", "TWR", "TWY", "TXL", "RWY", "APN", "ACFT",
    "TSA", "TRA", "PJE", "ATC", "ATS", "AFIS", "FIS", "FPL", "TMA", "CTR", "ATZ",
    "AWY", "ACC", "FIR", "AIP", "SUP", "AMDT", "IAC", "IAP", "SID", "STAR", "VFR",
    "IFR", "AMSL", "AGL", "TORA", "TODA", "ASDA", "LDA", "DTHR", "OCA/H", "OCA",
    "OCH", "CAT", "GND", "NOTAM", "MEDEVAC", "HEAD", "PNP", "UTC", "NM", "FT",
    "MHz", "VHF", "U/S", "AD", "ALS",
]


def preserve_acronyms(txt):
    """Mantiene en MAYÚSCULAS los acrónimos aeronáuticos y canales (ej. CH 90X, MHz)."""
    txt = re.sub(r"(\d+(?:\.\d+)?)\s*(nm|ft|m)\b", lambda m: f"{m.group(1)} {m.group(2).upper() if m.group(2).lower() in ('nm','ft') else 'm'}", txt, flags=re.IGNORECASE)
    txt = re.sub(r"(\d+(?:\.\d+)?)\s*mhz\b", r"\1 MHz", txt, flags=re.IGNORECASE)
    for acr in ACRONYM_TOKENS:
        txt = re.sub(rf"(?<![A-Za-z0-9]){re.escape(acr)}(?![A-Za-z0-9])", acr, txt, flags=re.IGNORECASE)
    txt = re.sub(r"\bACDM\b", "A-CDM", txt)
    txt = re.sub(r"\bch\s*([0-9]+[xy])\b", lambda m: f"CH {m.group(1).upper()}", txt, flags=re.IGNORECASE)
    txt = re.sub(r"\bmhz\b", "MHz", txt, flags=re.IGNORECASE)
    txt = re.sub(
        r"\b(TWY|TXL|RWY|CTR|TMA|ATZ|AWY|FIR|SPR|SPP)\s*([a-z0-9/]+)\b",
        lambda m: (
            f"{m.group(1).upper()} {m.group(2)}"
            if m.group(2).lower() in {"y", "e", "o", "u", "a", "de", "en", "con", "por", "sin", "al", "del", "no", "cerrada", "cerradas", "cerrado", "disponible", "inoperativo", "fuera"}
            else f"{m.group(1).upper()} {m.group(2).upper()}"
        ),
        txt,
        flags=re.IGNORECASE,
    )
    for tok in ("RNAV", "RNP", "AR", "FAF", "IAF", "IF", "MAPT", "JCL", "LPA", "SLS", "IQT", "URA", "MLV", "IAND", "ZCO", "BTE", "VATES", "ATATU", "SPIM", "SPJC", "SPZO", "SPJR", "SPLP", "SPLH"):
        txt = re.sub(rf"(?<![A-Za-z0-9]){tok}(?![A-Za-z0-9])", tok, txt, flags=re.IGNORECASE)
    for proper in ("Perú", "Peru", "Nacional", "Bergerie", "Iquitos", "Lima", "Cusco", "Piura", "Pisco", "Chiclayo", "Pucallpa", "Tarapoto", "Talara", "Yurimaguas", "Malvinas", "Salinas", "Huacho", "Sullana", "Nasca"):
        rep_p = "Perú" if proper.lower() == "peru" else proper
        txt = re.sub(rf"\b{proper.lower()}\b", rep_p, txt, flags=re.IGNORECASE)
    txt = re.sub(r"\b([A-Za-z]{2}\d{3})\b", lambda m: m.group(1).upper(), txt)
    return txt


REVIEWED_ITEM_E_SUMMARIES = {
    "RWY 16L AVBL FOR LDG FOR ALL FLT DEST MIL OR POLICE APN": (
        "RWY 16L disponible para aterrizaje de todos los vuelos con destino a la plataforma militar o policial."
    ),
    "RWY 16L NOT AVBL DUE TO OPERATIONAL REASONS, EXC EMERG FLT": (
        "RWY 16L no disponible por razones operacionales, excepto para vuelos de emergencia."
    ),
    (
        "REF SUP 12/24 TEMPORARY BIDIRECTIONAL RWY CROSSING PROC. FOR TOWING ACFT IS SUSPENDED, ACCEPTABLE "
        "RWY 16L/34R CROSSING PROC FOR TOWING ACFT AS FOLLOWS: - WHEN RWY 16L/34R IN USE BIDIRECTIONAL: TWY "
        "A AND TWY L - ACFT AND VEHICLES SHALL HOLD SHORT OF CAT I MARKINGS/SIGNS AND WAIT FOR ATC "
        "INSTRUCTIONS, ACFT AND VEHICLES MUST ENSURE TO CROSS CAT I MARKING BFR REP RWY VACATED. - WHEN RWY "
        "16L/34R BIDIRECTIONAL: TWY F AND L7 - ACFT AND VEHICLES SHALL HOLD SHORT OF CAT I MARKINGS/SIGNS "
        "AND WAIT FOR ATC INSTRUTIONS, ACFT AND VEHICLES MUST ENSURE TO CROSS CAT I MARKING BFR REP RWY "
        "VACATED"
    ): (
        "Suspendido el procedimiento temporal de cruce bidireccional para remolque del SUP 12/24. Cruce de RWY 16L/34R para remolque vía TWY A–L y TWY F–L7: esperar antes de marcas/señales CAT I, aguardar instrucción ATC y cruzar CAT I antes de reportar pista libre."
    ),
    (
        "WHEN RWY 16L/34R IN USE UNIDIRECTIONAL (WEST TO EAST) TWY L5 AND TWY D - TAX ACFT SHALL HOLD SHORT "
        "OF CAT I MARKING AND WAIT FOR ATC INSTRUCTIONS, TAX ACFT MUST ENSURE TO CROSS CAT I MARKINGS/SIGNS "
        "BFR REP RWY VACATED"
    ): (
        "Con la RWY 16L/34R en uso unidireccional de oeste a este, las aeronaves en rodaje por las TWY L5 y D deben esperar antes de la señalización CAT I, aguardar instrucciones ATC y cruzar dicha señalización antes de reportar pista libre."
    ),
    (
        "WHEN RWY 16L/34R IN USE BIDIRECTIONAL TWY L5 AND TWY D - TAX ACFT SHALL HOLD SHORT OF CAT I MARKING "
        "AND WAIT FOR ATC INSTRUCTIONS, TAX ACFT MUST ENSURE TO CROSS CAT I MARKINGS/SIGNS BFR REP RWY "
        "VACATED"
    ): (
        "Con la RWY 16L/34R en uso bidireccional, las aeronaves en rodaje por las TWY L5 y D deben esperar antes de la señalización CAT I, aguardar instrucciones ATC y cruzar dicha señalización antes de reportar pista libre."
    ),
    (
        "ALL ACFT TKOF FM RWY 16L MUST FLW NEXT INSTRUCTION: DO NOT CONSIDER TWY L1 AS HLDG POINT. HLDG "
        "POINT RWY 16L IS LOCATED ON TWY L. ALL ACFT DO NOT PASS HLDG POINT WO PREVIOUS AUTH FM ATC"
    ): (
        "Punto de espera de RWY 16L ubicado en TWY L (no considerar TWY L1 como punto de espera). No cruzar sin autorización previa de ATC."
    ),
    (
        "RWY 16R AVBL FM V2 INT 2773M TORA, ALL DEPARTURES LEAVING APN 1 MUST REPORT ON GND FREQ IF UNABLE "
        "TO TKOF FM V2 INT"
    ): (
        "RWY 16R disponible desde intersección V2 (TORA 2 773 m). Salidas desde APN 1 que no puedan despegar desde V2 deben notificarlo en frecuencia GND."
    ),
    (
        "RWY 16L HLDG POINT MARKINGS AND SIGNS NOT AVBL ON TWY B, C, D, E AND G. PILOTS SHALL REPORT RWY "
        "VACATED WHEN ACFT HAS FULLY ENTERED TWY A OR TWY F"
    ): (
        "Marcas y señales de punto de espera de RWY 16L no disponibles en TWY B, C, D, E y G. Reportar pista libre cuando la aeronave haya ingresado completamente a TWY A o TWY F."
    ),
    (
        "TWY L BTN TWY L5 AND TWY L7 NOT AVBL FOR TAX CAT D AND CAT E ACFT. RWY 34R AVBL FOR CAT D AND CAT E "
        "ACFT VIA TWY F"
    ): (
        "TWY L entre TWY L5 y TWY L7 no disponible para rodaje de aeronaves CAT D y CAT E. RWY 34R disponible para CAT D y CAT E vía TWY F."
    ),
    "LIMA EMERGENCY FREQ 121.500MHZ COV LTD. AVBL ONLY IN EACH TMA": (
        "Frecuencia de emergencia Lima 121.500 MHz con cobertura limitada, disponible únicamente dentro de cada TMA."
    ),
}


def translate_icao_to_spanish(n_obj, cutoff_utc=None, for_table=True):
    """Traduce o normaliza el campo E (+ D para tabla) a español limpio con acrónimos en mayúsculas."""
    msg = str(n_obj.get("icaoMessage", ""))
    e_raw = extract_item_e(msg)
    u = re.sub(r"\s+", " ", e_raw.upper()).strip()
    sched_info = evaluate_notam_schedule(n_obj, cutoff_utc=cutoff_utc)
    sched = sched_info["table_schedule_local"] if for_table else ""
    prefix_prog = "[PROGRAMADO] " if sched_info["is_scheduled"] else ""

    def _finish(text, append_sched=True):
        out = preserve_acronyms(text.strip())
        if append_sched and for_table and sched and sched not in out:
            out = f"{out.rstrip('.')} ({sched})."
        elif not out.endswith("."):
            out += "."
        return prefix_prog + out

    reviewed = REVIEWED_ITEM_E_SUMMARIES.get(u.rstrip("."))
    if reviewed:
        return _finish(reviewed, append_sched=for_table)

    # Operaciones segregadas RWY 16R LDG ONLY / RWY 16L TKOF ONLY (ej. A3424/26, A4063/26)
    if re.search(r"\bRWY\s+16R\s+AVBL\s+(?:FOR\s+)?LDG\s+ONLY\s+AND\s+RWY\s+16L\s+AVBL\s+(?:FOR\s+)?TKOF\s+ONLY\b", u):
        excs = []
        if "EMERG" in u:
            excs.append("vuelos de emergencia")
        if "HEAD" in u:
            excs.append("aeronaves de Estado (HEAD)")
        if "MEDEVAC" in u:
            excs.append("MEDEVAC")
        if "MEDICAL TRANSPORTATION" in u:
            excs.append("transporte médico")
        exc_txt = f", excepto {', '.join(excs)}" if excs else ""
        return _finish(f"RWY 16R disponible solo para aterrizajes y RWY 16L disponible solo para despegues{exc_txt}.")

    # Prohibición de giro de 180° en pista para evitar deterioro asfáltico (ej. A3712/26, A3740/26, A4156/26)
    m_180 = re.match(r"^180\s+DEG\s+TURN\s+ON\s+RWY\s+([0-9/LRC]+)\s+IS\s+NOT\s+ALLOWED\s+IN\s+ORDER\s+TO\s+AVOID\s+ASPHALTIC\s+LAYER\s+DETERIORATION", u)
    if m_180:
        return _finish(
            f"Prohibido el giro de 180° en RWY {m_180.group(1)} para evitar deterioro de la capa asfáltica (limitación en superficie; no declara cierre de pista)."
        )

    # TXL / Taxi lane limitada por obras entre puestos (ej. A3513/26, A4052/26)
    m_txl = re.match(
        r"^(?:TAXI\s+LANE|TXL)\s+([A-Z0-9\s]+?)\s+BTN\s+(?:ACFT\s+)?STAND\s+([A-Z0-9]+)\s+AND\s+(?:ACFT\s+)?STAND\s+([A-Z0-9]+)\s+LTD\s+DUE\s+(?:TO\s+)?WIP",
        u,
    )
    if m_txl:
        lane, s1, s2 = m_txl.groups()
        extra = " Precaución durante el rodaje." if "CTN" in u else ""
        return _finish(
            f"TXL {lane.strip()} limitada por obras entre referencias de puestos {s1} y {s2} (no declara cierre de dichos puestos).{extra}",
            append_sched=for_table,
        )

    # Grúas / perforadoras y gradiente mínimo de ascenso (ej. A2978/26, A4010/26 - regla 8: usar 'mantener')
    m_grad = re.search(
        r"OBST\s+DRILL\s+RIGS\s+AND\s+CONST\s+CRANES\s+OF\s+(\d+M)\s+HGT\s+DIST\s+(\d+M)\s+FM\s+END\s+RWY\s+([0-9LRC/]+).*?MIN\s+CLIMB\s+GRADIENT\s+OF\s+([0-9.]+)\s*PCT",
        u,
    )
    if m_grad:
        hgt, dist, rwy, pct = m_grad.groups()
        return _finish(
            f"Precaución por obstáculos (perforadoras y grúas de construcción de {hgt.lower()} de altura a {dist.lower()} del extremo de RWY {rwy}); ACFT en salida deberán mantener gradiente de ascenso mínimo de {pct}%."
        )

    # Restricción monomotor en TMA Lima (ej. A2864/26, A3970/26)
    m_tma = re.search(
        r"LIMA\s+TMA:\s+ENTRY\s+OF\s+SINGLE-ENGINE\s+CAT\s+A\s+ACFT\s+RESTRICTED\s+WITHIN\s+(\d+\s*NM)\s+RADIUS\s+CENTERED\s+ON\s+([A-Z]+\s+DVOR|[A-Z]+\s+VOR)",
        u,
    )
    if m_tma:
        rad, vor = m_tma.groups()
        return _finish(
            f"Entrada de ACFT monomotor CAT A restringida en el TMA Lima dentro de un radio de {rad} centrado en {vor} (solo multimotores CAT A, B, C y D autorizados, excepto VFR a 2 000 FT o inferior fuera de procedimientos IFR/rutas ATS y operaciones dentro de SPR68 y SPR68A)."
        )

    # Radar MSSR / SSR fuera de servicio (ej. A4102/26)
    m_mssr = re.match(r"^(MSSR\s+MODE\s+S|MSSR|SSR|PSR|RADAR)\s+([A-ZÁÉÍÓÚÑ\s]+?)\s+U/S(?:\s+DUE\s+TO\s+MAINT)?$", u)
    if m_mssr:
        kind_r, loc_r = m_mssr.groups()
        causa = " por mantenimiento" if "MAINT" in u else ""
        return _finish(f"Radar {kind_r} de {loc_r.strip().title()} fuera de servicio{causa}.")

    # Aproximación VOR vigente con cambio de altitud FAF por DTHR (ej. A3979/26)
    m_faf = re.match(
        r"^(VOR|ILS|RNP|RNAV)\s+RWY\s+([0-9LRC]+)\s+IAP\s+REMAINS\s+IN\s+FORCE\.\s+FAF\s+ALT\s+CHG\s+TO\s+(\d+)\s*FT\s+DUE\s+TO\s+DTHR\s+(\d+)\s*M\.\s+OCA/H\s+AND\s+VIS\s+WITHOUT\s+CHG",
        u,
    )
    if m_faf:
        proc_t, rwy_t, faf_ft, dthr_m = m_faf.groups()
        return _finish(
            f"Sigue vigente la aproximación {proc_t} a RWY {rwy_t}. Altitud del FAF cambia a {faf_ft} FT por umbral desplazado (DTHR) de {dthr_m} m; OCA/H y visibilidad sin cambios."
        )

    # Cierres de pista (inglés y español)
    m_rwy = re.match(r"^RWY\s+([0-9/LRC]+)\s+CLSD(?:\s+(?:DUE\s+TO|DEBIDO\s+A)\s+WIP)?$", u)
    if m_rwy:
        base = f"RWY {m_rwy.group(1)} cerrada por trabajos de mantenimiento" if "WIP" in u else f"RWY {m_rwy.group(1)} cerrada"
        return _finish(base)

    # Cierres de calle de rodaje o puerta de transferencia (con o sin tramo BTN ... AND/TO ...)
    m_twy = re.match(
        r"^(TWY|GATE\s+TRANSFER)\s+([A-Z0-9,\s/\-]+?)\s+CLSD(?:\s+BTN\s+([A-Z0-9\s]+?)\s+(?:AND|TO)\s+([A-Z0-9\s]+?))?(?:\s+(?:DUE\s+TO|DEBIDO\s+A)\s+WIP)?(?:\.\s*(.*))?$",
        u,
    )
    if m_twy:
        surf_raw, ident, b1, b2, tail = m_twy.groups()
        seg = re.sub(r"\bCLSD\b", "", ident, flags=re.IGNORECASE)
        seg = re.sub(r"\s+", " ", re.sub(r"\b(?:TO|AND)\b", "y", seg.strip().replace(" BTN ", " entre "))).strip()
        surface = "Puerta de transferencia" if surf_raw.startswith("GATE") else "TWY"
        plural = "," in seg or " y " in seg.lower()
        adj = "cerradas" if plural else "cerrada"
        tramo = f" entre {b1.strip()} y {b2.strip()}" if (b1 and b2) else ""
        base = f"{surface} {seg} {adj}{tramo}"
        if "WIP" in u:
            base += " por trabajos de mantenimiento"
        tail_u = (tail or "").upper()
        m_avbl = re.search(r"\bTWY\s+([A-Z0-9,\s]+?)\s+AND\s+([A-Z0-9]+)\s+AVBL\b", tail_u)
        if m_avbl:
            base += f". TWY {m_avbl.group(1).strip()} y {m_avbl.group(2).strip()} disponibles"
        elif "TWY L AVBL" in tail_u:
            base += ". TWY L disponible"
        if "PILOTS CTN" in tail_u:
            base += ". Precaución para las tripulaciones"
        if "EXP DLA" in tail_u:
            base += ". Prever demoras"
        return _finish(base)

    # Radioayudas / luces fuera de servicio
    m_navaid = re.match(
        r"^(DME|VOR|ILS|ILS/DME|VOR/DME|NDB)\s*([A-Z]{2,4})?(?:\s+FREQ\s+([0-9.]+)\s*MHZ)?(?:\s+(CH\s*\d+[XY]))?\s*(?:U/S|NOT\s+AVBL)(?:\s+DUE\s+TO\s+(FLTCK|MAINT))?(?:\.\s*(.*))?$",
        u,
    )
    if m_navaid:
         eq, ident, freq, ch, cause, tail = m_navaid.groups()
         det = []
         if freq:
             det.append(f"{freq} MHz")
         if ch:
             det.append(ch.strip())
         det_s = f" ({', '.join(det)})" if det else ""
         id_s = f" {ident}" if ident else ""
         cause_s = " por inspección en vuelo" if cause == "FLTCK" else (" por mantenimiento" if cause == "MAINT" else "")
         base = f"{eq}{id_s}{det_s} fuera de servicio{cause_s}"
         if tail and re.search(r"IAC\s+RWY\s*([0-9LRC]+)\s+NOT\s+AVBL", tail):
             r_m = re.search(r"IAC\s+RWY\s*([0-9LRC]+)\s+NOT\s+AVBL", tail)
             base += f"; procedimiento IAC RWY {r_m.group(1)} no disponible"
         elif tail and "EXP DLA" in tail:
             base += ". Prever demoras"
         return _finish(base)

    m_als = re.match(r"^(ALS|SEQUENCED\s+FLG\s+LGT)\s+RWY\s+([0-9/LRC]+)\s+U/S\.?$", u)
    if m_als:
        kind_l = "Sistema de luces de aproximación (ALS)" if m_als.group(1) == "ALS" else "Luces de destellos secuenciales"
        return _finish(f"{kind_l} de RWY {m_als.group(2)} fuera de servicio.")

    m_apapi = re.match(r"^(PAPI|APAPI)\s+RWY\s+([0-9/LRC]+)\s+(?:INOP|U/S)\.?$", u)
    if m_apapi:
        return _finish(f"{m_apapi.group(1)} de RWY {m_apapi.group(2)} inoperativo.")

    m_bird = re.match(r"^BIRD\s+HAZARD\s+RWY\s+([0-9/LRC]+)\.?$", u)
    if m_bird:
        return _finish(f"Peligro de aves en RWY {m_bird.group(1)}.")

    m_pje = re.match(r"^PJE\s+OVER\s+([A-Z0-9\-\s]+?)\s+ZONE\.\s*PREVIOUS\s+COOR\s+WITH\s+([A-Z\s]+?)\s+IS\s+REQUIRED", u)
    if m_pje:
        zona, atc_u = m_pje.groups()
        return _finish(f"Ejercicio de lanzamiento de paracaidistas (PJE) sobre zona {zona.strip().title()}. Requiere coordinación previa con {atc_u.strip().title()}.")

    m_chk = re.match(r"^CHECKPOINT\s+(VOR/DME|VOR):\s*HDG\s+(\d+)\s+([0-9.]+NM)\s+INT\s+TWY\s+([A-Z0-9]+)\s+AND\s+TWY\s+([A-Z0-9]+)\s+NO(?:T)?\s+AVBL", u)
    if m_chk:
        eq, hdg, dist, t1, t2 = m_chk.groups()
        return _finish(f"Punto de verificación {eq} (rumbo {hdg}°, {dist} en intersección de TWY {t1} y TWY {t2}) no disponible.")

    if "GNSS SIGNAL DEGRADATION" in u:
        m_dist = re.search(r"(\d+\s*NM)\s+AND\s+BELOW\s+(\d+\s*FT)\s+FROM\s+([A-Z0-9]+)", u)
        zona = f" dentro de {m_dist.group(1)} y por debajo de {m_dist.group(2)} respecto a {m_dist.group(3)}" if m_dist else ""
        return _finish(f"Degradación de señal GNSS reportada{zona}; procedimientos RNAV/RNP/AR afectados. Verificar posición con medios alternos y prever demoras.")

    if "TWR WO VIS" in u:
        # Versión en español o inglés
        if re.search(r"\b(LADO|IZQUIERDO|DERECHO|DEBIDO|MALEZA|ARBOLES)\b", u):
            txt_es = re.sub(r"^TWR\s+WO\s+VIS\s+FST\s+(\d+)\s*M\b", r"TWR sin visibilidad en los primeros \1 m", u, flags=re.IGNORECASE)
            txt_es = re.sub(r"^TWR\s+WO\s+VIS\b", "TWR sin visibilidad", txt_es, flags=re.IGNORECASE)
            txt_es = txt_es.capitalize()
            txt_es = re.sub(r"\brwy\s*([0-9/lrc]+)\b", lambda m: f"RWY {m.group(1).upper()}", txt_es, flags=re.IGNORECASE)
            txt_es = txt_es.replace("arboles", "árboles")
            return _finish(txt_es)
        m_vis = re.match(r"TWR\s+WO\s+VIS\s+TO\s+(.*?)(?:\s+DUE\s+TO\s+(.*))?$", u)
        if m_vis:
            zonas = re.sub(r",\s*", ", ", m_vis.group(1)).replace(" INT ", ", intersección ").replace(" AND ", " y ")
            causa = m_vis.group(2) or ""
            causa = re.sub(r"ACFT\s+PARKED\s+ON\s+STAND\s+NR\s*(\d+)", r"ACFT estacionada en puesto \1", causa, flags=re.IGNORECASE)
            txt_vis = f"TWR sin visibilidad hacia {zonas}" + (f" debido a {causa}." if causa else ".")
            return _finish(txt_vis)

    if re.match(r"^AD\s+(?:[A-ZÁÉÍÓÚÑ]+\s+)?CLSD\.?$", u):
        return _finish("AD cerrado de forma permanente." if is_perm_notam(n_obj) else "AD cerrado.")

    if re.match(r"^RWY\s+([0-9/LRC]+)\s+NO(?:T)?\s+AVBL\.?$", u):
        rwy_na = re.match(r"^RWY\s+([0-9/LRC]+)", u).group(1)
        return _finish(f"RWY {rwy_na} no disponible.")

    # Avisos redactados en español (Serie C o texto español con abreviaturas OACI como NO AVBL, WIP, CLSD, U/S, BTN)
    spanish_markers = re.search(
        r"\b(DEBIDO|DESDE|HASTA|ENTRE|PÉRDIDA|PERDIDA|INTERFERENCIA|FUERA\s+DE\s+SERVICIO|"
        r"CERRAD[AO]S?|SUSPENDID[AO]S?|DURANTE|VIGENCIA|TRIPULACION|CONSIGNAR|FRANJA|BORDE|"
        r"PILOTOS|CAPA\s+ASFALTICA|DESPRENDIMIENTO|ASESORAMIENTO|TORRE|CAPACIDAD|INGRESE|"
        r"NOTIFICAR|NUEVA\s+FREQ|POLICIA\s+NACIONAL|REQUIERE\s+PREVIA)\b",
        u,
    )
    english_only_markers = re.search(
        r"\b(SHALL|MUST|WHEN\s+RWY|DUE\s+TO|REMAINS\s+IN\s+FORCE|HOLD\s+SHORT|PILOTS\s+SHALL|ALL\s+FANS)\b",
        u,
    )
    if not spanish_markers or english_only_markers:
        return REVIEW_PENDING

    txt = e_raw
    txt = re.sub(r"\s*COORD:.*$", "", txt, flags=re.IGNORECASE).strip()
    txt = re.sub(r"\s*RDO:.*$", "", txt, flags=re.IGNORECASE).strip()
    txt = re.sub(r"\s*F\)[^\n]*$", "", txt, flags=re.IGNORECASE).strip()
    txt = re.sub(r"\.([A-Za-zÁÉÍÓÚÑáéíóúñ])", r". \1", txt)
    txt = re.sub(r"([A-Za-z])\(", r"\1 (", txt)
    abbrev_es = [
        (r"^WIP\s+FRANJA\b", "Trabajos en la franja"),
        (r"^APN\s+CLSD\s+DEBIDO\s+A\s+MAX\s+CAPACIDAD\b", "Plataforma (APN) cerrada debido a máxima capacidad"),
        (r"^FST\s+(\d+)\s*M\b", r"Primeros \1 m de"),
        (r"\.\s*FST\s+(\d+)\s*M\b", r". Primeros \1 m de"),
        (r"\bINFO\s+DE\s+AD\b", "INFO de AD"),
        (r"\bNO\s+AVBL\b", "no disponible"),
        (r"\bAVBL\s+SOLO\s+OPS\b", "disponible solo para operaciones"),
        (r"\bAVBL\b", "disponible"),
        (r"\bU/S\b", "fuera de servicio"),
        (r"\bINOP\b", "inoperativo"),
        (r"\bCLSD\b", "cerrado"),
        (r"\bWIP\b", "trabajos en progreso"),
        (r"^TRA\s+DEBIDO\s+A\b", "Área temporalmente reservada (TRA) debido a"),
        (r"^TSA\s+DEBIDO\s+A\b", "Área temporalmente segregada (TSA) debido a"),
        (r"\bPOSS\b", "Posible"),
        (r"\bPERDIDA\b", "pérdida"),
        (r"\bCAPA\s+ASFALTICA\b", "capa asfáltica"),
        (r"\bMAX\s+CAPACIDAD\b", "máxima capacidad"),
        (r"\bTRIPULACION\b", "tripulación"),
        (r"\bPOLICIA\s+NACIONAL\s+DEL\s+PERU\b", "Policía Nacional del Perú"),
        (r"\bPOLICIA\b", "Policía"),
        (r"\bDIRECCION\b", "dirección"),
        (r"\bLIMITE\b", "límite"),
        (r"\bNOTIFICACION\b", "notificación"),
        (r"\bREALIZARA\b", "realizará"),
        (r"\bSGL\b", "de señal"),
        (r"\bAPCH\b", "aproximación"),
        (r"\bBTN\b", "entre"),
        (r"\bRDL\b", "radiales"),
        (r"\bFM\s+([A-Za-z]{3})\s+VOR\b", r"del VOR \1"),
        (r"\bPREVIA\s+COOR\b", "coordinación previa"),
        (r"\bCOOR\b", "coordinación"),
        (r"\bCTC\b", "contactar a"),
        (r"\bREP\b", "reportar a"),
        (r"\bRTE\b", "ruta"),
        (r"\bFREQ\b", "frecuencia"),
        (r"\bALTN\b", "alterna"),
        (r"\bAEREOS\b", "aéreos"),
        (r"\bREQ\b", "solicitar"),
    ]
    if txt == txt.upper():
        txt = txt.lower().capitalize()
    for pat, rep in abbrev_es:
        txt = re.sub(pat, rep, txt, flags=re.IGNORECASE)
    txt = txt[0].upper() + txt[1:] if txt else txt
    txt = re.sub(r"\.\s+([a-záéíóúñ])", lambda m: ". " + m.group(1).upper(), txt)
    return _finish(txt)


# =============================================================================
# GEOMETRÍAS Y SÍMBOLOS APROBADOS PARA PLANOS SPJC (1800x1200) Y SPZO (2000x290)
# =============================================================================
# Regla de diseño estricta:
# - Solo cierres de tramos de pista/calle llevan trazos rojos (stroke-linecap="butt").
# - Puertas de entrada o transferencia cerradas: puntos rojos (nunca líneas transversales).
# - Obras y limitaciones sin cierre: solo puntos ámbar de referencia.
# - Procedimientos: solo puntos azules de referencia (nunca trazos de pista completa).

SPJC_RUNWAY_SEGMENTS = {
    "16L/34R": [(186, 548, 1658, 124)],
    "16R/34L": [(38, 1132, 1510, 704)],
}

SPJC_TAXIWAY_SEGMENTS = {
    "M": [(810, 476, 1412, 292)],
    "M_R_M1": [(810, 476, 965, 428)],
    "M_M1_M2": [(965, 428, 1142, 372)],
    "M_M2_M3": [(1142, 372, 1255, 338)],
    "M_M3_M4": [(1255, 338, 1412, 292)],
    "U_Q_U1": [(840, 775, 1058, 728)],
    "V3": [(1105, 750, 1122, 804)],
    "V5": [(1480, 646, 1498, 696)],
}

SPJC_GATE_POINTS = {
    "M1": (972, 452),
    "M2": (1150, 396),
    "M3": (1262, 362),
    "M4": (1420, 316),
    "U1": (1050, 704),
    "U2": (1228, 652),
    "U3": (1358, 612),
}

SPZO_RUNWAY_SEGMENTS = {
    "10/28": [(74, 68, 1870, 77)],
}

SPZO_TAXIWAY_SEGMENTS = {
    "A": [(846, 153, 887, 148), (887, 148, 1001, 82)],
    "B": [(780, 82, 780, 153)],
    "C": [(400, 153, 672, 153)],
    "C_PARTIAL_D": [(418, 153, 672, 153)],
    "D": [(429, 82, 404, 104), (404, 104, 400, 153)],
}


def classify_surface_record(n_obj, cutoff_utc=None, target_date_utc=None):
    """
    Reconcilia dinámicamente un registro de superficie SPJC o SPZO desde su texto fuente:
    - Determina categoría gráfica ('red', 'amber', 'blue'), tipo de geometría
      ('closure_seg', 'closure_gate', 'point', 'unknown'), coordenadas sobre el lienzo
      correspondiente, etiquetas propias (incluyendo V3 y V5 independientes cuando se afectan),
      y ventanas UTC intersectadas para DÍA (12:00-00:00 UTC) y NOCHE (00:00-12:00 UTC).
    """
    icao = str(n_obj.get("facilityDesignator", "")).strip().upper()
    nid = str(n_obj.get("notamNumber", "")).strip().upper()
    msg = str(n_obj.get("icaoMessage", ""))
    item_e = extract_item_e(msg)
    u = re.sub(r"\s+", " ", item_e.upper()).strip()

    sched = evaluate_notam_schedule(n_obj, cutoff_utc=cutoff_utc, target_date_utc=target_date_utc)
    summary = translate_icao_to_spanish(n_obj, cutoff_utc=cutoff_utc, for_table=False)

    rec = {
        "id": nid,
        "icao": icao,
        "title": "Superficie",
        "summary": summary,
        "tone": "blue",          # 'red' | 'amber' | 'blue'
        "kind": "Procedimiento", # 'Cierre' | 'Obras / limitación' | 'Procedimiento'
        "segments": [],          # [(x1,y1,x2,y2,dashed_approx), ...] SOLO para tone=='red'
        "points": [],            # [(x,y,pin_tag), ...]
        "extra_labels": [],      # [(x,y,text,tone), ...] ej. V3 / V5 independientes
        "geometry_known": True,
        "geometry_note": "",
        "schedule": sched,
        "raw": n_obj,
    }

    if icao == "SPJC":
        # 1. Procedimientos conocidos (SOLO puntos azules, nunca trazos)
        if "DO NOT CONSIDER TWY L1 AS HLDG POINT" in u or ("HLDG POINT RWY 16L IS LOCATED ON TWY L" in u):
            rec.update({
                "title": "P1 · Espera RWY 16L en TWY L",
                "tone": "blue", "kind": "Procedimiento",
                "points": [(244.8, 616.8, "P1")],
            })
            return rec

        if "WHEN RWY 16L/34R IN USE" in u and "TWY L5 AND TWY D" in u:
            mode_lbl = "Unidirec. W→E" if "UNIDIRECTIONAL" in u else "Bidirec."
            rec.update({
                "title": f"P2 · Cruce L5 y D ({mode_lbl})",
                "tone": "blue", "kind": "Procedimiento",
                "points": [(1107.0, 273.6, "P2"), (1085.4, 229.2, "P2")],
            })
            return rec

        if "CROSSING PROC" in u and "TOWING ACFT" in u and "TWY A AND TWY L" in u:
            rec.update({
                "title": "P3 · Remolque A–L / F–L7",
                "tone": "blue", "kind": "Procedimiento",
                "points": [(192.6, 520.8, "P3"), (1670.4, 129.6, "P3")],
            })
            return rec

        if re.search(r"\bRWY\s+16R\s+AVBL\s+(?:FOR\s+)?LDG\s+ONLY\s+AND\s+RWY\s+16L\s+AVBL\s+(?:FOR\s+)?TKOF\s+ONLY\b", u):
            rec.update({
                "title": "P4 · Pistas segregadas 16R / 16L",
                "tone": "blue", "kind": "Procedimiento",
                "points": [(636.0, 392.0, "P4"), (666.0, 918.0, "P4")],
            })
            return rec

        if "RWY 16R AVBL FM V2 INT" in u and "TORA" in u:
            rec.update({
                "title": "P5 · RWY 16R desde V2 (TORA)",
                "tone": "blue", "kind": "Procedimiento",
                "points": [(335.0, 1046.0, "P5")],
            })
            return rec

        if "RWY 16L AVBL FOR LDG" in u and ("MIL" in u or "POLICE" in u):
            rec.update({
                "title": "P6 · RWY 16L llegadas MIL/policía",
                "tone": "blue", "kind": "Procedimiento",
                "points": [(900.0, 336.0, "P6")],
            })
            return rec

        # 2. Obras y limitaciones sin cierre (SOLO puntos ámbar, nunca trazos)
        if "HLDG POINT MARKINGS AND SIGNS NOT AVBL" in u and "TWY B" in u:
            rec.update({
                "title": "Marcas espera 16L (B, C, D, E, G)",
                "tone": "amber", "kind": "Limitación",
                "points": [
                    (705.0, 342.0, ""), (975.0, 272.0, ""), (1055.0, 248.0, ""),
                    (1185.0, 212.0, ""), (1285.0, 182.0, nid),
                ],
            })
            return rec

        if "TWY L" in u and "L5" in u and "L7" in u and ("CAT D" in u or "CAT E" in u) and "CLSD" not in u:
            rec.update({
                "title": "TWY L (L5–L7) · CAT D/E",
                "tone": "amber", "kind": "Limitación",
                "points": [(1395.0, 259.0, f"{nid} · CAT D/E")],
            })
            return rec

        if ("TAXI LANE T BLUE" in u or "TXL T BLUE" in u) and "CLSD" not in u:
            rec.update({
                "title": "TXL T BLUE (ref. puestos 601–202)",
                "tone": "amber", "kind": "Obras / limitación",
                "points": [(1154.0, 664.0, f"{nid} · TXL T BLUE (aprox.)")],
                "geometry_note": "Puestos 601 y 202 no individualizados en plano base; punto ámbar de sector aproximado.",
            })
            return rec

        if "STRIP" in u and "16R" in u and "CLSD" not in u:
            rec.update({
                "title": "Franja RWY 16R (obras)",
                "tone": "amber", "kind": "Obras en franja",
                "points": [(920.0, 935.0, f"{nid} · Franja 16R (aprox.)")],
                "geometry_note": "Sin perímetro publicado; punto ámbar de sector aproximado.",
            })
            return rec

        if "WIP" in u and "TWY V" in u and "V1" in u and "TWY Q" in u and "CLSD" not in u:
            rec.update({
                "title": "Cercanías TWY V (V1–Q)",
                "tone": "amber", "kind": "Obras en superficie",
                "points": [(605.0, 925.0, f"{nid} · Obras V1–Q (aprox.)")],
                "geometry_note": "Sin perímetro publicado; punto ámbar de sector aproximado.",
            })
            return rec

        # 3. Cierres de pistas, tramos de calles y puertas de transferencia (ROJO)
        # Pista completa cerrada o no disponible para operaciones salvo emergencias
        m_rwy_clsd = re.match(r"^RWY\s+(16L(?:/34R)?|34R|16R(?:/34L)?|34L)\s+(CLSD|NOT\s+AVBL)\b", u)
        if m_rwy_clsd and not re.search(r"\b(FOR\s+TAX\s+CAT|BTN|PORTION)\b", u.split(".", 1)[0]):
            rwy_key = "16L/34R" if m_rwy_clsd.group(1) in ("16L", "16L/34R", "34R") else "16R/34L"
            segs = [(x1, y1, x2, y2, False) for x1, y1, x2, y2 in SPJC_RUNWAY_SEGMENTS[rwy_key]]
            rec.update({
                "title": f"RWY {rwy_key}",
                "tone": "red", "kind": "Cierre",
                "segments": segs,
            })
            return rec

        # Cierres combinados o individuales de tramos TWY M / TWY U / V3 / V5 y puertas M1-M4 / U1-U3
        if re.search(r"\b(CLSD|CERRAD[AO]|NOT\s+AVBL)\b", u):
            segs = []
            pts = []
            extra_lbls = []
            notes = []

            # Tramos de TWY M
            if re.match(r"^TWY\s+M\s+CLSD\b", u) and "BTN" not in u.split(".", 1)[0]:
                segs.extend((x1, y1, x2, y2, False) for x1, y1, x2, y2 in SPJC_TAXIWAY_SEGMENTS["M"])
            if "BTN TWY R TO TWY M1" in u or "BTN TWY R AND TWY M1" in u:
                segs.extend((x1, y1, x2, y2, False) for x1, y1, x2, y2 in SPJC_TAXIWAY_SEGMENTS["M_R_M1"])
            if "BTN TWY M1 TO TWY M2" in u or "BTN TWY M1 AND TWY M2" in u:
                segs.extend((x1, y1, x2, y2, False) for x1, y1, x2, y2 in SPJC_TAXIWAY_SEGMENTS["M_M1_M2"])
            if "BTN TWY M2 TO TWY M3" in u or "BTN TWY M2 AND TWY M3" in u:
                segs.extend((x1, y1, x2, y2, False) for x1, y1, x2, y2 in SPJC_TAXIWAY_SEGMENTS["M_M2_M3"])
            if "BTN TWY M3 TO TWY M4" in u or "BTN TWY M3 AND TWY M4" in u:
                segs.extend((x1, y1, x2, y2, False) for x1, y1, x2, y2 in SPJC_TAXIWAY_SEGMENTS["M_M3_M4"])

            # Tramos de TWY U
            if "TWY U" in u and ("TWY Q" in u and "U1" in u) and "CLSD" in u:
                segs.extend((x1, y1, x2, y2, False) for x1, y1, x2, y2 in SPJC_TAXIWAY_SEGMENTS["U_Q_U1"])
            elif "TWY U" in u and "U3" in u and "212" in u and "CLSD" in u:
                pts.append((1415.0, 625.0, f"{nid} · U (U3–212 aprox.)"))
                notes.append("Extremo hacia puesto 212 no individualizado en plano base.")

            # V3 y V5 con etiqueta independiente obligatoria junto a su tramo
            if re.search(r"\bTWY\s+V3\s+CLSD\b|\bAND\s+TWY\s+V3\s+CLSD\b|\bV3\s+CLSD\b", u):
                segs.extend((x1, y1, x2, y2, False) for x1, y1, x2, y2 in SPJC_TAXIWAY_SEGMENTS["V3"])
                extra_lbls.append((1128.0, 815.0, f"V3 · {nid}", "red"))
            if re.search(r"\bTWY\s+V5\s+CLSD\b|\bAND\s+TWY\s+V5\s+CLSD\b|\bV5\s+CLSD\b", u):
                segs.extend((x1, y1, x2, y2, False) for x1, y1, x2, y2 in SPJC_TAXIWAY_SEGMENTS["V5"])
                extra_lbls.append((1504.0, 706.0, f"V5 · {nid}", "red"))

            # Puertas de transferencia cerradas -> PUNTOS ROJOS (nunca trazos)
            for gate_code, (gx, gy) in SPJC_GATE_POINTS.items():
                if re.search(rf"\bGATE\s+TRANSFER\s+{gate_code}\s+(?:CLSD|NOT\s+AVBL)\b", u) or (
                    re.search(rf"\bAND\s+{gate_code}\s+CLSD\b", u)
                ):
                    pts.append((gx, gy, gate_code))

            if segs or pts:
                rec.update({
                    "title": "Superficie / puerta cerrada",
                    "tone": "red",
                    "kind": "Cierre",
                    "segments": segs,
                    "points": pts,
                    "extra_labels": extra_lbls,
                    "geometry_note": " ".join(notes),
                })
                return rec

        # 4. Cualquier aviso nuevo en SPJC cuya geometría exacta no esté tabulada
        if re.search(r"\b(CLSD|CERRAD[AO])\b", u):
            rec.update({
                "title": "Cierre en superficie (ubicación por verificar)",
                "tone": "red", "kind": "Cierre",
                "geometry_known": False,
                "geometry_note": "Geometría exacta no disponible en el plano base; consultar texto OACI.",
            })
        elif re.search(r"\b(WIP|OBRA|LTD|NOT\s+AVBL|DEPRESSION|DETERIORATION|CTN)\b", u):
            rec.update({
                "title": "Obras / limitación (ubicación por verificar)",
                "tone": "amber", "kind": "Obras / limitación",
                "geometry_known": False,
                "geometry_note": "Geometría exacta no disponible en el plano base; consultar texto OACI.",
            })
        else:
            rec.update({
                "title": "Procedimiento en superficie",
                "tone": "blue", "kind": "Procedimiento",
                "geometry_known": False,
                "geometry_note": "Referencia puntual no tabulada en el plano base; consultar texto OACI.",
            })
        return rec

    # ========================= CUSCO · SPZO (2000x290) =========================
    if "180 DEG TURN ON RWY 10/28 IS NOT ALLOWED" in u:
        rec.update({
            "title": "RWY 10/28 · Prohibido giro 180°",
            "tone": "amber", "kind": "Limitación",
            "points": [(1150.0, 72.0, f"{nid} · Prohibido giro 180°")],
        })
        return rec

    if "DEPRESSION" in u and "TWY C" in u and "CLSD" not in u:
        rec.update({
            "title": "Inicio de TWY C (depresión pavimento)",
            "tone": "amber", "kind": "Obras / precaución",
            "points": [(527.0, 148.0, f"{nid} · Inicio TWY C (aprox.)")],
            "geometry_note": "Punto exacto de la depresión no publicado; referencia aproximada.",
        })
        return rec

    m_spzo_rwy = re.match(r"^RWY\s+10/28\s+(CLSD|NOT\s+AVBL)\b", u)
    if m_spzo_rwy:
        rec.update({
            "title": "RWY 10/28",
            "tone": "red", "kind": "Cierre",
            "segments": [(x1, y1, x2, y2, False) for x1, y1, x2, y2 in SPZO_RUNWAY_SEGMENTS["10/28"]],
        })
        return rec

    m_spzo_twy = re.match(r"^TWY\s+([ABCD])\s+(CLSD|CERRAD[AO])\b", u)
    if m_spzo_twy:
        twy_c = m_spzo_twy.group(1)
        if twy_c == "C" and ("TWY D" in u or "PORTION" in u or "PARTE" in u):
            rec.update({
                "title": "TWY C (tramo hacia TWY D)",
                "tone": "red", "kind": "Cierre",
                "segments": [(x1, y1, x2, y2, True) for x1, y1, x2, y2 in SPZO_TAXIWAY_SEGMENTS["C_PARTIAL_D"]],
                "geometry_note": "Extremo inicial del tramo en TWY C aproximado sobre el plano base.",
            })
        else:
            rec.update({
                "title": f"TWY {twy_c}",
                "tone": "red", "kind": "Cierre",
                "segments": [(x1, y1, x2, y2, False) for x1, y1, x2, y2 in SPZO_TAXIWAY_SEGMENTS[twy_c]],
            })
        return rec

    if "PART OF TWY C CLSD" in u or ("TWY C" in u and "CLSD" in u and "TWY D" in u):
        rec.update({
            "title": "Parte de TWY C (hasta antes de D)",
            "tone": "red", "kind": "Cierre",
            "segments": [(x1, y1, x2, y2, True) for x1, y1, x2, y2 in SPZO_TAXIWAY_SEGMENTS["C_PARTIAL_D"]],
            "geometry_note": "Extremo inicial sin precisar en el NOTAM; trazo de sector aproximado.",
        })
        return rec

    if re.search(r"\b(CLSD|CERRAD[AO])\b", u):
        rec.update({
            "title": "Cierre en superficie SPZO (ubicación por verificar)",
            "tone": "red", "kind": "Cierre",
            "geometry_known": False,
            "geometry_note": "Geometría exacta no disponible en el plano base AD 2 SPZO 09; consultar texto OACI.",
        })
    elif re.search(r"\b(WIP|OBRA|LTD|NOT\s+AVBL|DEPRESSION|DETERIORATION|CTN)\b", u):
        rec.update({
            "title": "Obras / limitación SPZO (ubicación por verificar)",
            "tone": "amber", "kind": "Obras / limitación",
            "geometry_known": False,
            "geometry_note": "Geometría exacta no disponible en el plano base AD 2 SPZO 09; consultar texto OACI.",
        })
    else:
        rec.update({
            "title": "Procedimiento en superficie SPZO",
            "tone": "blue", "kind": "Procedimiento",
            "geometry_known": False,
            "geometry_note": "Referencia puntual no tabulada en el plano base AD 2 SPZO 09; consultar texto OACI.",
        })
    return rec


# =============================================================================
# RENDERIZADO SVG DE PLANOS (LIMPIEZA DE DETALLES SECUNDARIOS + ETIQUETAS)
# =============================================================================

def build_spjc_cleanup_masks():
    """Oculta mangas de viento, luces PAPI y recuadros vacíos secundarios del fondo 1800x1200 sin alterar pavimentos."""
    rects = [
        (1453, 202, 20, 28),
        (352, 414, 35, 20),
        (1347, 763, 21, 33),
        (414, 921, 20, 35),
        (255, 456, 22, 45),
        (1243, 294, 24, 46),
        (456, 938, 28, 52),
        (1298, 772, 28, 52),
        (1760, 112, 40, 140),
        (1656, 480, 66, 130),
    ]
    return "".join(
        f'<rect x="{x}" y="{y}" width="{w}" height="{h}" fill="#ffffff"/>'
        for x, y, w, h in rects
    )


def build_spzo_cleanup_masks():
    """Oculta la cota 'FRANJA 3520 X 150 m' y puntos verdes de luces de umbral en el fondo 2000x290."""
    return (
        '<rect x="488" y="30" width="208" height="22" fill="#ffffff"/>'
        '<rect x="56" y="58" width="17" height="23" fill="#ffffff"/>'
        '<rect x="1871" y="42" width="12" height="70" fill="#ffffff"/>'
    )


def build_spjc_svg_base_labels():
    """Etiquetas limpias sobre el plano base oficial SPJC (viewBox 0 0 1800 1200)."""
    labels = [
        ("16L", 124.9, 424.2, "rwy-end"),
        ("34R", 912.3, 143.9, "rwy-end"),
        ("16R", 53.7, 916.7, "rwy-end"),
        ("34L", 837.0, 590.9, "rwy-end"),
        ("RWY 16L / 34R", 445.6, 318.2, "rwy-name"),
        ("RWY 16R / 34L", 435.5, 765.2, "rwy-name"),
        ("L", 214.9, 507.6, "twy"),
        ("L1", 117.8, 500.0, "twy"),
        ("L3", 309.8, 409.1, "twy"),
        ("L4", 537.0, 301.5, "twy"),
        ("L5", 606.7, 272.7, "twy"),
        ("L7", 924.9, 128.8, "twy"),
        ("A", 254.9, 303.0, "twy"),
        ("B", 396.3, 290.9, "twy"),
        ("C", 546.8, 233.3, "twy"),
        ("D", 593.3, 207.6, "twy"),
        ("E", 659.1, 183.3, "twy"),
        ("F", 815.9, 69.7, "twy"),
        ("G", 714.3, 150.0, "twy"),
        ("Q", 419.3, 540.9, "twy"),
        ("R", 449.8, 533.3, "twy"),
        ("R1", 423.5, 489.4, "twy"),
        ("R2", 443.7, 590.9, "twy"),
        ("M", 478.7, 389.4, "twy"),
        ("M1", 535.2, 354.5, "twy"),
        ("M2", 634.2, 304.5, "twy"),
        ("M3", 694.8, 278.8, "twy"),
        ("M4", 783.7, 239.4, "twy"),
        ("U", 524.6, 621.2, "twy"),
        ("U1", 588.1, 610.6, "twy"),
        ("U2", 689.1, 578.8, "twy"),
        ("U3", 756.8, 548.5, "twy"),
        ("V", 535.9, 647.0, "twy"),
        ("V1", 13.6, 900.0, "twy"),
        ("V2", 159.1, 850.0, "twy"),
        ("V3", 616.6, 648.5, "twy"),
        ("V5", 828.7, 551.5, "twy"),
        ("T BLUE", 641.0, 553.0, "apn"),
        ("TERMINAL", 645.1, 484.8, "term"),
        ("TERMINAL 1", 624.9, 36.4, "term"),
        ("APN 100s", 725.1, 268.2, "apn"),
        ("APN 200s", 745.3, 497.0, "apn"),
        ("APN 300s", 522.1, 474.2, "apn"),
        ("APN 400s", 543.3, 540.9, "apn"),
        ("APN 500s", 548.4, 384.8, "apn"),
        ("APN 600s", 586.7, 571.2, "apn"),
    ]
    out = []
    for txt, nx, ny, cls in labels:
        x, y = nx * 1.8, ny * 1.2
        out.append(f'<text x="{x:.1f}" y="{y:.1f}" class="lbl-{cls}">{html.escape(txt)}</text>')
    return "\n".join(out)


def _tone_hex(tone):
    return {"red": COLOR_CLOSURE, "amber": COLOR_AMBER, "blue": COLOR_PROCEDURE}.get(tone, "#475569")


def _render_record_svg_elements(records, is_spzo=False):
    """
    Dibuja exclusivamente:
    - Trazos rojos rectilíneos (stroke-linecap="butt") para cierres de tramo ('segments', solo si tone=='red').
    - Puntos circulares (rojos para puertas cerradas, ámbar para obras/limitaciones, azules para procedimientos).
    - Etiquetas independientes (ej. V3 y V5 junto a su tramo cuando estén afectados).
    """
    seg_svg = []
    pt_svg = []
    lbl_svg = []
    drawn_segs = set()
    drawn_pts = set()
    drawn_pin_tags = set()
    placed_labels = []

    r_dot = 10 if is_spzo else 11
    font_sz = 16 if is_spzo else 20

    for rec in records:
        if rec["schedule"]["is_scheduled"]:
            # Los avisos futuros PROGRAMADO no se dibujan como cierres actuales simultáneos;
            # si tienen punto de referencia se muestran con etiqueta '(PROG.)', nunca trazo rojo sólido activo.
            pass
        col = _tone_hex(rec["tone"])
        if rec["tone"] == "red" and not rec["schedule"]["is_scheduled"]:
            for x1, y1, x2, y2, is_approx in rec["segments"]:
                key = (x1, y1, x2, y2, is_approx)
                if key in drawn_segs:
                    continue
                drawn_segs.add(key)
                is_rwy = abs(x2 - x1) > 1000
                width = (20 if is_spzo else 24) if is_rwy else (18 if is_spzo else 16)
                dash = ' stroke-dasharray="18 10"' if is_approx else ""
                seg_svg.append(
                    f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="{COLOR_CLOSURE}" '
                    f'stroke-width="{width}" stroke-opacity="0.68" stroke-linecap="butt"{dash}/>'
                )

        for px, py, tag in rec["points"]:
            pt_key = (round(px, 1), round(py, 1), col)
            if pt_key not in drawn_pts:
                drawn_pts.add(pt_key)
                pt_svg.append(
                    f'<circle cx="{px:.1f}" cy="{py:.1f}" r="{r_dot}" fill="{col}" stroke="#ffffff" stroke-width="3"/>'
                )
            if tag:
                tag_txt = f"{tag} (PROG.)" if rec["schedule"]["is_scheduled"] else tag
                tag_key = (round(px, 1), round(py, 1), tag_txt, col)
                if tag_key in drawn_pin_tags:
                    continue
                drawn_pin_tags.add(tag_key)
                lx = px + (15 if not is_spzo else 14)
                ly = py + (6 if not is_spzo else 24)
                if tag == "P3" and px < 300:
                    lx, ly = px - 34, py - 10
                elif tag == "P2" and py < 250:
                    lx, ly = px + 16, py - 8
                elif "TXL T BLUE" in tag_txt:
                    lx, ly = px + 14, py - 24
                # Evitar solapamiento vertical entre etiquetas cercanas
                for ox, oy in placed_labels:
                    if abs(lx - ox) < 110 and abs(ly - oy) < (font_sz + 2):
                        ly = oy + font_sz + 4
                placed_labels.append((lx, ly))
                lbl_svg.append(
                    f'<text x="{lx:.1f}" y="{ly:.1f}" font-size="{font_sz}" font-weight="800" '
                    f'fill="{col}" stroke="#ffffff" stroke-width="3.8" paint-order="stroke">{html.escape(tag_txt)}</text>'
                )

        for ex, ey, etxt, etone in rec["extra_labels"]:
            ecol = _tone_hex(etone)
            lbl_svg.append(
                f'<text x="{ex:.1f}" y="{ey:.1f}" font-size="{font_sz}" font-weight="900" '
                f'fill="{ecol}" stroke="#ffffff" stroke-width="4" paint-order="stroke">{html.escape(etxt)}</text>'
            )

    return "".join(seg_svg) + "".join(pt_svg) + "".join(lbl_svg)


def render_spjc_block_svg(bg_uri, block_records):
    overlays = _render_record_svg_elements(block_records, is_spzo=False)
    return f"""
    <div class="canvas-wrap">
      <svg viewBox="0 15 1800 1165" class="canvas-svg" xmlns="http://www.w3.org/2000/svg">
        <image href="{bg_uri}" x="0" y="0" width="1800" height="1200"/>
        {build_spjc_cleanup_masks()}
        {overlays}
        {build_spjc_svg_base_labels()}
      </svg>
    </div>
    """


def render_spzo_svg(bg_uri, spzo_records):
    overlays = _render_record_svg_elements(spzo_records, is_spzo=True)
    labels = [
        ("10", 45.6 * 2.0, 198.1 * 0.29, "rwy-end"),
        ("28", 934.5 * 2.0, 198.1 * 0.29, "rwy-end"),
        ("RWY 10 / 28", 669.5 * 2.0, 204.0 * 0.29, "rwy-name"),
        ("D", 203.7 * 2.0, 380.5 * 0.29, "twy"),
        ("C", 263.5 * 2.0, 492.2 * 0.29, "twy"),
        ("B", 392.6 * 2.0, 380.5 * 0.29, "twy"),
        ("A", 469.5 * 2.0, 386.4 * 0.29, "twy"),
        ("TERMINAL", 390.9 * 2.0, 798.1 * 0.29, "term"),
    ]
    lbl_svg = "\n".join(
        f'<text x="{x:.1f}" y="{y:.1f}" class="lbl-spzo-{cls}">{html.escape(txt)}</text>'
        for txt, x, y, cls in labels
    )
    return f"""
    <div class="spzo-map-wrap">
      <svg viewBox="0 0 2000 290" class="spzo-svg" xmlns="http://www.w3.org/2000/svg">
        <image href="{bg_uri}" x="0" y="0" width="2000" height="290"/>
        {build_spzo_cleanup_masks()}
        {overlays}
        {lbl_svg}
      </svg>
    </div>
    """


def format_surface_card_validity_and_windows(rec, is_spjc=True):
    n_obj = rec["raw"]
    sch = rec["schedule"]
    b_utc = fmt_utc(n_obj.get("startDate") or extract_item_b_raw(n_obj.get("icaoMessage", "")))
    c_utc = "PERM" if sch["is_perm"] else fmt_utc(
        n_obj.get("endDate") or extract_item_c_raw(n_obj.get("icaoMessage", "")),
        include_est=True, n_obj=n_obj,
    )
    prog = "PROGRAMADO · " if sch["is_scheduled"] else ""
    if not sch["parsed_ok"]:
        win_txt = sch["card_schedule_utc"]
    elif is_spjc:
        parts = []
        if sch["intersects_day"]:
            parts.append(f"DÍA: {sch['day_windows_utc']}")
        if sch["intersects_night"]:
            parts.append(f"NOCHE: {sch['night_windows_utc']}")
        win_txt = " | ".join(parts) if parts else sch["card_schedule_utc"]
        if sch["d_raw"] and "(" in sch["card_schedule_utc"]:
            cal_note = sch["card_schedule_utc"].split("(", 1)[1].rstrip(")")
            win_txt += f" ({cal_note})"
    else:
        win_txt = sch["card_schedule_utc"]
    return f"{prog}B) {b_utc} → C) {c_utc} · {win_txt}"


def render_bottom_surface_strip(records, today_date, cutoff_local_dt, is_spjc=True, link_to_annex=True):
    """
    Banda inferior unificada de fichas de cierres, obras, limitaciones y procedimientos
    conservando colores (rojo/ámbar/azul), vigencia B)-C) (con PERM/EST/PROGRAMADO) y ventanas UTC.
    """
    if not records:
        return (
            '<div class="uleg-empty-box">Sin afectaciones activas ni programadas registradas en las superficies '
            'del área de movimiento para este corte.</div>'
        )

    tone_order = {"red": 0, "amber": 1, "blue": 2}
    ordered = sorted(records, key=lambda r: (tone_order.get(r["tone"], 3), r["id"]))

    cards_html = []
    unknown_notes = []
    for rec in ordered:
        nid = rec["id"]
        n_obj = rec["raw"]
        tone = rec["tone"]
        sch = rec["schedule"]
        badges = []
        if sch["is_scheduled"]:
            badges.append('<span class="badge-prog">PROGRAMADO</span>')
        if not sch["parsed_ok"]:
            badges.append('<span class="badge-warn">REVISAR D)</span>')
        if not rec["geometry_known"]:
            badges.append('<span class="badge-warn">SIN GEOMETRÍA</span>')
            unknown_notes.append(f"{nid}: {rec['geometry_note']}")
        if is_red_notam(n_obj, today_date, cutoff_local_dt):
            badges.append('<span class="badge-new">N</span>')

        code_html = (
            f'<a href="#{anchor_id(nid)}" class="notam-link">{html.escape(nid)}</a>'
            if link_to_annex
            else f'<span class="notam-code">{html.escape(nid)}</span>'
        )
        body = rec["summary"]
        if rec["geometry_note"]:
            body = f"{body.rstrip('.')} · {rec['geometry_note']}"
        sched_line = format_surface_card_validity_and_windows(rec, is_spjc=is_spjc)
        cards_html.append(f"""
        <div class="mcard mcard-{tone}">
          <div class="mcard-head">
            {code_html}
            <span class="mcard-title">· {html.escape(rec['kind'])}: {html.escape(rec['title'])}</span>
            {''.join(badges)}
          </div>
          <div class="mcard-body">{html.escape(body)}</div>
          <div class="mcard-sched">{html.escape(sched_line)}</div>
        </div>
        """)

    warn_banner = ""
    if unknown_notes:
        warn_banner = (
            '<div class="geom-warn-bar"><strong>Aviso de geometría pendiente:</strong> '
            + html.escape(" | ".join(unknown_notes))
            + "</div>"
        )

    grid_cls = "bottom-cards-grid" if is_spjc else "bottom-cards-grid-spzo"
    return f"""
    {warn_banner}
    <div class="{grid_cls}">
      {''.join(cards_html)}
    </div>
    """


# =============================================================================
# AGRUPACIÓN Y RELACIONES DOCUMENTADAS EN TABLA ANS (4 BLOQUES)
# =============================================================================

def is_spanish_notam_row(row):
    if str(row["notam"]).upper().startswith("C"):
        return True
    e_up = extract_item_e(row["raw"].get("icaoMessage", "")).upper()
    return bool(re.search(
        r"\b(DEBIDO|EJERCICIOS|PARACAIDISMO|ESPACIOS|REQUIERE|FUERA\s+DE\s+SERVICIO|PERDIDA|INGRESE|TRIPULACION)\b",
        e_up,
    ))


def enrich_and_unify_table_rows(rows):
    """
    1. Agrupa pares bilingües (Serie A + Serie C del mismo evento) y cierres de superficies
       del mismo aeródromo únicamente cuando comparten aeródromo, fechas B)-C), horario D) y régimen.
    2. Cuando un mismo aeródromo tiene cierres simultáneos de RWY y TWY con distinta fecha de inicio
       (ej. Pucallpa o Chiclayo con 1 min o días de diferencia), documenta la relación activa en
       OBSERVACIONES sin inventar reemplazos ni ocultar diferencias de vigencia.
    """
    grouped = []
    idx_map = {}

    for r in rows:
        d_norm = re.sub(r"\s+", " ", extract_item_d(r["raw"].get("icaoMessage", "")).upper()).strip()
        # Para pares bilingües exactos (ej. A2896/26 y C2930/26 en SPIM PERM con 7 min de diferencia de B),
        # normalizar clave si ambos son PERM y comparten el mismo tema FANS-1/A CPDLC
        e_up = extract_item_e(r["raw"].get("icaoMessage", "")).upper()
        if "FANS-1/A" in e_up and r["hasta"] == "PERM":
            key = (r["section"], r["aeropuerto"], "FANS_CPDLC_PERM", d_norm)
        else:
            key = (r["section"], r["aeropuerto"], r["is_red"], r["desde"], r["hasta"], d_norm)

        if key not in idx_map:
            nr = dict(r)
            nr["notams"] = [r["notam"]]
            nr["notam_inis"] = [r["notam_ini"]]
            nr["has_es"] = is_spanish_notam_row(r)
            idx_map[key] = len(grouped)
            grouped.append(nr)
        else:
            g = grouped[idx_map[key]]
            g["notams"].append(r["notam"])
            if r["notam_ini"] not in g["notam_inis"]:
                g["notam_inis"].append(r["notam_ini"])
            if g["dias"].isdigit() and r["dias"].isdigit():
                g["dias"] = str(max(int(g["dias"]), int(r["dias"])))
            elif g["dias"] != r["dias"] and "s/v" in (g["dias"], r["dias"]):
                g["dias"] = "s/v"
            g["is_red"] = g["is_red"] or r["is_red"]

            r_is_es = is_spanish_notam_row(r)
            prefixes = {str(n)[0].upper() for n in g["notams"] if n}
            if ("A" in prefixes and "C" in prefixes) or (r_is_es != g.get("has_es", False)):
                if r_is_es and not g.get("has_es", False):
                    g["texto"] = r["texto"]
                    g["has_es"] = True
            else:
                m1 = re.match(r"^(\[PROGRAMADO\]\s*)?(RWY\s+[0-9/LRC]+)\s+cerrada\s+(por trabajos de mantenimiento.*)$", g["texto"], re.IGNORECASE)
                m2 = re.match(r"^(?:\[PROGRAMADO\]\s*)?(TWY\s+[A-Z0-9,\s/y]+?)\s+cerradas?\b", r["texto"], re.IGNORECASE)
                if m1 and m2:
                    pref = m1.group(1) or ""
                    g["texto"] = f"{pref}{m1.group(2)} y {m2.group(1)} cerradas {m1.group(3)}"
                elif r["texto"].strip().lower() != g["texto"].strip().lower():
                    g["texto"] = g["texto"].rstrip(".") + "; asimismo, " + r["texto"]

    # Relaciones documentadas en OBSERVACIONES entre cierres RWY y TWY activos del mismo aeródromo
    by_ad = {}
    for g in grouped:
        by_ad.setdefault(g["aeropuerto"], []).append(g)

    for ad, ad_rows in by_ad.items():
        rwy_rows = [x for x in ad_rows if re.search(r"\bRWY\s+[0-9/LRC]+\s+CLSD\b", extract_item_e(x["raw"].get("icaoMessage", "")).upper())]
        twy_rows = [x for x in ad_rows if re.search(r"\bTWY\s+[A-Z0-9,\s]+\s+CLSD\b", extract_item_e(x["raw"].get("icaoMessage", "")).upper())]
        if rwy_rows and twy_rows:
            for rw in rwy_rows:
                peers = [n for tw in twy_rows if tw is not rw for n in tw["notams"]]
                if peers and not rw["obs"]:
                    rw["obs"] = f"Relacionado con {', '.join(peers)} (cierre de TWY en {ad.title()})."
            for tw in twy_rows:
                peers = [n for rw in rwy_rows if rw is not tw for n in rw["notams"]]
                if peers and not tw["obs"]:
                    tw["obs"] = f"Relacionado con {', '.join(peers)} (cierre de RWY en {ad.title()})."

    return grouped


# =============================================================================
# ESTILOS COMPARTIDOS PARA REPORTE CTNAV Y EDICIÓN POR PIB
# =============================================================================

def build_common_css():
    return f"""
  @page {{
    size: A4 landscape;
    margin: 6.5mm 7.5mm 6.5mm 7.5mm;
  }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{
    font-family: 'Segoe UI', Arial, Helvetica, sans-serif;
    color: #1e293b;
    background: #ffffff;
    -webkit-print-color-adjust: exact;
    print-color-adjust: exact;
  }}
  a {{ text-decoration: none; }}
  .page {{
    width: 100%;
    page-break-after: always;
    position: relative;
  }}
  .page:last-child {{ page-break-after: auto; }}

  .top-hdr {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    border-bottom: 2.2px solid #0f294a;
    padding: 2px 0 5px 0;
    margin-bottom: 5px;
  }}
  .top-hdr-left {{
    display: flex;
    align-items: center;
    gap: 12px;
  }}
  .top-hdr-left img {{
    height: 31px;
    width: auto;
    flex-shrink: 0;
  }}
  .top-title {{
    font-size: 13.8px;
    font-weight: 800;
    color: #0f294a;
    letter-spacing: 0.2px;
  }}
  .top-sub {{
    font-size: 8.3px;
    color: #475569;
    margin-top: 1.5px;
  }}
  .top-meta {{
    text-align: right;
    font-size: 8.5px;
    color: #334155;
    line-height: 1.38;
  }}
  .top-meta strong {{ color: #0f294a; }}

  .legend-bar {{
    margin-bottom: 5px;
    font-size: 7.7px;
    font-weight: 600;
    color: #0f172a;
    background: #f1f5f9;
    border: 1px solid #cbd5e1;
    border-left: 3.5px solid #0f294a;
    border-radius: 4px;
    padding: 3px 7px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 8px;
  }}
  .dot-r {{ color: {COLOR_CLOSURE}; font-weight: 800; }}
  .dot-a {{ color: {COLOR_AMBER}; font-weight: 800; }}
  .dot-b {{ color: {COLOR_PROCEDURE}; font-weight: 800; }}

  .spjc-map-grid {{
    display: grid;
    grid-template-columns: repeat(2, minmax(0, 1fr));
    gap: 7px;
  }}
  .panel {{
    border: 1px solid #cbd5e1;
    border-radius: 5px;
    padding: 4px 5px;
    background: #f8fafc;
  }}
  .panel-hdr {{
    display: flex;
    justify-content: space-between;
    align-items: baseline;
    margin-bottom: 3px;
    border-bottom: 1px solid #e2e8f0;
    padding-bottom: 2px;
  }}
  .panel-title {{
    font-size: 9.4px;
    font-weight: 800;
    color: #0f294a;
  }}
  .panel-sub {{
    font-size: 7.4px;
    color: #475569;
    font-weight: 600;
  }}

  .canvas-wrap {{
    position: relative;
    width: 100%;
    background: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 4px;
    overflow: hidden;
  }}
  .canvas-svg {{
    display: block;
    width: 100%;
    height: auto;
  }}
  @media print {{
    .spjc-map-grid {{ break-inside: avoid; }}
    .spjc-map-grid .canvas-svg {{ max-height: 82mm; }}
    .mcard {{ break-inside: avoid; }}
  }}

  .spjc-notams {{
    margin-top: 5px;
    border-top: 1.4px solid #cbd5e1;
    padding-top: 4px;
  }}
  .band-hdr {{
    display: flex;
    justify-content: space-between;
    align-items: baseline;
    margin-bottom: 3.5px;
  }}
  .band-title {{
    font-size: 8.6px;
    font-weight: 800;
    color: #0f294a;
    letter-spacing: 0.2px;
  }}
  .band-sub {{
    font-size: 7.1px;
    color: #475569;
  }}

  .bottom-cards-grid {{
    display: grid;
    grid-template-columns: repeat(4, minmax(0, 1fr));
    gap: 3.5px;
  }}
  .bottom-cards-grid-spzo {{
    display: grid;
    grid-template-columns: repeat(2, minmax(0, 1fr));
    gap: 6px;
    margin-bottom: 8px;
  }}
  .geom-warn-bar {{
    background: #fffbeb;
    border: 1px solid #f59e0b;
    border-left: 3.5px solid #d97706;
    border-radius: 3px;
    padding: 3px 6px;
    font-size: 7.2px;
    color: #78350f;
    margin-bottom: 4px;
  }}
  .uleg-empty-box {{
    background: #f8fafc;
    border: 1px solid #cbd5e1;
    border-radius: 4px;
    padding: 6px 8px;
    font-size: 7.8px;
    color: #334155;
    margin-bottom: 6px;
  }}

  .mcard {{
    background: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 3.5px;
    padding: 2.5px 4.5px;
    line-height: 1.16;
  }}
  .mcard-red {{ border-color: #fca5a5; border-left: 3.2px solid {COLOR_CLOSURE}; background: #fffafa; }}
  .mcard-amber {{ border-color: #fcd34d; border-left: 3.2px solid {COLOR_AMBER}; background: #fffdf5; }}
  .mcard-blue {{ border-color: #93c5fd; border-left: 3.2px solid {COLOR_PROCEDURE}; background: #f5f9ff; }}
  .mcard-head {{
    font-size: 6.9px;
    font-weight: 800;
    margin-bottom: 1.5px;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 2.5px;
  }}
  .mcard-red .notam-link, .mcard-red .notam-code {{ color: #b91c1c; text-decoration: underline; }}
  .mcard-amber .notam-link, .mcard-amber .notam-code {{ color: #92400e; text-decoration: underline; }}
  .mcard-blue .notam-link, .mcard-blue .notam-code {{ color: #1e40af; text-decoration: underline; }}
  .notam-code {{ text-decoration: none !important; }}
  .mcard-title {{ color: #0f172a; }}
  .mcard-body {{ font-size: 6.4px; color: #1e293b; }}
  .mcard-sched {{ font-size: 6.1px; color: #475569; margin-top: 1.5px; font-weight: 600; }}

  .badge-new {{
    background: {COLOR_CLOSURE};
    color: #ffffff;
    font-size: 5.5px;
    font-weight: 800;
    padding: 0.5px 3px;
    border-radius: 2px;
  }}
  .badge-prog {{
    background: #0f294a;
    color: #ffffff;
    font-size: 5.5px;
    font-weight: 800;
    padding: 0.5px 3px;
    border-radius: 2px;
  }}
  .badge-warn {{
    background: #d97706;
    color: #ffffff;
    font-size: 5.5px;
    font-weight: 800;
    padding: 0.5px 3px;
    border-radius: 2px;
  }}

  .spzo-map-wrap {{
    background: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 4px;
    padding: 16px 8px;
    margin-bottom: 9px;
  }}
  .spzo-svg {{
    display: block;
    width: 100%;
    height: auto;
  }}
  .spzo-page .mcard {{ padding: 5.5px 8px; }}
  .spzo-page .mcard-head {{ font-size: 8.6px; margin-bottom: 2.5px; }}
  .spzo-page .mcard-body {{ font-size: 7.8px; }}
  .spzo-page .mcard-sched {{ font-size: 7.2px; margin-top: 2.5px; }}
  .spzo-note {{
    background: #f8fafc;
    border: 1px solid #cbd5e1;
    border-left: 3.5px solid #0f294a;
    border-radius: 4px;
    padding: 6px 9px;
    font-size: 7.8px;
    color: #334155;
    line-height: 1.38;
  }}

  .lbl-rwy-end {{ font-size: 24px; font-weight: 800; fill: #0f172a; }}
  .lbl-rwy-name {{ font-size: 24px; font-weight: 800; fill: #1e293b; }}
  .lbl-twy {{ font-size: 20px; font-weight: 700; fill: #334155; }}
  .lbl-apn {{ font-size: 18px; font-weight: 700; fill: #475569; }}
  .lbl-term {{ font-size: 21px; font-weight: 800; fill: #0f294a; }}

  .lbl-spzo-rwy-end {{ font-size: 22px; font-weight: 800; fill: #0f172a; }}
  .lbl-spzo-rwy-name {{ font-size: 22px; font-weight: 800; fill: #1e293b; }}
  .lbl-spzo-twy {{ font-size: 22px; font-weight: 800; fill: #0f294a; }}
  .lbl-spzo-term {{ font-size: 22px; font-weight: 800; fill: #0f294a; }}
"""


def build_maps_pages_html(
    spjc_records,
    spzo_records,
    logo_uri,
    spjc_bg_uri,
    spzo_bg_uri,
    fecha_larga,
    fecha_ddmmyy,
    corte_label,
    source_label,
    today_date,
    cutoff_local_dt,
    link_to_annex=True,
):
    """Construye el HTML de las páginas de planos de Lima (SPJC) y Cusco (SPZO)."""
    spjc_day_recs = [
        r for r in spjc_records
        if r["schedule"]["intersects_day"] or not r["schedule"]["parsed_ok"]
    ]
    spjc_night_recs = [
        r for r in spjc_records
        if r["schedule"]["intersects_night"] or not r["schedule"]["parsed_ok"]
    ]

    spjc_day_svg = render_spjc_block_svg(spjc_bg_uri, spjc_day_recs)
    spjc_night_svg = render_spjc_block_svg(spjc_bg_uri, spjc_night_recs)
    spjc_strip_html = render_bottom_surface_strip(
        spjc_records, today_date, cutoff_local_dt, is_spjc=True, link_to_annex=link_to_annex,
    )

    spzo_svg = render_spzo_svg(spzo_bg_uri, spzo_records)
    spzo_strip_html = render_bottom_surface_strip(
        spzo_records, today_date, cutoff_local_dt, is_spjc=False, link_to_annex=link_to_annex,
    )

    click_hint = " · Clic en cada código NOTAM para consultar el texto OACI en el Anexo." if link_to_annex else ""
    spzo_obs = (
        f"Se representan {len(spzo_records)} aviso(s) de superficie vigentes/programados sobre el plano base AD 2 SPZO 09 (24 MAR 2022, vigencia cartográfica no verificada). "
        "Solo los cierres de tramo llevan trazo rojo; obras/limitaciones llevan punto ámbar y procedimientos punto azul."
        if spzo_records
        else "Sin afectaciones activas ni programadas en el área de movimiento de Cusco (SPZO) para este corte."
    )

    return f"""
<div class="page" id="sec-spjc">
  <div class="top-hdr">
    <div class="top-hdr-left">
      <img src="{logo_uri}" alt="DGAC">
      <div>
        <div class="top-title">LIMA · SPJC | Obras, cierres, limitaciones y procedimientos en superficie</div>
        <div class="top-sub">Área de movimiento al {html.escape(fecha_larga)} · Cada aviso aplica solo en sus fechas y ventanas UTC publicadas (no son cierres simultáneos){click_hint}</div>
      </div>
    </div>
    <div class="top-meta">
      <div><strong>Fecha:</strong> {html.escape(fecha_ddmmyy)} · <strong>Corte:</strong> {html.escape(corte_label)}</div>
      <div><strong>Fuente:</strong> {html.escape(source_label)} · <strong>Base:</strong> AIRAC AIP SUP 34/2025 (vigencia cartográfica no verificada)</div>
    </div>
  </div>

  <div class="legend-bar">
    <div>
      <span class="dot-r">■ TRAZO ROJO:</span> cierre de tramo &nbsp;|&nbsp;
      <span class="dot-r">● PUNTO ROJO:</span> puerta cerrada &nbsp;|&nbsp;
      <span class="dot-a">● PUNTO ÁMBAR:</span> obras / limitación sin cierre &nbsp;|&nbsp;
      <span class="dot-b">● PUNTO AZUL:</span> procedimiento
    </div>
    <div>Ventanas operacionales en <strong>UTC</strong> (equivalencia Lima UTC-5 en encabezados) · Trazado manual referencial</div>
  </div>

  <div class="spjc-map-grid">
    <div class="panel">
      <div class="panel-hdr">
        <span class="panel-title">DÍA | 12:00 – 00:00 UTC</span>
        <span class="panel-sub">07:00 – 19:00 Hora Lima · {len(spjc_day_recs)} aviso(s) en bloque</span>
      </div>
      {spjc_day_svg}
    </div>
    <div class="panel">
      <div class="panel-hdr">
        <span class="panel-title">NOCHE | 00:00 – 12:00 UTC</span>
        <span class="panel-sub">19:00 – 07:00 Hora Lima · {len(spjc_night_recs)} aviso(s) en bloque</span>
      </div>
      {spjc_night_svg}
    </div>
  </div>

  <div class="spjc-notams" id="sec-spjc-notams">
    <div class="band-hdr">
      <span class="band-title">PROCEDIMIENTOS, OBRAS, LIMITACIONES Y CIERRES EN SUPERFICIE SPJC ({len(spjc_records)})</span>
      <span class="band-sub">Vigencias B)–C) y ventanas intersectadas por bloque en UTC · Conserva PERM, EST y avisos futuros PROGRAMADO</span>
    </div>
    {spjc_strip_html}
  </div>
</div>

<div class="page spzo-page" id="sec-spzo">
  <div class="top-hdr">
    <div class="top-hdr-left">
      <img src="{logo_uri}" alt="DGAC">
      <div>
        <div class="top-title">CUSCO · SPZO | Pista y calles de rodaje (Área de movimiento)</div>
        <div class="top-sub">Superficies evaluadas al {html.escape(fecha_larga)}{click_hint}</div>
      </div>
    </div>
    <div class="top-meta">
      <div><strong>Fecha:</strong> {html.escape(fecha_ddmmyy)} · <strong>Corte:</strong> {html.escape(corte_label)}</div>
      <div><strong>Fuente:</strong> {html.escape(source_label)} · <strong>Base:</strong> AD 2 SPZO 09 (24 MAR 2022, sin vigencia verificada)</div>
    </div>
  </div>

  <div class="legend-bar" style="margin-bottom: 8px;">
    <div>
      <span class="dot-r">■ TRAZO ROJO:</span> cierre de tramo &nbsp;|&nbsp;
      <span class="dot-a">● PUNTO ÁMBAR:</span> obras / limitación / precaución &nbsp;|&nbsp;
      <span class="dot-b">● PUNTO AZUL:</span> procedimiento
    </div>
    <div>Vigencias y horarios operacionales en <strong>UTC</strong> · Geometría manual referencial sobre AD 2 SPZO 09</div>
  </div>

  {spzo_svg}

  <div class="band-hdr" style="margin-bottom: 5px;">
    <span class="band-title">PROCEDIMIENTOS, OBRAS, LIMITACIONES Y CIERRES EN SUPERFICIE SPZO ({len(spzo_records)})</span>
    <span class="band-sub">Vigencias B)–C) y horarios en UTC</span>
  </div>
  {spzo_strip_html}

  <div class="spzo-note">
    <strong>Nota cartográfica y operacional SPZO:</strong> {html.escape(spzo_obs)}
  </div>
</div>
"""


# =============================================================================
# CONSTRUCCIÓN DEL REPORTE UNIFICADO CTNAV (PDF COMPLETO)
# =============================================================================

def build_unified_report(cutoff_utc=None, target_date_utc=None, history_fetcher=fetch_ctnav_history_notam):
    active_raw, now_utc, last_sync, filtered_expired = fetch_strictly_active_notams(cutoff_utc=cutoff_utc)
    now_local = now_utc.astimezone(LIMA_TZ)
    today_date = now_local.date()

    active = {
        nid: notam
        for nid, notam in active_raw.items()
        if str(notam.get("facilityDesignator", "")).strip().upper() not in EXCLUDED_REPORT_ICAOS
        and not re.search(r"\bRAG\s+INSTL\b", extract_item_e(notam.get("icaoMessage", "")), re.IGNORECASE)
    }

    yymmdd = now_local.strftime("%y%m%d")
    fecha_ddmmyy = now_local.strftime("%d/%m/%y")
    fecha_larga = f"{today_date.day:02d} de {MESES_ES[today_date.month]} del {today_date.year}"

    days_back = 3 if today_date.weekday() == 0 else 1
    cutoff_local_dt = datetime.combine(
        today_date - timedelta(days=days_back), time(18, 0), tzinfo=LIMA_TZ
    )

    print(
        f"Generando reporte {yymmdd} ({fecha_ddmmyy}) | Corte UTC: {now_utc.strftime('%H:%M:%S')} "
        f"(Local: {now_local.strftime('%H:%M:%S')}) | Activos verificados: {len(active)} | "
        f"Vencidos/cancelados filtrados: {len(filtered_expired)}"
    )

    logo_uri = img_to_data_uri(os.path.join(ASSETS_DIR, "logo_dgac.png"))
    spjc_bg_uri = img_to_data_uri(os.path.join(ASSETS_DIR, "spjc_map_bg.png"))
    spzo_bg_uri = img_to_data_uri(os.path.join(ASSETS_DIR, "spzo_map_bg.png"))
    indicadores = load_indicadores_ctnav()

    # 1. Reconciliar avisos de superficie SPJC y SPZO (independiente de exclusiones de puestos/TXL de tabla)
    spjc_records = []
    spzo_records = []
    represented_surface_ids = set()

    for nid, n_obj in sorted(active.items(), key=lambda x: (str(x[1].get("facilityDesignator", "")), x[0])):
        icao = str(n_obj.get("facilityDesignator", "")).strip().upper()
        msg_e = extract_item_e(n_obj.get("icaoMessage", ""))
        if icao in ("SPJC", "SPZO") and is_surface_notice_spjc_spzo(icao, msg_e):
            rec = classify_surface_record(n_obj, cutoff_utc=now_utc, target_date_utc=target_date_utc)
            if target_date_utc is not None and not rec["schedule"]["active_on_target_date"]:
                continue
            represented_surface_ids.add(nid)
            if icao == "SPJC":
                spjc_records.append(rec)
            else:
                spzo_records.append(rec)

    # 2. Construir Tabla ANS en cuatro bloques (retirando superficies SPJC/SPZO ya representadas)
    history_cache = {}
    verified_table_rows = []
    for nid, n_obj in sorted(active.items(), key=lambda x: (str(x[1].get("facilityDesignator", "")), x[0])):
        if nid in represented_surface_ids:
            continue
        if not is_ans_reportable(n_obj, indicadores):
            continue
        sched_eval = evaluate_notam_schedule(n_obj, cutoff_utc=now_utc, target_date_utc=target_date_utc)
        if target_date_utc is not None and not sched_eval["active_on_target_date"]:
            continue

        icao = str(n_obj.get("facilityDesignator", "")).strip().upper()
        if icao in LIMA_ICAOS:
            sec = "LIMA"
        elif icao in CUSCO_ICAOS:
            sec = "CUSCO"
        elif icao in INTL_ICAOS:
            sec = "AEROPUERTOS INTERNACIONALES"
        else:
            sec = "AEROPUERTOS NACIONALES"

        ad_name = AIRPORT_DISPLAY.get(icao) or indicadores.get(icao, (icao, ""))[0].upper() or icao
        notam_ini, dias_txt, _ = resolve_notam_history(
            nid, n_obj, active, today_date, now_utc,
            history_fetcher=history_fetcher, history_cache=history_cache,
        )
        obs_parts = []
        if sched_eval["is_scheduled"]:
            obs_parts.append("Aviso futuro PROGRAMADO.")
        replaced_id = extract_replaced_notam(n_obj.get("icaoMessage", ""))
        if replaced_id and replaced_id in active:
            obs_parts.append(f"Reemplaza a {replaced_id}.")

        verified_table_rows.append({
            "section": sec,
            "aeropuerto": ad_name,
            "notam": nid,
            "texto": translate_icao_to_spanish(n_obj, cutoff_utc=now_utc, for_table=True),
            "desde": fmt_local(n_obj.get("startDate") or extract_item_b_raw(n_obj.get("icaoMessage", ""))),
            "hasta": fmt_local(
                n_obj.get("endDate") or extract_item_c_raw(n_obj.get("icaoMessage", "")),
                include_est=True, n_obj=n_obj,
            ),
            "obs": " ".join(obs_parts),
            "notam_ini": notam_ini,
            "dias": dias_txt,
            "is_red": is_red_notam(n_obj, today_date, cutoff_local_dt),
            "raw": n_obj,
        })

    unified_table_rows = enrich_and_unify_table_rows(verified_table_rows)

    # Cuatro bloques estrictos en el orden requerido; rojo editorial dentro de cada bloque
    section_order = ["LIMA", "CUSCO", "AEROPUERTOS INTERNACIONALES", "AEROPUERTOS NACIONALES"]

    def render_row_html(r, idx):
        cls = "row-red" if r["is_red"] else ("row-alt" if idx % 2 == 1 else "row-norm")
        obs_html = html.escape(r["obs"]) if r["obs"] else '<span class="obs-empty">—</span>'
        links_html = "<br>".join(
            f'<a href="#{anchor_id(nid)}" class="tbl-link">{html.escape(nid)}</a>'
            for nid in r.get("notams", [r["notam"]])
        )
        inis_html = "<br>".join(html.escape(ni) for ni in r.get("notam_inis", [r["notam_ini"]]))
        return f"""
            <tr class="{cls}">
              <td class="col-ad">{html.escape(r['aeropuerto'])}</td>
              <td class="col-notam">{links_html}</td>
              <td class="col-txt">{html.escape(r['texto'])}</td>
              <td class="col-dt">{html.escape(r['desde'])}</td>
              <td class="col-dt">{html.escape(r['hasta'])}</td>
              <td class="col-obs">{obs_html}</td>
              <td class="col-ini">{inis_html}</td>
              <td class="col-dias">{html.escape(str(r['dias']))}</td>
            </tr>
        """

    table_body_html = []
    for sec in section_order:
        sec_rows = [r for r in unified_table_rows if r["section"] == sec]
        table_body_html.append(
            f'<tr class="sec-row"><td colspan="8">{html.escape(sec)} ({len(sec_rows)})</td></tr>'
        )
        if not sec_rows:
            table_body_html.append(
                '<tr class="row-norm"><td colspan="8" style="text-align:center;color:#64748b;">'
                'Sin ocurrencias adicionales fuera de las superficies graficadas en este bloque.</td></tr>'
            )
        else:
            for idx, r in enumerate(sec_rows):
                table_body_html.append(render_row_html(r, idx))

    # 3. Anexo OACI con texto íntegro original de todos los avisos citados
    cited_ids = []
    for rec in spjc_records + spzo_records:
        if rec["id"] not in cited_ids:
            cited_ids.append(rec["id"])
    for r in verified_table_rows:
        if r["notam"] not in cited_ids:
            cited_ids.append(r["notam"])

    annex_cards = []
    for nid in cited_ids:
        n_obj = active[nid]
        icao = str(n_obj.get("facilityDesignator", "")).strip().upper()
        raw_msg = html.escape(str(n_obj.get("icaoMessage", "")).strip())
        b_loc = fmt_local(n_obj.get("startDate") or extract_item_b_raw(n_obj.get("icaoMessage", "")))
        c_loc = fmt_local(
            n_obj.get("endDate") or extract_item_c_raw(n_obj.get("icaoMessage", "")),
            include_est=True, n_obj=n_obj,
        )
        b_utc = fmt_utc(n_obj.get("startDate") or extract_item_b_raw(n_obj.get("icaoMessage", "")))
        c_utc = "PERM" if is_perm_notam(n_obj) else fmt_utc(
            n_obj.get("endDate") or extract_item_c_raw(n_obj.get("icaoMessage", "")),
            include_est=True, n_obj=n_obj,
        )
        back_href = (
            "#sec-spjc-notams" if nid in {r["id"] for r in spjc_records}
            else ("#sec-spzo" if nid in {r["id"] for r in spzo_records} else "#sec-tabla")
        )
        tags = []
        if is_scheduled_future(n_obj, now_utc):
            tags.append(' <span class="badge-prog">PROGRAMADO</span>')
        if is_red_notam(n_obj, today_date, cutoff_local_dt):
            tags.append(' <span class="badge-new">NOVEDAD</span>')
        annex_cards.append(f"""
        <div class="anx-card" id="{anchor_id(nid)}">
          <div class="anx-head">
            <span><strong>{html.escape(nid)}</strong> · {html.escape(icao)}{''.join(tags)}</span>
            <span class="anx-meta">UTC: {html.escape(b_utc)} → {html.escape(c_utc)} | Local: {html.escape(b_loc)} → {html.escape(c_loc)} · <a href="{back_href}" class="back-link">↑ Volver</a></span>
          </div>
          <pre class="anx-pre">{raw_msg}</pre>
        </div>
        """)

    corte_label = f"{now_utc.strftime('%H:%M')} UTC ({now_local.strftime('%H:%M')} HL)"
    sync_note = f"CTNAV API (last_sync: {last_sync})" if last_sync else "CTNAV API"
    maps_html = build_maps_pages_html(
        spjc_records=spjc_records,
        spzo_records=spzo_records,
        logo_uri=logo_uri,
        spjc_bg_uri=spjc_bg_uri,
        spzo_bg_uri=spzo_bg_uri,
        fecha_larga=fecha_larga,
        fecha_ddmmyy=fecha_ddmmyy,
        corte_label=corte_label,
        source_label=sync_note,
        today_date=today_date,
        cutoff_local_dt=cutoff_local_dt,
        link_to_annex=True,
    )

    html_doc = f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<title>Reporte Diario de NOTAMs ANS - {html.escape(fecha_ddmmyy)}</title>
<style>
  {build_common_css()}

  .tbl-note {{
    font-size: 7.5px;
    color: #475569;
    margin-bottom: 6px;
    background: #f1f5f9;
    padding: 4.5px 8px;
    border-radius: 3px;
    border-left: 3px solid #0f294a;
    line-height: 1.32;
  }}
  table.ops-tbl {{
    width: 100%;
    border-collapse: collapse;
    font-size: 7.4px;
    table-layout: fixed;
  }}
  table.ops-tbl thead {{ display: table-header-group; }}
  table.ops-tbl th {{
    background: #0f294a;
    color: #ffffff;
    font-weight: 700;
    text-align: center;
    padding: 6px 4.5px;
    border: 1px solid #0f294a;
    font-size: 7.5px;
    letter-spacing: 0.2px;
    line-height: 1.22;
  }}
  .obs-empty {{ color: #94a3b8; display: block; text-align: center; }}
  table.ops-tbl td {{
    padding: 3px 4.5px;
    border: 1px solid #cbd5e1;
    vertical-align: middle;
    line-height: 1.23;
    word-wrap: break-word;
  }}
  tr.sec-row td {{
    background: #dbeafe;
    color: #0f294a;
    font-weight: 800;
    font-size: 7.7px;
    padding: 3.2px 6px;
    letter-spacing: 0.35px;
    border-top: 1.5px solid #0f294a;
  }}
  tr.row-norm td {{ background: #ffffff; color: #0f172a; }}
  tr.row-alt td {{ background: #f8fafc; color: #0f172a; }}
  tr.row-red td {{ background: #fef2f2; color: #c53929; font-weight: 600; }}
  .col-ad {{ width: 10.5%; font-weight: 700; text-align: left; }}
  .col-notam {{ width: 7.5%; text-align: center; font-weight: 800; }}
  .col-txt {{ width: 35.0%; text-align: left; }}
  .col-dt {{ width: 9.2%; text-align: center; font-variant-numeric: tabular-nums; }}
  .col-obs {{ width: 17.1%; text-align: left; }}
  .col-ini {{ width: 7.0%; text-align: center; }}
  .col-dias {{ width: 4.5%; text-align: center; font-weight: 700; }}
  .tbl-link {{ color: #1d4ed8; text-decoration: underline; }}
  tr.row-red .tbl-link {{ color: #b91c1c; text-decoration: underline; }}

  .sign-footer {{
    margin-top: 5px;
    display: flex;
    justify-content: space-between;
    align-items: flex-end;
    font-size: 7.3px;
    color: #334155;
    border-top: 1px solid #cbd5e1;
    padding-top: 4px;
  }}
  .sign-cols {{ display: flex; gap: 22px; font-weight: 700; color: #0f294a; }}
  .sign-notes {{ text-align: right; font-size: 6.6px; color: #64748b; max-width: 68%; line-height: 1.3; }}

  .anx-grid {{
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 5.5px;
  }}
  .anx-card {{
    border: 1px solid #cbd5e1;
    border-radius: 4px;
    padding: 4px 6px;
    background: #f8fafc;
    break-inside: avoid;
  }}
  .anx-head {{
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 6px;
    font-size: 7.3px;
    color: #0f294a;
    border-bottom: 1px solid #e2e8f0;
    padding-bottom: 2px;
    margin-bottom: 2.5px;
  }}
  .anx-meta {{ font-size: 6.3px; color: #475569; text-align: right; }}
  .back-link {{ color: #1d4ed8; font-weight: 700; text-decoration: underline; }}
  .anx-pre {{
    font-family: 'Consolas', 'Courier New', monospace;
    font-size: 6.2px;
    color: #1e293b;
    white-space: pre-wrap;
    word-break: break-word;
    line-height: 1.24;
  }}
</style>
</head>
<body>

{maps_html}

<div class="page" id="sec-tabla">
  <div class="top-hdr">
    <div class="top-hdr-left">
      <img src="{logo_uri}" alt="DGAC">
      <div>
        <div class="top-title">REPORTE DIARIO DE LIMITACIONES EN LOS SERVICIOS DE NAVEGACIÓN AÉREA</div>
        <div class="top-sub">Dirección General de Aeronáutica Civil (DGAC) · Centro de Tránsito y Navegación Aérea (CTNAV)</div>
      </div>
    </div>
    <div class="top-meta">
      <div><strong>Fecha:</strong> {html.escape(fecha_ddmmyy)} · <strong>Horarios de tabla:</strong> Hora Local (UTC-5)</div>
      <div><strong>Fuente:</strong> {html.escape(sync_note)} · <strong>Corte:</strong> {html.escape(corte_label)} · <strong>Filas:</strong> {len(unified_table_rows)} ({len(verified_table_rows)} NOTAMs)</div>
    </div>
  </div>

  <div class="tbl-note">
    <strong>Alcance:</strong> Ocurrencias operacionales vigentes y programadas agrupadas en cuatro bloques (Lima, Cusco, Aeropuertos Internacionales y Aeropuertos Nacionales). Las afectaciones de superficie de Lima (SPJC) y Cusco (SPZO) figuran en los planos y fichas de las páginas anteriores y se retiran de esta tabla para evitar duplicidad. Haga clic en cualquier código de <strong>NOTAM ACTUAL</strong> para abrir su texto íntegro OACI en el Anexo.
  </div>

  <table class="ops-tbl">
    <thead>
      <tr>
        <th class="col-ad">Aeropuerto</th>
        <th class="col-notam">NOTAM ACTUAL</th>
        <th class="col-txt">Texto del NOTAM</th>
        <th class="col-dt">DESDE<br>(Hora Local)</th>
        <th class="col-dt">HASTA<br>(Hora Local)</th>
        <th class="col-obs">OBSERVACIONES</th>
        <th class="col-ini">NOTAM INICIAL</th>
        <th class="col-dias">DÍAS</th>
      </tr>
    </thead>
    <tbody>
      {''.join(table_body_html)}
    </tbody>
  </table>

  <div class="sign-footer">
    <div class="sign-cols">
      <span>Elaborado por: CTNAV</span>
      <span>Revisado por: DGAC</span>
      <span>Aprobado por: DGAC</span>
    </div>
    <div class="sign-notes">
      *Filas en <strong>rojo editorial (#C53929)</strong>: avisos publicados o iniciados desde el corte anterior (18:00 HL del día hábil previo) o que vencen hoy; resto vigente en negro.<br>
      *<strong>NOTAM INICIAL / DÍAS:</strong> calculados únicamente sobre el NOTAMN vigente o su cadena explícita NOTAMR verificada en el archivo histórico CTNAV (<code>s/v</code> cuando un eslabón previo no consta; <code>Prog.</code> si B es futuro).<br>
      *Excluidos de esta tabla: horarios SER/AVBL O/R, SEI sin afectación ANS, puestos/TXL internos de plataforma (sí evaluados en planos SPJC/SPZO), actividades Costa Verde y pistas privadas sin servicio ATS.
    </div>
  </div>
</div>

<div class="page" id="sec-anexo">
  <div class="top-hdr">
    <div class="top-hdr-left">
      <img src="{logo_uri}" alt="DGAC">
      <div>
        <div class="top-title">ANEXO: NOTAMs DE REFERENCIA (TEXTO ÍNTEGRO OACI)</div>
        <div class="top-sub">Fuente oficial consultada en vivo: <a href="https://ctnav.pe/notam/" style="color:#1d4ed8;text-decoration:underline;">https://ctnav.pe/notam/</a> ({len(cited_ids)} NOTAMs citados · {html.escape(sync_note)}).</div>
      </div>
    </div>
    <div class="top-meta">
      <div><strong>Fecha:</strong> {html.escape(fecha_ddmmyy)} · <strong>Corte:</strong> {html.escape(corte_label)}</div>
      <div><a href="#sec-spjc" class="back-link">Plano SPJC</a> · <a href="#sec-spzo" class="back-link">Plano SPZO</a> · <a href="#sec-tabla" class="back-link">Tabla ANS</a></div>
    </div>
  </div>

  <div class="anx-grid">
    {''.join(annex_cards)}
  </div>
</div>

</body>
</html>
"""

    html_path = os.path.join(BASE_DIR, f"{yymmdd}_reporte_unificado.html")
    with open(html_path, "w", encoding="utf-8") as f:
        f.write(html_doc)

    os.makedirs(LOCAL_OUT_DIR, exist_ok=True)
    pdf_filename = f"{yymmdd} REPORTE NOTAMS ANS.pdf"
    local_pdf = os.path.join(LOCAL_OUT_DIR, pdf_filename)
    drive_pdf = os.path.join(DRIVE_OUT_DIR, pdf_filename) if DRIVE_OUT_DIR else ""

    render_html_to_pdf(html_path, local_pdf)
    if drive_pdf:
        safe_sync(local_pdf, drive_pdf)
    print(f"PDF unificado generado: {local_pdf}")

    limpiar_archivos_antiguos(today_date, dias_retencion=7)

    drive_oauth = os.environ.get("DRIVE_OAUTH_JSON", "").strip()
    if drive_oauth:
        upload_via_drive_api(local_pdf, drive_oauth, today_date=today_date)
    elif not upload_via_apps_script_webhook([(local_pdf, "application/pdf")]):
        if os.environ.get("GITHUB_ACTIONS") == "true":
            raise RuntimeError("No se configuró un destino de Drive para el PDF.")

    return local_pdf


if __name__ == "__main__":
    build_unified_report()
