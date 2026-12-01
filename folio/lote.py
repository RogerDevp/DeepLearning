"""Importación de archivos Excel (.xlsx) y CSV (.csv) y exportación en lote para Folio."""
import csv
import re
from io import BytesIO, StringIO

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

from corpus import CATALOG, SEDES
from modelo import strip_accents

MAX_ROWS = 200

COLUMNS = [
    "tipo",
    "sede",
    "nombre",
    "dni",
    "domicilio",
    "destinatario",
    "objeto",
    "motivo",
    "hechos",
    "expediente",
    "especialista",
    "domicilio_procesal",
    "casilla",
    "abogado",
    "anexos",
]

COLUMN_ALIASES = {
    "tipo": "tipo",
    "tipo de escrito": "tipo",
    "tipo_escrito": "tipo",
    "categoria": "tipo",
    "documento": "tipo",
    "escrito": "tipo",
    "sede": "sede",
    "ciudad": "sede",
    "jurisdiccion": "sede",
    "provincia": "sede",
    "nombre": "nombre",
    "nombre completo": "nombre",
    "nombres y apellidos": "nombre",
    "cliente": "nombre",
    "solicitante": "nombre",
    "demandante": "nombre",
    "otorgante": "nombre",
    "dni": "dni",
    "nro dni": "dni",
    "numero dni": "dni",
    "documento identidad": "dni",
    "domicilio": "domicilio",
    "domicilio real": "domicilio",
    "direccion": "domicilio",
    "destinatario": "destinatario",
    "juzgado": "destinatario",
    "notaria": "destinatario",
    "fiscalia": "destinatario",
    "entidad": "destinatario",
    "objeto": "objeto",
    "dato principal": "objeto",
    "apoderado": "objeto",
    "demandado": "objeto",
    "causante": "objeto",
    "predio": "objeto",
    "prenombre": "objeto",
    "motivo": "motivo",
    "finalidad": "motivo",
    "finalidad del pedido": "motivo",
    "asunto": "motivo",
    "pedido": "motivo",
    "hechos": "hechos",
    "hechos del caso": "hechos",
    "fundamentos": "hechos",
    "descripcion": "hechos",
    "expediente": "expediente",
    "carpeta": "expediente",
    "nro expediente": "expediente",
    "especialista": "especialista",
    "secretario": "especialista",
    "fiscal": "especialista",
    "domicilio procesal": "domicilio_procesal",
    "domicilio_procesal": "domicilio_procesal",
    "casilla": "casilla",
    "casilla electronica": "casilla",
    "sinoe": "casilla",
    "abogado": "abogado",
    "letrado": "abogado",
    "anexos": "anexos",
    "adjuntos": "anexos",
}

SAMPLE_ROWS = [
    {
        "tipo": "poder",
        "sede": "puno",
        "nombre": "María Elena Condori Quispe",
        "dni": "42856123",
        "domicilio": "Jr. Lima N.° 415, Puno",
        "destinatario": "",
        "objeto": "Carlos Alberto Condori Quispe (DNI N.° 44129876)",
        "motivo": "delegar un trámite administrativo y registral en SUNARP",
        "hechos": "Por motivos de trabajo fuera de la región Puno requiero que mi hermano realice la inscripción registral y recoja las constancias en SUNARP Puno.",
        "expediente": "",
        "especialista": "",
        "domicilio_procesal": "",
        "casilla": "",
        "abogado": "Abog. Ejemplo Uno · Reg. ICAP N.° 0001",
        "anexos": "Copia literal de la Partida Electrónica",
    },
    {
        "tipo": "alimentos",
        "sede": "juliaca",
        "nombre": "Carmen Rosa Quispe Flores",
        "dni": "45678912",
        "domicilio": "Jr. Los Incas N.° 240, Juliaca",
        "destinatario": "",
        "objeto": "Luis Fernando Mamani – pensión de S/ 800.00 para menor hijo",
        "motivo": "fijar pensión alimenticia mensual a favor de menor hijo por estado de necesidad",
        "hechos": "Fruto de nuestra relación procreamos a nuestro menor hijo de 7 años. El demandado labora de manera estable en Juliaca pero hace ocho meses no aporta para alimentación ni estudios.",
        "expediente": "",
        "especialista": "",
        "domicilio_procesal": "Jr. San Román N.° 346, Juliaca",
        "casilla": "45890",
        "abogado": "Abog. Ejemplo Uno · Reg. ICAP N.° 0001",
        "anexos": "Acta de nacimiento del menor; Boletas de matrícula escolar",
    },
    {
        "tipo": "compraventa",
        "sede": "juliaca",
        "nombre": "Roberto Mamani Choque",
        "dni": "01284590",
        "domicilio": "Jr. Moquegua N.° 320, Juliaca",
        "destinatario": "",
        "objeto": "Elena Vargas Apaza – Partida N.° 11045821 (SUNARP Juliaca)",
        "motivo": "transferir propiedad de predio urbano al contado con pago bancarizado",
        "hechos": "Soy propietario registral del predio urbano de 180 m² en Urb. La Rinconada, Juliaca. Acordamos la venta definitiva por S/ 185,000.00 mediante transferencia bancaria libre de cargas.",
        "expediente": "",
        "especialista": "",
        "domicilio_procesal": "",
        "casilla": "",
        "abogado": "Abog. Ejemplo Uno · Reg. ICAP N.° 0001",
        "anexos": "HR/PU 2026; Constancia de transferencia bancaria",
    },
    {
        "tipo": "auto",
        "sede": "puno",
        "nombre": "Ana Lucía Ejemplo Quispe",
        "dni": "01000103",
        "domicilio": "Av. El Sol N.° 640, Puno",
        "destinatario": "",
        "objeto": "Pedro Ejemplo Quispe (herederos forzosos)",
        "motivo": "declarar herederos universales de padre fallecido sin testamento ante notario",
        "hechos": "El causante falleció abintestato en la ciudad de Puno el 15 de marzo de 2025 sin dejar testamento, acreditándose el entroncamiento con las partidas de nacimiento.",
        "expediente": "",
        "especialista": "",
        "domicilio_procesal": "",
        "casilla": "",
        "abogado": "Abog. Ejemplo Uno · Reg. ICAP N.° 0001",
        "anexos": "Acta de defunción; Certificados negativos de SUNARP",
    },
]


def normalize_header(h: str) -> str:
    clean = strip_accents(str(h or "")).strip()
    clean = re.sub(r"[^a-z0-9_ ]+", " ", clean)
    clean = " ".join(clean.split())
    return COLUMN_ALIASES.get(clean, COLUMN_ALIASES.get(clean.replace("_", " "), ""))


def clean_cell(val) -> str:
    if val is None:
        return ""
    if isinstance(val, bool):
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def clean_dni(raw: str) -> str:
    digits = re.sub(r"\D+", "", raw or "")
    if len(digits) == 7:
        # En Excel los DNI de Puno que empiezan con 0 (ej. 01000103) suelen perder el cero inicial
        digits = "0" + digits
    return digits


def resolve_tipo(raw_tipo: str) -> str | None:
    val = strip_accents(raw_tipo or "").strip()
    if not val or val in ("auto", "automatico", "detectar", "ia"):
        return None
    if val in CATALOG:
        return val
    # Coincidencia por título o clave normalizada
    for k, meta in CATALOG.items():
        title_norm = strip_accents(meta["titulo"])
        if val == title_norm or val in title_norm or k.replace("_", " ") == val:
            return k
    return "__invalido__"


def resolve_sede(raw_sede: str, default_sede: str = "puno") -> str:
    val = strip_accents(raw_sede or "").strip()
    if not val:
        return default_sede if default_sede in SEDES else "puno"
    if val in SEDES:
        return val
    if "juliaca" in val or "san roman" in val:
        return "juliaca"
    if "ilave" in val or "collao" in val:
        return "ilave"
    if "azangaro" in val:
        return "azangaro"
    if "yunguyo" in val:
        return "yunguyo"
    if "puno" in val:
        return "puno"
    return default_sede if default_sede in SEDES else "puno"


def slug_filename(idx: int, tipo: str, nombre: str) -> str:
    safe_name = re.sub(r"[^a-zA-Z0-9]+", "_", strip_accents(nombre or "sin_nombre")).strip("_")[:38]
    safe_tipo = re.sub(r"[^a-z0-9_]+", "", tipo or "escrito")
    return f"{idx:02d}_{safe_tipo}_{safe_name or 'documento'}.docx"


def parse_spreadsheet(raw: bytes, filename: str = "") -> list[tuple[int, dict]]:
    """Lee un archivo .xlsx o .csv y devuelve una lista de (nro_fila, diccionario_normalizado)."""
    if not raw:
        raise ValueError("El archivo está vacío.")
    if len(raw) > 8 * 1024 * 1024:
        raise ValueError("El archivo supera el límite de 8 MB.")

    fname = (filename or "").lower()
    is_xlsx = fname.endswith(".xlsx") or raw[:4] == b"PK\x03\x04"

    raw_rows: list[tuple[int, list[str]]] = []
    if is_xlsx:
        try:
            wb = openpyxl.load_workbook(BytesIO(raw), data_only=True, read_only=True)
            ws = wb.active
            for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                vals = [clean_cell(c) for c in row]
                if any(vals):
                    raw_rows.append((row_idx, vals))
            wb.close()
        except Exception:
            raise ValueError("No se pudo leer el archivo Excel (.xlsx). Verifica que no esté dañado ni protegido.") from None
    else:
        text = None
        for enc in ("utf-8-sig", "utf-8", "latin-1"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise ValueError("No se pudo decodificar el archivo CSV.")
        sample = text[:4096]
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
        except csv.Error:
            delim = ";" if sample.count(";") > sample.count(",") else ","
            dialect = csv.excel
            dialect.delimiter = delim
        reader = csv.reader(StringIO(text), dialect)
        for row_idx, row in enumerate(reader, start=1):
            vals = [clean_cell(c) for c in row]
            if any(vals):
                raw_rows.append((row_idx, vals))

    if len(raw_rows) < 2:
        raise ValueError("El archivo debe contener una fila de encabezados y al menos una fila con datos.")

    _, headers = raw_rows[0]
    col_map: dict[int, str] = {}
    for col_i, h in enumerate(headers):
        key = normalize_header(h)
        if key and key not in col_map.values():
            col_map[col_i] = key

    required_present = {"nombre", "dni", "motivo", "hechos"} & set(col_map.values())
    if len(required_present) < 3:
        raise ValueError(
            "Encabezados no reconocidos. Usa las columnas de la plantilla: tipo, sede, nombre, dni, domicilio, objeto, motivo, hechos."
        )

    parsed = []
    for row_idx, vals in raw_rows[1:]:
        row_dict = {k: "" for k in COLUMNS}
        for col_i, key in col_map.items():
            if col_i < len(vals):
                row_dict[key] = vals[col_i]
        if any(row_dict.values()):
            row_dict["dni"] = clean_dni(row_dict["dni"])
            parsed.append((row_idx, row_dict))
        if len(parsed) >= MAX_ROWS:
            break

    if not parsed:
        raise ValueError("No se encontraron filas con datos debajo de los encabezados.")
    return parsed


def build_template_xlsx() -> bytes:
    """Genera la plantilla Excel modelo (.xlsx) con casos de ejemplo de Puno/Juliaca y hoja guía."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Casos"

    hdr_fill = PatternFill(start_color="164D44", end_color="164D44", fill_type="solid")
    hdr_font = Font(color="FFFFFF", bold=True, size=11)
    ws.append(COLUMNS)
    for col_idx in range(1, len(COLUMNS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r in SAMPLE_ROWS:
        ws.append([r[c] for c in COLUMNS])
        # Asegurar DNI como texto para preservar ceros iniciales de Puno (ej. 01284590)
        ws.cell(row=ws.max_row, column=COLUMNS.index("dni") + 1).number_format = "@"

    widths = {
        "tipo": 16, "sede": 12, "nombre": 28, "dni": 12, "domicilio": 30,
        "destinatario": 24, "objeto": 38, "motivo": 42, "hechos": 52,
        "expediente": 20, "especialista": 20, "domicilio_procesal": 28,
        "casilla": 14, "abogado": 32, "anexos": 34,
    }
    for col_idx, name in enumerate(COLUMNS, start=1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        ws.column_dimensions[col_letter].width = widths.get(name, 20)
    ws.freeze_panes = "A2"

    # Hoja 2: Guía de tipos y sedes válidas
    guide = wb.create_sheet("Guia_Tipos")
    guide.append(["Código tipo", "Título del escrito", "Área", "Qué colocar en la columna 'objeto'"])
    for col_idx in range(1, 5):
        c = guide.cell(row=1, column=col_idx)
        c.fill = hdr_fill
        c.font = hdr_font
    guide.append(["auto (o vacío)", "Detección automática por IA", "Automático", "La red neuronal detecta el tipo según 'motivo' y 'hechos'"])
    for k, meta in CATALOG.items():
        guide.append([k, meta["titulo"], meta["grupo"], meta["objeto"]])
    guide.append([])
    guide.append(["Sedes válidas", "puno, juliaca, ilave, azangaro, yunguyo", "", "Si se deja vacío 'destinatario', Folio lo completa según tipo y sede."])
    for col_letter, w in [("A", 20), ("B", 40), ("C", 24), ("D", 50)]:
        guide.column_dimensions[col_letter].width = w

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def build_template_csv() -> bytes:
    """Genera la plantilla CSV modelo en UTF-8 con BOM para abrir correctamente tildes en Excel."""
    sio = StringIO()
    writer = csv.writer(sio)
    writer.writerow(COLUMNS)
    for r in SAMPLE_ROWS:
        writer.writerow([r[c] for c in COLUMNS])
    return sio.getvalue().encode("utf-8-sig")


def build_summary_xlsx(items: list[dict]) -> bytes:
    """Genera una hoja Excel de resumen para incluir dentro del paquete ZIP exportado."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Resumen_Lote"
    hdr_fill = PatternFill(start_color="164D44", end_color="164D44", fill_type="solid")
    hdr_font = Font(color="FFFFFF", bold=True, size=11)
    headers = ["Archivo Word", "Cliente", "DNI", "Tipo de escrito", "Sede", "Detección / Nota"]
    ws.append(headers)
    for idx in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=idx)
        c.fill = hdr_fill
        c.font = hdr_font
    for it in items:
        nota = it.get("advertencia") or ("Tipo detectado por IA" if it.get("tipo_detectado_ia") else "OK")
        ws.append([
            it.get("archivo", ""),
            it.get("nombre", ""),
            it.get("dni", ""),
            it.get("tipo_titulo", ""),
            it.get("sede", ""),
            nota,
        ])
    for col_letter, w in [("A", 38), ("B", 28), ("C", 13), ("D", 34), ("E", 14), ("F", 48)]:
        ws.column_dimensions[col_letter].width = w
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()

