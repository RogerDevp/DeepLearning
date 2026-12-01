"""Servidor local de Folio · Asistente documental jurídico y notarial (Puno / Juliaca – Perú)."""
import asyncio
import hashlib
import json
import re
import sys
import unicodedata
from datetime import datetime
from io import BytesIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

import torch
from aiohttp import web
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt

from corpus import CATALOG, DATA, OBJECTS, ROOT, SEDES, TEMPLATES_DIR, TYPES, list_templates, read_word, records
from lote import (
    build_summary_xlsx,
    build_template_csv,
    build_template_xlsx,
    parse_spreadsheet,
    resolve_sede,
    resolve_tipo,
    slug_filename,
)
from modelo import DIM, KINDS, Red, decode, detect_mismatch, predict_type, sentence, tokens

WEB = ROOT / "web"
CACHE = {}
MESES = [
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre",
]
ORDINALES = ["PRIMERO", "SEGUNDO", "TERCERO", "CUARTO", "QUINTO", "SEXTO", "SÉPTIMO", "OCTAVO", "NOVENO", "DÉCIMO"]


def bundle():
    path = DATA / "modelos.pt"
    stamp = path.stat().st_mtime_ns
    if CACHE.get("stamp") != stamp:
        b = torch.load(path, map_location="cpu", weights_only=True)
        dim = b.get("dim", DIM)
        classes = b.get("classes", list(TYPES.keys()))
        b["classes"] = classes
        for kind in KINDS:
            net = Red(len(b["vocab"]), kind, dim=dim, num_classes=len(classes))
            net.load_state_dict(b["models"][kind])
            b["models"][kind] = net.eval()
        CACHE.update(stamp=stamp, data=b)
    return CACHE["data"]


def field(data, key, limit=2000):
    value = data.get(key)
    if not isinstance(value, str) or not (0 < len(value.strip()) <= limit) or any(
        ord(c) < 32 and c not in "\r\n\t" for c in value
    ):
        raise ValueError("Revisa el campo «" + key + "».")
    return value.strip()


def opt_field(data, key, limit=500):
    value = data.get(key, "")
    if not isinstance(value, str):
        return ""
    value = value.strip()
    if len(value) > limit or any(ord(c) < 32 and c not in "\r\n\t" for c in value):
        raise ValueError("Revisa el campo opcional «" + key + "».")
    return value


def category(d):
    k = field(d, "tipo")
    if k not in TYPES:
        raise ValueError("Tipo de escrito desconocido.")
    return k


def style(d):
    s = d.get("formato") or {}
    margins = s.get("margins", [2.5, 2.5, 2.5, 3.0])
    size = s.get("size", 11.5)
    if (
        len(margins) != 4
        or not all(isinstance(x, (float, int)) and 1 <= x <= 5 for x in margins)
        or not 9 <= size <= 16
    ):
        raise ValueError("Formato inválido.")
    return dict(margins=margins, size=size)


def spanish_date(ciudad: str) -> str:
    now = datetime.now()
    return f"{ciudad}, {now.day} de {MESES[now.month - 1]} de {now.year}."


def format_facts(facts: str) -> str:
    """Estructura los hechos del caso en numerales jurídicos (PRIMERO.-, SEGUNDO.-) sin alterar su contenido."""
    lines = [ln.strip() for ln in re.split(r"\n+", facts.strip()) if ln.strip()]
    if not lines:
        return ""
    # Si el usuario ya numeró con PRIMERO / 1.- / 1., respetar su formato.
    if re.match(r"^(PRIMERO|PRIMERA|1\s*[.\-)])", lines[0], flags=re.IGNORECASE):
        return "\n\n".join(lines)
    # Si escribió un solo bloque largo con varias oraciones, mantenerlo limpio en PRIMERO.-
    formatted = []
    for idx, ln in enumerate(lines):
        label = ORDINALES[idx] if idx < len(ORDINALES) else f"{idx + 1}°"
        formatted.append(f"{label}.- {ln}")
    return "\n\n".join(formatted)


def format_anexos(base_anexos: list[str], extra: str) -> str:
    items = list(base_anexos)
    if extra:
        for ln in re.split(r"[\n;]+", extra):
            clean = ln.strip().lstrip("-•* ")
            if clean:
                items.append(clean if clean.endswith(".") else clean + ".")
    letters = "ABCDEFGHIJKLMNÑOPQRSTUVWXYZ"
    lines = []
    for i, item in enumerate(items):
        code = f"1-{letters[i]}" if i < len(letters) else f"1-{i + 1}"
        lines.append(f"{code}. {item}")
    return "\n".join(lines)


def compose_document(k: str, d: dict, sede_key: str):
    """Construye las secciones previas y posteriores al petitorio con estructura jurídica peruana auténtica."""
    meta = CATALOG[k]
    sede = SEDES.get(sede_key, SEDES["puno"])
    fmt_doc = meta["formato_doc"]

    nombre = field(d, "nombre")
    dni = field(d, "dni")
    domicilio = field(d, "domicilio")
    destinatario = field(d, "destinatario")
    facts = field(d, "hechos", 4000)
    expediente = opt_field(d, "expediente", 120) or "[Por asignar]"
    especialista = opt_field(d, "especialista", 150) or "[Por asignar]"
    dom_proc = opt_field(d, "domicilio_procesal", 300)
    casilla = opt_field(d, "casilla", 80)
    abogado = opt_field(d, "abogado", 200)
    anexos_extra = opt_field(d, "anexos", 1500)

    fecha_linea = spanish_date(sede["ciudad"])
    cierre = meta["cierre"].format(**sede)
    hechos_fmt = format_facts(facts)
    anexos_fmt = format_anexos(meta["anexos_base"], anexos_extra)
    abogado_firma = abogado if abogado else "[NOMBRE DEL ABOGADO PATROCINANTE] · Reg. ICAP N.° [______]"

    comparecencia_extra = ""
    if dom_proc:
        comparecencia_extra += f", señalando domicilio procesal en {dom_proc}"
    if casilla:
        comparecencia_extra += f" y Casilla Electrónica SINOE N.° {casilla}"

    if fmt_doc == "minuta":
        before = "\n\n".join([
            meta["sumilla"],
            destinatario,
            (
                f"Sírvase usted extender en su Registro de Escrituras Públicas una de {meta['titulo'].upper()} "
                f"que otorga {nombre}, de nacionalidad peruana, identificado(a) con DNI N.° {dni}, "
                f"con domicilio en {domicilio}, distrito y provincia de {sede['provincia']}, departamento de Puno, "
                f"en los términos y cláusulas siguientes:"
            ),
            "PRIMERO.- OBJETO Y ALCANCE PRINCIPAL:",
            "",
        ])
        after_parts = [
            f"\n\nSEGUNDO.- ANTECEDENTES Y CONDICIONES PARTICULARES:\n\n{hechos_fmt}",
            f"TERCERO.- BASE LEGAL APLICABLE:\n\n{meta['derecho']}",
            f"CUARTO.- DOCUMENTOS E INSERTOS DE REFERENCIA:\n\n{anexos_fmt}",
            cierre,
            fecha_linea,
            f"________________________________________\n{nombre.upper()}\nDNI N.° {dni}",
            f"________________________________________\n{abogado_firma}",
        ]
        return before, "\n\n".join(after_parts)

    if fmt_doc == "carta":
        before = "\n\n".join([
            "CARTA NOTARIAL",
            fecha_linea,
            destinatario,
            f"ASUNTO: {meta['sumilla']}",
            "De mi consideración:",
            "",
        ])
        after_parts = [
            f"\n\nANTECEDENTES Y FUNDAMENTOS DE HECHO:\n\n{hechos_fmt}",
            f"BASE LEGAL:\n\n{meta['derecho']}",
            cierre,
            "Atentamente,",
            f"________________________________________\n{nombre.upper()}\nDNI N.° {dni}\nDomicilio: {domicilio}",
        ]
        if anexos_extra:
            after_parts.insert(2, f"DOCUMENTOS ADJUNTOS:\n\n{anexos_fmt}")
        return before, "\n\n".join(after_parts)

    if fmt_doc == "declaracion":
        before = "\n\n".join([
            "DECLARACIÓN JURADA",
            (
                f"Yo, {nombre}, de nacionalidad peruana, identificado(a) con DNI N.° {dni}, "
                f"con domicilio real en {domicilio}, provincia de {sede['provincia']}, departamento de Puno; "
                f"en pleno uso de mis facultades físicas y mentales:"
            ),
            "DECLARO BAJO JURAMENTO:",
            "",
        ])
        after_parts = [
            f"\n\nDETALLE DE LO DECLARADO:\n\n{hechos_fmt}",
            f"MARCO LEGAL Y RESPONSABILIDAD:\n\n{meta['derecho']}",
            cierre,
            fecha_linea,
            f"________________________________________\n{nombre.upper()}\nDNI N.° {dni}\n(Huella Digital)",
        ]
        return before, "\n\n".join(after_parts)

    # Formato judicial / fiscal / solicitud notarial / administrativo
    if fmt_doc == "notarial_solicitud":
        hdr = [
            f"NOTARÍA PÚBLICA : {sede['notaria']}",
            f"MATERIA         : {meta['titulo'].upper()}",
            "ESCRITO N.°     : 01",
            f"SUMILLA         : {meta['sumilla']}",
        ]
    elif fmt_doc == "fiscal":
        hdr = [
            f"CARPETA FISCAL  : {expediente}",
            f"FISCAL          : {especialista}",
            "CUADERNO        : Principal",
            "ESCRITO N.°     : 01",
            f"SUMILLA         : {meta['sumilla']}",
        ]
    elif fmt_doc == "administrativo":
        hdr = [
            f"EXPEDIENTE ADM. : {expediente}",
            f"DEPENDENCIA     : {sede['ciudad']}",
            "ESCRITO N.°     : 01",
            f"SUMILLA         : {meta['sumilla']}",
        ]
    else:
        hdr = [
            f"EXPEDIENTE      : {expediente}",
            f"ESPECIALISTA    : {especialista}",
            "CUADERNO        : Principal",
            "ESCRITO N.°     : 01",
            f"SUMILLA         : {meta['sumilla']}",
        ]

    before = "\n\n".join([
        "\n".join(hdr),
        destinatario,
        (
            f"{nombre}, identificado(a) con DNI N.° {dni}, con domicilio real en {domicilio}"
            f"{comparecencia_extra}; ante usted respetuosamente me presento y expongo:"
        ),
        "I. PETITORIO:",
        "",
    ])
    after_parts = [
        f"\n\nII. FUNDAMENTOS DE HECHO:\n\n{hechos_fmt}",
        f"III. FUNDAMENTOS DE DERECHO:\n\n{meta['derecho']}",
        f"IV. VÍA PROCEDIMENTAL Y COMPETENCIA:\n\n{meta['via']}",
        f"V. MEDIOS PROBATORIOS Y ANEXOS:\n\n{anexos_fmt}",
        f"POR LO EXPUESTO:\n\n{cierre}",
        fecha_linea,
    ]
    if fmt_doc == "administrativo":
        after_parts.append(f"________________________________________\n{nombre.upper()}\nDNI N.° {dni}")
    else:
        after_parts.append(
            f"________________________________________          ________________________________________\n"
            f"      {nombre.upper()}                                {abogado_firma}\n"
            f"      DNI N.° {dni}"
        )
    return before, "\n\n".join(after_parts)


@web.middleware
async def local(request, handler):
    hosts = ("127.0.0.1", "localhost")
    if request.host.split(":")[0] not in hosts or (
        request.method == "POST"
        and request.headers.get("Origin", f"http://{request.host}") != f"http://{request.host}"
    ):
        raise web.HTTPForbidden()
    try:
        return await handler(request)
    except (ValueError, TypeError, KeyError, AttributeError) as e:
        return web.json_response(dict(error=str(e)), status=400)


def generate_document_data(d: dict) -> dict:
    k = category(d)
    sede_key = opt_field(d, "sede", 40) or "puno"
    engine = field(d, "motor")
    if engine not in (*KINDS, "plantilla"):
        raise ValueError("Motor desconocido.")
    dni = field(d, "dni")
    if not re.fullmatch(r"[0-9]{8}", dni):
        raise ValueError("El DNI debe tener exactamente ocho dígitos.")
    motivo = field(d, "motivo", 300)
    facts = field(d, "hechos", 4000)

    if k == "nombre" and re.fullmatch(
        r"(?:yo )?(?:deseo|quiero|solicito)(?: (?:el cambio de mi (?:pre)?nombre|cambiar(?:me)? (?:mi |el )?(?:pre)?nombre))?[.! ]*",
        " ".join(facts.casefold().split()),
    ):
        raise ValueError(
            "Describe un motivo justificado concreto en Hechos del caso (art. 29° CC: homonimia, uso habitual o afectación personal)."
        )
    for value, label in [(motivo, "la finalidad del pedido"), (facts, "los hechos del caso")]:
        words = re.findall(r"[^\W\d_]+", value.casefold())
        if len(words) < 2 or not any(len(w) > 2 and re.search("[aeiouáéíóúü]", w) for w in words):
            raise ValueError(f"Describe {label} en una frase clara y comprensible.")

    objeto = field(d, "objeto")
    b = bundle()
    cls_engine = engine if engine in KINDS else "lstm"
    cls_label = "LSTM" if cls_engine == "lstm" else "Transformer"
    sugerido, advertencia, confianza = detect_mismatch(
        b["models"][cls_engine], b["vocab"], b["classes"], k, motivo, facts, engine_label=cls_label
    )

    if engine == "plantilla":
        base_formula = b["options"].get(k, [f"Solicito se atienda mi pedido respecto de {{objeto}} conforme a lo expuesto."])[0]
        pedido = base_formula.replace("{objeto}", objeto)
        generated = []
    else:
        generated = decode(b["models"][engine], b["vocab"], k, motivo, use_fuzzy=True)
        if generated.count("{objeto}") != 1:
            generated = decode(b["models"][engine], b["vocab"], k, motivo, use_fuzzy=False)
        if generated.count("{objeto}") != 1:
            raise ValueError(
                "La red no produjo un petitorio completo con el dato principal. Precisa la finalidad o elige una sugerencia de la categoría."
            )
        pedido = sentence(generated).replace("{objeto}", objeto)

    before, after = compose_document(k, d, sede_key)
    fmt = next((r["formato"] for r in reversed(records()) if r["tipo"] == k and r.get("formato")), None)
    return dict(
        texto=before + pedido + after,
        antes=before,
        despues=after,
        formato=fmt,
        tokens_generados=len(generated),
        petitorio=pedido,
        advertencia=advertencia,
        tipo_sugerido=sugerido,
        confianza_coherencia=confianza,
    )


async def generate(req):
    d = await req.json()
    return web.json_response(generate_document_data(d))


def build_docx_bytes(text: str, fmt: dict) -> bytes:
    doc = Document()
    for edge, v in zip(["top", "right", "bottom", "left"], fmt["margins"]):
        setattr(doc.sections[0], edge + "_margin", Cm(v))

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(fmt["size"])
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.15

    blocks = text.split("\n\n")
    for idx, block in enumerate(blocks):
        clean = block.strip()
        if not clean:
            continue
        if idx == 0 and any(clean.startswith(p) for p in ("EXPEDIENTE", "CARPETA FISCAL", "NOTARÍA PÚBLICA", "EXPEDIENTE ADM.")):
            for hline in clean.splitlines():
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.left_indent = Cm(6.8)
                p.paragraph_format.space_after = Pt(2)
                p.paragraph_format.line_spacing = 1.05
                if ":" in hline:
                    k, v = hline.split(":", 1)
                    r1 = p.add_run(k + ":")
                    r1.bold = True
                    r1.font.size = Pt(10.5)
                    r2 = p.add_run(v)
                    r2.bold = ("SUMILLA" in k.upper())
                    r2.font.size = Pt(10.5)
                else:
                    r = p.add_run(hline)
                    r.bold = True
                    r.font.size = Pt(10.5)
            continue

        p = doc.add_paragraph()
        if idx == 0 and clean.isupper():
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(10)
            r = p.add_run(clean)
            r.bold = True
            r.font.size = Pt(13)
        elif clean.startswith("____"):
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(22)
            p.paragraph_format.space_after = Pt(2)
            r = p.add_run(clean)
            r.font.size = Pt(10.5)
        elif re.match(r"^(Puno|Juliaca|Ilave|Azángaro|Yunguyo),\s+\d{1,2}\s+de\s+", clean):
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p.paragraph_format.space_before = Pt(10)
            p.paragraph_format.space_after = Pt(12)
            p.add_run(clean)
        elif clean.isupper() or re.match(r"^(I|II|III|IV|V|VI)\.\s+", clean):
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(4)
            r = p.add_run(clean)
            r.bold = True
        elif re.match(r"^(PRIMERO|SEGUNDO|TERCERO|CUARTO|QUINTO|SEXTO|SÉPTIMO|OCTAVO|NOVENO|DÉCIMO)\.-", clean):
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            pos = clean.index(".-") + 2
            r1 = p.add_run(clean[:pos])
            r1.bold = True
            p.add_run(clean[pos:])
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.add_run(clean)

    footer_p = doc.sections[0].footer.paragraphs[0]
    footer_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fr = footer_p.add_run("Generado con Folio · Revisar y validar antes de presentar")
    fr.font.size = Pt(8.5)

    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()


async def export(req):
    d = await req.json()
    fmt = style(d)
    text = field(d, "texto", 24000)
    return web.Response(
        body=build_docx_bytes(text, fmt),
        content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    )


async def batch_template(req):
    fmt = (req.query.get("fmt") or "xlsx").lower()
    if fmt == "csv":
        return web.Response(
            body=build_template_csv(),
            content_type="text/csv",
            headers={"Content-Disposition": 'attachment; filename="Plantilla_Lote_Folio.csv"'},
        )
    return web.Response(
        body=build_template_xlsx(),
        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="Plantilla_Lote_Folio.xlsx"'},
    )


async def batch_import(req):
    raw = await req.read()
    filename = req.query.get("archivo", "")
    engine = req.query.get("motor", "lstm")
    default_sede = req.query.get("sede", "puno")
    if engine not in (*KINDS, "plantilla"):
        raise ValueError("Motor desconocido.")
    if default_sede not in SEDES:
        default_sede = "puno"

    rows = parse_spreadsheet(raw, filename)
    b = bundle()
    cls_engine = engine if engine in KINDS else "lstm"

    results = []
    ok_count = err_count = warn_count = 0

    for seq_idx, (excel_row, row) in enumerate(rows, start=1):
        sede_key = resolve_sede(row.get("sede", ""), default_sede)
        sede_info = SEDES[sede_key]
        tipo_detectado_ia = False
        conf_ia = None
        try:
            k = resolve_tipo(row.get("tipo", ""))
            if k == "__invalido__":
                raise ValueError(f"Tipo de escrito no reconocido: «{row.get('tipo')}». Usa un código válido o «auto».")
            if k is None:
                pred_k, prob, _ = predict_type(
                    b["models"][cls_engine], b["vocab"], b["classes"],
                    row.get("motivo", ""), row.get("hechos", ""), use_fuzzy=True,
                )
                if not pred_k:
                    raise ValueError("No se pudo detectar automáticamente el tipo de escrito; especifica la columna «tipo».")
                k = pred_k
                tipo_detectado_ia = True
                conf_ia = round(prob * 100)

            dest = row.get("destinatario") or CATALOG[k]["destinatario"].format(**sede_info)
            payload = dict(row)
            payload["tipo"] = k
            payload["sede"] = sede_key
            payload["motor"] = engine
            payload["destinatario"] = dest

            gen = generate_document_data(payload)
            ok_count += 1
            if gen.get("advertencia"):
                warn_count += 1
            results.append(
                dict(
                    fila=excel_row,
                    estado="ok",
                    tipo=k,
                    tipo_titulo=CATALOG[k]["titulo"],
                    tipo_detectado_ia=tipo_detectado_ia,
                    confianza_ia=conf_ia,
                    sede=sede_info["ciudad"],
                    nombre=row.get("nombre", ""),
                    dni=row.get("dni", ""),
                    archivo=slug_filename(seq_idx, k, row.get("nombre", "")),
                    petitorio=gen["petitorio"],
                    texto=gen["texto"],
                    formato=gen["formato"],
                    advertencia=gen["advertencia"],
                    tipo_sugerido=gen["tipo_sugerido"],
                    error=None,
                )
            )
        except Exception as e:
            err_count += 1
            results.append(
                dict(
                    fila=excel_row,
                    estado="error",
                    tipo=row.get("tipo", ""),
                    tipo_titulo=row.get("tipo", "") or "—",
                    tipo_detectado_ia=False,
                    confianza_ia=None,
                    sede=sede_info["ciudad"],
                    nombre=row.get("nombre", ""),
                    dni=row.get("dni", ""),
                    archivo="",
                    petitorio="",
                    texto="",
                    formato=None,
                    advertencia=None,
                    tipo_sugerido=None,
                    error=str(e),
                )
            )

    return web.json_response(
        dict(
            total=len(results),
            ok=ok_count,
            errores=err_count,
            alertas=warn_count,
            motor=engine,
            documentos=results,
        )
    )


async def batch_export(req):
    d = await req.json()
    items = d.get("documentos")
    if not isinstance(items, list) or not items:
        raise ValueError("No hay documentos generados para exportar.")
    if len(items) > 200:
        raise ValueError("Máximo 200 documentos por paquete ZIP.")

    buf = BytesIO()
    used_names = set()
    valid_items = []
    with ZipFile(buf, "w", compression=ZIP_DEFLATED) as zf:
        for idx, it in enumerate(items, start=1):
            if it.get("estado") != "ok" or not it.get("texto"):
                continue
            fmt = style(dict(formato=it.get("formato")))
            text = field(it, "texto", 24000)
            raw_name = re.sub(r"[^a-zA-Z0-9._-]+", "_", str(it.get("archivo") or f"doc_{idx:02d}.docx"))
            if not raw_name.lower().endswith(".docx"):
                raw_name += ".docx"
            fname = raw_name
            n = 2
            while fname in used_names:
                fname = raw_name[:-5] + f"_{n}.docx"
                n += 1
            used_names.add(fname)
            zf.writestr(fname, build_docx_bytes(text, fmt))
            it_copy = dict(it)
            it_copy["archivo"] = fname
            valid_items.append(it_copy)

        if not valid_items:
            raise ValueError("No hay documentos válidos para exportar en el paquete.")
        zf.writestr("00_Resumen_Lote_Folio.xlsx", build_summary_xlsx(valid_items))

    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    return web.Response(
        body=buf.getvalue(),
        content_type="application/zip",
        headers={"Content-Disposition": f'attachment; filename="Folio_Lote_{stamp}.zip"'},
    )


async def extract(req):
    raw = await req.read()
    try:
        ps, fmt = read_word(raw)
    except Exception:
        raise ValueError("Selecciona un DOCX válido con texto y menos de 8 MB.") from None
    return web.json_response(dict(parrafos=ps, formato=fmt))


async def add(req):
    d = await req.json()
    k = category(d)
    t = field(d, "texto", 1000)
    group = unicodedata.normalize("NFKC", field(d, "grupo", 100)).casefold()
    digest = hashlib.sha256(group.encode()).hexdigest()
    if "{objeto}" not in t or len(tokens(t)) > 130 or re.search(r"\d|@|\{(?!objeto\})", t) or d.get("revisado") is not True:
        raise ValueError("Revisa la anonimización, incluye {objeto} y usa hasta 130 palabras y signos, sin cifras.")
    motive = field(d, "motivo", 300)
    if re.search(r"\d|@", motive):
        raise ValueError("El motivo debe estar anonimizado.")
    slot = int(digest[:8], 16) % 10
    row = dict(
        tipo=k,
        texto=t,
        motivo=motive,
        grupo=digest,
        formato=style(d),
        division="test" if slot == 0 else "val" if slot == 1 else "train",
    )
    for saved in records():
        if all(row[z] == saved[z] for z in ("tipo", "texto", "motivo")):
            raise ValueError("Este ejemplo ya está registrado.")
    with (DATA / "revisados.jsonl").open("a", encoding="utf8") as f:
        f.write(json.dumps(row, ensure_ascii=False) + "\n")
    return web.json_response(dict(division=row["division"]))


def resolve_template(rel_id: str) -> Path:
    if not rel_id or ".." in rel_id or rel_id.startswith("/"):
        raise ValueError("Plantilla inválida.")
    target = (TEMPLATES_DIR / rel_id).resolve()
    if TEMPLATES_DIR.resolve() not in target.parents or not target.is_file() or target.suffix.lower() != ".docx":
        raise ValueError("Plantilla no encontrada.")
    return target


async def templates_list(req):
    return web.json_response(dict(plantillas=list_templates()))


async def template_preview(req):
    target = resolve_template(req.query.get("id", ""))
    ps, fmt = read_word(target.read_bytes())
    return web.json_response(dict(titulo=target.stem.replace("_", " "), parrafos=ps, formato=fmt))


async def template_download(req):
    target = resolve_template(req.query.get("id", ""))
    return web.Response(
        body=target.read_bytes(),
        content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{target.name}"'},
    )


async def status(req):
    cat_public = {
        k: {
            "titulo": v["titulo"],
            "grupo": v["grupo"],
            "formato_doc": v["formato_doc"],
            "objeto": v["objeto"],
            "objeto_placeholder": v["objeto_placeholder"],
            "destinatario": v["destinatario"],
            "sugerencias": v["sugerencias"],
            "demo": v["demo"],
        }
        for k, v in CATALOG.items()
    }
    return web.json_response(
        dict(
            tipos=TYPES,
            catalogo=cat_public,
            sedes=SEDES,
            objetos=OBJECTS,
            inventario=json.loads((DATA / "inventario.json").read_text(encoding="utf8")),
            resultados=bundle()["report"],
            revisados=sum("formato" in r for r in records()),
            plantillas=list_templates(),
        )
    )


class Training:
    def __init__(self):
        self.task = None
        self.state = "disponible"

    async def run(self):
        try:
            proc = await asyncio.create_subprocess_exec(
                sys.executable, str(ROOT / "modelo.py"), stdout=asyncio.subprocess.DEVNULL, cwd=ROOT
            )
            self.state = "completado" if await proc.wait() == 0 else "error"
        except OSError:
            self.state = "error"

    async def handle(self, req):
        if req.method == "POST" and (self.task is None or self.task.done()):
            self.state = "entrenando"
            self.task = asyncio.create_task(self.run())
        return web.json_response(dict(estado=self.state))


training = Training()


async def asset(req):
    name = req.match_info.get("name", "index.html")
    if name not in ("index.html", "app.js", "estilo.css"):
        raise web.HTTPNotFound()
    return web.FileResponse(WEB / name)


app = web.Application(middlewares=[local], client_max_size=8 * 1024**2)
for route, handler in [
    ("generar", generate),
    ("word", export),
    ("extraer", extract),
    ("ejemplos", add),
    ("lote/importar", batch_import),
    ("lote/exportar", batch_export),
]:
    app.router.add_post("/api/" + route, handler)
app.router.add_get("/api/estado", status)
app.router.add_get("/api/lote/plantilla", batch_template)
app.router.add_get("/api/plantillas", templates_list)
app.router.add_get("/api/plantillas/ver", template_preview)
app.router.add_get("/api/plantillas/descargar", template_download)
app.router.add_get("/api/entrenar", training.handle)
app.router.add_post("/api/entrenar", training.handle)
app.router.add_get("/", asset)
app.router.add_get("/{name}", asset)

if __name__ == "__main__":
    web.run_app(app, host="127.0.0.1", port=8765, access_log=None)
