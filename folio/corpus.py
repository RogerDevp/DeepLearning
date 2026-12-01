"""Corpus jurídico peruano (Puno / Juliaca), catálogo documental y lectura de archivos Word."""
import hashlib
import json
from collections import Counter
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from docx import Document

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "datos"
WORKSPACE = ROOT.parent
TEMPLATES_DIR = WORKSPACE / "01_plantillas_puno_peru"

SEDES = {
    "puno": {
        "ciudad": "Puno",
        "provincia": "Puno",
        "corte": "CORTE SUPERIOR DE JUSTICIA DE PUNO – SEDE CENTRAL PUNO",
        "fiscalia": "DISTRITO FISCAL DE PUNO – SEDE PUNO",
        "notaria": "NOTARÍA PÚBLICA DE LA PROVINCIA DE PUNO",
        "sunarp": "Oficina Registral de Puno – Zona Registral N.° XIII",
        "municipalidad": "MUNICIPALIDAD PROVINCIAL DE PUNO",
        "deprove": "DEPROVE PNP – PUNO",
    },
    "juliaca": {
        "ciudad": "Juliaca",
        "provincia": "San Román",
        "corte": "CORTE SUPERIOR DE JUSTICIA DE PUNO – SEDE JULIACA (SAN ROMÁN)",
        "fiscalia": "DISTRITO FISCAL DE PUNO – SEDE SAN ROMÁN (JULIACA)",
        "notaria": "NOTARÍA PÚBLICA DE LA PROVINCIA DE SAN ROMÁN – JULIACA",
        "sunarp": "Oficina Registral de Juliaca – Zona Registral N.° XIII",
        "municipalidad": "MUNICIPALIDAD PROVINCIAL DE SAN ROMÁN – JULIACA",
        "deprove": "DEPROVE PNP – JULIACA",
    },
    "ilave": {
        "ciudad": "Ilave",
        "provincia": "El Collao",
        "corte": "CORTE SUPERIOR DE JUSTICIA DE PUNO – SEDE EL COLLAO (ILAVE)",
        "fiscalia": "DISTRITO FISCAL DE PUNO – SEDE EL COLLAO (ILAVE)",
        "notaria": "NOTARÍA PÚBLICA DE LA PROVINCIA DE EL COLLAO – ILAVE",
        "sunarp": "Oficina Registral de Puno – Zona Registral N.° XIII",
        "municipalidad": "MUNICIPALIDAD PROVINCIAL DE EL COLLAO – ILAVE",
        "deprove": "COMISARÍA SECTORIAL PNP – ILAVE",
    },
    "azangaro": {
        "ciudad": "Azángaro",
        "provincia": "Azángaro",
        "corte": "CORTE SUPERIOR DE JUSTICIA DE PUNO – SEDE AZÁNGARO",
        "fiscalia": "DISTRITO FISCAL DE PUNO – SEDE AZÁNGARO",
        "notaria": "NOTARÍA PÚBLICA DE LA PROVINCIA DE AZÁNGARO",
        "sunarp": "Oficina Registral de Juliaca – Zona Registral N.° XIII",
        "municipalidad": "MUNICIPALIDAD PROVINCIAL DE AZÁNGARO",
        "deprove": "COMISARÍA SECTORIAL PNP – AZÁNGARO",
    },
    "yunguyo": {
        "ciudad": "Yunguyo",
        "provincia": "Yunguyo",
        "corte": "CORTE SUPERIOR DE JUSTICIA DE PUNO – SEDE YUNGUYO",
        "fiscalia": "DISTRITO FISCAL DE PUNO – SEDE YUNGUYO",
        "notaria": "NOTARÍA PÚBLICA DE LA PROVINCIA DE YUNGUYO",
        "sunarp": "Oficina Registral de Puno – Zona Registral N.° XIII",
        "municipalidad": "MUNICIPALIDAD PROVINCIAL DE YUNGUYO",
        "deprove": "COMISARÍA SECTORIAL PNP – YUNGUYO",
    },
}

# Catálogo integral de 18 tipos de escritos notariales, judiciales, fiscales y administrativos del Perú.
CATALOG = {
    "poder": {
        "titulo": "Minuta de poder notarial",
        "grupo": "Notarial",
        "formato_doc": "minuta",
        "objeto": "Nombre y DNI del apoderado",
        "objeto_placeholder": "Ej. Luis Alberto Quispe Mamani (DNI N.° 45123678)",
        "destinatario": "SEÑOR NOTARIO PÚBLICO ({notaria})",
        "sumilla": "MINUTA DE PODER NOTARIAL",
        "via": "Instrumento Público Notarial – Decreto Legislativo N.° 1049 (Ley del Notariado)",
        "derecho": (
            "Artículos 145°, 155° y 156° del Código Civil (representación voluntaria, poder general y poder especial); "
            "artículos 74° y 75° del Código Procesal Civil cuando comprenda facultades procesales; "
            "y Decreto Legislativo N.° 1049, Ley del Notariado."
        ),
        "anexos_base": [
            "Copia del DNI vigente del/de la poderdante.",
            "Copia del DNI del/de la apoderado(a).",
            "Documentos sustentatorios del trámite o bien objeto de representación.",
        ],
        "cierre": "Agregue usted, Señor Notario, la introducción y conclusión de ley, y sírvase cursar los partes respectivos al Registro de Mandatos y Poderes de la {sunarp} para su debida inscripción.",
        "sugerencias": [
            "delegar un trámite administrativo y registral en SUNARP",
            "otorgar poder para operaciones bancarias y cobros",
            "conferir poder judicial amplio con facultades especiales",
            "autorizar venta y saneamiento de inmueble",
        ],
        "demo": {
            "nombre": "María Elena Condori Quispe",
            "dni": "42856123",
            "domicilio": "Jr. Lima N.° 415, Puno",
            "objeto": "Carlos Alberto Condori Quispe (DNI N.° 44129876)",
            "motivo": "delegar un trámite administrativo y registral en SUNARP",
            "hechos": "Por motivos de trabajo fuera de la región Puno no puedo apersonarme personalmente a la Oficina Registral de Puno ni a la Municipalidad Provincial para gestionar la inscripción y el recojo de documentos de mi inmueble urbano.",
            "anexos": "Copia literal de la Partida Electrónica del inmueble.",
        },
        "palabras_clave": ["poder", "apoderado", "representacion", "minuta", "delegar", "facultades", "notario", "tramite"],
    },
    "compraventa": {
        "titulo": "Minuta de compraventa de inmueble",
        "grupo": "Notarial",
        "formato_doc": "minuta",
        "objeto": "Comprador(a) y Partida Electrónica del predio",
        "objeto_placeholder": "Ej. Juana Ramos Ticona – Partida Electrónica N.° 11024589",
        "destinatario": "SEÑOR NOTARIO PÚBLICO ({notaria})",
        "sumilla": "MINUTA DE COMPRAVENTA DE BIEN INMUEBLE",
        "via": "Escritura Pública – Decreto Legislativo N.° 1049 y Registro de Predios SUNARP",
        "derecho": (
            "Artículos 1351°, 1484°, 1529° y siguientes del Código Civil (contrato de compraventa y saneamiento por evicción); "
            "Ley N.° 28194 (Ley de Bancarización de medios de pago); y TUO de la Ley de Tributación Municipal (D.S. N.° 156-2004-EF)."
        ),
        "anexos_base": [
            "Copias de DNI de vendedor(a) y comprador(a).",
            "Copia literal actualizada de la Partida Electrónica del predio (SUNARP).",
            "Constancia de no adeudo de Impuesto Predial (HR/PU) y pago de Alcabala.",
            "Constancia del medio de pago bancarizado (Ley N.° 28194).",
        ],
        "cierre": "Agregue usted, Señor Notario, las demás cláusulas de ley y sírvase cursar los partes notariales al Registro de Predios de la {sunarp}.",
        "sugerencias": [
            "transferir propiedad de predio urbano al contado con pago bancarizado",
            "celebrar compraventa de terreno con pago en cuotas pactadas",
        ],
        "demo": {
            "nombre": "Roberto Mamani Choque",
            "dni": "01284590",
            "domicilio": "Jr. Moquegua N.° 320, Juliaca",
            "objeto": "Elena Vargas Apaza – Partida N.° 11045821 (SUNARP Juliaca)",
            "motivo": "transferir propiedad de predio urbano al contado con pago bancarizado",
            "hechos": "Soy propietario registral del predio urbano de 180 m² ubicado en la Urb. La Rinconada Mz. D Lote 8, Juliaca. Ambas partes hemos acordado la venta definitiva por el precio total de S/ 185,000.00 cancelados mediante transferencia bancaria, libre de cargas y gravámenes.",
            "anexos": "HR/PU 2026 y constancia de transferencia interbancaria.",
        },
        "palabras_clave": ["compraventa", "vender", "inmueble", "predio", "terreno", "transferir", "precio", "bancarizado"],
    },
    "sucesion": {
        "titulo": "Solicitud de sucesión intestada notarial",
        "grupo": "Notarial",
        "formato_doc": "notarial_solicitud",
        "objeto": "Nombre del causante y herederos forzosos",
        "objeto_placeholder": "Ej. Pedro Quispe Flores (herederos: cónyuge e hijos)",
        "destinatario": "SEÑOR NOTARIO PÚBLICO ({notaria})",
        "sumilla": "SOLICITO TRÁMITE DE SUCESIÓN INTESTADA NOTARIAL (LEY N.° 26662)",
        "via": "Asunto No Contencioso de Competencia Notarial – Ley N.° 26662",
        "derecho": (
            "Artículos 660°, 815°, 816° y 817° del Código Civil (órdenes sucesorios y herederos forzosos); "
            "y artículos 1°, 38°, 39° al 44° de la Ley N.° 26662, Ley de Competencia Notarial en Asuntos No Contenciosos."
        ),
        "anexos_base": [
            "Copia del DNI del/de la solicitante.",
            "Copia certificada del Acta de Defunción del causante.",
            "Copias certificadas de Partidas de Nacimiento y/o Matrimonio de los presuntos herederos.",
            "Certificado Negativo de Testamento y Certificado Negativo de Sucesión Intestada (SUNARP).",
        ],
        "cierre": "Sírvase usted, Señor Notario, admitir la presente solicitud, disponer las publicaciones de ley y la anotación preventiva ante la {sunarp}, y oportunamente extender el Acta de Declaratoria de Herederos.",
        "sugerencias": [
            "declarar herederos universales de padre o madre fallecido sin testamento",
            "tramitar sucesión intestada notarial en representación de menor heredero",
        ],
        "demo": {
            "nombre": "Ana Lucía Ejemplo Quispe",
            "dni": "01000103",
            "domicilio": "Av. El Sol N.° 640, Puno",
            "objeto": "Pedro Ejemplo Quispe (herederos: hijos forzosos)",
            "motivo": "declarar herederos universales de padre o madre fallecido sin testamento",
            "hechos": "El causante falleció abintestato en la ciudad de Puno el 15 de marzo de 2025, habiendo tenido su último domicilio en el distrito y provincia de Puno. No dejó testamento ni existe otro trámite sucesorio, conforme acreditan los certificados negativos de SUNARP.",
            "anexos": "Acta de defunción, partidas de nacimiento y certificados negativos de SUNARP.",
        },
        "palabras_clave": ["sucesion", "intestada", "causante", "fallecido", "herederos", "testamento", "declaratoria"],
    },
    "prescripcion": {
        "titulo": "Solicitud de prescripción adquisitiva notarial",
        "grupo": "Notarial",
        "formato_doc": "notarial_solicitud",
        "objeto": "Ubicación y área del predio a prescribir",
        "objeto_placeholder": "Ej. Jr. Bolívar N.° 210, Puno (área: 165.40 m²)",
        "destinatario": "SEÑOR NOTARIO PÚBLICO ({notaria})",
        "sumilla": "SOLICITO DECLARACIÓN DE PROPIEDAD POR PRESCRIPCIÓN ADQUISITIVA DE DOMINIO",
        "via": "Asunto No Contencioso Notarial – Ley N.° 27157, Ley N.° 27333 y Ley N.° 26662",
        "derecho": (
            "Artículo 950° del Código Civil (prescripción adquisitiva de dominio); artículo 21° de la Ley N.° 27157; "
            "artículo 5° de la Ley N.° 27333; y artículos 39° y siguientes del D.S. N.° 035-2006-VIVIENDA."
        ),
        "anexos_base": [
            "Copia del DNI del/de la solicitante.",
            "Planos de ubicación, localización y perimétrico visados, más memoria descriptiva.",
            "Certificado de Búsqueda Catastral y Copia Literal de Partida Registral (SUNARP).",
            "Declaraciones de autoavalúo (HR/PU), recibos de servicios y declaración de tres (03) testigos mayores de 25 años.",
        ],
        "cierre": "Sírvase admitir la presente solicitud, efectuar la anotación preventiva ante la {sunarp}, las notificaciones a colindantes, publicaciones y carteles de ley, y en su oportunidad declarar la propiedad por prescripción adquisitiva.",
        "sugerencias": [
            "declarar propiedad por posesión continua pacífica y pública por más de diez años",
            "sanear titularidad notarial de predio urbano con planos visados y testigos",
        ],
        "demo": {
            "nombre": "Félix Huanca Mamani",
            "dni": "02418975",
            "domicilio": "Jr. San Martín N.° 518, Juliaca",
            "objeto": "Predio urbano en Jr. San Martín N.° 518, Juliaca (192.50 m²)",
            "motivo": "declarar propiedad por posesión continua pacífica y pública por más de diez años",
            "hechos": "Desde enero de 2012 vengo ejerciendo posesión continua, pacífica, pública y a título de propietario sobre el inmueble urbano indicado, pagando puntualmente el impuesto predial y los servicios de agua y energía eléctrica, con reconocimiento unánime de mis colindantes.",
            "anexos": "Planos visados, recibos de Electro Puno y SEDA Juliaca, declaración de 3 testigos.",
        },
        "palabras_clave": ["prescripcion", "adquisitiva", "posesion", "predio", "colindantes", "diez", "sanear"],
    },
    "carta_notarial": {
        "titulo": "Carta notarial de requerimiento / mora",
        "grupo": "Notarial",
        "formato_doc": "carta",
        "objeto": "Prestación, monto adeudado o contrato requerido",
        "objeto_placeholder": "Ej. pago de S/ 15,000.00 por contrato de mutuo del 10/01/2025",
        "destinatario": "SEÑOR(A) [DESTINATARIO DE LA CARTA NOTARIAL] – {ciudad}",
        "sumilla": "REQUERIMIENTO DE CUMPLIMIENTO DE OBLIGACIÓN Y CONSTITUCIÓN EN MORA",
        "via": "Diligencia Extrajudicial por Conducto Notarial – Decreto Legislativo N.° 1049",
        "derecho": (
            "Artículos 1333° (constitución en mora), 1361° (obligatoriedad de los contratos) y 1429° (resolución de pleno derecho "
            "por incumplimiento) del Código Civil; y artículos 100° y 101° del Decreto Legislativo N.° 1049."
        ),
        "anexos_base": [
            "Copia del contrato o documento que acredita la obligación (opcional).",
        ],
        "cierre": "Vencido el plazo perentorio otorgado sin verificarse el cumplimiento íntegro, me veré obligado a iniciar las acciones judiciales civiles y/o penales correspondientes.",
        "sugerencias": [
            "requerir pago de deuda vencida y constituir en mora bajo apercibimiento",
            "intimar resolución de contrato de arrendamiento y desocupación de inmueble",
        ],
        "demo": {
            "nombre": "Lucía Pari Apaza",
            "dni": "41562389",
            "domicilio": "Av. Tacna N.° 290, Puno",
            "objeto": "cancelación de deuda de S/ 12,000.00 según contrato de mutuo",
            "motivo": "requerir pago de deuda vencida y constituir en mora bajo apercibimiento",
            "hechos": "El 10 de mayo de 2025 celebramos un contrato de préstamo por S/ 12,000.00 con vencimiento al 10 de noviembre de 2025. A pesar de mis reiteradas comunicaciones amistosas, hasta la fecha no se ha cumplido con devolver el capital prestado.",
            "anexos": "Copia simple del contrato de mutuo.",
        },
        "palabras_clave": ["carta", "notarial", "requerimiento", "mora", "resolucion", "intimacion", "plazo"],
    },
    "declaracion_jurada": {
        "titulo": "Declaración jurada notarial / administrativa",
        "grupo": "Notarial",
        "formato_doc": "declaracion",
        "objeto": "Hecho, situación o condición declarada bajo juramento",
        "objeto_placeholder": "Ej. ingresos mensuales promedio de S/ 2,200.00 como trabajador independiente",
        "destinatario": "A QUIEN CORRESPONDA / AUTORIDAD COMPETENTE ({ciudad})",
        "sumilla": "DECLARACIÓN JURADA CON RESPONSABILIDAD DE LEY",
        "via": "Principio de Presunción de Veracidad – Art. IV numeral 1.7 y Art. 51° TUO Ley N.° 27444",
        "derecho": (
            "Artículo IV numeral 1.7 del Título Preliminar y artículo 51° del TUO de la Ley N.° 27444 "
            "(Ley del Procedimiento Administrativo General); y artículo 411° del Código Penal (falsa declaración en procedimiento administrativo)."
        ),
        "anexos_base": [
            "Copia simple del DNI del/de la declarante.",
        ],
        "cierre": "Firmo e imprimo mi huella digital en la ciudad de {ciudad}, sometiéndome a las responsabilidades administrativas, civiles y penales en caso de falsedad.",
        "sugerencias": [
            "declarar bajo juramento ingresos económicos y domicilio real",
            "declarar veracidad de documentos y ausencia de impedimentos legales",
        ],
        "demo": {
            "nombre": "Edwin Ticona Ccama",
            "dni": "46123980",
            "domicilio": "Jr. 9 de Octubre N.° 145, Juliaca",
            "objeto": "ingresos mensuales netos de S/ 1,800.00 y domicilio real actual",
            "motivo": "declarar bajo juramento ingresos económicos y domicilio real",
            "hechos": "Me desempeño como técnico independiente en la ciudad de Juliaca percibiendo ingresos mensuales variables que promedian S/ 1,800.00, residiendo de forma permanente en la dirección consignada en el encabezado.",
            "anexos": "",
        },
        "palabras_clave": ["declaracion", "jurada", "juramento", "veracidad", "ingresos", "domiciliaria"],
    },
    "nombre": {
        "titulo": "Demanda de cambio o adición de nombre",
        "grupo": "Civil",
        "formato_doc": "judicial",
        "objeto": "Prenombre o nombre solicitado",
        "objeto_placeholder": "Ej. Maribel Sofía Quispe Condori",
        "destinatario": "SEÑOR JUEZ DEL JUZGADO ESPECIALIZADO EN LO CIVIL ({corte})",
        "sumilla": "INTERPONGO DEMANDA DE CAMBIO / ADICIÓN DE PRENOMBRE",
        "via": "Proceso No Contencioso – Artículos 749° al 754° del Código Procesal Civil",
        "derecho": (
            "Artículo 2° inciso 1 de la Constitución Política del Perú (derecho a la identidad); "
            "artículos 19°, 25° y 29° del Código Civil (motivos justificados para el cambio o adición de nombre); "
            "y artículos 23°, 424°, 425° y 749° del Código Procesal Civil."
        ),
        "anexos_base": [
            "Copia del DNI del/de la solicitante.",
            "Copia certificada del Acta de Nacimiento expedida por RENIEC / Municipalidad.",
            "Certificados negativos de Antecedentes Penales, Judiciales, Policiales y REDAM.",
            "Arancel judicial por ofrecimiento de pruebas y cédulas de notificación.",
        ],
        "cierre": "Sírvase admitir a trámite la presente demanda no contenciosa, disponer las publicaciones de ley y en su oportunidad declararla FUNDADA, cursándose los partes judiciales a RENIEC.",
        "sugerencias": [
            "cambiar prenombre por confusión reiterada y homonimia en trámites",
            "adecuar prenombre al uso habitual y social desde la infancia",
            "solicitar cambio o adición de nombre por afectación psicológica y burlas",
        ],
        "demo": {
            "nombre": "Silvia Ejemplo Chambi",
            "dni": "40000107",
            "domicilio": "Jr. Ficticio N.° 203, Puno",
            "objeto": "Silvia Elena",
            "motivo": "adecuar prenombre al uso habitual y social desde la infancia",
            "hechos": "En mi partida de nacimiento fui inscrita con un prenombre distinto al que uso pública y continuamente desde mi etapa escolar y universitaria. Esta discordancia me genera constantes observaciones en trámites académicos, laborales y bancarios.",
            "anexos": "Acta de nacimiento certificada, constancias de estudios y certificados de antecedentes.",
        },
        "palabras_clave": ["nombre", "prenombre", "adicion", "supresion", "homonimia", "burlas", "identidad", "reniec"],
    },
    "herencia": {
        "titulo": "Demanda de petición de herencia",
        "grupo": "Civil",
        "formato_doc": "judicial",
        "objeto": "Causante y bienes hereditarios reclamados",
        "objeto_placeholder": "Ej. sucesión de Juan Quispe Mamani – Partida N.° 05012345",
        "destinatario": "SEÑOR JUEZ DEL JUZGADO ESPECIALIZADO EN LO CIVIL ({corte})",
        "sumilla": "INTERPONGO DEMANDA DE PETICIÓN DE HERENCIA Y DECLARATORIA DE HEREDERO",
        "via": "Proceso de Conocimiento – Artículo 664° del Código Civil y Artículo 475° del CPC",
        "derecho": (
            "Artículos 660°, 664° (acción petitoria de herencia imprescriptible), 724° y 816° del Código Civil; "
            "y artículos 424°, 425° y 475° inciso 1 del Código Procesal Civil."
        ),
        "anexos_base": [
            "Copia del DNI del/de la demandante.",
            "Copia certificada del Acta de Defunción del causante y Partida de Nacimiento del demandante.",
            "Copia literal de la Partida de Sucesión Intestada y de los predios de la masa hereditaria (SUNARP).",
            "Arancel judicial y cédulas de notificación.",
        ],
        "cierre": "Sírvase admitir la presente demanda en la vía de conocimiento y oportunamente declararla FUNDADA, ordenando mi concurrencia como heredero(a) legal con costas y costos.",
        "sugerencias": [
            "reclamar concurrencia hereditaria al haber sido excluido de sucesión intestada",
            "solicitar declaración de heredero y entrega de cuota hereditaria",
        ],
        "demo": {
            "nombre": "Juana Ejemplo Flores",
            "dni": "01000108",
            "domicilio": "Jr. Puno N.° 312, Puno",
            "objeto": "sucesión de Mariano Ejemplo – inmueble en Partida N.° 05008741",
            "motivo": "reclamar concurrencia hereditaria al haber sido excluido de sucesión intestada",
            "hechos": "Pese a mi condición de hija legítima del causante, mis coherederos tramitaron la sucesión intestada omitiendo mi inclusión y apropiándose exclusivamente del inmueble familiar ubicado en la ciudad de Puno.",
            "anexos": "Partida de nacimiento, acta de defunción y copia literal de SUNARP.",
        },
        "palabras_clave": ["herencia", "peticion", "coherederos", "excluido", "masa", "hereditaria", "preterido"],
    },
    "desalojo": {
        "titulo": "Demanda de desalojo",
        "grupo": "Civil",
        "formato_doc": "judicial",
        "objeto": "Demandado(a) y dirección del inmueble a restituir",
        "objeto_placeholder": "Ej. Jorge Salas – Jr. Arequipa N.° 450, Puno",
        "destinatario": "SEÑOR JUEZ DEL JUZGADO ESPECIALIZADO EN LO CIVIL ({corte})",
        "sumilla": "INTERPONGO DEMANDA DE DESALOJO POR OCUPACIÓN PRECARIA / FALTA DE PAGO",
        "via": "Proceso Sumarísimo – Artículos 546° inciso 4, 585° y 586° del Código Procesal Civil",
        "derecho": (
            "Artículos 911° (posesión precaria), 923° y 1697° del Código Civil; artículos 546°, 585° y 586° del Código Procesal Civil; "
            "Ley N.° 26872 (Conciliación Extrajudicial); y IV Pleno Casatorio Civil (Casación N.° 2195-2011-Ucayali)."
        ),
        "anexos_base": [
            "Copia del DNI del/de la demandante.",
            "Copia literal de dominio del inmueble expedida por SUNARP.",
            "Acta de Conciliación Extrajudicial por inasistencia o falta de acuerdo.",
            "Carta notarial de resolución / requerimiento de desocupación (si corresponde).",
            "Arancel judicial y cédulas de notificación.",
        ],
        "cierre": "Sírvase admitir la presente demanda en la vía sumarísima y en su oportunidad declararla FUNDADA, ordenando la desocupación y lanzamiento de ley.",
        "sugerencias": [
            "solicitar restitución de inmueble ocupado sin título por ocupante precario",
            "demandar desalojo por vencimiento de contrato y falta de pago de renta",
        ],
        "demo": {
            "nombre": "Rosa María Aguilar Flores",
            "dni": "01319842",
            "domicilio": "Av. La Torre N.° 510, Puno",
            "objeto": "Héctor Paredes – inmueble en Jr. Arequipa N.° 450, Puno",
            "motivo": "solicitar restitución de inmueble ocupado sin título por ocupante precario",
            "hechos": "Soy propietaria registral del predio indicado. El demandado ocupa el inmueble sin contrato vigente y, pese a habérsele cursado carta notarial de requerimiento e invitación a conciliar, se niega a restituir la posesión.",
            "anexos": "Copia literal SUNARP, carta notarial y acta de conciliación.",
        },
        "palabras_clave": ["desalojo", "precario", "arrendamiento", "inquilino", "restitucion", "lanzamiento", "desocupar"],
    },
    "deuda": {
        "titulo": "Demanda de obligación de dar suma de dinero",
        "grupo": "Civil",
        "formato_doc": "judicial",
        "objeto": "Deudor(a) y monto líquido exigido (S/)",
        "objeto_placeholder": "Ej. Mario Quispe – S/ 25,000.00 más intereses legales",
        "destinatario": "SEÑOR JUEZ DEL JUZGADO [CIVIL / DE PAZ LETRADO] ({corte})",
        "sumilla": "INTERPONGO DEMANDA DE OBLIGACIÓN DE DAR SUMA DE DINERO",
        "via": "Proceso Único de Ejecución / Proceso Abreviado – Artículos 688° y 689° del CPC",
        "derecho": (
            "Artículos 1219° inciso 1, 1242°, 1246° y 1648° del Código Civil; artículos 424°, 425°, 688° y 689° del Código Procesal Civil; "
            "y Ley N.° 27287 (Ley de Títulos Valores, de corresponder)."
        ),
        "anexos_base": [
            "Copia del DNI del/de la demandante.",
            "Título ejecutivo (letra de cambio, pagaré) o contrato de mutuo / reconocimiento de deuda original.",
            "Carta notarial de requerimiento de pago / Acta de Conciliación Extrajudicial.",
            "Arancel judicial y cédulas de notificación.",
        ],
        "cierre": "Sírvase admitir la demanda y expedir el mandato ejecutivo / sentencia correspondiente ordenando el pago íntegro del capital, intereses, costas y costos.",
        "sugerencias": [
            "exigir pago de préstamo impago respaldado en contrato de mutuo",
            "ejecutar letra de cambio o pagaré vencido por deuda líquida",
        ],
        "demo": {
            "nombre": "César Augusto Paredes Vela",
            "dni": "29451870",
            "domicilio": "Jr. Unión N.° 284, Juliaca",
            "objeto": "Raúl Calsín Mamani – S/ 18,500.00 más intereses",
            "motivo": "exigir pago de préstamo impago respaldado en contrato de mutuo",
            "hechos": "El 12 de febrero de 2025 otorgué un préstamo de S/ 18,500.00 mediante contrato con firmas legalizadas y vencimiento al 12 de agosto de 2025. A la fecha la obligación se encuentra vencida, líquida y exigible sin pago alguno.",
            "anexos": "Contrato de mutuo legalizado y carta notarial de requerimiento.",
        },
        "palabras_clave": ["deuda", "dinero", "pagare", "letra", "mutuo", "prestamo", "obligacion", "cobro"],
    },
    "apelacion": {
        "titulo": "Recurso de apelación de auto o sentencia",
        "grupo": "Civil",
        "formato_doc": "judicial",
        "objeto": "Número de expediente y resolución impugnada",
        "objeto_placeholder": "Ej. Exp. 00933-2025-0-2101-JP-FC-01 – Resolución N.° 04",
        "destinatario": "SEÑOR JUEZ DEL JUZGADO CORRESPONDIENTE ({corte})",
        "sumilla": "INTERPONGO RECURSO DE APELACIÓN CONTRA LA RESOLUCIÓN IMPUGNADA",
        "via": "Recurso Impugnatorio Ordinario – Artículos 364° al 377° del Código Procesal Civil",
        "derecho": (
            "Artículo 139° incisos 5 y 6 de la Constitución Política del Perú (debida motivación y pluralidad de instancia); "
            "artículos 364°, 365°, 366° y 367° del Código Procesal Civil; y artículo 155°-C de la Ley Orgánica del Poder Judicial."
        ),
        "anexos_base": [
            "Comprobante de pago de arancel judicial por recurso de apelación (salvo exoneración legal).",
            "Cédulas de notificación.",
        ],
        "cierre": "Sírvase conceder el recurso de apelación interpuesto dentro del plazo de ley y elevar los actuados al Superior Jerárquico para su revocación o anulación.",
        "sugerencias": [
            "apelar auto que declara improcedente escrito por error de motivación",
            "impugnar sentencia por errónea valoración probatoria solicitando revocatoria",
        ],
        "demo": {
            "nombre": "José Ejemplo Mamani",
            "dni": "40000111",
            "domicilio": "Jr. Ficticio N.° 108, Puno",
            "objeto": "Exp. 00933-2025-0-2101-JP-FC-01 – Resolución N.° 02",
            "motivo": "apelar auto que declara improcedente escrito por error de motivación",
            "hechos": "La resolución impugnada declara improcedente mi pedido omitiendo valorar los medios probatorios anexados oportunamente, lo cual vulnera mi derecho a la debida motivación y me genera un agravio procesal y patrimonial directo.",
            "anexos": "Arancel judicial por recurso de apelación y cédulas.",
        },
        "palabras_clave": ["apelacion", "apelar", "impugnar", "resolucion", "sentencia", "auto", "revocar", "agravio"],
    },
    "nulidad": {
        "titulo": "Solicitud de nulidad de acto procesal",
        "grupo": "Civil",
        "formato_doc": "judicial",
        "objeto": "Expediente y acto o resolución viciada",
        "objeto_placeholder": "Ej. Exp. 00165-2025-0-2101-JR-CI-01 – Notificación de Res. N.° 03",
        "destinatario": "SEÑOR JUEZ DEL JUZGADO CORRESPONDIENTE ({corte})",
        "sumilla": "DEDUZCO NULIDAD DE ACTO PROCESAL POR VULNERACIÓN DEL DEBIDO PROCESO",
        "via": "Remedio Procesal – Artículos 171° al 176° del Código Procesal Civil",
        "derecho": (
            "Artículo 139° incisos 3 y 14 de la Constitución Política del Perú (debido proceso y derecho de defensa); "
            "y artículos 171°, 172°, 174° y 176° del Código Procesal Civil (principios de legalidad, trascendencia y oportunidad)."
        ),
        "anexos_base": [
            "Arancel judicial por pedido de nulidad de actos procesales.",
            "Documentos que acreditan el vicio procesal invocado.",
        ],
        "cierre": "Sírvase correr traslado a la contraparte y declarar FUNDADA la nulidad deducida, reponiendo el proceso al estado anterior al vicio.",
        "sugerencias": [
            "pedir nulidad de notificación defectuosa que impidió ejercer defensa",
            "deducir nulidad de resolución dictada con vicio procesal insubsanable",
        ],
        "demo": {
            "nombre": "Carlos Ejemplo Condori",
            "dni": "02000112",
            "domicilio": "Jr. Ejemplo N.° 346, Juliaca",
            "objeto": "Exp. 00165-2025-0-2101-JR-CI-01 – Cédula de notificación de Res. N.° 02",
            "motivo": "pedir nulidad de notificación defectuosa que impidió ejercer defensa",
            "hechos": "La notificación fue diligenciada en un domicilio distinto al consignado en autos, impidiéndome absolver el traslado dentro del plazo legal y causándome estado de indefensión absoluta.",
            "anexos": "Arancel judicial por nulidad y cargo de notificación defectuosa.",
        },
        "palabras_clave": ["nulidad", "vicio", "indefension", "notificacion", "insubsistente", "acto", "procesal"],
    },
    "alimentos": {
        "titulo": "Demanda de alimentos",
        "grupo": "Familia",
        "formato_doc": "judicial",
        "objeto": "Demandado(a), alimentista y pensión solicitada",
        "objeto_placeholder": "Ej. Juan Pérez contra quien se pide S/ 800.00 mensuales para menor hijo",
        "destinatario": "SEÑOR JUEZ DEL JUZGADO DE PAZ LETRADO ({corte})",
        "sumilla": "INTERPONGO DEMANDA DE ALIMENTOS Y ASIGNACIÓN ANTICIPADA",
        "via": "Proceso Único – Código de los Niños y Adolescentes y Artículos 560° y ss. del CPC",
        "derecho": (
            "Artículo 6° de la Constitución Política del Perú; artículos 472°, 474° y 481° del Código Civil "
            "(criterios para fijar alimentos); artículos 92° y 93° del Código de los Niños y Adolescentes; "
            "y artículos 560° al 572° y 675° (asignación anticipada) del Código Procesal Civil."
        ),
        "anexos_base": [
            "Copia del DNI de la/del demandante.",
            "Copia certificada del Acta de Nacimiento del/de la menor alimentista.",
            "Boletas y comprobantes de gastos de alimentación, educación, salud y vivienda.",
            "Documentos que acreditan ingresos o capacidad laboral del demandado (proceso exonerado de tasas judiciales, Art. 562° CPC).",
        ],
        "cierre": "Sírvase admitir la presente demanda de alimentos, conceder la asignación anticipada correspondiente y en su oportunidad declararla FUNDADA.",
        "sugerencias": [
            "fijar pensión alimenticia mensual a favor de menor hijo por estado de necesidad",
            "solicitar asignación anticipada y retención porcentual de haberes por alimentos",
            "contestar demanda de alimentos proponiendo pensión proporcional a ingresos",
        ],
        "demo": {
            "nombre": "Carmen Rosa Quispe Flores",
            "dni": "45678912",
            "domicilio": "Jr. Los Incas N.° 240, Juliaca",
            "objeto": "Luis Fernando Mamani – pensión de S/ 750.00 para menor M.M.Q.",
            "motivo": "fijar pensión alimenticia mensual a favor de menor hijo por estado de necesidad",
            "hechos": "Fruto de nuestra relación procreamos a nuestro menor hijo de 7 años, quien cursa estudios primarios y se encuentra bajo mi exclusivo cuidado. El demandado labora de manera estable en Juliaca pero hace más de ocho meses no cumple con aportar para alimentación, educación ni salud.",
            "anexos": "Acta de nacimiento del menor, constancia de matrícula escolar y boletas de gastos.",
        },
        "palabras_clave": ["alimentos", "pension", "alimenticia", "menor", "hijo", "hija", "manutencion", "asignacion"],
    },
    "union_hecho": {
        "titulo": "Demanda de reconocimiento de unión de hecho",
        "grupo": "Familia",
        "formato_doc": "judicial",
        "objeto": "Conviviente demandado(a) y periodo de convivencia",
        "objeto_placeholder": "Ej. Arturo Ejemplo – convivencia desde 2018 hasta 2025",
        "destinatario": "SEÑOR JUEZ DEL JUZGADO ESPECIALIZADO DE FAMILIA ({corte})",
        "sumilla": "INTERPONGO DEMANDA DE RECONOCIMIENTO JUDICIAL DE UNIÓN DE HECHO",
        "via": "Proceso de Conocimiento – Artículo 326° del Código Civil y Artículo 475° del CPC",
        "derecho": (
            "Artículo 5° de la Constitución Política del Perú (protección de la unión de hecho y comunidad de bienes); "
            "artículo 326° del Código Civil; y artículos 424°, 425° y 475° del Código Procesal Civil."
        ),
        "anexos_base": [
            "Copia del DNI del/de la demandante.",
            "Certificados negativos de matrimonio de ambos convivientes (RENIEC).",
            "Prueba escrita de la convivencia (constancias domiciliarias, contratos, partidas de hijos, recibos comunes).",
            "Arancel judicial y cédulas de notificación.",
        ],
        "cierre": "Sírvase admitir a trámite la presente demanda y oportunamente declararla FUNDADA, ordenando su inscripción en el Registro Personal de la {sunarp}.",
        "sugerencias": [
            "reconocer judicialmente convivencia mayor a dos años con efectos patrimoniales",
            "declarar unión de hecho propia para sociedad de gananciales y derechos sucesorios",
        ],
        "demo": {
            "nombre": "Flora Ejemplo Apaza",
            "dni": "01000114",
            "domicilio": "Jr. Ejemplo N.° 648, Yunguyo",
            "objeto": "Arturo Ejemplo – convivencia continua por más de seis años",
            "motivo": "reconocer judicialmente convivencia mayor a dos años con efectos patrimoniales",
            "hechos": "Durante más de seis años mantuvimos una convivencia pública, pacífica, estable y libre de impedimento matrimonial en nuestro domicilio común, adquiriendo bienes muebles e inmuebles producto del esfuerzo compartido.",
            "anexos": "Certificados negativos de matrimonio, constancia vecinal y comprobantes de compras comunes.",
        },
        "palabras_clave": ["union", "hecho", "convivencia", "conviviente", "concubinato", "gananciales"],
    },
    "divorcio": {
        "titulo": "Demanda / solicitud de divorcio",
        "grupo": "Familia",
        "formato_doc": "judicial",
        "objeto": "Cónyuge y fecha de matrimonio o separación",
        "objeto_placeholder": "Ej. Pedro Salas – matrimonio del 12/06/2015, separados desde 2020",
        "destinatario": "SEÑOR JUEZ DEL JUZGADO ESPECIALIZADO DE FAMILIA ({corte})",
        "sumilla": "INTERPONGO DEMANDA DE DIVORCIO POR CAUSAL DE SEPARACIÓN DE HECHO",
        "via": "Proceso de Conocimiento – Artículos 333° inc. 12, 345°-A CC y 480° CPC (o Ley N.° 29227 vía notarial)",
        "derecho": (
            "Artículos 333° inciso 12, 345°-A, 348° y 349° del Código Civil; Tercer Pleno Casatorio Civil "
            "(Casación N.° 4664-2010-Puno); y artículos 480° y siguientes del Código Procesal Civil."
        ),
        "anexos_base": [
            "Copia del DNI del/de la demandante.",
            "Copia certificada del Acta de Matrimonio actualizada.",
            "Constatación policial de separación o documentos que acreditan domicilios distintos.",
            "Partidas de nacimiento de hijos y constancia de cumplimiento alimentario (de corresponder).",
        ],
        "cierre": "Sírvase admitir la presente demanda con citación del Ministerio Público y en su oportunidad declarar disuelto el vínculo matrimonial y fenecida la sociedad de gananciales.",
        "sugerencias": [
            "demandar divorcio por separación de hecho superior al plazo legal",
            "solicitar separación convencional y divorcio ulterior de mutuo acuerdo",
        ],
        "demo": {
            "nombre": "Patricia Flores Quispe",
            "dni": "43129845",
            "domicilio": "Av. Circunvalación N.° 820, Puno",
            "objeto": "Ricardo Gómez – matrimonio de 2016, separados desde 2021",
            "motivo": "demandar divorcio por separación de hecho superior al plazo legal",
            "hechos": "Contrajimos matrimonio civil en Puno en el año 2016. Por incompatibilidad de caracteres nos encontramos separados de hecho de modo ininterrumpido desde enero de 2021, superando ampliamente el plazo legal, sin obligaciones alimentarias pendientes.",
            "anexos": "Acta de matrimonio certificada y constatación policial domiciliaria.",
        },
        "palabras_clave": ["divorcio", "matrimonio", "conyuge", "separacion", "vinculo", "matrimonial"],
    },
    "apersonamiento": {
        "titulo": "Escrito de apersonamiento y domicilio procesal",
        "grupo": "Penal y Procesal",
        "formato_doc": "judicial",
        "objeto": "Expediente judicial o carpeta fiscal",
        "objeto_placeholder": "Ej. Exp. 00322-2025-0-2101-JR-PE-02 / Carpeta Fiscal 2036-2025",
        "destinatario": "SEÑOR JUEZ / FISCAL PROVINCIAL ({corte})",
        "sumilla": "ME APERSONO, DESIGNO ABOGADO DEFENSOR Y SEÑALO DOMICILIO PROCESAL Y CASILLA ELECTRÓNICA",
        "via": "Derecho de Defensa y Comparecencia – Art. 139° inc. 14 Constitución / Art. 71° y 80° NCPP / Art. 74° CPC",
        "derecho": (
            "Artículo 139° inciso 14 de la Constitución Política del Perú (derecho de defensa); "
            "artículos 71° y 80° del Nuevo Código Procesal Penal (o artículos 74° y 75° del Código Procesal Civil); "
            "y artículo 155°-A de la Ley Orgánica del Poder Judicial (Casilla Electrónica SINOE)."
        ),
        "anexos_base": [
            "Copia simple del DNI del/de la recurrente.",
            "Papeleta de habilitación del abogado patrocinante (ICAP).",
        ],
        "cierre": "Sírvase tenerme por apersonado(a) a la presente instancia, por designado mi abogado defensor y por señalados mi domicilio procesal y casilla electrónica.",
        "sugerencias": [
            "comparecer en expediente judicial designando abogado y casilla electrónica",
            "señalar nuevo domicilio procesal y solicitar copias de carpeta fiscal",
            "solicitar constitución en actor civil dentro de investigación preparatoria",
        ],
        "demo": {
            "nombre": "Beatriz Ejemplo Quispe",
            "dni": "01000116",
            "domicilio": "Av. Ejemplo N.° 563, Puno",
            "objeto": "Carpeta Fiscal N.° 2036-2025 – 2.° Fiscalía Penal Corporativa de Puno",
            "motivo": "señalar nuevo domicilio procesal y solicitar copias de carpeta fiscal",
            "hechos": "Habiendo tomado conocimiento de la investigación seguida en la carpeta fiscal indicada, necesito apersonarme formalmente, designar a mi abogado patrocinante y obtener copias simples para ejercer mi derecho de defensa.",
            "anexos": "Copia de DNI y papeleta de habilitación ICAP.",
        },
        "palabras_clave": ["apersonamiento", "apersono", "comparecer", "domicilio", "procesal", "casilla", "defensa", "actor"],
    },
    "denuncia": {
        "titulo": "Denuncia penal / querella",
        "grupo": "Penal y Procesal",
        "formato_doc": "fiscal",
        "objeto": "Denunciado(a) / querellado(a) y presunto delito",
        "objeto_placeholder": "Ej. Juan Torres – presunto delito de estafa / difamación",
        "destinatario": "SEÑOR FISCAL PROVINCIAL PENAL CORPORATIVO DE TURNO ({fiscalia})",
        "sumilla": "FORMULO DENUNCIA PENAL Y SOLICITO INICIO DE DILIGENCIAS PRELIMINARES",
        "via": "Investigación Preliminar – Artículos 326°, 328° y 330° del Nuevo Código Procesal Penal",
        "derecho": (
            "Artículo 159° de la Constitución Política del Perú; artículos IV, 60°, 326°, 328° y 330° del Nuevo Código Procesal Penal "
            "(D.L. N.° 957); y tipos penales pertinentes del Código Penal (D.L. N.° 635) según la calificación jurídica de los hechos."
        ),
        "anexos_base": [
            "Copia del DNI del/de la denunciante.",
            "Elementos de convicción documentales, comprobantes, fotografías, capturas certificadas o actas.",
            "Relación de testigos con nombres completos y direcciones (de existir).",
        ],
        "cierre": "Sírvase admitir la presente denuncia penal y disponer el inicio inmediato de las diligencias preliminares urgentes e inaplazables conforme a ley.",
        "sugerencias": [
            "formular denuncia penal ante fiscalía solicitando diligencias preliminares",
            "interponer querella por difamación y solicitar reparación civil",
            "solicitar intervención preventiva ante fiscalía de prevención del delito",
        ],
        "demo": {
            "nombre": "Marta Ejemplo Choque",
            "dni": "01000117",
            "domicilio": "Jr. Deza N.° 412, Puno",
            "objeto": "Ernesto Ejemplo – presunto delito de difamación agravada (Art. 132° CP)",
            "motivo": "interponer querella por difamación y solicitar reparación civil",
            "hechos": "El 18 de octubre de 2025, ante diversos vecinos y mediante publicaciones públicas en redes sociales en la ciudad de Puno, el querellado me atribuyó falsamente conductas deshonrosas que afectan gravemente mi reputación personal y familiar.",
            "anexos": "Constatación notarial de publicaciones y relación de tres testigos.",
        },
        "palabras_clave": ["denuncia", "penal", "delito", "fiscalia", "querella", "difamacion", "estafa", "prevencion", "diligencias"],
    },
    "administrativo": {
        "titulo": "Solicitud administrativa / policial (Ley 27444)",
        "grupo": "Administrativo y Laboral",
        "formato_doc": "administrativo",
        "objeto": "Trámite, certificado o acto administrativo solicitado",
        "objeto_placeholder": "Ej. Certificado de Identificación Vehicular (Placa Z1A-000) / Licencia",
        "destinatario": "SEÑOR TITULAR DE LA ENTIDAD ({municipalidad} / {deprove})",
        "sumilla": "SOLICITO TRÁMITE ADMINISTRATIVO CONFORME AL TUO DE LA LEY N.° 27444",
        "via": "Procedimiento Administrativo General – TUO de la Ley N.° 27444 (D.S. N.° 004-2019-JUS)",
        "derecho": (
            "Artículo 2° inciso 20 de la Constitución Política del Perú (derecho de petición administrativa); "
            "y artículos 117° y 124° del Texto Único Ordenado de la Ley N.° 27444, Ley del Procedimiento Administrativo General."
        ),
        "anexos_base": [
            "Copia simple del DNI del/de la administrado(a).",
            "Comprobante de pago de tasa administrativa conforme al TUPA vigente (de corresponder).",
            "Documentos sustentatorios del trámite solicitado.",
        ],
        "cierre": "Sírvase dar trámite a la presente solicitud y acceder a lo peticionado dentro del plazo de ley.",
        "sugerencias": [
            "solicitar certificado de identificación vehicular ante DEPROVE PNP",
            "presentar petición administrativa de constancia o licencia municipal",
            "reclamar pago de beneficios sociales laborales y liquidación",
        ],
        "demo": {
            "nombre": "Héctor Ejemplo Mamani",
            "dni": "40000118",
            "domicilio": "Jr. Ejemplo N.° 884, Juli – Puno",
            "objeto": "Certificado de Identificación Vehicular (Placa Z1A-000)",
            "motivo": "solicitar certificado de identificación vehicular ante DEPROVE PNP",
            "hechos": "Siendo propietario del vehículo automotor con placa Z1A-000, requiero la verificación pericial y expedición del Certificado de Identificación Vehicular para completar el saneamiento registral ante SUNARP Puno.",
            "anexos": "Copia de Tarjeta de Identificación Vehicular y Boleta Informativa SUNARP.",
        },
        "palabras_clave": ["administrativo", "solicitud", "municipalidad", "certificado", "vehicular", "deprove", "licencia", "laboral", "beneficios"],
    },
}

TYPES = {k: v["titulo"] for k, v in CATALOG.items()}
OBJECTS = {k: v["objeto"] for k, v in CATALOG.items()}

# 40 intenciones jurídicas peruanas auténticas × 6 paráfrasis = 240 pares (160 train / 40 val / 40 test).
# Cada fórmula objetivo contiene exactamente un marcador {objeto} y redacción procesal/notarial adecuada al Perú.
SCENARIOS = [
    # --- PODER (4 intenciones) ---
    (
        "poder",
        "Otorgo poder especial a favor de {objeto} para que, en mi nombre y representación, gestione trámites administrativos, municipales y registrales ante SUNARP y demás entidades públicas, presentando escritos y recogiendo constancias o resoluciones.",
        [
            "delegar un trámite administrativo y registral en SUNARP",
            "representación para trámites administrativos municipales y registrales",
            "autorizar gestiones ante entidades públicas y recojo de constancias",
            "encargar un trámite administrativo y registral en mi nombre",
            "conferir poder para trámites ante municipalidad y registros públicos",
            "delegar gestión documental y trámites administrativos locales",
        ],
    ),
    (
        "poder",
        "Confiero poder especial a favor de {objeto} para realizar operaciones bancarias y financieras, efectuar cobros, retiros, depósitos, transferencias y suscribir comprobantes ante entidades supervisadas por la SBS.",
        [
            "otorgar poder para operaciones bancarias y cobros",
            "autorizar retiros cobros y movimientos bancarios en mi nombre",
            "delegar trámites financieros y cobro de cheques en banco",
            "facultar gestión bancaria depósitos y transferencias",
            "representación para cobrar dinero y operar cuentas bancarias",
            "conferir facultades bancarias y cobro ante entidades financieras",
        ],
    ),
    (
        "poder",
        "Confiero poder amplio y general a favor de {objeto} con las facultades generales del artículo 74 y especiales del artículo 75 del Código Procesal Civil, para representarme en procesos judiciales, conciliar, transigir e interponer recursos.",
        [
            "conferir poder judicial amplio con facultades especiales",
            "otorgar representación judicial con facultades para conciliar y litigar",
            "facultar representación procesal completa ante juzgados y salas",
            "delegar defensa judicial con poderes generales y especiales",
            "autorizar representación en juicio conciliación y apelaciones",
            "otorgar poder para actuar en procesos judiciales y conciliaciones",
        ],
    ),
    (
        "poder",
        "Otorgo poder especial con las facultades del artículo 156 del Código Civil a favor de {objeto} para sanear, arrendar o transferir bienes inmuebles de mi propiedad, pactar condiciones y suscribir las minutas y escrituras públicas respectivas.",
        [
            "autorizar venta y saneamiento de inmueble",
            "delegar facultades para vender o arrendar una propiedad",
            "conferir poder especial para firmar minuta y escritura de inmueble",
            "representación para disponer y sanear bien inmueble en notaría",
            "otorgar poder para celebrar compraventa de casa o terreno",
            "facultar enajenación y suscripción de escritura pública de predio",
        ],
    ),
    # --- COMPRAVENTA (2 intenciones) ---
    (
        "compraventa",
        "Doy en venta real y enajenación perpetua a favor de {objeto} el inmueble descrito en los antecedentes, libre de cargas y gravámenes, por el precio pactado cancelado íntegramente mediante medio de pago bancarizado conforme a la Ley 28194.",
        [
            "transferir propiedad de predio urbano al contado con pago bancarizado",
            "vender inmueble urbano con cancelación total vía transferencia bancaria",
            "celebrar compraventa definitiva de casa al contado sin gravámenes",
            "otorgar minuta de compraventa de inmueble con pago íntegro bancarizado",
            "enajenar propiedad inscrita en registros públicos al contado",
            "formalizar venta real de terreno urbano pagado íntegramente",
        ],
    ),
    (
        "compraventa",
        "Transfiero en compraventa a favor de {objeto} la propiedad del bien inmueble detallado, pactándose el pago del saldo del precio en cuotas cronogramadas con obligación de saneamiento por evicción conforme al artículo 1529 del Código Civil.",
        [
            "celebrar compraventa de terreno con pago en cuotas pactadas",
            "vender inmueble con pago fraccionado y saldo pendiente en armadas",
            "formalizar compraventa de predio a plazos con cronograma de pagos",
            "otorgar minuta de compraventa con pago parcial y saldo en cuotas",
            "transferir terreno rústico o urbano con pago diferido en cuotas",
            "vender propiedad inmueble acordando cancelación por armadas",
        ],
    ),
    # --- SUCESIÓN INTESTADA (2 intenciones) ---
    (
        "sucesion",
        "Al amparo de los artículos 38 y siguientes de la Ley 26662 y el artículo 816 del Código Civil, solicito se tramite la sucesión intestada notarial de {objeto}, a fin de que se declare a los herederos forzosos universales conforme a ley.",
        [
            "declarar herederos universales de padre o madre fallecido sin testamento",
            "solicitar sucesión intestada notarial por fallecimiento abintestato",
            "tramitar declaratoria de herederos ante notario público",
            "iniciar sucesión intestada de familiar fallecido sin dejar testamento",
            "pedir declaración notarial de herederos forzosos legales",
            "tramitar herencia intestada ante notaría por ausencia de testamento",
        ],
    ),
    (
        "sucesion",
        "En representación de heredero forzoso menor de edad y conforme al artículo 817 del Código Civil y la Ley 26662, solicito se tramite la sucesión intestada notarial de {objeto}, disponiéndose las publicaciones y anotación preventiva registral.",
        [
            "tramitar sucesión intestada notarial en representación de menor heredero",
            "solicitar declaratoria de herederos a favor de hijo menor de edad",
            "iniciar sucesión intestada representando a menor heredero forzoso",
            "pedir sucesión notarial de causante a favor de menor de edad",
            "declarar heredero forzoso menor de edad en trámite notarial",
            "solicitar sucesión intestada en nombre de menor por fallecimiento",
        ],
    ),
    # --- PRESCRIPCIÓN ADQUISITIVA (2 intenciones) ---
    (
        "prescripcion",
        "Al amparo del artículo 950 del Código Civil, la Ley 27157 y la Ley 27333, solicito se me declare propietario por prescripción adquisitiva de dominio del inmueble {objeto}, por haberlo poseído de manera continua, pacífica, pública y como propietario por más de diez años.",
        [
            "declarar propiedad por posesión continua pacífica y pública por más de diez años",
            "solicitar prescripción adquisitiva notarial por diez años de posesión",
            "obtener título de propiedad por prescripción larga de inmueble urbano",
            "pedir declaración notarial de propietario por posesión continua",
            "tramitar prescripción adquisitiva extraordinaria de predio urbano",
            "solicitar reconocimiento de propiedad por posesión de diez años",
        ],
    ),
    (
        "prescripcion",
        "Conforme al artículo 5 de la Ley 27333 y la Ley 26662, solicito el saneamiento y declaración notarial de propiedad por prescripción adquisitiva del predio {objeto}, adjuntando planos visados, memoria descriptiva y declaración de testigos colindantes.",
        [
            "sanear titularidad notarial de predio urbano con planos visados y testigos",
            "solicitar saneamiento físico legal de inmueble por prescripción notarial",
            "regularizar propiedad de lote urbano mediante prescripción adquisitiva",
            "tramitar prescripción notarial con planos perimétricos y testigos",
            "sanear propiedad posesoria ante notario con respaldo técnico",
            "pedir titulación notarial de predio urbano mediante prescripción",
        ],
    ),
    # --- CARTA NOTARIAL (2 intenciones) ---
    (
        "carta_notarial",
        "Por conducto notarial y conforme al artículo 1333 del Código Civil, requiero formalmente el cumplimiento íntegro de {objeto} en el plazo perentorio de cinco días hábiles, constituyéndolo en mora bajo apercibimiento de iniciar las acciones judiciales pertinentes.",
        [
            "requerir pago de deuda vencida y constituir en mora bajo apercibimiento",
            "exigir cumplimiento de obligación pendiente mediante carta notarial",
            "intimar en mora a deudor por préstamo o pago vencido",
            "cursar requerimiento notarial de pago con plazo perentorio",
            "comunicar cobro formal de adeudo bajo advertencia de demanda",
            "requerir devolución de dinero por conducto notarial",
        ],
    ),
    (
        "carta_notarial",
        "Al amparo del artículo 1429 del Código Civil, requiero por vía notarial la regularización inmediata de {objeto} dentro del plazo de quince días, bajo expreso apercibimiento de resolver de pleno derecho el contrato y exigir la restitución del inmueble.",
        [
            "intimar resolución de contrato de arrendamiento y desocupación de inmueble",
            "requerir entrega de inmueble y resolver contrato por incumplimiento",
            "comunicar resolución contractual por conducto notarial",
            "exigir desocupación de casa arrendada por falta de pago",
            "cursar carta notarial de resolución de contrato de alquiler",
            "intimar cumplimiento contractual bajo apercibimiento de resolución",
        ],
    ),
    # --- DECLARACIÓN JURADA (2 intenciones) ---
    (
        "declaracion_jurada",
        "Declaro bajo juramento, al amparo del principio de presunción de veracidad de la Ley 27444 y asumiendo la responsabilidad penal del artículo 411 del Código Penal, que es plenamente veraz lo relativo a {objeto}.",
        [
            "declarar bajo juramento ingresos económicos y domicilio real",
            "manifestar bajo juramento situación económica y residencia actual",
            "emitir declaración jurada de ingresos mensuales para proceso",
            "declarar domicilio real y ocupación bajo responsabilidad legal",
            "presentar declaración jurada de ingresos y carga familiar",
            "dejar constancia jurada de mis ingresos y dirección domiciliaria",
        ],
    ),
    (
        "declaracion_jurada",
        "Declaro libre y voluntariamente bajo juramento, conforme al artículo 51 del TUO de la Ley 27444, la autenticidad y ausencia de impedimentos respecto de {objeto}, sometiéndome a fiscalización posterior y a las responsabilidades de ley.",
        [
            "declarar veracidad de documentos y ausencia de impedimentos legales",
            "afirmar bajo juramento inexistencia de impedimentos o antecedentes",
            "declarar autenticidad de documentación presentada en trámite",
            "suscribir declaración jurada de no tener bienes ni impedimentos",
            "confirmar bajo juramento veracidad de datos para trámite notarial",
            "manifestar ausencia de impedimentos legales bajo juramento",
        ],
    ),
    # --- CAMBIO DE NOMBRE (3 intenciones) ---
    (
        "nombre",
        "Al amparo del artículo 29 del Código Civil y en la vía del proceso no contencioso, solicito se autorice el cambio de mi prenombre a {objeto} por la confusión reiterada y homonimia acreditada en los hechos, cursándose partes a RENIEC.",
        [
            "cambiar prenombre por confusión reiterada y homonimia en trámites",
            "confusión repetida con otra persona por coincidencia de nombres",
            "solicitar cambio de nombre por homonimia que causa perjuicio",
            "corregir confusión de identidad producida por nombre coincidente",
            "pedir modificación de prenombre por problemas de homonimia",
            "cambiar nombre por confusión documental con homónimo",
        ],
    ),
    (
        "nombre",
        "Conforme al artículo 29 del Código Civil y al artículo 749 del Código Procesal Civil, solicito se autorice el cambio o adición de mi prenombre a {objeto}, a fin de adecuar mi registro civil al nombre de uso habitual y público desde mi infancia.",
        [
            "adecuar prenombre al uso habitual y social desde la infancia",
            "uso habitual y continuo de otro prenombre en mi vida diaria",
            "reconocimiento legal del nombre con el que soy conocido habitualmente",
            "adicionar o cambiar prenombre por uso constante y notorio",
            "solicitar cambio de prenombre para concordar con uso habitual",
            "ajustar partida de nacimiento al prenombre usado toda mi vida",
        ],
    ),
    (
        "nombre",
        "Invocando el derecho constitucional a la identidad y el artículo 29 del Código Civil, solicito el cambio o supresión de mi prenombre a {objeto}, al constituir motivo justificado la afectación psicológica, burlas y menoscabo social expuestos en los hechos.",
        [
            "solicitar cambio o adición de nombre por afectación psicológica y burlas",
            "cambiar prenombre por resultar objeto de burlas y perjuicio moral",
            "suprimir nombre que genera afectación emocional y bullying",
            "pedir modificación de nombre por significado peyorativo o burla",
            "cambiar nombre por motivo justificado de daño psicológico",
            "solicitar autorización judicial de cambio de nombre por burlas escolares",
        ],
    ),
    # --- PETICIÓN DE HERENCIA (2 intenciones) ---
    (
        "herencia",
        "Al amparo del artículo 664 del Código Civil y en la vía del proceso de conocimiento, interpongo demanda de petición de herencia y declaratoria de heredero respecto de {objeto}, a fin de concurrir en igualdad de derechos sobre la masa hereditaria.",
        [
            "reclamar concurrencia hereditaria al haber sido excluido de sucesión intestada",
            "demandar petición de herencia por exclusión indebida de sucesión",
            "pedir inclusión como heredero legal en masa hereditaria familiar",
            "reclamar derechos sucesorios tras haber sido omitido en sucesión",
            "iniciar proceso de petición de herencia para concurrir con coherederos",
            "solicitar participación en bienes hereditarios como hijo preterido",
        ],
    ),
    (
        "herencia",
        "Conforme a los artículos 664 y 816 del Código Civil, solicito se me declare heredero legal y se ordene la entrega de la cuota hereditaria que me corresponde respecto de {objeto}, con inscripción registral y condena de costas y costos.",
        [
            "solicitar declaración de heredero y entrega de cuota hereditaria",
            "demandar reconocimiento de calidad de heredero y restitución de bienes",
            "exigir entrega de bienes sucesorios poseídos por coherederos",
            "reclamar cuota parte de herencia y reconocimiento sucesorio",
            "pedir declaratoria judicial de heredero sobre inmueble familiar",
            "solicitar restitución de porción hereditaria correspondiente",
        ],
    ),
    # --- DESALOJO (2 intenciones) ---
    (
        "desalojo",
        "Al amparo del artículo 911 del Código Civil y los artículos 585 y 586 del Código Procesal Civil, interpongo demanda de desalojo por ocupación precaria contra {objeto}, a fin de que desocupe y restituya íntegramente el inmueble de mi propiedad.",
        [
            "solicitar restitución de inmueble ocupado sin título por ocupante precario",
            "demandar desalojo por ocupación precaria sin contrato vigente",
            "pedir desocupación y lanzamiento de poseedor precario de inmueble",
            "recuperar posesión de casa ocupada indebidamente sin título",
            "iniciar desalojo sumarísimo contra ocupante precario del predio",
            "exigir entrega judicial de terreno ocupado sin autorización",
        ],
    ),
    (
        "desalojo",
        "Conforme a los artículos 1697 del Código Civil y 585 del Código Procesal Civil, interpongo demanda de desalojo por vencimiento de contrato y falta de pago de renta contra {objeto}, solicitando la restitución del predio y costas procesales.",
        [
            "demandar desalojo por vencimiento de contrato y falta de pago de renta",
            "solicitar desalojo de inquilino moroso con contrato vencido",
            "pedir restitución de local o vivienda alquilada por impago de alquiler",
            "exigir desocupación de arrendatario que incumple pago de merced conductiva",
            "iniciar demanda de desalojo por resolución de arrendamiento",
            "recuperar inmueble alquilado tras vencimiento de plazo contractual",
        ],
    ),
    # --- OBLIGACIÓN DE DAR SUMA DE DINERO (2 intenciones) ---
    (
        "deuda",
        "Al amparo de los artículos 1219 y 1648 del Código Civil, interpongo demanda de obligación de dar suma de dinero contra {objeto}, a fin de que cumpla con cancelar el capital adeudado más los intereses legales devengados, costas y costos.",
        [
            "exigir pago de préstamo impago respaldado en contrato de mutuo",
            "demandar cobro judicial de dinero prestado mediante contrato",
            "reclamar devolución de deuda vencida con intereses legales",
            "iniciar demanda por incumplimiento de pago de reconocimiento de deuda",
            "cobrar obligación dineraria líquida y exigible en vía judicial",
            "solicitar pago forzoso de suma de dinero adeudada por contrato",
        ],
    ),
    (
        "deuda",
        "Conforme a los artículos 688 y 689 del Código Procesal Civil y la Ley de Títulos Valores, promuevo proceso único de ejecución de obligación de dar suma de dinero contra {objeto}, solicitando se expida mandato ejecutivo de pago.",
        [
            "ejecutar letra de cambio o pagaré vencido por deuda líquida",
            "demandar ejecución de título valor impago en proceso ejecutivo",
            "solicitar mandato ejecutivo para cobrar pagaré o cheque rechazado",
            "iniciar proceso único de ejecución por letra de cambio vencida",
            "exigir pago judicial mediante ejecución de título valor",
            "cobrar deuda contenida en título ejecutivo con mandato de pago",
        ],
    ),
    # --- APELACIÓN (2 intenciones) ---
    (
        "apelacion",
        "Dentro del plazo legal y al amparo de los artículos 364 y 366 del Código Procesal Civil, interpongo recurso de apelación contra el auto expedido en {objeto}, a fin de que el superior en grado declare su nulidad o revocatoria por error de motivación.",
        [
            "apelar auto que declara improcedente escrito por error de motivación",
            "impugnar resolución interlocutoria que causa agravio procesal",
            "interponer apelación de auto solicitando nulidad al superior",
            "recurrir auto judicial por vulneración de la debida motivación",
            "apelar resolución de inadmisibilidad o improcedencia dictada con error",
            "solicitar elevación al superior para revocar auto impugnado",
        ],
    ),
    (
        "apelacion",
        "Conforme a los artículos 364, 365 y 366 del Código Procesal Civil, interpongo recurso de apelación contra la sentencia recaída en {objeto}, solicitando al órgano superior que la revoque por errónea valoración probatoria y reformándola ampare mi pretensión.",
        [
            "impugnar sentencia por errónea valoración probatoria solicitando revocatoria",
            "apelar sentencia de primera instancia por error de hecho y derecho",
            "interponer recurso de apelación contra sentencia desfavorable",
            "pedir revocación de sentencia al superior jerárquico por agravio",
            "recurrir fallo judicial solicitando reforma total de la sentencia",
            "apelar sentencia que omite valorar pruebas esenciales del caso",
        ],
    ),
    # --- NULIDAD PROCESAL (2 intenciones) ---
    (
        "nulidad",
        "Al amparo de los artículos 171 y 174 del Código Procesal Civil y del artículo 139 inciso 14 de la Constitución, deduzco nulidad de acto procesal respecto de {objeto}, por notificación defectuosa que vulneró mi derecho de defensa.",
        [
            "pedir nulidad de notificación defectuosa que impidió ejercer defensa",
            "deducir nulidad por emplazamiento irregular en domicilio incorrecto",
            "solicitar nulidad de cédula de notificación que causó indefensión",
            "anular acto de notificación mal diligenciado en el proceso",
            "plantear nulidad procesal por falta de notificación válida",
            "pedir reposición del proceso por vicio en la notificación judicial",
        ],
    ),
    (
        "nulidad",
        "De conformidad con los artículos 171 al 176 del Código Procesal Civil, formulo nulidad del acto procesal contenido en {objeto}, solicitando se declare su insubsistencia y se reponga el trámite al estado anterior al vicio insubsanable.",
        [
            "deducir nulidad de resolución dictada con vicio procesal insubsanable",
            "solicitar nulidad de actuados por infracción al debido proceso",
            "pedir declaración de insubsistencia de acto procesal viciado",
            "plantear nulidad de resolución expedida contraviniendo norma imperativa",
            "anular diligencia o resolución por afectación grave al debido proceso",
            "solicitar nulidad procesal por omisión de requisito esencial",
        ],
    ),
    # --- ALIMENTOS (3 intenciones) ---
    (
        "alimentos",
        "Al amparo de los artículos 472 y 481 del Código Civil y el artículo 92 del Código de los Niños y Adolescentes, interpongo demanda de alimentos contra {objeto}, a fin de que se fije una pensión alimenticia mensual y adelantada suficiente para cubrir sus necesidades integrales.",
        [
            "fijar pensión alimenticia mensual a favor de menor hijo por estado de necesidad",
            "demandar alimentos para menor de edad por incumplimiento del padre",
            "solicitar pensión de alimentos para alimentación educación y salud de hijo",
            "interponer demanda de alimentos en vía de proceso único",
            "pedir fijación judicial de pensión mensual alimenticia",
            "reclamar pensión de manutención para hijo menor de edad",
        ],
    ),
    (
        "alimentos",
        "Conforme a los artículos 481 del Código Civil y 675 del Código Procesal Civil, solicito se fije pensión alimenticia y asignación anticipada de alimentos respecto de {objeto}, disponiéndose la retención directa sobre sus remuneraciones y gratificaciones.",
        [
            "solicitar asignación anticipada y retención porcentual de haberes por alimentos",
            "pedir medida cautelar de asignación anticipada de pensión de alimentos",
            "demandar alimentos con descuento por planilla y retención de sueldo",
            "exigir pensión porcentual de remuneraciones y asignación provisional",
            "solicitar retención salarial urgente por alimentos de menor",
            "fijar porcentaje de haberes y asignación anticipada alimenticia",
        ],
    ),
    (
        "alimentos",
        "Dentro del plazo legal y conforme a los artículos 481 del Código Civil y 565 del Código Procesal Civil, contesto la demanda de alimentos respecto de {objeto}, solicitando se fije una pensión justa y proporcional acorde a mis reales ingresos y cargas familiares.",
        [
            "contestar demanda de alimentos proponiendo pensión proporcional a ingresos",
            "absolver traslado de demanda de alimentos acreditando ingresos reales",
            "responder demanda alimenticia solicitando monto equitativo por carga familiar",
            "presentar contestación de alimentos con declaración jurada de ingresos",
            "oponerme a monto excesivo de alimentos proponiendo pensión razonable",
            "contestar proceso de alimentos ajustando pensión a capacidad económica",
        ],
    ),
    # --- UNIÓN DE HECHO (2 intenciones) ---
    (
        "union_hecho",
        "Al amparo del artículo 5 de la Constitución y el artículo 326 del Código Civil, interpongo demanda de reconocimiento judicial de unión de hecho respecto de {objeto}, por haber mantenido convivencia pública, pacífica y libre de impedimento por más de dos años.",
        [
            "reconocer judicialmente convivencia mayor a dos años con efectos patrimoniales",
            "demandar declaración judicial de unión de hecho propia",
            "solicitar reconocimiento de convivencia continua y pública",
            "pedir declaración judicial de concubinato propio de más de dos años",
            "iniciar proceso para acreditar unión de hecho y comunidad de bienes",
            "solicitar reconocimiento legal de pareja conviviente ante juzgado",
        ],
    ),
    (
        "union_hecho",
        "Conforme al artículo 326 del Código Civil, solicito se declare la existencia de la unión de hecho respecto de {objeto}, reconociéndose el régimen de sociedad de gananciales y los derechos sucesorios y previsionales correspondientes.",
        [
            "declarar unión de hecho propia para sociedad de gananciales y derechos sucesorios",
            "reconocer unión de hecho con fines hereditarios y liquidación de bienes",
            "solicitar reconocimiento de convivencia para pensión y herencia",
            "pedir declaración de unión de hecho para protección patrimonial común",
            "obtener sentencia de unión de hecho e inscripción en registro personal",
            "declarar convivencia legal para división de bienes adquiridos en común",
        ],
    ),
    # --- DIVORCIO (2 intenciones) ---
    (
        "divorcio",
        "Al amparo de los artículos 333 inciso 12 y 345-A del Código Civil, interpongo demanda de divorcio por causal de separación de hecho respecto de {objeto}, solicitando la disolución del vínculo matrimonial y el fenecimiento de la sociedad de gananciales.",
        [
            "demandar divorcio por separación de hecho superior al plazo legal",
            "solicitar disolución del vínculo matrimonial por separación continua",
            "interponer demanda de divorcio por causal de separación prolongada",
            "pedir divorcio judicial acreditando más de dos o cuatro años separados",
            "iniciar proceso de divorcio por separación de hecho y fin de gananciales",
            "demandar divorcio ante juzgado de familia por ruptura definitiva",
        ],
    ),
    (
        "divorcio",
        "Conforme a la Ley 29227 y al artículo 333 inciso 13 del Código Civil, solicitamos de mutuo acuerdo la separación convencional y posterior divorcio ulterior respecto de {objeto}, habiendo transcurrido más de dos años desde la celebración del matrimonio.",
        [
            "solicitar separación convencional y divorcio ulterior de mutuo acuerdo",
            "tramitar divorcio rápido de común acuerdo por vía notarial o municipal",
            "pedir disolución matrimonial consensuada conforme a la ley 29227",
            "iniciar separación convencional por mutuo disenso de ambos cónyuges",
            "solicitar divorcio de mutuo acuerdo con acta de conciliación",
            "tramitar divorcio ulterior consensuado tras dos años de matrimonio",
        ],
    ),
    # --- APERSONAMIENTO (3 intenciones) ---
    (
        "apersonamiento",
        "Al amparo del artículo 139 inciso 14 de la Constitución y las normas procesales vigentes, solicito se me tenga por apersonado en {objeto}, teniendo por designado a mi abogado patrocinante y por señalados mi domicilio procesal y casilla electrónica SINOE.",
        [
            "comparecer en expediente judicial designando abogado y casilla electrónica",
            "apersonarme al proceso y nombrar abogado defensor particular",
            "formalizar comparecencia en expediente judicial como parte procesal",
            "solicitar se me tenga por apersonado con defensa técnica",
            "incorporarme al proceso judicial señalando defensa colegiada",
            "apersonarme en causa judicial y acreditar abogado patrocinante",
        ],
    ),
    (
        "apersonamiento",
        "Solicito se tenga por señalado mi domicilio procesal y casilla electrónica en {objeto}, autorizándose además la expedición de copias simples y el acceso íntegro a los actuados para el adecuado ejercicio de mi derecho de defensa.",
        [
            "señalar nuevo domicilio procesal y solicitar copias de carpeta fiscal",
            "comunicar variación de domicilio procesal y pedir acceso a actuados",
            "registrar nueva dirección procesal y casilla electrónica en expediente",
            "consignar domicilio procesal y requerir copias simples del expediente",
            "actualizar domicilio procesal y correo de notificaciones en carpeta",
            "señalar domicilio procesal para futuras notificaciones y pedir copias",
        ],
    ),
    (
        "apersonamiento",
        "Al amparo de los artículos 98, 100 y 101 del Nuevo Código Procesal Penal, me apersono y solicito mi constitución en actor civil dentro de {objeto}, reservándome y precisando mi pretensión resarcitoria por los daños ocasionados.",
        [
            "solicitar constitución en actor civil dentro de investigación preparatoria",
            "apersonarme como agraviado y constituirme en actor civil",
            "pedir incorporación como actor civil para reclamar reparación civil",
            "formular solicitud de actor civil en proceso penal formalizado",
            "constituirme en actor civil acreditando daño y pretensión resarcitoria",
            "solicitar legitimación como actor civil ante juzgado penal",
        ],
    ),
    # --- DENUNCIA PENAL / QUERELLA (3 intenciones) ---
    (
        "denuncia",
        "Al amparo de los artículos 326 y 328 del Nuevo Código Procesal Penal, formulo denuncia penal contra {objeto}, solicitando se disponga el inicio de las diligencias preliminares y se recaben los elementos de convicción pertinentes.",
        [
            "formular denuncia penal ante fiscalía solicitando diligencias preliminares",
            "denunciar presunto delito ante ministerio público para investigación",
            "poner en conocimiento de fiscalía hechos delictivos en mi agravio",
            "solicitar apertura de investigación preliminar por comisión de delito",
            "presentar denuncia penal por estafa usurpación o lesiones",
            "pedir investigación fiscal por hechos ilícitos descritos",
        ],
    ),
    (
        "denuncia",
        "Conforme a los artículos 132 y 138 del Código Penal y los artículos 459 y 460 del Nuevo Código Procesal Penal, interpongo querella por ejercicio privado de la acción penal contra {objeto}, solicitando sanción penal y el pago de reparación civil.",
        [
            "interponer querella por difamación y solicitar reparación civil",
            "demandar por delito contra el honor y difamación agravada",
            "iniciar proceso privado de querella por expresiones difamatorias",
            "formular querella penal por calumnia o injuria en mi agravio",
            "denunciar difamación en acción privada pidiendo pena y reparación",
            "presentar querella particular contra responsable de difamación",
        ],
    ),
    (
        "denuncia",
        "Conforme a la Ley Orgánica del Ministerio Público y al Reglamento de Fiscalías de Prevención del Delito, solicito su intervención preventiva, diligencia de constatación y exhortación respecto de {objeto} para evitar la comisión de ilícitos penales.",
        [
            "solicitar intervención preventiva ante fiscalía de prevención del delito",
            "pedir constatación fiscal y exhortación preventiva por amenazas",
            "requerir actuación de fiscalía de prevención ante riesgo inminente",
            "solicitar acciones preventivas del ministerio público contra hostigamiento",
            "pedir intervención de prevención del delito para resguardar integridad",
            "gestionar constatación preventiva fiscal por peligro de usurpación o daños",
        ],
    ),
    # --- ADMINISTRATIVO / POLICIAL / LABORAL (3 intenciones) ---
    (
        "administrativo",
        "Al amparo del artículo 2 inciso 20 de la Constitución y del TUO de la Ley 27444, solicito se disponga el peritaje correspondiente y se expida {objeto}, adjuntando los requisitos establecidos en el TUPA vigente.",
        [
            "solicitar certificado de identificación vehicular ante DEPROVE PNP",
            "pedir peritaje vehicular y expedición de certificado policial CIV",
            "tramitar verificación de motor y chasis ante unidad policial",
            "solicitar constancia policial de identificación de vehículo automotor",
            "gestionar certificado vehicular en comisaría para trámite registral",
            "requerir inspección técnica policial y certificado CIV de vehículo",
        ],
    ),
    (
        "administrativo",
        "En ejercicio del derecho de petición administrativa y conforme a los artículos 117 y 124 del TUO de la Ley 27444, solicito a su despacho se sirva atender y otorgar {objeto} dentro del plazo legal establecido.",
        [
            "presentar petición administrativa de constancia o licencia municipal",
            "solicitar trámite administrativo ante municipalidad o entidad pública",
            "pedir expedición de certificado o resolución administrativa",
            "formular solicitud general conforme a la ley de procedimiento administrativo",
            "gestionar autorización licencia o acceso a información pública",
            "requerir atención de pedido administrativo ante gobierno local",
        ],
    ),
    (
        "administrativo",
        "Al amparo de la Nueva Ley Procesal del Trabajo Ley 29497 y la normativa laboral vigente, solicito el reconocimiento y pago íntegro de {objeto}, comprendiendo CTS, vacaciones, gratificaciones e intereses legales laborales.",
        [
            "reclamar pago de beneficios sociales laborales y liquidación",
            "solicitar abono de CTS vacaciones y gratificaciones impagas",
            "demandar pago de liquidación laboral y remuneraciones devengadas",
            "exigir cumplimiento de beneficios laborales tras cese de trabajo",
            "pedir reconocimiento de vínculo laboral y pago de derechos sociales",
            "reclamar liquidación de beneficios sociales ante juzgado laboral",
        ],
    ),
]


def records():
    """Devuelve el corpus dividido de forma estratificada (4 train / 1 val / 1 test por intención) + ejemplos revisados."""
    splits = ["train", "train", "train", "train", "val", "test"]
    rows = [
        dict(tipo=k, motivo=m, texto=t, grupo=f"corpus-{i}-{j}", division=s)
        for i, (k, t, ms) in enumerate(SCENARIOS)
        for j, (m, s) in enumerate(zip(ms, splits))
    ]
    path = DATA / "revisados.jsonl"
    if path.exists():
        rows.extend(json.loads(line) for line in path.read_text(encoding="utf8").splitlines() if line)
    return rows


def read_word(raw):
    with ZipFile(BytesIO(raw)) as z:
        if len(z.infolist()) > 2000 or sum(f.file_size for f in z.infolist()) > 24_000_000:
            raise ValueError("El documento supera el tamaño admitido.")
    doc = Document(BytesIO(raw))
    ps = [p for p in doc.paragraphs if p.text.strip()]
    if not ps:
        raise ValueError("El Word carece de párrafos de texto.")
    section = doc.sections[0]
    size = next((r.font.size.pt for p in ps for r in p.runs if r.font.size), 12)
    return [p.text.strip() for p in ps], dict(
        size=max(9, min(16, size)),
        margins=[
            round(max(1, min(5, v.cm)), 2) if v else 2.5
            for v in (section.top_margin, section.right_margin, section.bottom_margin, section.left_margin)
        ],
    )


def list_templates():
    """Lista las plantillas DOCX organizadas en 01_plantillas_puno_peru."""
    items = []
    if not TEMPLATES_DIR.exists():
        return items
    area_labels = {
        "01_notariales": "Notariales",
        "02_civil": "Civil",
        "03_familia": "Familia",
        "04_penal_y_fiscal": "Penal y Fiscal",
        "05_administrativo_y_laboral": "Administrativo y Laboral",
    }
    for p in sorted(TEMPLATES_DIR.rglob("*.docx")):
        if p.name.startswith("~"):
            continue
        rel = p.relative_to(TEMPLATES_DIR)
        area_key = rel.parts[0] if len(rel.parts) > 1 else "otros"
        clean_name = p.stem
        if len(clean_name) > 3 and clean_name[:2].isdigit() and clean_name[2] == "_":
            clean_name = clean_name[3:]
        clean_name = clean_name.replace("_", " ")
        items.append(
            dict(
                id=str(rel).replace("\\", "/"),
                area=area_labels.get(area_key, area_key),
                titulo=clean_name,
                archivo=p.name,
            )
        )
    return items


def inventory(folder):
    """Calcula inventario de DOCX útiles excluyendo borradores/duplicados y la carpeta de la app."""
    counts, seen, headings = Counter(), set(), Counter()
    errors = total = plantillas = casos = 0
    ignored_dirs = {"folio", "04_borradores_y_duplicados", "03_expedientes_pdf_y_audio"}
    category_rules = [
        ("poder", ["poder"]),
        ("compraventa", ["compraventa", "anticipo", "constitucion"]),
        ("sucesion", ["sucesion"]),
        ("prescripcion", ["prescripcion", "rectificacion"]),
        ("carta_notarial", ["carta_notarial", "carta notarial"]),
        ("declaracion_jurada", ["declaracion_jurada", "declaracion jurada"]),
        ("nombre", ["cambio de nombre", "cambio_de_nombre", "cambio_adicion_nombre"]),
        ("herencia", ["herencia"]),
        ("desalojo", ["desalojo"]),
        ("deuda", ["obligacion", "contradiccion"]),
        ("apelacion", ["apelacion"]),
        ("nulidad", ["nulidad", "subsanacion"]),
        ("alimentos", ["alimentos", "tenencia", "disposicion"]),
        ("union_hecho", ["union_de_hecho", "union de hecho"]),
        ("divorcio", ["divorcio", "separacion_convencional"]),
        ("apersonamiento", ["apersonamiento", "actor_civil", "actor civil"]),
        ("denuncia", ["querella", "denuncia", "prevencion", "terminacion", "informe"]),
        ("administrativo", ["administrativa", "vehicular", "civ", "beneficios"]),
    ]
    for p in folder.rglob("*.docx"):
        if p.name.startswith("~") or any(part in ignored_dirs for part in p.relative_to(folder).parts):
            continue
        total += 1
        rel_parts = p.relative_to(folder).parts
        if rel_parts and rel_parts[0] == "01_plantillas_puno_peru":
            plantillas += 1
        elif rel_parts and rel_parts[0] == "02_casos_locales_organizados":
            casos += 1
        try:
            paragraphs, _ = read_word(p.read_bytes())
        except Exception:
            errors += 1
            continue
        body = " ".join(" ".join(paragraphs).lower().split())
        digest = hashlib.sha256(body.encode()).digest()
        if digest in seen:
            continue
        seen.add(digest)
        name = p.stem.lower()
        key = "otros"
        for cat, needles in category_rules:
            if any(n in name for n in needles):
                key = cat
                break
        counts[key] += 1
        headings.update(
            w for w in ["petitorio", "fundamentos de hecho", "fundamentos de derecho", "anexos", "medios probatorios"] if w in body
        )
    return dict(
        archivos=total,
        unicos=len(seen),
        plantillas=plantillas,
        casos_locales=casos,
        errores=errors,
        categorias=dict(counts),
        menciones=dict(headings),
    )


if __name__ == "__main__":
    import sys

    print(json.dumps(inventory(Path(sys.argv[1]).resolve()), indent=2, ensure_ascii=False))
