# Folio · Asistente Documental Jurídico y Notarial con Deep Learning (SIS319)

Aplicación local de **Aprendizaje Profundo en PyTorch** para la redacción asistida de escritos jurídicos y notariales conforme a la normativa peruana (Código Civil, Código Procesal Civil, Nuevo Código Procesal Penal, Ley N.° 26662, D.L. N.° 1049 y TUO Ley N.° 27444), adaptada a la jurisdicción de **Puno y Juliaca (San Román – Perú)**.

## Estructura del repositorio

- `folio/` — Aplicación web local (`aiohttp` + PyTorch + `python-docx` + `openpyxl`):
  - `modelo.py`: Redes neuronales **LSTM** y **Transformer causal** con **aprendizaje multitarea** (generación autorregresiva del petitorio + clasificación neuronal de categoría para el detector de coherencia).
  - `corpus.py`: Catálogo de **18 tipos de escritos**, sedes de la Corte Superior de Justicia de Puno / SUNARP Zona Registral N.° XIII / Distrito Fiscal de Puno y **258 pares curados** (43 intenciones × 6 paráfrasis).
  - `lote.py`: Importación masiva de archivos **Excel (`.xlsx`)** y **CSV (`.csv`)** (hasta 200 filas), detección automática de tipo por IA (`tipo=auto`) y exportación de paquetes **ZIP** (`.docx` + resumen Excel).
  - `app.py`: API REST local y generador de documentos Word con formato judicial/notarial peruano.
  - `web/`: Interfaz con 4 secciones (**Redacción**, **Lote Excel / CSV**, **Biblioteca y Plantillas** y **Laboratorio IA**).
- `01_plantillas_puno_peru/` — **34 plantillas `.docx` limpias y anonimizadas** (Notariales, Civil, Familia, Penal/Fiscal y Administrativo/Laboral), plantillas modelo Excel/CSV (`Plantilla_Lote_Folio.xlsx` / `.csv`) y **8 lotes CSV sintéticos de prueba** (`15` a `120` casos).

## Resultados del modelo multitarea (43 casos de prueba)

| Motor | Petitorios exactos | Precisión por token | Clasificación de tipo (coherencia) | Mejor época | Pérdida de validación |
|---|---:|---:|---:|---:|---:|
| Plantilla (frecuente por categoría) | 18 / 43 (42%) | — | — | — | — |
| **LSTM (multitarea)** | **32 / 43 (74%)** | **76.6%** | **39 / 43 (90.7%)** | 90 | 0.1033 |
| **Transformer (multitarea)** | **28 / 43 (65%)** | **67.9%** | **34 / 43 (79.1%)** | 110 | 0.1177 |

## Instalación y ejecución

```bash
cd folio
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python app.py
```

Luego abre **http://127.0.0.1:8765** en tu navegador. Para reentrenar los modelos en CPU:

```bash
cd folio
.venv/bin/python modelo.py
```

> **Privacidad:** Todos los casos y ejemplos incluidos en este repositorio son **ficticios y anonimizados**. Las carpetas de expedientes locales reales están excluidas explícitamente en `.gitignore`.
