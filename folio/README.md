# Folio · Asistente documental jurídico y notarial (Puno / Juliaca – Perú)

Proyecto local de Aprendizaje Profundo (SIS319 – UNAP) ampliado a un asistente documental práctico para la redacción de minutas notariales, demandas civiles y de familia, escritos penales/fiscales y solicitudes administrativas conforme a la normativa peruana (Código Civil, CPC, NCPP, Ley N.° 26662, D.L. N.° 1049 y TUO Ley N.° 27444) y las sedes de la **Corte Superior de Justicia de Puno**, **SUNARP Zona Registral N.° XIII (Oficinas de Puno y Juliaca)** y el **Distrito Fiscal de Puno**.

## Ejecutar

Desde la carpeta `folio`:

```bash
.venv/bin/python app.py
```

Luego abre **http://127.0.0.1:8765** en tu navegador.

## Qué incluye esta versión

- **18 tipos de escritos** organizados por área (Notarial, Civil, Familia, Penal/Procesal y Administrativo/Laboral), con selector de sede (`Puno`, `Juliaca – San Román`, `Ilave – El Collao`, `Azángaro`, `Yunguyo`).
- **Redacción estructurada completa**: genera automáticamente el cuadro de expediente/sumilla (o encabezado notarial de minuta/carta/declaración), comparecencia formal, petitorio redactado por la red neuronal (editable), fundamentos de hecho numerados (`PRIMERO.-`, `SEGUNDO.-`), fundamentos de derecho con artículos peruanos vigentes, vía procedimental, anexos numerados (`1-A`, `1-B`, …) y bloques de firma (con registro **ICAP**).
- **Detector de coherencia**: advierte si la finalidad ingresada pertenece a otra categoría (por ejemplo, redactar «demanda de alimentos» teniendo seleccionado «cambio de nombre») y ofrece cambiar de categoría en un clic.
- **Biblioteca con 34 plantillas `.docx` limpias y anonimizadas** (`../01_plantillas_puno_peru/`) filtrables por área con vista previa y descarga directa, además de la herramienta para incorporar nuevos ejemplos anonimizados desde archivos Word.
- **Exportación profesional a Word (`.docx`)**: márgenes judiciales peruanos (3.0 cm izquierdo para cosido), Times New Roman, párrafos justificados, cuadro de sumilla alineado a la derecha y encabezados en negrita.

## Experimento reproducible (SIS319)

El corpus base contiene **258 pares curados** (43 intenciones jurídicas distintas × 6 formulaciones cada una), divididos de forma estratificada en **172 entrenamiento / 43 validación / 43 prueba** en 18 categorías.

Ambas arquitecturas (**LSTM** y **Transformer causal** de 2 bloques y 4 cabezas, dimensión 96) operan con **aprendizaje multitarea**:
1. **Generación condicional (`forward`)**: redactan el petitorio token a token usando contexto del prefijo (`<tipo:categoria>` + palabras clave normalizadas).
2. **Clasificación de categoría (`classify`)**: predicen la categoría jurídica únicamente desde la finalidad/hechos (sin ver `<tipo>`) mediante `cls_head` con *label smoothing* (`0.1`), alimentando el **detector neuronal de coherencia**.

| Motor | Aciertos exactos en prueba | Precisión por token | Clasificación de tipo (coherencia) | Mejor época | Pérdida de validación |
|---|---:|---:|---:|---:|---:|
| Plantilla (frecuente por categoría) | 18 / 43 (42%) | — | — | — | — |
| LSTM (multitarea) | 32 / 43 (74%) | 76.6% | 39 / 43 (90.7%) | 90 | 0.1033 |
| Transformer (multitarea) | 28 / 43 (65%) | 67.9% | 34 / 43 (79.1%) | 110 | 0.1177 |

Para reentrenar modelos y recalcular el inventario desde `folio/`:

```bash
.venv/bin/python modelo.py
.venv/bin/python corpus.py .. > datos/inventario.json
```
