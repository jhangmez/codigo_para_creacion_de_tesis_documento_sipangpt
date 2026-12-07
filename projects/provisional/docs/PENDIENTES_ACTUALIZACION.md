# Registro Maestro de Pendientes y Valores Provisionales (`provisional`)

> **Propósito:** Lista viva de control para rastrear **todos** los valores provisionales, campos en blanco, decisiones administrativas y requisitos externos que deberán actualizarse antes de presentar oficialmente el Proyecto de Investigación V2 ante la Unidad de Investigación de FICSA-UNPRG y, posteriormente, al consolidar el Informe Final de Tesis.
>
> **Política de privacidad:** Este archivo se versiona en Git y **no debe contener** datos personales sensibles reales (DNI, números telefónicos, códigos universitarios, comprobantes de pago ni firmas escaneadas). Todos esos datos locales residen exclusivamente en `projects/provisional/datos_personales.local.json` (ignorado por Git) y en `archivos_a_enviar/` (ignorado por Git).

---

## Tabla Resumen Ejecutiva

| ID | Pendiente | Valor / Marcador Actual | Dónde Actualizar | Prioridad | Estado |
| :--- | :--- | :--- | :--- | :---: | :---: |
| `P01` | Código oficial SELGESTIUN | `[CÓDIGO PROVISIONAL]` / `provisional` | `datos_personales.local.json`, `project.json`, carpetas y `TESIS_FINAL_PROVISIONAL_*.docx` | Alta | `[ ] Pendiente` |
| `P02` | Nombre del docente asesor | En blanco / `[Por asignar]` | `datos_personales.local.json` (`asesor_nombre`) y `project.json` | Alta | `[ ] Pendiente` |
| `P03` | Número de constancia del asesor | `NÚMERO DE CONSTANCIA: ` (vacío) | `datos_personales.local.json` (`numero_constancia`) | Alta | `[ ] Pendiente` |
| `P04` | Rúbrica escaneada, firma del asesor y nueva resolución/jurado | Celda vacía / `[Por asignar]` en `APROBACIÓN DEL JURADO` | `CONSTANCIA_*.docx`, `PROYECTO_*.docx`, `TESIS_FINAL_*.docx` y `Formato N.° 1` | Alta | `[ ] Pendiente` |
| `P05` | Firmas de ambos bachilleres | Líneas de firma sin imagen | Solicitudes, `PROYECTO_*.docx` y `Formato N.° 1` | Alta | `[ ] Pendiente` |
| `P06` | Confirmar "Solicitud de asignación de tutor/asesor" | No existe plantilla en descargas/2024 | Confirmar con UI FICSA si pide formato adicional | Alta | `[ ] Por confirmar` |
| `P07` | Nombre del Director de la UI FICSA | Genérico (`DIRECTOR DE LA UNIDAD DE INVESTIGACIÓN`) | `datos_personales.local.json` (`director_ui_nombre`, opcional) | Media | `[ ] Opcional` |
| `P08` | Verificar DNI y código universitario del coautor | Discrepancia histórica en prefijo de 2 dígitos (`20...`) | Contrastar DNI físico y constancia vigente en `datos_personales.local.json` | Alta | `[ ] Por verificar` |
| `P09` | Confirmar `1.6. Lugar` (anonimizado vs. nominal) | `Universidad privada de la región Lambayeque (área de operaciones de TI)` | `datos_personales.local.json` (`lugar_proyecto`) | Media | `[ ] Por definir` |
| `P10` | Fechas reales de envío y cronograma (6 meses) | `06/12/2026` (`06 dic 2026` a `06 jun 2027`) | `datos_personales.local.json` y etiquetas de meses en `Tabla A4` | Media | `[ ] Actualizar al envío` |
| `P11` | Modalidad de solicitud de jurado (2 individuales vs. conjunta) | 2 archivos individuales (`GOMEZ_PADILLA`, `PANTALEON_SIRLOPU`) | Confirmar con UI FICSA si también requiere carta conjunta como en 2024 | Media | `[ ] Por confirmar` |
| `P12` | Verificar `Gomez` sin tilde en SELGESTIUN | `Gomez Padilla Jhan Carlos` | Verificar al registrar en plataforma web SELGESTIUN | Alta | `[x] Aplicado en código` |
| `P13` | Vouchers de pago Págalo.pe (tasa `0164`) | No adjuntados aún | Guardar PDFs en `/Users/jhan/Documents/TESIS/ARCHIVOS_A_ENVIAR/provisional/` | Alta | `[ ] Pendiente` |
| `P14` | Copias/fotos de Grado de Bachiller (ambos) | No adjuntados aún | Guardar en `/Users/jhan/Documents/TESIS/ARCHIVOS_A_ENVIAR/provisional/` | Alta | `[ ] Pendiente` |
| `P15` | PDF de `Formato N.° 1` descargado de SELGESTIUN | Solo texto preparado en `FORMATO_01_SELGESTIUN.md` | Subir datos a SELGESTIUN, descargar PDF, firmar y visar | Alta | `[ ] Pendiente` |
| `P16` | Alinear Carátula, `1.2`–`1.6`, `2.3`, `Tabla 1`, Cap. 4 y Conclusiones del Informe Final V2 | Migrado en `TESIS_FINAL_PROVISIONAL_GOMEZ_PANTALEON.docx` y `TESIS.md` (17 ediciones) | Re-ejecutar `build_informe_final_v2.py` tras completar `asesor_nombre` | Media | `[x] Completado (V2 base)` |
| `P17` | Completar Fases 4–5 del Informe Final | Encuesta SUS real (`[Z]`, `[X]`, `[Y]`), `4.5.5`, `4.5.6`, Caps. 5–7, `Anexo G` | Redactar y auditar en `projects/provisional/TESIS_FINAL_PROVISIONAL_GOMEZ_PANTALEON.docx` | Futura | `[ ] Fase posterior` |

---

## Bloque A — Trámites Obligatorios Previos al Envío

- [ ] **`P01` — Código oficial SELGESTIUN (`[CÓDIGO PROVISIONAL]` → ej. `ISV26XXX`)**
  - **Situación actual:** Se utiliza el marcador `[CÓDIGO PROVISIONAL]` en solicitudes y la carpeta `projects/provisional/` (`code: "PROVISIONAL"`).
  - **Al recibir el código definitivo en SELGESTIUN:**
    1. Actualizar `"codigo_proyecto_solicitud"` en `projects/provisional/datos_personales.local.json`.
    2. Actualizar `"id"`, `"code"` y `"documents"` en `projects/provisional/project.json`.
    3. Renombrar `projects/provisional/` → `projects/<CODIGO>/` y `/Users/jhan/Documents/TESIS/ARCHIVOS_A_ENVIAR/provisional/` → `/Users/jhan/Documents/TESIS/ARCHIVOS_A_ENVIAR/<CODIGO>/`.
    4. Renombrar los documentos generados sustituyendo `_PROVISIONAL` por `_<CODIGO>` (incluyendo `TESIS_FINAL_PROVISIONAL_GOMEZ_PANTALEON.docx` → `TESIS_FINAL_<CODIGO>_GOMEZ_PANTALEON.docx`), y actualizar `README.md`, `agents.md` y las rutas de salida en los scripts generadores.

- [ ] **`P02` — Nombre del docente asesor**
  - **Situación actual:** En blanco en la tabla de `CONSTANCIA_ACEPTACION_ASESOR_PROVISIONAL.docx` y `[Por asignar]` en la sección `1.3. Asesor` y pie de firma de `PROYECTO_DE_INVESTIGACION_PROVISIONAL.docx`.
  - **Dónde actualizar:** Campo `"asesor_nombre"` en `projects/provisional/datos_personales.local.json` y `"advisor"` en `projects/provisional/project.json`.

- [ ] **`P03` — Número oficial de constancia del asesor**
  - **Situación actual:** Encabezado `NÚMERO DE CONSTANCIA: ` sin código correlativo (en 2024 siguió el formato `InicialesAsesor-Año-Número`).
  - **Dónde actualizar:** Campo `"numero_constancia"` en `projects/provisional/datos_personales.local.json`.

- [ ] **`P04` — Rúbrica escaneada, firma del docente asesor y nueva resolución de jurado**
  - **Dónde insertar:** Celda `Rúbrica escaneada` en `CONSTANCIA_ACEPTACION_ASESOR_*.docx`, bloque de firma `Asesor` al final de la Bibliografía de `PROYECTO_DE_INVESTIGACION_*.docx`, sección `APROBACIÓN DEL JURADO` (`P7`: nueva resolución decanal V2 y nombres de Presidente, Secretario y Vocal) en `TESIS_FINAL_PROVISIONAL_GOMEZ_PANTALEON.docx` / `TESIS.md`, y recuadro `Asesor` en el PDF del `Formato N.° 1`.

- [ ] **`P05` — Firmas de ambos bachilleres**
  - **Dónde insertar:** En ambas solicitudes (`SOLICITUD_ASIGNACION_JURADO_GOMEZ_PADILLA.docx` y `SOLICITUD_ASIGNACION_JURADO_PANTALEON_SIRLOPU.docx`), al final de la Bibliografía en `PROYECTO_DE_INVESTIGACION_*.docx` y en el PDF del `Formato N.° 1`.

- [ ] **`P06` — Confirmar si existe "Solicitud de asignación de tutor/asesor"**
  - **Hallazgo:** Entre las plantillas descargadas (`~/Downloads/` y `ARCHIVOS_A_ENVIAR/plantillas_originales/`) únicamente existen 3 formatos (Constancia de aceptación como asesor, Solicitud de asignación de jurado y Esquema de proyecto). En el expediente 2024 (`ISV24025`) ni en los videos tutoriales del VRI sobre SELGESTIUN figura una solicitud separada de tutor.
  - **Acción:** Confirmar en ventanilla / secretaría de Unidad de Investigación FICSA si basta con la `Constancia de aceptación como asesor` o si exigen un oficio adicional; en ese último caso, guardar la plantilla en `projects/provisional/plantillas/`.

---

## Bloque B — Verificaciones de Consistencia y Decisiones Editoriales

- [ ] **`P07` — Nombre del Director actual de la Unidad de Investigación FICSA**
  - **Situación actual:** Las solicitudes están dirigidas genéricamente al cargo (`DIRECTOR DE LA UNIDAD DE INVESTIGACIÓN`), siguiendo el mismo criterio usado en la solicitud de anulación del 02/12/2026.
  - **Dónde actualizar (opcional):** Si se confirma el nombre oficial vigente del director, rellenar `"director_ui_nombre"` en `projects/provisional/datos_personales.local.json`.

- [ ] **`P08` — Verificación de DNI y código universitario del coautor (Anthony Guillermo Pantaleón Sirlopú)**
  - **Hallazgos en documentos 2024 (`ISV24025`):**
    1. En los archivos históricos figura con tildes (`Pantaleón Sirlopú`) en las solicitudes y sin tildes (`PANTALEON SIRLOPU`) en la constancia de asesor y archivo de DNI PDF: confirmar grafía exacta en su DNI físico (y ajustar `"nombre_completo"` en `datos_personales.local.json` si hiciera falta).
    2. Se detectó una discrepancia de prefijo de 2 dígitos (`20...` en el Formato 1 de 2024 frente al código sin ese prefijo en la constancia de 160 créditos y solicitud de anulación): confirmar cuál es el código oficial vigente en su constancia de matrícula o bachiller dentro de `datos_personales.local.json`.

- [ ] **`P09` — Decisión sobre `1.6. Lugar` en el anteproyecto**
  - **Situación actual:** Se mantiene anonimizado como `"Universidad privada de la región Lambayeque (área de operaciones de TI)"`, alineado con el título y con la reserva institucional.
  - **Acción:** Confirmar con el asesor si conviene conservar la redacción anonimizada o indicar el nombre institucional expreso como en 2024; actualizar `"lugar_proyecto"` en `datos_personales.local.json`.

- [ ] **`P10` — Actualización de fechas exactas si cambia el día de presentación**
  - **Dónde actualizar:** Campos `"fecha_texto"`, `"fecha_corta"`, `"fecha_inicio"` y `"fecha_termino"` en `projects/provisional/datos_personales.local.json`. Si cambia el mes de inicio, actualizar también las etiquetas de cabecera `month_labels` y nota fuente de `tabla_2` y `tabla_a4` en `projects/provisional/scripts/build_tramites_y_anteproyecto.py`.

- [ ] **`P11` — Evaluar si se requiere también una Solicitud de Jurado Conjunta (2 autores en 1 documento)**
  - **Situación actual:** Se generaron **2 solicitudes individuales** (`SOLICITUD_ASIGNACION_JURADO_GOMEZ_PADILLA` y `SOLICITUD_ASIGNACION_JURADO_PANTALEON_SIRLOPU`), ambas ya presentes en `archivos_a_enviar/` en `.docx` y `.pdf`.
  - **Nota:** En 2024 (`ISV24025`) se presentó 1 archivo conjunto con ambos autores. Confirmar si la UI FICSA prefiere las 2 cartas separadas o 1 carta conjunta.

- [x] **`P12` — Apellido `Gomez` sin tilde**
  - **Estado:** Verificado en código, `project.json`, `FORMATO_01_SELGESTIUN.md`, constancia, solicitud de Jhan y anteproyecto. Recordar mantener exactamente **`Gomez`** (sin tilde) al completar formularios web en SELGESTIUN.

---

## Bloque C — Requisitos Externos por Adjuntar antes de Enviar

- [ ] **`P13` — Comprobantes de pago Págalo.pe (código de tasa `0164 - FICSA - PRESENTACIÓN PROYECTO TESIS`)**
  - Guardar los comprobantes de ambos bachilleres en `/Users/jhan/Documents/TESIS/ARCHIVOS_A_ENVIAR/provisional/`.
- [ ] **`P14` — Copias o fotografías del Diploma / Constancia de Grado de Bachiller (ambos autores)**
  - Guardar en `/Users/jhan/Documents/TESIS/ARCHIVOS_A_ENVIAR/provisional/`.
- [ ] **`P15` — PDF del `Formato N.° 1` descargado de SELGESTIUN**
  - Completar el registro en SELGESTIUN utilizando los textos preparados en [FORMATO_01_SELGESTIUN.md](FORMATO_01_SELGESTIUN.md), descargar el PDF generado por la plataforma y recabar las firmas de ambos bachilleres, asesor y `V.° B.° Dirección de Escuela`.

---

## Bloque D — Sincronización con el Informe Final de Tesis V2

- [x] **`P16` — Alinear portada, capítulos introductorios, operacionalización y trazabilidad OE1–OE5 del Informe Final V2**
  - Generados `projects/provisional/TESIS_FINAL_PROVISIONAL_GOMEZ_PANTALEON.docx`, `projects/provisional/TESIS.md` y las 12 figuras oficiales en `projects/provisional/figures/` mediante `projects/provisional/scripts/build_informe_final_v2.py` (17 correcciones quirúrgicas verificadas). Cuando se asigne `"asesor_nombre"` en `datos_personales.local.json`, re-ejecutar dicho script para reflejarlo automáticamente en el informe final.
- [ ] **`P17` — Completar Fases 4–5 del Informe Final de Tesis**
  - Ejecutar e incorporar los resultados reales de la encuesta SUS (`n = 15` a `30`, reemplazando `[Z]`, `[X]` e `[Y]` en Resumen/Abstract), redactar `4.5.5`, `4.5.6`, Capítulos 5–7 y completar `APROBACIÓN DEL JURADO`, `DEDICATORIA`, `AGRADECIMIENTOS` y `Anexo G` antes de presentar el informe final.

---

## Comandos Exactos de Regeneración, Exportación PDF y Auditoría

Ejecutar siempre desde la raíz del repositorio usando `.venv/bin/python`:

```bash
# 1. Regenerar los 4 DOCX y el espejo Markdown del anteproyecto
python3 -m py_compile projects/provisional/scripts/build_tramites_y_anteproyecto.py
.venv/bin/python projects/provisional/scripts/build_tramites_y_anteproyecto.py

# 1b. Regenerar el Informe Final V2 completo (.docx, TESIS.md y 12 figuras)
python3 -m py_compile projects/provisional/scripts/build_informe_final_v2.py
.venv/bin/python projects/provisional/scripts/build_informe_final_v2.py

# 2. Exportar los 4 DOCX a PDF usando Microsoft Word (macOS)
osascript <<'APPLESCRIPT'
set outDir to POSIX path of (POSIX file "/Users/jhan/Documents/TESIS/V2/codigo_para_creacion_de_tesis_documento_sipangpt/projects/provisional/archivos_a_enviar/")
set fileNames to {"CONSTANCIA_ACEPTACION_ASESOR_PROVISIONAL", "SOLICITUD_ASIGNACION_JURADO_GOMEZ_PADILLA", "SOLICITUD_ASIGNACION_JURADO_PANTALEON_SIRLOPU", "PROYECTO_DE_INVESTIGACION_PROVISIONAL"}
repeat with fn in fileNames
    set fnStr to (fn as text)
    set inAlias to (POSIX file (outDir & fnStr & ".docx")) as alias
    set pdfPath to outDir & fnStr & ".pdf"
    tell application "Microsoft Word"
        activate
        open inAlias
        save as active document file name pdfPath file format format PDF
        close active document saving no
    end tell
end repeat
tell application "Microsoft Word" to quit saving no
APPLESCRIPT

# 3. Sincronizar los 8 archivos (.docx + .pdf) a la carpeta externa de envío
cp -p projects/provisional/archivos_a_enviar/*.docx projects/provisional/archivos_a_enviar/*.pdf \
   /Users/jhan/Documents/TESIS/ARCHIVOS_A_ENVIAR/provisional/

# 4. Auditar estilo APA 7 e hipervínculos nativos OpenXML
.venv/bin/python manage.py list
.venv/bin/python manage.py audit --project provisional
.venv/bin/python manage.py hyperlinks --project provisional --verify-only
```
