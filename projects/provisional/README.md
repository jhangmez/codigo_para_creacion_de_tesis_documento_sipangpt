# Proyecto de Tesis V2 — Código Provisional (`provisional`)

> **Estado:** `in_progress` (código y carpeta provisionales con anteproyecto listo y documento principal de informe final V2 alineado)  
> **Código Unidad de Investigación:** `PROVISIONAL` *(se renombrará al código oficial cuando sea asignado por FICSA-UNPRG, p. ej. `ISV26XXX`)*  
> **Institución:** Universidad Nacional Pedro Ruiz Gallo (UNPRG) — FICSA — Ingeniería de Sistemas  
> **Tipo actual:** `informe_final` *(incluye también el `anteproyecto/` completo y documentos de trámite)*

---

## Propósito

Este directorio aloja de manera completamente aislada el **nuevo proyecto de tesis (V2)** con identificador **provisional** (`provisional`), iniciado desde cero tras el cierre administrativo del proyecto anterior (`projects/ISV24025/`). Una vez que la Unidad de Investigación FICSA-UNPRG asigne el código oficial definitivo del nuevo proyecto, esta carpeta e identificador podrán renombrarse al código correspondiente.

La estructura está preparada para elaborar primero el **Proyecto de Investigación (Anteproyecto)** conforme a los formatos de la Unidad de Investigación de FICSA-UNPRG (ver [ESTRUCTURA_ANTEPROYECTO_UNPRG.md](ESTRUCTURA_ANTEPROYECTO_UNPRG.md)) y, posteriormente, evolucionar hacia el informe final de tesis utilizando la capa compartida en `core/`. Todo valor pendiente o provisional antes del envío se mantiene rastreado en [docs/PENDIENTES_ACTUALIZACION.md](docs/PENDIENTES_ACTUALIZACION.md).

---

## Estructura del Proyecto

```text
projects/provisional/
├── project.json                      # Metadatos, rutas y configuración APA 7 (código PROVISIONAL)
├── README.md                         # Documentación del proyecto V2
├── ESTRUCTURA_ANTEPROYECTO_UNPRG.md  # Plantilla reglamentaria del anteproyecto FICSA-UNPRG
├── TESIS.md                          # Espejo Markdown del Informe Final V2 alineado a OE1–OE5
├── TESIS_FINAL_PROVISIONAL_GOMEZ_PANTALEON.docx
├── datos_personales.example.json     # Plantilla pública sin PII para trámites
├── plantillas/                       # Plantillas oficiales UNPRG (.docx)
├── anteproyecto/                     # Salida del anteproyecto (.docx y espejo .md)
├── archivos_a_enviar/                # Documentos finales (.docx y .pdf) listos para trámite (gitignored)
├── docs/                             # Textos Formato N.° 1 y registro PENDIENTES_ACTUALIZACION.md
├── figures/                          # 12 figuras oficiales a 300 DPI del Informe Final V2
└── scripts/                          # build_tramites_y_anteproyecto.py y build_informe_final_v2.py
```

---

## Operación mediante `manage.py` (desde la raíz del repositorio)

```bash
# Verificar registro y estado del proyecto
python3 manage.py list

# Auditar estilo y normas APA 7
python3 manage.py audit --project provisional

# Verificar o convertir hipervínculos OpenXML nativos
python3 manage.py hyperlinks --project provisional --verify-only

# Regenerar constancia, solicitudes y anteproyecto (requiere datos_personales.local.json)
python3 projects/provisional/scripts/build_tramites_y_anteproyecto.py

# Regenerar Informe Final V2 (.docx, TESIS.md y 12 figuras) desde el respaldo legacy
python3 projects/provisional/scripts/build_informe_final_v2.py
```

### Documentos Generados para Trámite (`archivos_a_enviar/` y `/Users/jhan/Documents/TESIS/ARCHIVOS_A_ENVIAR/provisional/`)
1. `CONSTANCIA_ACEPTACION_ASESOR_PROVISIONAL.docx` / `.pdf`
2. `SOLICITUD_ASIGNACION_JURADO_GOMEZ_PADILLA.docx` / `.pdf`
3. `SOLICITUD_ASIGNACION_JURADO_PANTALEON_SIRLOPU.docx` / `.pdf`
4. `PROYECTO_DE_INVESTIGACION_PROVISIONAL.docx` / `.pdf` (además del espejo `anteproyecto/PROYECTO_DE_INVESTIGACION_PROVISIONAL.md`)

> 📌 **Antes de enviar en SELGESTIUN:** revise [docs/PENDIENTES_ACTUALIZACION.md](docs/PENDIENTES_ACTUALIZACION.md) y [docs/FORMATO_01_SELGESTIUN.md](docs/FORMATO_01_SELGESTIUN.md).

---

## Activos del Proyecto Legacy Reutilizables como Insumo Selectivo

Aunque el planteamiento V2 parte desde cero con un enfoque y título renovados, pueden consultarse de manera selectiva y sin arrastrar sesgos de alcance desde `projects/ISV24025/`:

1. **Infraestructura documental (`core/`):** Constructores de tablas y figuras APA 7 (`core/docx_builder.py`), hipervínculos nativos OpenXML (`core/hyperlinks.py`), auditoría en español (`core/audit.py`) y guardado dual en OneDrive (`core/platform_utils.py`).
2. **Metodología de evaluación técnica y rigor bibliográfico:** Experiencia previa en diseño experimental reproducible, verificación estricta de referencias APA 7 y prevención de fuga de datos.
3. **Flujos de búsqueda de evidencia científica (`core/evidence_scanner.py`):** Herramientas para catalogar papers filtrados por pregunta de investigación.
