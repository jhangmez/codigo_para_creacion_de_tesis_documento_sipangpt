# Código para Creación y Gestión Automatizada del Documento de Tesis (SipánGPT)

<p align="center">
  <img src="https://img.shields.io/badge/Python-3.10%2B-blue.svg" alt="Python 3.10+">
  <img src="https://img.shields.io/badge/Formato-OpenXML%20%2F%20Word%20(.docx)-2b579a.svg" alt="Word docx">
  <img src="https://img.shields.io/badge/Compatibilidad-macOS%20%7C%20Windows-brightgreen.svg" alt="macOS & Windows">
  <img src="https://img.shields.io/badge/Norma-APA%207ma%20Edici%C3%B3n-orange.svg" alt="APA 7">
  <img src="https://img.shields.io/badge/Instituci%C3%B3n-UNPRG-darkred.svg" alt="UNPRG">
</p>

Repositorio oficial de ingeniería documental, automatización y sincronización de contenidos para la elaboración del informe final de tesis de titulación profesional en **Ingeniería de Sistemas** de la **Universidad Nacional Pedro Ruiz Gallo (UNPRG)**, desarrollado en el marco del proyecto de investigación asistencial para una universidad privada en la región Lambayeque:

> **«Chatbot basado en Transformers como asistente en las operaciones de TI en una universidad privada en la región Lambayeque»**

---

## 📋 Descripción del Proyecto

Este repositorio aloja la infraestructura computacional en Python y OpenXML diseñada para estructurar, auditar, sincronizar y editar de manera quirúrgica el documento de tesis en formato Microsoft Word (`.docx`) y Markdown (`TESIS.md`). 

El sistema resuelve las limitaciones de edición remota en Word Online y provee una arquitectura de sincronización bidireccional (*Dual Mirror*) compatible de forma nativa tanto con **macOS** como con **Windows**.

---

## 🏛️ Características Principales

1. **Protocolo Espejo Dual (*Dual Mirror*):**
   - Mantiene una paridad absoluta del 100% entre el documento binario Word ([TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx](TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx)) y el archivo Markdown legible por máquina ([TESIS.md](TESIS.md)).
2. **Sincronización Multiplataforma con OneDrive:**
   - **macOS:** Integración con la API Apple File Provider (`~/Library/CloudStorage/OneDrive-Personal/...`) y validación de estado mediante `fileproviderctl`.
   - **Windows:** Detección automática de rutas sincronizadas vía `%OneDrive%`, `%OneDriveConsumer%` y Registro de Windows.
3. **Paginación Dinámica y Partición de Secciones OpenXML:**
   - Partición formal en secciones independientes: preliminares con pie vacío (sin foliación visible en portada) y cuerpo capitular desvinculado (`is_linked_to_previous = False`) con campo dinámico nativo `PAGE` reiniciando en página 1 desde la Introducción.
4. **Tabla de Contenidos (TOC) e Índices Dinámicos Automatizados:**
   - Contenedor Structured Document Tag (`<w:sdt>`) con instrucción de campo `TOC \o "1-3" \h \z \u` y tabulación derecha con puntos guía fijada a 15,0 cm (`8504 dxa`), erradicando desbordes de línea en títulos largos.
   - Índice de Figuras (`11` entradas con campos dinámicos `PAGEREF _RefFig1..11`) e Índice de Tablas (`14` entradas con campos `PAGEREF _RefTab1..14`) vinculados a títulos APA 7 en dos líneas sin nivel de esquema (`outlineLvl`).
5. **Auditoría Estricta de Normas Académicas y Estilo en Español:**
   - **0 comas de Oxford:** Erradicación del vicio anglosajón de coma previa a conjunción copulativa (`", y"` / `", e"`).
   - **0 guiones largos o em-dashes (`—`):** Normalización a paréntesis o comas explicativas para evitar inconsistencias tipográficas.
   - **0 citas numéricas entre corchetes:** Adhesión estricta al sistema autor-año de las normas APA 7ma edición.
   - **0 negritas inline en prosa corrida y 0 residuos LaTeX (`$`):** Cumplimiento de la sección 6.22 de APA 7 en todos los párrafos narrativos, limpieza de sintaxis `$...$` en el `.docx` y coma decimal española uniforme en texto, tablas y gráficos.
6. **Gestión Dinámica de Referencias:**
   - Compilación y ordenamiento alfabético automatizado (con normalización Unicode de tildes y política de solo-inserción) de **113 fuentes bibliográficas** consolidadas en el Capítulo 8 (antecedentes nacionales e internacionales, bases teóricas de Transformers/RAG/*LLM-as-a-Judge*/SUS/Jev/ShareGPT/ChatML/Apple MLX/Pydantic v2/NextAuth v5/Vercel AI Gateway, infraestructura real Docker/GHCR/Cloudflare/OVHcloud, literatura Open Access 2024–2026 de calidad de servicio/satisfacción, encuesta `Gu et al. (2026)`, fundamentos STAIR `Kumar et al. (2026)`/`Majri (2026)` y marcos metodológicos CRISP-ML(Q)/CRISP-ML(QS)/Kanban), aplicando sangría francesa de 1,27 cm (0,5 pulg.) e interlineado 1.5.
7. **Pipeline Programático de Figuras 300 DPI y Tablas APA 7:**
   - Generación automatizada de **11 figuras a 300 DPI** (`figures/figura_1..11`) a partir de arquitectura del sistema, telemetría real de entrenamiento (`trainer_state.json`), capturas UI limpias y anonimizadas desde origen (`--only-ui`, sin parches) y resultados auditados del benchmark (`tanda_4` y `tanda_1`), junto con **14 tablas APA 7** calibradas al ancho útil de 15,0 cm.

---

## 📂 Estructura del Repositorio

```text
codigo_para_creacion_de_tesis_documento_sipangpt/
├── .gitattributes             # Normalización de saltos de línea LF y declaración binaria de .docx
├── .gitignore                # Reglas estrictas de exclusión (secretos, temporales de Word, SO)
├── README.md                 # Documentación técnica principal del repositorio
├── requirements.txt          # Dependencias base de Python (python-docx, lxml)
├── agents.md                 # Guía de operación, lecciones aprendidas y bitácora técnica para agentes IA
├── TESIS.md                  # Versión completa del documento de tesis en formato Markdown
├── TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx # Documento oficial de tesis en formato Word
├── figures/                  # Figuras oficiales a 300 DPI generadas programáticamente (Figuras 1–11)
│   ├── figura_1_flujo_sistema.png
│   ├── figura_2_curvas_perdida_lora.png
│   ├── figura_3_gradiente_y_lr_lora.png
│   ├── figura_4_arquitectura_4_capas.png
│   ├── figura_5_ui_chat_citas.png
│   ├── figura_6_ui_admin_ingesta.png
│   ├── figura_7_ui_politicas_rag.png
│   ├── figura_8_exactitud_comparada_t4.png
│   ├── figura_9_latencia_boxplots_t4.png
│   ├── figura_10_jev_exactitud.png
│   └── figura_11_jev_calidad_tecnica.png
└── scripts/                  # Scripts de automatización, generación gráfica y auditoría multiplataforma
    ├── __init__.py
    ├── platform_utils.py     # Detección de rutas OneDrive, backup y guardado dual (macOS/Windows)
    ├── audit_style_grammar.py# Validador regex de directivas académicas (0 comas Oxford, 0 em-dashes, 0 [1])
    ├── fix_toc_bookmarks.py  # Reparación de marcadores OpenXML del TOC
    ├── update_sdt_cached_pages.py # Sincronización de entradas en caché del campo TOC
    ├── apply_page_numbering.py # Inyección de foliación automática OpenXML en pie derecho
    ├── anonymize_institution.py # Anonimización institucional y neutralización regional SipánGPT
    ├── apply_audit_revisions.py # Consolidación de referencias reales APA 7, reordenamiento y Anexo H
    ├── apply_obs_b_c.py      # Correcciones de observaciones iniciales de estructura y citas
    ├── apply_puntos_3_4.py   # Corrección de Ramírez, pleonasmo y siglas en mayúsculas (LLMs, human-AI)
    ├── apply_hipotesis_muestra.py # Reincorporación de hipótesis en Capítulo 1 y precisión muestral en Resumen
    ├── apply_hito17_fixes.py # Concisión de Resumen/Abstract, eliminación de página en blanco y Neumann (2025)
    ├── apply_bases_teoricas.py # Ensamblaje inicial de bases teóricas (2.2)
    ├── apply_cap2_completo.py# Redacción de las 19 subsecciones de 2.2, 2.3, tabla APA 7 y 28 referencias
    ├── apply_infra_cap2.py   # Actualización a Docker multietapa, GitHub Actions/GHCR, Cloudflare y VPS OVHcloud
    ├── apply_pulido_cap2.py  # Ajuste de anchos de columna, renumeración a Tabla 1 e Índice de tablas
    ├── apply_reemplazo_refs_oa.py # Reemplazo de citas antiguas/cerradas por artículos Open Access (2024–2026)
    ├── fix_semver_docx.py    # Corrección tipográfica de comodines de versión semántica (v*.*.*) en 2.2.4.7
    ├── apply_2248_metodologia.py # Incorporación de 2.2.4.8 (CRISP-DM / CRISP-ML(Q) y Kanban) y 5 refs OA
    ├── apply_cap2_huecos_y_455.py # Cierre de 3 huecos (SUS, Jev, ShareGPT), 3 micro-refuerzos y renombre 4.5.5
    ├── generate_figura1_flujo.py # Generación de Figura 1 (300 DPI) del flujo de trabajo en Cap. 3
    ├── apply_cap3_metodologia.py # Redacción completa de Cap. 3 (3.1–3.6.5), Figura 1, Tablas 2–5 y 5 refs
    ├── apply_obs_fase2.py    # Subsanación Fase 2 ($X$/$Y$, pág. 11 vacía, PAGEREF, Tabla 1 y Tablas 2–3)
    ├── generate_cap4_figures.py # Generación 300 DPI de Figuras 2–11 (--only-benchmark y --only-ui limpio sin parches)
    ├── apply_cap4_bloque_tecnico.py # Bloque técnico Cap. 4 (4.1–4.5.3), Tablas 6–14, Figuras 2–11 y --dry-run
    ├── apply_obs_fase3.py    # Subsanación Fase 3-A (título Figura 9, cita Anaya y Tablas 7, 11 y 12)
    ├── apply_obs_fase3_b.py  # Subsanación Fase 3-B (Jev Tanda 1 en 4.5.3, maxDuration en 4.4.3 e integración Gu et al.)
    ├── apply_obs_fase3_c.py  # Subsanación Fase 3-C (depuración de 4 tandas en 4.5.2/Tabla 12 y retiro de negritas Cap. 3–4)
    ├── apply_obs_fase3_d.py  # Subsanación Fase 3-D (Fig. 8–11 con coma decimal, STAIR/Fawcett, pareada y Artículo 101253)
    ├── update_ui_screenshots.py # Re-incrustación de Figuras 5–7 limpias de origen en el .docx
    ├── apply_obs_criticas_v2.py # Alineación pgvector/JSONB, Apple MLX, perplejidad, ChatML/Pydantic/NextAuth/Gateway (+5 refs)
    ├── update_resumen_benchmark.py # Sincronización de métricas oficiales tanda_10 (gpt-6.2-astra) en Resumen/Abstract
    └── evidence_tools/       # Utilidades de procesamiento de evidencia científica bibliográfica
        ├── __init__.py
        ├── scan_topics.py
        ├── extract_approved_evidence.py
        └── dump_all_evidence.py
```

---

## 🚀 Guía de Instalación y Uso

### Prerrequisitos
- **Python 3.10** o superior instalado en el sistema.
- Cliente de **Microsoft OneDrive** configurado (opcional si solo se desea editar en local).
- `requirements.txt` instala las dependencias base de manipulación documental (`python-docx` y `lxml`). Si deseas regenerar las figuras a 300 DPI (`scripts/generate_figura1_flujo.py` y `scripts/generate_cap4_figures.py --only-benchmark`), asegúrate de contar además con `matplotlib`, `numpy`, `openpyxl` y `Pillow`.

---

### En Windows (PowerShell)

```powershell
# 1. Clonar el repositorio
git clone https://github.com/jhangmez/codigo_para_creacion_de_tesis_documento_sipangpt.git
cd codigo_para_creacion_de_tesis_documento_sipangpt

# 2. Crear y activar entorno virtual
python -m venv .venv
.\.venv\Scripts\Activate.ps1

# 3. Instalar dependencias base
pip install -r requirements.txt

# 4. Ejecutar auditoría de estilo y validación preflight de Cap. 4
python scripts\audit_style_grammar.py
python scripts\apply_cap4_bloque_tecnico.py --dry-run

# 5. Regenerar gráficos comparativos del benchmark (opcional, requiere matplotlib/openpyxl)
python scripts\generate_cap4_figures.py --only-benchmark
```

> ⚠️ **Importante en Windows:** Antes de ejecutar cualquier script que modifique el archivo `.docx`, asegúrese de **cerrar Microsoft Word de escritorio** y **cerrar la pestaña de Word Online en el navegador** para evitar errores de bloqueo de archivo (`[WinError 32] Sharing violation`).

---

### En macOS (Zsh / Terminal)

```bash
# 1. Clonar el repositorio
git clone https://github.com/jhangmez/codigo_para_creacion_de_tesis_documento_sipangpt.git
cd codigo_para_creacion_de_tesis_documento_sipangpt

# 2. Crear y activar entorno virtual
python3 -m venv .venv
source .venv/bin/activate

# 3. Instalar dependencias base
pip install -r requirements.txt

# 4. Ejecutar auditoría de estilo y validación preflight de Cap. 4
python3 scripts/audit_style_grammar.py
python3 scripts/apply_cap4_bloque_tecnico.py --dry-run

# 5. Regenerar gráficos comparativos del benchmark (opcional, requiere matplotlib/openpyxl)
python3 scripts/generate_cap4_figures.py --only-benchmark
```

> 📌 **Actualización de campos en Word:** Tras cualquier edición automatizada al `.docx`, abre el archivo en Microsoft Word de escritorio, presiona `Ctrl + E` (`Cmd + E` en macOS) seguido de `F9` y elige **Actualizar toda la tabla** en los índices para recalcular los campos `TOC` y `PAGEREF`.

---

## 📊 Estado Actual de Avance del Documento

| Sección de la Tesis | Estado | Contenido Incorporado |
| :--- | :---: | :--- |
| **Páginas Preliminares** | ✅ Completo (`tanda_10`) | Portada institucional UNPRG, Aprobación, Dedicatoria, Agradecimientos, **Resumen (`371` palabras)** y **Abstract (`340` palabras)** actualizados con las métricas oficiales de **`tanda_10`** (juez ciego *cross-provider* `gpt-6.2-astra` en Azure OpenAI y motor Sipán-STAIR optimizado con `gemini-4-hydrogen` + `Float32Array KNN + BM25 + RRF` + expansión de vecinos: `77,00%` vs. `2,00%`, `90,0%` útiles, alucinaciones `96,0% → 8,0%`, latencia `12,46 s` vs. `11,28 s`), Índice General automático (`TOC`), Índice de Figuras (`11` campos `PAGEREF _RefFig1..11`) e Índice de Tablas (`14` campos `PAGEREF _RefTab1..14`). |
| **Capítulo 1: Introducción** | ✅ Completo | 1.1 Síntesis de la situación problemática, 1.2 Formulación del problema, 1.3 Hipótesis de la investigación (general y específicas contrastables), 1.4 Objetivos (general y 5 específicos), 1.5 Justificación cuatridimensional (teórica, práctica, social ODS y ambiental Green AI) y 1.6 Estructura del informe (armonizada a 7 capítulos). |
| **Capítulo 2: Antecedentes (2.1)** | ✅ Completo | 25 estudios empíricos cuantitativos categorizados formalmente en 10 Nacionales y 15 Internacionales, con métricas inferenciales/descriptivas y párrafo de cierre de brecha científica. |
| **Capítulo 2: Bases Teóricas y Variables (2.2 y 2.3)** | ✅ Completo | Redacción íntegra de las Bases Teóricas (2.2): cierre de 3 huecos (SUS, Jev, ShareGPT), perplejidad `PPL = exp(L)` y `ChatML` (`2.2.2.5`), `Apple MLX` (`2.2.3.1`), `AdamW 8 bits` y *Cut Cross-Entropy* (`2.2.3.3`), `NextAuth v5` y `Vercel AI Gateway` (`2.2.4.3`), integración de `Gu et al. (2026)` en `2.2.2.2`, literatura Open Access 2024–2026, infraestructura real Docker/GHCR/OVHcloud/Cloudflare/Edge M4, CRISP-ML(Q)/CRISP-ML(QS) y Kanban en `2.2.4.8`, Operacionalización de Variables (`2.3`) y `Tabla 1` unificada en formato APA 7 de dos líneas. |
| **Capítulo 3: Metodología** | ✅ Completo | Redacción integral (`3.1`–`3.6.5`): enfoque cuantitativo con diseño cuasi-experimental de contrastación experimental pareada (`N = 50`), alineación técnica `pgvector`/JSONB (similitud de coseno exacta sobre `≤ 60` candidatos ToC con `0%` pérdida ANN y `0,21 s` de mediana, dejando `pgvector` habilitado para HNSW) en `Tabla 2`, `3.3`, **Figura 1** (300 DPI) y `3.6.4`, ciclos CRISP-ML(Q)/CRISP-ML(QS), Kanban con límites WIP, muestra de 13 manuales y 400 diálogos ShareGPT, `Apple MLX`, `NextAuth v5`, `Pydantic v2`, `Vercel AI Gateway`, aspectos éticos y **Tablas 2–5** en formato APA 7. |
| **Capítulo 4: Resultados** | 🟡 En progreso (`4.1`–`4.5.3` completo; migración `tanda_10` en curso) | Bloque técnico (`4.1`–`4.5.3`) redactado, sin negritas inline en prosa y auditado: ingesta multimodal de 13 manuales (360 págs.), LoRA Gemma-4 con `Apple MLX` en Mac Mini M4 (`13,99 GB` pico, `~25 W` SoC / `~29,5 Wh` chip), arquitectura `Sipán-STAIR` (`Kumar et al., 2026`; `Majri, 2026`), plataforma Next.js 16 + Docker/VPS OVHcloud + Cloudflare Tunnel, capturas UI limpias anonimizadas de origen (**Figuras 5–7** con `Gemini 3.8 Flash` y `base de datos vectorial PostgreSQL`) y selección dinámica de modelo (`4.4.4`), trazabilidad histórica inicial (`maxOutputTokens` `600` → `2048`), validación auxiliar Jev (Tanda 1), **Tablas 6–14** APA 7 y **Figuras 2–11** a 300 DPI con coma decimal española. **Nota de transición:** el cuerpo de `4.1`–`4.5.3` (y sus referencias cruzadas en Cap. 1–3) conserva aún las métricas históricas de `tanda_4` (`99,00%` vs. `5,00%`, `0,0%` alucinaciones, `45,00 s` vs. `13,64 s`), pendientes de migrar a `tanda_10` en las siguientes intervenciones junto con `4.5.4` (Escala SUS con usuarios finales) y `4.5.5` (Contrastación de hipótesis). |
| **Capítulo 5: Discusión** | ⏳ Borrador | Estructura lista para contrastación una vez completados 4.5.4 y 4.5.5. |
| **Capítulo 6: Conclusiones** | ⏳ Borrador | Estructura lista para síntesis de objetivos e hipótesis. |
| **Capítulo 7: Recomendaciones** | ⏳ Borrador | Estructura lista para directivas de trabajo futuro. |
| **Capítulo 8: Referencias** | ✅ Actualizado | **113 fuentes bibliográficas** rigurosamente formateadas en APA 7ma edición con sangría francesa y orden alfabético estricto (incluyendo `Artículo 101253` en `Gu et al., 2026`, `Auth.js`, `Hannun et al.`, `Kim`, `Pydantic Services Inc.`, `Vercel (2026)` y fuentes para Cap. 2 completo, Cap. 3 y Cap. 4). |
| **Anexos** | ✅ Actualizado | Estructura definida de Anexos A a G e incorporación transcrita y depurada del Anexo H (Guía de entrevista diagnóstica aplicada al personal de operaciones de TI). |

---

## 🔒 Seguridad y Manejo de Secretos

- El repositorio cuenta con una política de exclusión estricta en [.gitignore](.gitignore) que bloquea cualquier archivo `.env`, llaves privadas (`*.pem`, `*.key`), tokens de autenticación y credenciales JSON.
- Todo desarrollo posterior que requiera credenciales externas deberá documentarse mediante un archivo de plantilla `.env.example` con valores ficticios.

---

## 📖 Guía para Agentes de Inteligencia Artificial

Para instrucciones detalladas sobre arquitectura de código, OpenXML twips, directivas de redacción académica y lecciones aprendidas, consulte el archivo [agents.md](agents.md).
