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
   - Índice de Figuras (`12` entradas con campos dinámicos `PAGEREF _RefFig1..12`) e Índice de Tablas (`20` entradas del cuerpo con campos `PAGEREF _RefTab1..20`, más `8` tablas APA 7 de anexos `A1`–`F2`).
5. **Auditoría Estricta de Normas Académicas y Estilo en Español:**
   - **0 comas de Oxford:** Erradicación del vicio anglosajón de coma previa a conjunción copulativa (`", y"` / `", e"`).
   - **0 guiones largos o em-dashes (`—`):** Normalización a paréntesis o comas explicativas para evitar inconsistencias tipográficas.
   - **0 citas numéricas entre corchetes:** Adhesión estricta al sistema autor-año de las normas APA 7ma edición.
   - **0 negritas inline en prosa corrida y 0 residuos LaTeX (`$`):** Cumplimiento de la sección 6.22 de APA 7 en todos los párrafos narrativos, limpieza de sintaxis `$...$` en el `.docx`, subíndices reales OpenXML (`κ_lin` / `κ_quad`), signo multiplicador (`×`) y coma decimal española uniforme en texto, tablas y gráficos.
6. **Gestión Dinámica de Referencias:**
   - Compilación y ordenamiento alfabético automatizado (con normalización Unicode de tildes, alineación izquierda y política de solo-inserción) de **116 fuentes bibliográficas** consolidadas en el Capítulo 8 (incluyendo retiro de referencias históricas no citadas `Li et al., 2026`, `TypeSafe AI, 2026` y `Vercel, 2026`, e incorporación de `Feinstein & Cicchetti, 1990` y `Landis & Koch, 1977`, además de `Cormack et al., 2009`, `Robertson & Zaragoza, 2009`, `Microsoft, 2026`, `OpenAI, 2026`, `Gu et al., 2026`, `Kumar et al., 2026`, `Majri, 2026`, infraestructura Docker/GHCR/Cloudflare/OVHcloud y CRISP-ML(Q)/CRISP-ML(QS)/Kanban), aplicando sangría francesa de 1,27 cm (0,5 pulg.) e interlineado 1.5.
7. **Pipeline Programático de Figuras 300 DPI, Tablas APA 7 e Hipervínculos Nativos OpenXML:**
   - Integración de **12 figuras a 300 DPI** en el manuscrito (`figures/figura_1..7`, `figura_8_ablacion_exactitud_3vias.png`, `figura_9_ablacion_latencia_3vias.png`, `figura_10_heldout_exactitud_3vias.png`, `figura_11_heldout_latencia_3vias.png` y `figura_10_evolucion_tandas_5_10.png` como **Figura 12**), incluyendo **Figura 5** actualizada al motor productivo vigente (`gemini-4-hydrogen` `Default`, razonamiento `Bajo` / `thinking_level='low'`) con *placeholder* anonimizado, cubriendo arquitectura del sistema, telemetría LoRA (`trainer_state.json`), capturas UI limpias, ablación *ceteris paribus* de tres vías en *Dev* (`N = 50`) y validación ciega final *Held-Out* (`N = 25`), junto con **28 tablas APA 7** (`20` en el cuerpo + `8` en los Anexos A–F) calibradas al ancho útil fijo de `15,0 cm` (`Tablas B1, C2, D1, F1, F2` recalibradas para evitar quiebres de palabra) y **111 hipervínculos nativos OpenXML** (`<w:hyperlink r:id="...">`, `0` URLs planas) para garantizar redirección íntegra al exportar a PDF.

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
├── figures/                  # Figuras oficiales a 300 DPI (Figuras 1–12 activas en el manuscrito e históricos)
│   ├── figura_1_flujo_sistema.png
│   ├── figura_2_curvas_perdida_lora.png
│   ├── figura_3_gradiente_y_lr_lora.png
│   ├── figura_4_arquitectura_4_capas.png
│   ├── figura_5_ui_chat_citas.png
│   ├── figura_6_ui_admin_ingesta.png
│   ├── figura_7_ui_politicas_rag.png
│   ├── figura_8_ablacion_exactitud_3vias.png
│   ├── figura_9_ablacion_latencia_3vias.png
│   ├── figura_10_heldout_exactitud_3vias.png
│   ├── figura_11_heldout_latencia_3vias.png
│   └── figura_10_evolucion_tandas_5_10.png # Figura 12 (Tandas 5–10)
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
    ├── generate_cap4_figures.py # Generación 300 DPI de Figuras 2–10 (--only-tanda10 y --only-ui limpio sin parches)
    ├── apply_cap4_bloque_tecnico.py # Bloque técnico inicial Cap. 4 (4.1–4.5.3), Tablas 6–14 y utilidades APA 7
    ├── apply_obs_fase3.py    # Subsanación Fase 3-A (título Figura 9, cita Anaya y Tablas 7, 11 y 12)
    ├── apply_obs_fase3_b.py  # Subsanación Fase 3-B (Jev Tanda 1 en 4.5.3, maxDuration en 4.4.3 e integración Gu et al.)
    ├── apply_obs_fase3_c.py  # Subsanación Fase 3-C (depuración de 4 tandas en 4.5.2/Tabla 12 y retiro de negritas Cap. 3–4)
    ├── apply_obs_fase3_d.py  # Subsanación Fase 3-D (Fig. 8–11 con coma decimal, STAIR/Fawcett, pareada y Artículo 101253)
    ├── update_ui_screenshots.py # Re-incrustación de Figuras 5–7 limpias de origen en el .docx
    ├── apply_obs_criticas_v2.py # Alineación pgvector/JSONB, Apple MLX, perplejidad, ChatML/Pydantic/NextAuth/Gateway (+5 refs)
    ├── update_resumen_benchmark.py # Sincronización de métricas oficiales tanda_10 (gpt-6.2-astra) en Resumen/Abstract
    ├── apply_cap2_tanda10.py # Migración Cap. 2 a tanda_10 (KNN+BM25+RRF, vecinos, RAM, Gu et al., limpieza Jev, +2 refs -> 115)
    ├── apply_cap3_tanda10.py # Migración Cap. 3 y Fig. 1 a Rama B tanda_10 y juez gpt-6.2-astra (+2 refs -> 117)
    ├── apply_cap4_tanda10.py # Migración integral Cap. 4 (4.1–4.5.3), Fig. 4/8–10, Tablas 11–14, meta-evaluación y auditoría OCR
    ├── clean_refs_tanda10.py # Depuración de referencias no citadas en Cap. 8 (117 -> 114)
    ├── apply_obs_alucinacion_auditoria.py # Desdoble tasa de fallos vs. alucinación (Asgari et al.) y 11/23 casos en 4.5.3
    ├── apply_obs_3_a_6.py    # Feinstein y Cicchetti (1990) (114 -> 115 refs), cronología 4.5.3, cuotas 68%/32% y Nota Fig. 5
    ├── apply_obs_7_a_9.py    # Compactación Resumen/Abstract a 1 página y limpieza de prosa RAG (4.3.2 y 4.3.4)
    ├── apply_pulido_apa7_final.py # Alineación izquierda en 8. Referencias y retiro de constantes en prosa
    ├── apply_obs_sustentacion.py # 6 ajustes de sustentación (LoRA vs. RAG, SUS/muestra, 4.2.3, 1.1 y Wh en 4.2.1)
    ├── apply_justificacion_paradigmas_2227.py # Justificación de contraste LoRA vs. RAG en 2.2.2.7
    ├── apply_micro_detalles_finales.py # Pulido conceptual 2.2.2.7, razonamiento integrado 4.4.1 y espejo Tabla 5/9
    ├── apply_matiz_sft_452_453.py # Precisiones metodológicas sobre SFT compacto (350 diálogos / unseen domain facts)
    ├── apply_integridad_dataset_hf.py # Integridad data.jsonl/Parquet (0/400 errores) y aislamiento de hf_loader.py
    ├── apply_ablacion_heldout_abc.py # Ablación 3 vías y Held-Out (N = 25) en Resumen, Cap. 2 y Cap. 3 (+ Fig. 1)
    ├── apply_puntos_41_32_43.py # Métricas IR (Tabla 15), meta-evaluación humana + Landis y Koch (1977) (-> 116 refs) y TCO
    ├── apply_puntos_31_42_51.py # Precisión GT sintético vs. verbatim (3.1), pgvector provisionado < 10 MB RAM y alcance FRT
    ├── apply_cierre_cap4_ablacion_heldout.py # Cierre Cap. 4: 4.5.2 (3 vías), nueva 4.5.3 Held-Out, Tablas 14–20 y Figuras 8–12
    ├── apply_pulido_final_cap4.py # Casos #1/#4/#7 en 4.5.2, limpieza 'banco ciego' y tipografía × / subíndices κ
    ├── apply_pulido_ir_h1.py # Document-Level Chunk P@K en Tabla 17, Article-Level Full Recall@8 y alineación H1/Tabla 1
    ├── apply_fuga_semantica_y_blindaje_454.py # Fuga semántica gemini-embedding-2 (0,8259 / 80,00%), sensibilidad 75%/76,32% y blindaje 4.5.4
    ├── apply_microajustes_pre_fase4.py # Arquitecturas candidatas (2.2.2.7), pipeline integral (4.3.2), Landis & Koch (4.5.4) y Ollama/M4
    ├── apply_anexos_a_f.py   # Redacción completa de Anexos A–F (8 tablas APA 7, Prisma, HF anonimizado, registros 50 + 25)
    ├── apply_native_hyperlinks.py # Conversión de 111 URLs a <w:hyperlink r:id="..."> nativos OpenXML (exportación PDF)
    ├── update_figura5_gemini4.py # Actualización de Figura 5 (300 DPI) a gemini-4-hydrogen Default/Bajo y sincronía 4.4.4
    ├── apply_pulido_anexos_y_latencia.py # SHA-256 completo en Tabla E1, anchos B1/C2/D1/F1/F2, picos held-out 4.4.1 y 4.3.2
    ├── update_draft_placeholders.py # Enriquecimiento de 9 guías en borrador ([Redacción correspondiente a ...]) para Fases 4–5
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
- `requirements.txt` instala las dependencias base de manipulación documental (`python-docx` y `lxml`). Si deseas regenerar las figuras a 300 DPI (`scripts/generate_figura1_flujo.py` y `scripts/generate_cap4_figures.py --only-tanda10`), asegúrate de contar además con `matplotlib`, `numpy`, `openpyxl` y `Pillow`.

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

# 4. Ejecutar auditoría estricta de estilo y directivas académicas
python scripts\audit_style_grammar.py

# 5. Regenerar Figura 4 y gráficos comparativos tanda_10 a 300 DPI (opcional, requiere matplotlib/openpyxl)
python scripts\generate_cap4_figures.py --only-tanda10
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

# 4. Ejecutar auditoría estricta de estilo y directivas académicas
python3 scripts/audit_style_grammar.py

# 5. Regenerar Figura 4 y gráficos comparativos tanda_10 a 300 DPI (opcional, requiere matplotlib/openpyxl)
python3 scripts/generate_cap4_figures.py --only-tanda10
```

> 📌 **Actualización de campos en Word:** Tras cualquier edición automatizada al `.docx`, abre el archivo en Microsoft Word de escritorio, presiona `Ctrl + E` (`Cmd + E` en macOS) seguido de `F9` y elige **Actualizar toda la tabla** en los índices para recalcular los campos `TOC` y `PAGEREF`.

---

## 📊 Estado Actual de Avance del Documento

| Sección de la Tesis | Estado | Contenido Incorporado |
| :--- | :---: | :--- |
| **Páginas Preliminares** | 🟡 En progreso (`RESUMEN`/`ABSTRACT` e índices completos; `P2–P4` en borrador guiado) | Portada institucional UNPRG, `APROBACIÓN DEL JURADO`, `DEDICATORIA` y `AGRADECIMIENTOS` con guías en borrador (`[Redacción correspondiente a ...]`, Resolución Decanal N.° 749-2024), **Resumen** y **Abstract** compactados a 1 página cada uno con ablación de tres vías en *Dev* (`N = 50`: `77,00%` RAG vs. `11,00%` *Zero-Shot* vs. `2,00%` LoRA) y prueba ciega *Held-Out* (`N = 25`: `68,00%` vs. `8,00%` vs. `2,00%`; pendientes `[Z]`, `[X]`, `[Y]%`), Índice General automático (`TOC`), Índice de Figuras (`12` campos `PAGEREF _RefFig1..12`) e Índice de Tablas (`20` campos `PAGEREF _RefTab1..20`). |
| **Capítulo 1: Introducción** | ✅ Completo | 1.1 Síntesis de la situación problemática, 1.2 Formulación del problema, 1.3 Hipótesis (con `H1` alineada a consultas Tier-0/Tier-1 frente al piso diagnóstico de `5` a `10` min dentro de una dispersión asistencial de hasta `72 h`, más `Nota aclaratoria`), 1.4 Objetivos (general y 5 específicos), 1.5 Justificación cuatridimensional y 1.6 Estructura del informe (7 capítulos). |
| **Capítulo 2: Antecedentes (2.1)** | ✅ Completo | 25 estudios empíricos cuantitativos categorizados en 10 Nacionales y 15 Internacionales, con métricas inferenciales/descriptivas y párrafo de cierre de brecha científica. |
| **Capítulo 2: Bases Teóricas y Variables (2.2 y 2.3)** | ✅ Completo (`tanda_10`) | 19 subsecciones teóricas (`2.2.1.1`–`2.2.4.8`), justificación de contraste LoRA vs. RAG frente a preentrenamiento, *Long-Context Prompt Stuffing* y GraphRAG (`2.2.2.7`), almacenamiento `JSONB` hidratado en RAM `< 10 MB` con `pgvector` provisionado para escalabilidad futura (`2.2.4.5`), operacionalización (`2.3`) en dos etapas (`Dev` `N = 50` + *Held-Out* `N = 25`) y **`Tabla 1`** APA 7 unificada. |
| **Capítulo 3: Metodología** | ✅ Completo (`tanda_10` + `Held-Out`) | Diseño cuasi-experimental con ablación *ceteris paribus* de tres vías en dos etapas (`Dev` `N = 50` + *Held-Out* `N = 25`), auditoría de fuga semántica con `gemini-embedding-2` (coseno máx. `0,8259` vs. *Dev*, `80,00%` de capítulos padre disjuntos, Jaccard `≤ 0,238`) en `3.5.2.c`, juez `gpt-6.2-astra`, **Figura 1** (300 DPI) y **`Tablas 2–5`** (con `Tabla 4` de 6 columnas). |
| **Capítulo 4: Resultados** | 🟡 En progreso (`4.1`–`4.5.4` completos; `4.5.5`–`4.5.6` en borrador guiado) | Bloque técnico integral (`4.1`–`4.5.4`) con **`Tablas 6–20`** y **`Figuras 2–12`** a 300 DPI, cero negritas en prosa: trazabilidad de picos de latencia *held-out* (`mediana 9,78 s`, picos hasta `43,07 s`) en `4.4.1`/`Tabla 11`, **Figura 5** actualizada a `gemini-4-hydrogen` (`Default`, `Bajo`) alineada con `4.4.4`, TCO productivo (`Tabla 12`), progresión oficial (`Tabla 13`), ablación 3 vías en *Dev* (`4.5.2`, `Tabla 14`, **Figuras 8–9**), nueva **`4.5.3`** *Held-Out* `N = 25` (`Tabla 15`, `Tabla 16`, **Figuras 10–11**, sensibilidad `75,00%`–`76,32%` sin inflación, métricas IR en **`Tabla 17`** con `Doc-Chunk P@K` y `Article-Level Full Recall@8 = 35,71%`) y **`4.5.4`** (auditoría interna anti-inflación de `gpt-6.2-astra`, `Tablas 18–19` con subíndices reales `κ_lin`/`κ_quad`, `Tabla 20` con 8 dificultades y restablecimiento Ollama/M4, **Figura 12** y auditoría OCR). Pendientes con checklist detallado en borrador: **`4.5.5`** (Escala SUS, `α`, Likert y Shapiro-Wilk/t/Wilcoxon) y **`4.5.6`** (Contrastación H1/H2 con Wilcoxon, McNemar e IC 95%). |
| **Capítulo 5: Discusión** | ⏳ Borrador guiado | Guía en borrador (`[Redacción correspondiente a ...]`) con 4 bloques obligatorios: contraste técnico/IR/TCO, contraste humano SUS, desplome de *Pagos* frente a *cross-encoder* y *trade-off Green AI*, más **8 limitaciones metodológicas** (incluyendo `pgvector HNSW` para múltiples réplicas). |
| **Capítulo 6: Conclusiones** | ⏳ Borrador guiado | Guía en borrador para 1 conclusión general + 5 específicas alineadas 1-a-1 con `OE1–OE5` y cifras verificadas. |
| **Capítulo 7: Recomendaciones** | ⏳ Borrador guiado | Guía en borrador para 6 recomendaciones derivadas del Cap. 5 (*cross-encoder*, factorial `2×2`, ablación *ToC*, `pgvector HNSW`, evaluadores externos y derivación Tier-2/3). |
| **Capítulo 8: Referencias** | ✅ Actualizado | **116 fuentes bibliográficas** en APA 7ma edición con sangría francesa `1,27 cm`, alineación izquierda, orden alfabético estricto e hipervínculos nativos OpenXML (`Feinstein & Cicchetti, 1990` y `Landis & Koch, 1977` incluidos). |
| **Anexos** | 🟡 Casi completo (`A–F` y `H` completos; `G` en borrador guiado) | **`Anexos A` (`A.1`–`A.4`) a `F`** completos con **`8` tablas APA 7 (`Tabla A1` a `Tabla F2`)** y **`111` hipervínculos nativos OpenXML**: 4 repositorios GitHub (`A`), topología y `12` rutas web/API (`B`), diccionario Prisma completo de `23` tablas y `9` *enums* (`C`), manual operativo (`D`), enlaces anonimizados en Hugging Face (`jhangmez/sipangpt-V2` y `jhangmez/sipangpt-gemma-4-e2b-it-gguf`) con hash SHA-256 íntegro de `64` caracteres y cláusula de no oficialidad y transferibilidad (`E`), registro completo `50` casos *Dev* + `25` casos *Held-Out* (`F`), anchos fijos recalibrados (`Tablas B1, C2, D1, F1, F2` en `15,0 cm`) y **`Anexo H`** completo; **`Anexo G`** reservado en borrador con checklist del instrumento anónimo (`D.S. N.° 016-2024-JUS`, 3 tareas en `sipangpt.com`, 10 ítems SUS + satisfacción). |

---

## 🔒 Seguridad y Manejo de Secretos

- El repositorio cuenta con una política de exclusión estricta en [.gitignore](.gitignore) que bloquea cualquier archivo `.env`, llaves privadas (`*.pem`, `*.key`), tokens de autenticación y credenciales JSON.
- Todo desarrollo posterior que requiera credenciales externas deberá documentarse mediante un archivo de plantilla `.env.example` con valores ficticios.

---

## 📖 Guía para Agentes de Inteligencia Artificial

Para instrucciones detalladas sobre arquitectura de código, OpenXML twips, directivas de redacción académica y lecciones aprendidas, consulte el archivo [agents.md](agents.md).
