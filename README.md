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
4. **Tabla de Contenidos (TOC) Automatizada:**
   - Contenedor Structured Document Tag (`<w:sdt>`) con instrucción de campo `TOC \o "1-3" \h \z \u` y tabulación derecha con puntos guía fijada a 15,0 cm (`8504 dxa`), erradicando desbordes de línea en títulos largos.
5. **Auditoría Estricta de Normas Académicas y Estilo en Español:**
   - **0 comas de Oxford:** Erradicación del vicio anglosajón de coma previa a conjunción copulativa (`", y"` / `", e"`).
   - **0 guiones largos o em-dashes (`—`):** Normalización a paréntesis o comas explicativas para evitar inconsistencias tipográficas.
   - **0 citas numéricas entre corchetes:** Adhesión estricta al sistema autor-año de las normas APA 7ma edición.
6. **Gestión Dinámica de Referencias:**
   - Compilación y ordenamiento alfabético automatizado (con normalización Unicode de tildes y política de solo-inserción) de **92 fuentes bibliográficas** consolidadas en el Capítulo 8 (antecedentes nacionales e internacionales, bases teóricas de Transformers/RAG/LLM-as-a-Judge, infraestructura real Docker/GHCR/Cloudflare, literatura Open Access 2024–2026 de calidad de servicio/satisfacción y marcos metodológicos CRISP-ML(Q)/CRISP-ML(QS)/Kanban), aplicando sangría francesa de 1,27 cm (0,5 pulg.) e interlineado 1.5.

---

## 📂 Estructura del Repositorio

```text
codigo_para_creacion_de_tesis_documento_sipangpt/
├── .gitattributes             # Normalización de saltos de línea LF y declaración binaria de .docx
├── .gitignore                # Reglas estrictas de exclusión (secretos, temporales de Word, SO)
├── README.md                 # Documentación técnica principal del repositorio
├── requirements.txt          # Dependencias de Python requeridas (python-docx, lxml)
├── agents.md                 # Guía de operación, lecciones aprendidas y bitácora técnica para agentes IA
├── TESIS.md                  # Versión completa del documento de tesis en formato Markdown
├── TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx # Documento oficial de tesis en formato Word
└── scripts/                  # Scripts de automatización y auditoría multiplataforma
    ├── __init__.py
    ├── platform_utils.py     # Detección de rutas OneDrive, backup y guardado dual (macOS/Windows)
    ├── audit_style_grammar.py# Validador regex de directivas académicas (0 comas Oxford, 0 em-dashes, 0 [1])
    ├── apply_page_numbering.py # Inyección de foliación automática OpenXML en pie derecho
    ├── anonymize_institution.py # Anonimización institucional y neutralización regional SipánGPT
    ├── apply_audit_revisions.py # Consolidación de referencias reales APA 7, reordenamiento y Anexo H
    ├── apply_puntos_3_4.py   # Corrección de Ramírez, pleonasmo y siglas en mayúsculas (LLMs, human-AI)
    ├── apply_hipotesis_muestra.py # Reincorporación de hipótesis en Capítulo 1 y precisión muestral en Resumen
    ├── apply_hito17_fixes.py # Concisión de Resumen/Abstract, eliminación de página en blanco y Neumann (2025)
    ├── apply_cap2_completo.py# Redacción de las 19 subsecciones de 2.2, 2.3, tabla APA 7 y 28 referencias
    ├── apply_infra_cap2.py   # Actualización a Docker multietapa, GitHub Actions/GHCR, Cloudflare y VPS OVHcloud
    ├── apply_pulido_cap2.py  # Ajuste de anchos de columna, renumeración a Tabla 1 e Índice de tablas
    ├── apply_reemplazo_refs_oa.py # Reemplazo de citas antiguas/cerradas por artículos Open Access (2024–2026)
    ├── fix_semver_docx.py    # Corrección tipográfica de comodines de versión semántica (v*.*.*) en 2.2.4.7
    ├── apply_2248_metodologia.py # Incorporación de 2.2.4.8 (CRISP-DM / CRISP-ML(Q) y Kanban) y 5 refs OA
    ├── update_resumen_benchmark.py # Sincronización de métricas del benchmark en Resumen/Abstract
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

---

### En Windows (PowerShell)

```powershell
# 1. Clonar el repositorio
git clone https://github.com/jhangmez/codigo_para_creacion_de_tesis_documento_sipangpt.git
cd codigo_para_creacion_de_tesis_documento_sipangpt

# 2. Crear y activar entorno virtual
python -m venv .venv
.\.venv\Scripts\Activate.ps1

# 3. Instalar dependencias
pip install -r requirements.txt

# 4. Ejecutar auditoría de estilo y calidad
python scripts\audit_style_grammar.py

# 5. Ejecutar actualización o sincronización
python scripts\update_resumen_benchmark.py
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

# 3. Instalar dependencias
pip install -r requirements.txt

# 4. Ejecutar auditoría de estilo
python3 scripts/audit_style_grammar.py

# 5. Ejecutar actualización o sincronización
python3 scripts/update_resumen_benchmark.py
```

---

## 📊 Estado Actual de Avance del Documento

| Sección de la Tesis | Estado | Contenido Incorporado |
| :--- | :---: | :--- |
| **Páginas Preliminares** | ✅ Completo | Portada institucional UNPRG, Aprobación, Dedicatoria, Agradecimientos, Resumen y Abstract (concisos a ~330 palabras con precisión de muestra de 13 documentos de TI y eliminación de páginas en blanco), Índice general automático e Índice de tablas actualizado con la Tabla 1. |
| **Capítulo 1: Introducción** | ✅ Completo | 1.1 Síntesis de la situación problemática, 1.2 Formulación del problema, 1.3 Hipótesis de la investigación (general y específicas contrastables), 1.4 Objetivos (general y 5 específicos), 1.5 Justificación cuatridimensional (teórica, práctica, social ODS y ambiental Green AI) y 1.6 Estructura del informe (armonizada a 7 capítulos). |
| **Capítulo 2: Antecedentes (2.1)** | ✅ Completo | 25 estudios empíricos cuantitativos categorizados formalmente en 10 Nacionales y 15 Internacionales, con métricas inferenciales/descriptivas y párrafo de cierre de brecha científica. |
| **Capítulo 2: Bases Teóricas y Variables (2.2 y 2.3)** | ✅ Completo | Redacción íntegra de las Bases Teóricas (2.2, incluyendo literatura Open Access 2024–2026 de calidad de servicio/satisfacción en 2.2.1.3–2.2.1.4, infraestructura productiva real con Docker multietapa, GitHub Actions/GHCR, VPS OVHcloud, separación Dev Neon vs. Prod Docker `db-prod`, Cloudflare Tunnels y nodo *Edge* M4 en 2.2.3.2/2.2.4.5/2.2.4.7, y marcos metodológicos CRISP-DM / CRISP-ML(Q) / CRISP-ML(QS) y Kanban en 2.2.4.8), Operacionalización de Variables (2.3) y Tabla 1 (con anchos de columna calibrados sin corte silábico). |
| **Capítulo 3: Metodología** | ⏳ Borrador | Estructura definida con marcadores para CRISP-DM / CRISP-ML(Q), Kanban, población, muestra de 13 manuales y 400 diálogos ShareGPT. |
| **Capítulo 4: Resultados** | ⏳ Borrador | Estructura definida con marcadores para ingesta, entrenamiento LoRA de Gemma-4, RAG Sipán-STAIR, plataforma web y benchmark (99,00% Sipán-STAIR vs 5,00% Gemma-4). |
| **Capítulo 5: Discusión** | ⏳ Borrador | Estructura lista para contrastación. |
| **Capítulo 6: Conclusiones** | ⏳ Borrador | Estructura lista para síntesis de objetivos e hipótesis. |
| **Capítulo 7: Recomendaciones** | ⏳ Borrador | Estructura lista para directivas de trabajo futuro. |
| **Capítulo 8: Referencias** | ✅ Actualizado | 92 fuentes bibliográficas rigurosamente formateadas en APA 7ma edición con sangría francesa y orden alfabético estricto (incluyendo reemplazo de referencias antiguas/cerradas por artículos Open Access 2024–2026 y adición de 5 fuentes Open Access 2021–2026 para CRISP-ML(Q), CRISP-ML(QS) y Kanban). |
| **Anexos** | ✅ Actualizado | Estructura definida de Anexos A a G e incorporación transcrita y depurada del Anexo H (Guía de entrevista diagnóstica aplicada al personal de operaciones de TI). |

---

## 🔒 Seguridad y Manejo de Secretos

- El repositorio cuenta con una política de exclusión estricta en [.gitignore](.gitignore) que bloquea cualquier archivo `.env`, llaves privadas (`*.pem`, `*.key`), tokens de autenticación y credenciales JSON.
- Todo desarrollo posterior que requiera credenciales externas deberá documentarse mediante un archivo de plantilla `.env.example` con valores ficticios.

---

## 📖 Guía para Agentes de Inteligencia Artificial

Para instrucciones detalladas sobre arquitectura de código, OpenXML twips, directivas de redacción académica y lecciones aprendidas, consulte el archivo [agents.md](agents.md).
