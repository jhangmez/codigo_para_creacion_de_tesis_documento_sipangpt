"""
Script idempotente para redactar e inyectar integralmente los Anexos A, B, C, D, E y F
en el documento Word (.docx) y TESIS.md a partir de los artefactos reales verificados en disco.

Respeta estrictamente:
- Anonimización institucional (cero menciones a siglas o nombres institucionales privados).
- Enlaces actualizados en Hugging Face bajo namespace personal (jhangmez) con cláusula de
  autoría independiente, no oficialidad y transferibilidad.
- Normas APA 7ma edición y gramática española (cero comas de Oxford, cero em-dashes, cero '$',
  cero citas numéricas entre corchetes y preservación intacta de Cap. 1–8, Anexo G y Anexo H).
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Pt

SCRIPTS_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(SCRIPTS_DIR))

from platform_utils import (  # noqa: E402
    DOCUMENT_DEFAULT_NAME,
    MARKDOWN_DEFAULT_NAME,
    create_backup,
    dual_save,
    get_workspace_path,
)
import apply_cap4_bloque_tecnico as cap4_base  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

BENCH_DIR = Path(r"F:\TRABAJOS\TESIS\V2\codigo_para_evaluar_sipangpt_benchmark")
VAL_REPORT = Path(r"F:\TRABAJOS\TESIS\V2\codigo_para_validar_dataset_de_finetuning\reporte_validacion.json")
FUGA_REPORT = BENCH_DIR / "reports/tables/heldout_ciego/INFORME_AUDITORIA_FUGA_SEMANTICA_HELDOUT.md"


# ---------------------------------------------------------------------------
# 1. Lectura programática de artefactos reales (Tablas E1, F1 y F2)
# ---------------------------------------------------------------------------
def _fmt_num(val: float, decimals: int = 2) -> str:
    return f"{val:.{decimals}f}".replace(".", ",")


def _load_heldout_leakage_map() -> dict[int, tuple[str, str]]:
    """Extrae (Jaccard, Max Coseno vs. Dev) por ID #1..#25 desde el informe de auditoría."""
    text = FUGA_REPORT.read_text(encoding="utf-8")
    out: dict[int, tuple[str, str]] = {}
    pat = re.compile(
        r"^\|\s*\*\*`#(\d+)`\*\*.*?\|\s*(?:\*\*)?`(\d,\d+)`(?:\*\*)?\s*\|\s*(?:\*\*)?`\d,\d+`(?:\*\*)?\s*\|\s*`[^`]+`\s*\|\s*(?:\*\*)?`(\d,\d+)`(?:\*\*)?\s*\("
    )
    for line in text.splitlines():
        m = pat.match(line)
        if m:
            out[int(m.group(1))] = (m.group(2), m.group(3))
    assert len(out) == 25, f"Se esperaban 25 filas de fuga semántica, leídas={len(out)}"
    return out


def _build_f1_rows() -> list[list[str]]:
    """Construye las 50 filas de validación Dev (3 vías) + fila resumen desde JSON reales."""
    gt50 = [
        json.loads(line)
        for line in (BENCH_DIR / "data/ground_truth/benchmark_test_50.jsonl").read_text(encoding="utf-8").splitlines()
        if line.strip()
    ]
    t10_j = json.loads((BENCH_DIR / "data/results/tanda_10/judge_evaluations_cache.json").read_text(encoding="utf-8"))
    t10_rag = json.loads((BENCH_DIR / "data/results/tanda_10/run_sipan_stair_rag.json").read_text(encoding="utf-8"))
    t10_ft = json.loads((BENCH_DIR / "data/results/tanda_10/run_gemma4_finetuned.json").read_text(encoding="utf-8"))
    ab_j = json.loads((BENCH_DIR / "data/results/ablacion_zeroshot/ablation_judge_cache.json").read_text(encoding="utf-8"))
    ab_zs = json.loads((BENCH_DIR / "data/results/ablacion_zeroshot/run_gemini_zeroshot.json").read_text(encoding="utf-8"))

    assert len(gt50) == len(t10_rag) == len(t10_ft) == len(ab_zs) == 50
    pts_map = {"C": 1.0, "P": 0.5, "I": 0.0}
    tot = {"ft": 0.0, "zs": 0.0, "rag": 0.0}
    lat = {"ft": 0.0, "zs": 0.0, "rag": 0.0}
    aluc = {"ft": 0, "zs": 0, "rag": 0}
    rows: list[list[str]] = []

    for i in range(1, 51):
        g = gt50[i - 1]
        assert int(g["id"]) == i
        turno = "Mono" if g["tipo"] == "monoturno" else "Multi"

        def fmt_cell(cache: dict, runs: list, tag: str, key: str) -> str:
            ev = cache[f"case_{i}_{tag}"]
            v = ev["veredicto"]
            a_flag = bool(ev["alucinacion_detectada"])
            s = runs[i - 1]["tiempo_total_ms"] / 1000.0
            tot[key] += pts_map[v]
            lat[key] += s
            if a_flag:
                aluc[key] += 1
            return f"{v} / {'Sí' if a_flag else 'No'} / {_fmt_num(s)} s"

        rows.append([
            str(i),
            g["modulo"],
            turno,
            fmt_cell(t10_j, t10_ft, "ft", "ft"),
            fmt_cell(ab_j, ab_zs, "zeroshot", "zs"),
            fmt_cell(t10_j, t10_rag, "rag", "rag"),
        ])

    assert round(tot["ft"] / 50 * 100, 2) == 2.00
    assert round(tot["zs"] / 50 * 100, 2) == 11.00
    assert round(tot["rag"] / 50 * 100, 2) == 77.00
    assert round(lat["ft"] / 50, 2) == 11.28
    assert round(lat["zs"] / 50, 2) == 6.29
    assert round(lat["rag"] / 50, 2) == 12.46

    rows.append([
        "Total",
        "5 módulos (N = 50)",
        "34 / 16",
        f"2,00% ({aluc['ft']}/50 aluc.; 11,28 s)",
        f"11,00% ({aluc['zs']}/50 aluc.; 6,29 s)",
        f"77,00% ({aluc['rag']}/50 aluc.; 12,46 s)",
    ])
    return rows


def _build_f2_rows() -> list[list[str]]:
    """Construye las 25 filas del Held-Out ciego (3 vías) + fila resumen desde JSON reales."""
    gt25 = [
        json.loads(line)
        for line in (BENCH_DIR / "data/ground_truth/benchmark_heldout_25.jsonl").read_text(encoding="utf-8").splitlines()
        if line.strip()
    ]
    ho_j = json.loads((BENCH_DIR / "data/results/heldout_ciego/heldout_judge_cache.json").read_text(encoding="utf-8"))
    ho_rag = json.loads((BENCH_DIR / "data/results/heldout_ciego/run_sipan_stair_rag.json").read_text(encoding="utf-8"))
    ho_zs = json.loads((BENCH_DIR / "data/results/heldout_ciego/run_gemini_zeroshot.json").read_text(encoding="utf-8"))
    ho_ft = json.loads((BENCH_DIR / "data/results/heldout_ciego/run_gemma4_finetuned.json").read_text(encoding="utf-8"))
    leak_map = _load_heldout_leakage_map()

    assert len(gt25) == len(ho_rag) == len(ho_zs) == len(ho_ft) == 25
    pts_map = {"C": 1.0, "P": 0.5, "I": 0.0}
    tot = {"ft": 0.0, "zs": 0.0, "rag": 0.0}
    lat = {"ft": 0.0, "zs": 0.0, "rag": 0.0}
    aluc = {"ft": 0, "zs": 0, "rag": 0}
    rows: list[list[str]] = []

    for i in range(1, 26):
        g = gt25[i - 1]
        assert int(g["id"]) == i
        turno = "Mono" if g["tipo"] == "monoturno" else "Multi"
        jac, cos_dev = leak_map[i]

        def eval_info(runs: list, tag: str, key: str, with_aluc: bool) -> str:
            ev = ho_j[f"case_{i}_{tag}"]
            v = ev["veredicto"]
            a_flag = bool(ev["alucinacion_detectada"])
            s = runs[i - 1]["tiempo_total_ms"] / 1000.0
            tot[key] += pts_map[v]
            lat[key] += s
            if a_flag:
                aluc[key] += 1
            if with_aluc:
                return f"{v} / {'Sí' if a_flag else 'No'} / {_fmt_num(s)} s"
            return f"{v} / {'Sí' if a_flag else 'No'} / {_fmt_num(s)} s"

        rows.append([
            str(i),
            g["modulo"],
            turno,
            f"{jac} / {cos_dev}",
            eval_info(ho_ft, "ft", "ft", False),
            eval_info(ho_zs, "zeroshot", "zs", False),
            eval_info(ho_rag, "rag", "rag", True),
        ])

    assert round(tot["ft"] / 25 * 100, 2) == 2.00
    assert round(tot["zs"] / 25 * 100, 2) == 8.00
    assert round(tot["rag"] / 25 * 100, 2) == 68.00
    assert round(lat["ft"] / 25, 2) == 12.06
    assert round(lat["zs"] / 25, 2) == 5.96
    assert round(lat["rag"] / 25, 2) == 12.63

    rows.append([
        "Total",
        "5 módulos (N = 25)",
        "17 / 8",
        "Máx. 0,238 / 0,8259",
        f"2,00% ({aluc['ft']}/25; 12,06 s)",
        f"8,00% ({aluc['zs']}/25; 5,96 s)",
        f"68,00% ({aluc['rag']}/25 aluc.; 12,63 s)",
    ])
    return rows


# ---------------------------------------------------------------------------
# 2. Especificación de contenidos de Anexos A–F
# ---------------------------------------------------------------------------
def build_anexos_content() -> dict:
    """Construye todos los párrafos y tablas APA 7 para 9. ANEXOS hasta Anexo F."""
    val_json = json.loads(VAL_REPORT.read_text(encoding="utf-8"))
    f1_rows = _build_f1_rows()
    f2_rows = _build_f2_rows()

    assert val_json["source"]["bytes"] == 1940739
    assert val_json["checks"]["syntactic_jsonl"]["valid_rows"] == 400
    assert val_json["checks"]["hf_parquet_splits"]["train_test_overlap_count"] == 0

    tables: dict[str, dict] = {
        "Tabla A1": {
            "num": "Tabla A1",
            "title": "Inventario de repositorios de código fuente del ecosistema SipánGPT en GitHub",
            "headers": ["Módulo / Repositorio", "Enlace oficial y rama", "Lenguaje y dependencias clave", "Función en el ciclo de ingeniería"],
            "rows": [
                [
                    "A.1. Ingesta y transcripción",
                    "https://github.com/jhangmez/codigo_para_generar_dataset_finetuning (rama main)",
                    "Python 3.10+, google-genai (>= 1.0.0), pypdf (>= 5.0.0), pydantic (>= 2.9.2)",
                    "Descarga automatizada de 13 PDFs vigentes y transcripción multimodal en lotes de 6 páginas hacia Markdown estructurado.",
                ],
                [
                    "A.2. Síntesis ShareGPT / ChatML",
                    "https://github.com/jhangmez/codigo_para_sintesis_dataset_sharegpt (rama main)",
                    "Python 3.10+, google-genai (>= 1.0.0), pydantic (>= 2.9.2), tqdm",
                    "Lectura de 267 secciones atómicas y síntesis controlada de 400 diálogos balanceados con validación de cuotas.",
                ],
                [
                    "A.3. Plataforma Web y RAG",
                    "https://github.com/jhangmez/sipangpt/tree/feature/V2 (rama feature/V2)",
                    "Next.js 16.3.1, React 19.2.8, AI SDK 7.0.66, Prisma 7.9.1, NextAuth v5",
                    "Aplicación web conversacional, consola RBAC, motor híbrido Sipán-STAIR en RAM y despliegue Docker CI/CD.",
                ],
                [
                    "A.4. Suite de Benchmark Científico",
                    "https://github.com/jhangmez/codigo_para_evaluar_sipangpt_benchmark (rama feature/V1.1)",
                    "Python >= 3.11, datasets, pydantic, openai, google-genai, openpyxl, seaborn",
                    "Ejecución controlada de 3 vías (Dev N = 50 y Held-Out N = 25), árbitro gpt-6.2-astra, IR y fuga semántica.",
                ],
            ],
            "widths_cm": [3.5, 4.7, 3.0, 3.8],
            "bold_last": False,
            "compact": True,
            "source": "*Fuente:* Metadatos de los cuatro repositorios auditados del proyecto (`README.md`, `requirements.txt`, `package.json` y `pyproject.toml`).",
        },
        "Tabla B1": {
            "num": "Tabla B1",
            "title": "Catálogo de rutas aplicacionales y puntos de enlace API en producción (https://sipangpt.com)",
            "headers": ["Ruta / Endpoint", "Control RBAC", "Protocolo / Método", "Propósito operativo en producción"],
            "rows": [
                ["/", "Público", "SSR / HTTP GET", "Portada institucional de acceso al asistente y publicaciones informativas."],
                ["/login", "Público", "NextAuth v5 / OAuth", "Inicio de sesión federado con Google OAuth y flujo de credenciales JWT."],
                ["/terms y /posts/[slug]", "Público", "SSR / HTTP GET", "Términos de uso, privacidad y difusión de avisos de soporte TI."],
                ["/chat y /chat/[id]", "Autenticado", "App Router + SSE", "Interfaz conversacional en tiempo real con selector de modelo y citas RAG."],
                ["/configuraciones/*", "Autenticado", "Server Actions / REST", "Gestión de perfil, memorias de largo plazo, consumo diario de tokens y sesiones activas."],
                ["/admin/dashboard", "ADMIN", "SSR / Prisma Agreg.", "Tablero de métricas operativas de resolución, consumo de tokens y latencias."],
                ["/admin/documents", "ADMIN", "REST + Server Actions", "Carga PDF/Markdown, ingesta multimodal, estado INDEXED/DEINDEXED y conteo de chunks."],
                ["/admin/models y /admin/settings", "ADMIN", "REST + Prisma", "Políticas de recuperación (umbral coseno 0,50), cuotas diarias y proveedores de IA."],
                ["/admin/conversations y /admin/administradores", "ADMIN", "SSR + RBAC", "Auditoría de conversaciones, categorías temáticas e invitaciones de rol ADMIN."],
                ["/api/chat", "Autenticado o API Key", "POST (SSE) / DELETE", "Ejecución del pipeline Sipán-STAIR, streaming W3C SSE y archivado lógico."],
                ["/api/feedback y /api/account/sessions/*", "Autenticado", "HTTP POST / GET", "Registro de calificación 1 a 5 estrellas y cierre remoto de sesiones activas."],
                ["/api/admin/documents/export e import", "ADMIN", "HTTP GET / POST", "Exportación e importación estructurada de documentos, árboles ToC y fragmentos."],
            ],
            "widths_cm": [3.8, 2.3, 2.9, 6.0],
            "bold_last": False,
            "compact": True,
            "source": "*Fuente:* Enrutamiento verificado en `app/` y `proxy.ts` del repositorio productivo `sipangpt` (`feature/V2`).",
        },
        "Tabla C1": {
            "num": "Tabla C1",
            "title": "Diccionario relacional de las veintitrés tablas del esquema Prisma / PostgreSQL 16 (db-prod)",
            "headers": ["Tabla física (@@map)", "Dominio funcional", "Claves e índices clave", "Descripción de entidades y persistencia"],
            "rows": [
                ["users", "Autenticación", "PK id; UNIQUE email", "Cuentas de usuario, rol RBAC por defecto (USER) y trazabilidad temporal."],
                ["admin_invitations", "Autenticación", "PK id; UNIQUE email, token", "Invitaciones firmadas y con expiración para alta controlada de administradores."],
                ["accounts", "Autenticación", "PK (provider, provider_account_id)", "Vínculos de proveedores OAuth y tokens federados de NextAuth v5."],
                ["sessions", "Autenticación", "UNIQUE session_token", "Sesiones activas con metadatos de navegador, sistema operativo y dispositivo."],
                ["verification_tokens", "Autenticación", "PK (identifier, token)", "Tokens temporales de verificación de correo y confirmación de acceso."],
                ["authenticators", "Autenticación", "PK (user_id, credential_id)", "Credenciales WebAuthn / passkeys asociadas opcionalmente a cada cuenta."],
                ["topic_categories", "Taxonomía TI", "PK id; UNIQUE name, code", "Cinco módulos operativos de soporte y orden de visualización."],
                ["topic_subcategories", "Taxonomía TI", "UNIQUE (category_id, code)", "Subtemas operativos vinculados jerárquicamente a cada módulo principal."],
                ["conversations", "Conversación", "PK id; FK user_id", "Hilos conversacionales del asistente con estado lógico is_archived."],
                ["messages", "Conversación", "IDX (conversation_id, created_at)", "Turnos USER/ASSISTANT, latencias parciales, tokens e intención detectada."],
                ["message_citations", "Conversación RAG", "FK message_id, document_id, chunk_id", "Citas verificables devueltas por Sipán-STAIR con página, fragmento y score."],
                ["documents", "Base documental", "PK id; toc_tree JSONB", "Metadatos de manuales PDF, estado INDEXED/DEINDEXED y árbol ToC jerárquico."],
                ["document_chunks", "Base documental", "IDX document_id, page_number", "Fragmentos por artículo con breadcrumbs y vector de 3072 dims en JSONB metadata."],
                ["user_memories", "Personalización", "IDX user_id", "Hechos persistentes del usuario controlables desde configuraciones."],
                ["ai_model_configs", "Gobernanza IA", "PK id; UNIQUE name", "Catálogo dinámico de modelos (LOCAL_MAC/GEMINI/OPENAI), tarifas y estado."],
                ["token_usage_logs", "Gobernanza IA", "IDX (concept, model_code, created_at)", "Bitácora auditable de tokens y costo USD por chat, embedding y OCR."],
                ["system_settings", "Gobernanza IA", "PK global_config", "Umbral coseno (0,50), tope 2000 caracteres, cuota 50 000 tokens y mantenimiento."],
                ["user_usages", "Gobernanza IA", "UNIQUE user_id", "Acumulador diario e histórico de consumo de tokens con reinicio cada 24 h."],
                ["feedbacks", "Evaluación", "FK message_id, user_id", "Valoración humana de 1 a 5 estrellas, etiquetas cualitativas y comentario."],
                ["request_logs", "Auditoría", "FK user_id; status_code", "Bitácora HTTP de latencia, método, endpoint y agente de usuario."],
                ["posts", "Contenido web", "PK id; UNIQUE slug", "Publicaciones informativas administrativas con estado DRAFT/PUBLISHED."],
                ["categories", "Contenido web", "PK id; UNIQUE name, slug", "Categorización de publicaciones editoriales en la portada pública."],
                ["preguntas", "Contenido web", "FK category_id, subcategory_id", "Banco dinámico de preguntas frecuentes sugeridas al iniciar el chat."],
            ],
            "widths_cm": [3.2, 2.5, 3.8, 5.5],
            "bold_last": False,
            "compact": True,
            "source": "*Fuente:* Extracción íntegra del archivo `prisma/schema.prisma` (`558` líneas) en `sipangpt` (`feature/V2`).",
        },
        "Tabla C2": {
            "num": "Tabla C2",
            "title": "Catálogo de las nueve enumeraciones tipadas definidas en el esquema Prisma ORM",
            "headers": ["Enumeración", "Valores permitidos", "Función de integridad de dominio"],
            "rows": [
                ["Role", "ADMIN, STUDENT, APPLICANT, JUROR, USER", "Control de acceso basado en roles (ANSI/INCITS 359-2012)."],
                ["MessageRole", "USER, ASSISTANT, SYSTEM", "Segregación estricta de emisor en cada turno persistido."],
                ["PostStatus", "DRAFT, PUBLISHED, ARCHIVED", "Ciclo editorial de publicaciones informativas en portada."],
                ["DocumentStatus", "PROCESSING, INDEXED, DEINDEXED, ERROR", "Aislamiento de documentos vigentes activos para búsqueda RAG."],
                ["ModelProvider", "LOCAL_MAC, OPENAI, GEMINI, ANTHROPIC, GROQ", "Abstracción multiproveedor de inferencia en la capa AI SDK."],
                ["ModelStatus", "ONLINE, DEGRADED, OFFLINE, DISABLED", "Monitoreo operativo del túnel Edge y proveedores externos."],
                ["InvitationStatus", "PENDING, ACCEPTED, EXPIRED, REVOKED", "Trazabilidad segura del alta de cuentas con perfil ADMIN."],
                ["ResolutionStatus", "RESOLVED_WITH_SOURCES, RESOLVED_GENERAL, NO_CONTEXT_FOUND, UNRESOLVED_BY_FALLBACK, POSITIVE_FEEDBACK, NEGATIVE_FEEDBACK, ERROR_OCCURRED", "Clasificación automática de cobertura documental y contingencias."],
                ["TokenUsageConcept", "CHAT_COMPLETION, RAG_EMBEDDING, DOCUMENT_OCR_TRANSCRIPTION, QUERY_ANALYSIS, OTHER", "Desglose contable preciso de costos por operación en Gemini API."],
            ],
            "widths_cm": [3.2, 6.8, 5.0],
            "bold_last": False,
            "compact": True,
            "source": "*Fuente:* Definiciones `enum` de `prisma/schema.prisma` (`sipangpt`, `feature/V2`).",
        },
        "Tabla D1": {
            "num": "Tabla D1",
            "title": "Guía rápida de operación de la plataforma SipánGPT para usuario final y administrador",
            "headers": ["Perfil operativo", "Sección / Vista", "Flujo paso a paso de operación", "Resultado y evidencia en interfaz"],
            "rows": [
                [
                    "Usuario final",
                    "Acceso (/login)",
                    "Seleccionar inicio de sesión institucional o cuenta autorizada y esperar redirección al espacio de chat.",
                    "Sesión JWT activa y cuota diaria habilitada (50 000 tokens/24 h).",
                ],
                [
                    "Usuario final",
                    "Chat (/chat)",
                    "Elegir variante generadora en el selector superior, formular consulta directa o multiturno (hasta 2000 caracteres) y enviar.",
                    "Respuesta transmitida por SSE en tiempo real con pasos operativos claros.",
                ],
                [
                    "Usuario final",
                    "Panel de citas",
                    "Desplegar la pestaña Fuentes Oficiales Citadas en el panel lateral y pulsar sobre el título o página del documento.",
                    "Apertura de respaldo normativo con breadcrumb, relevancia y enlace #page=X.",
                ],
                [
                    "Usuario final",
                    "Feedback y ajustes",
                    "Valorar la respuesta (1 a 5 estrellas) y administrar memorias, historial y sesiones desde /configuraciones.",
                    "Registro en feedbacks y cierre selectivo de sesiones remotas.",
                ],
                [
                    "Administrador",
                    "Base de conocimiento (/admin/documents)",
                    "Cargar PDF normativo, supervisar transcripción anti-pereza y alternar estado entre INDEXED o DEINDEXED.",
                    "Árbol toc_tree persistido, fragmentos creados e índice RAM invalidado al vuelo.",
                ],
                [
                    "Administrador",
                    "Políticas RAG (/admin/settings)",
                    "Ajustar umbral mínimo de coseno (0,50 recomendado), longitud máxima de prompt, cuotas diarias o modo mantenimiento.",
                    "Aplicación inmediata en tiempo de ejecución sobre /api/chat.",
                ],
                [
                    "Administrador",
                    "Monitoreo y RBAC",
                    "Inspeccionar estado del túnel Ollama (/admin/models), conversaciones auditadas y emitir invitaciones ADMIN.",
                    "Trazabilidad continua de latencias, costos y segregación de privilegios.",
                ],
            ],
            "widths_cm": [2.4, 3.0, 5.1, 4.5],
            "bold_last": False,
            "compact": True,
            "source": "*Fuente:* Flujos verificados en las vistas productivas ilustradas en las Figuras 5, 6 y 7 (`sipangpt`, `feature/V2`).",
        },
        "Tabla E1": {
            "num": "Tabla E1",
            "title": "Ficha técnica consolidada del dataset en Hugging Face (jhangmez/sipangpt-V2) y modelo cuantizado GGUF",
            "headers": ["Componente o dimensión auditada", "Especificación / Métrica verificada", "Detalle técnico y trazabilidad"],
            "rows": [
                [
                    "Repositorio del dataset (Opción anonimizada)",
                    "https://huggingface.co/datasets/jhangmez/sipangpt-V2",
                    "Licencia CC BY-SA 4.0; espejo limpio bajo autoría propia transferible.",
                ],
                [
                    "Integridad binaria (data.jsonl)",
                    "1 940 739 bytes (1895,25 KiB); SHA-256 e3145c4f...ef30d",
                    "400/400 filas sintáctica y estructuralmente válidas; 0 IDs duplicados.",
                ],
                [
                    "Partición estratificada Parquet",
                    "train = 350 filas (87,5%); test = 50 filas (12,5%)",
                    "0 solapamientos Train/Test; paridad 1-a-1 ShareGPT (conversations) y ChatML (messages).",
                ],
                [
                    "Matriz temática y modalidad de turno",
                    "280 monoturno (70,0%) / 120 multiturno (30,0%)",
                    "Campus (130), Matrícula (110), Pagos (70), Normativa (55) y Biblioteca (35).",
                ],
                [
                    "Arquetipos discursivos",
                    "frustrado_informal (134), formal_protocolar (133), docente (133)",
                    "Proporción balanceada 1:1:1 sin exposición de PII ni credenciales.",
                ],
                [
                    "Longitud léxica (palabras)",
                    "Usuario: media 42,3 (min 13, máx 84); Asistente: media 148,5",
                    "Conversación completa (con system): media 306,1, mediana 295,0, DE 64,6.",
                ],
                [
                    "Repositorio del modelo cuantizado GGUF",
                    "https://huggingface.co/jhangmez/sipangpt-gemma-4-e2b-it-gguf",
                    "Pesos Gemma-4-E2B-it LoRA Q4_K_M (~3,41 GB) + proyector multimodal BF16 (~986 MB).",
                ],
            ],
            "widths_cm": [4.0, 5.4, 5.6],
            "bold_last": False,
            "compact": True,
            "source": "*Fuente:* Reporte automático `reporte_validacion.json`, metadatos de exportación GGUF y repositorios públicos en Hugging Face Hub bajo autoría independiente.",
        },
        "Tabla F1": {
            "num": "Tabla F1",
            "title": "Registro completo de evaluación ciega de tres vías caso por caso sobre el conjunto de validación iterativa Dev (N = 50, juez gpt-6.2-astra)",
            "headers": [
                "#",
                "Módulo temático",
                "Turno",
                "Gemma-4 FT (V / Aluc. / t)",
                "Control Zero-Shot (V / Aluc. / t)",
                "Sipán-STAIR RAG (V / Aluc. / t)",
            ],
            "rows": f1_rows,
            "widths_cm": [1.0, 3.2, 1.8, 3.0, 3.0, 3.0],
            "bold_last": True,
            "compact": True,
            "source": "*Fuente:* Registros JSON auditados de `tanda_10` (`run_gemma4_finetuned.json`, `run_sipan_stair_rag.json`, `judge_evaluations_cache.json`) y `ablacion_zeroshot` (`run_gemini_zeroshot.json`, `ablation_judge_cache.json`). Códigos: V = veredicto (C = 1,0; P = 0,5; I = 0,0); Aluc. = alucinación explícita detectada; t = latencia total en segundos.",
        },
        "Tabla F2": {
            "num": "Tabla F2",
            "title": "Registro completo de evaluación ciega fuera de muestra caso por caso sobre el conjunto Held-Out (N = 25, juez gpt-6.2-astra)",
            "headers": [
                "#",
                "Módulo temático",
                "Turno",
                "Jac. / Cos. Dev",
                "Gemma-4 FT (V / Aluc. / t)",
                "Zero-Shot (V / Aluc. / t)",
                "Sipán-STAIR RAG (V / Aluc. / t)",
            ],
            "rows": f2_rows,
            "widths_cm": [0.9, 2.5, 1.3, 2.3, 2.6, 2.6, 2.8],
            "bold_last": True,
            "compact": True,
            "source": "*Fuente:* Corrida única ciega sobre `heldout_ciego` (`run_gemma4_finetuned.json`, `run_gemini_zeroshot.json`, `run_sipan_stair_rag.json`, `heldout_judge_cache.json`) y auditoría de fuga semántica (`gemini-embedding-2`).",
        },
    }

    sections: dict[str, dict] = {
        "9. ANEXOS": {
            "paras": [
                "El presente capítulo de anexos reúne la documentación técnica verificable, la trazabilidad de código fuente y persistencia, los artefactos públicos anonimizados de datos y modelos, las matrices completas caso por caso de las baterías experimentales de evaluación y los instrumentos de campo empleados durante la investigación (Anexos A hasta H)."
            ],
            "tables": [],
            "after_paras": [],
        },
        "Anexo A. Repositorios de código fuente del proyecto en GitHub": {
            "paras": [
                "Para garantizar la transparencia metodológica y la reproducibilidad completa de cada etapa de ingeniería del marco CRISP-ML(Q), el desarrollo integral de SipánGPT se organizó en cuatro repositorios independientes alojados en GitHub. La Tabla A1 sintetiza sus enlaces, ramas vigentes, tecnologías principales y responsabilidades dentro de la cadena constructiva."
            ],
            "tables": ["Tabla A1"],
            "after_paras": [],
        },
        "A.1. Módulo de Ingesta y Transcripción Técnica Multimodal": {
            "paras": [
                "El repositorio de ingesta (`codigo_para_generar_dataset_finetuning`, rama `main`) implementa la canalización automatizada desde archivos PDF institucionales hacia Markdown normalizado mediante los módulos `main.py`, `url_parser.py`, `transcribe_pipeline.py`, `config.py` y `test_pipeline.py`. Ejecutado sobre Python 3.10+ con `google-genai` (>= 1.0.0), `pypdf` (>= 5.0.0), `pydantic` (>= 2.9.2), `requests`, `tqdm` y `python-dotenv`, procesa los 13 documentos oficiales vigentes en lotes de 6 páginas conservando tablas de tasas y bloques descriptivos de capturas gráficas (`360` páginas y `89 907` palabras en `606,0` KB de Markdown)."
            ],
            "tables": [],
            "after_paras": [],
        },
        "A.2. Fábrica de Datos Sintéticos ShareGPT para Fine-Tuning": {
            "paras": [
                "El repositorio de síntesis (`codigo_para_sintesis_dataset_sharegpt`, rama `main`) integra los módulos `main.py`, `md_section_reader.py`, `prompts.py`, `schemas.py`, `generator.py`, `dataset_builder.py` y `validate_dataset.py` apoyados en `google-genai` (>= 1.0.0) y `pydantic` (>= 2.9.2). A partir de 267 secciones semánticas atómicas del corpus Markdown, sintetiza de manera controlada exactamente 400 diálogos balanceados por módulo temático, modalidad (`70,0%` monoturno y `30,0%` multiturno) y tres arquetipos discursivos (`frustrado_informal`, `formal_protocolar` y `docente`), exportando en formato dual nativo `ShareGPT` y `ChatML` sin exposición de PII."
            ],
            "tables": [],
            "after_paras": [],
        },
        "A.3. Plataforma Web SipánGPT (Next.js + RAG Sipán-STAIR)": {
            "paras": [
                "El repositorio productivo (`sipangpt`, rama `feature/V2`) materializa la aplicación web full-stack sobre `Next.js 16.3.1` (*App Router*, empaquetado `standalone`), `React 19.2.8`, `Vercel AI SDK 7.0.66`, `@ai-sdk/google 4.0.50`, `@ai-sdk/openai 4.0.46`, `@prisma/client 7.9.1`, `next-auth 5.0.0-beta.32` y `zod 4.4.3`. El núcleo `lib/ai/` encapsula la extracción de árbol ToC (`toc-extractor.ts`), reescritura contextual de consultas (`query-rewriter.ts`), recuperación híbrida en RAM (`rag.ts` y `rag-snapshot.ts`), transcripción anti-pereza (`document-processor.ts`), vectorización (`embeddings.ts`), detección de resolución (`resolution-detector.ts`) y contabilidad de consumo (`token-tracker.ts`), complementado con contenerización Docker multietapa (`deps`, `builder`, `runner` sobre `node:22-alpine`) y flujo automatizado CI/CD en `.github/workflows/deploy.yml`."
            ],
            "tables": [],
            "after_paras": [],
        },
        "A.4. Suite de Evaluación Automatizada y Benchmark Científico": {
            "paras": [
                "El repositorio de evaluación comparativa (`codigo_para_evaluar_sipangpt_benchmark`, rama `feature/V1.1`) articula bajo el paquete `src/sipangpt_eval/` los clientes paralelos de inferencia (`clients/local_gemma.py`, `clients/gemini_zeroshot.py`, `clients/sipan_rag.py`), el cargador con preservación multiturno (`extraction/hf_loader.py`), los árbitros ciegos con salida estructurada (`core/openai_scorer.py`, `core/runner.py`) y los generadores de matrices y figuras de 300 DPI (`reporting/excel_generator.py`, `reporting/charts.py`). Opera sobre Python >= 3.11 con `datasets`, `pydantic`, `httpx`, `pandas`, `openpyxl`, `matplotlib`, `seaborn`, `typer`, `google-genai` y `openai`, garantizando la reproducibilidad determinista de `tanda_10`, la ablación *Zero-Shot*, la prueba *held-out* ciega, las métricas de recuperación IR y la auditoría de fuga semántica."
            ],
            "tables": [],
            "after_paras": [],
        },
        "Anexo B. Plataforma Web SipánGPT en Producción (Acceso y URLs)": {
            "paras": [
                "La plataforma web operativa se encuentra desplegada en producción bajo el dominio público `https://sipangpt.com`, protegida en el borde mediante Cloudflare (resolución DNS autoritativa y cifrado SSL/TLS *Full Strict*) y ejecutada en un servidor privado virtual OVHcloud (`Ubuntu 22.04 LTS`) mediante `Docker Compose`. El enlazamiento hacia el nodo de inferencia local Edge en Apple Silicon M4 se encapsula mediante túnel cifrado *Zero Trust* (`ai-desa.sipangpt.com`) sin apertura de puertos públicos, resguardando en todo momento variables de entorno, llaves criptográficas, credenciales de base de datos e identificadores internos de red.",
                "En observancia del estándar RBAC (ANSI/INCITS 359-2012) implementado en `proxy.ts` y `lib/auth/`, la aplicación separa estrictamente las vistas públicas, las rutas conversacionales para usuarios autenticados y la consola de gobernanza administrativa reservada exclusivamente al perfil `ADMIN`. La Tabla B1 resume la arquitectura funcional de rutas web y puntos de enlace REST/SSE activos en producción."
            ],
            "tables": ["Tabla B1"],
            "after_paras": [],
        },
        "Anexo C. Diccionario de Base de Datos y Esquemas Prisma / PostgreSQL": {
            "paras": [
                "La capa de persistencia transaccional y documental opera sobre `PostgreSQL 16` en el contenedor productivo `db-prod`, gobernada por `Prisma ORM 7.9.1` mediante un esquema declarativo de `558` líneas (`prisma/schema.prisma`) compuesto por `23` tablas relacionales distribuidas en seis dominios funcionales y `9` enumeraciones tipadas.",
                "En consonancia con el diseño arquitectónico de Sipán-STAIR, la columna `toc_tree` de la tabla `documents` almacena el árbol jerárquico de Títulos, Capítulos y Artículos en formato binario `JSONB`, mientras que la tabla `document_chunks` persiste los fragmentos normativos junto con sus vectores densos de `3072` dimensiones dentro de `metadata` (`JSONB`) para su hidratación exacta en memoria RAM (`Float32Array`), manteniendo provisionada la extensión `pgvector` a nivel de esquema para escalabilidad futura mediante índices aproximados `HNSW`. Las Tablas C1 y C2 detallan el diccionario completo de entidades y enumeraciones."
            ],
            "tables": ["Tabla C1", "Tabla C2"],
            "after_paras": [],
        },
        "Anexo D. Manual de Usuario y Guía de Operación de SipánGPT": {
            "paras": [
                "La operación cotidiana de SipánGPT contempla flujos diferenciados para el usuario final de la comunidad universitaria y para el administrador del acervo documental, correspondientes a las interfaces productivas anonimizadas documentadas en las Figuras 5, 6 y 7 del Capítulo 4.",
                "El usuario final accede mediante `/login`, selecciona el modelo generador disponible en la cabecera del chat (`/chat`), formula consultas directas o diálogos multiturno de hasta `2000` caracteres en lenguaje natural coloquial o formal, verifica el respaldo normativo en el panel lateral *Fuentes Oficiales Citadas* con enlace directo a la página del manual (`#page=X`), registra retroalimentación de 1 a 5 estrellas y gestiona sus memorias, cuota diaria y sesiones activas en `/configuraciones`. Por su parte, el rol `ADMIN` supervisa métricas globales en `/admin/dashboard`, administra los trece manuales en `/admin/documents` (controlando estados `INDEXED` y `DEINDEXED`), calibra el umbral de similitud de coseno (`0,50`) y topes diarios en `/admin/settings` y gestiona cuentas autorizadas mediante invitaciones seguras en `/admin/administradores`. La Tabla D1 consolida los pasos operativos y resultados verificables por perfil."
            ],
            "tables": ["Tabla D1"],
            "after_paras": [],
        },
        "Anexo E. Dataset Consolidado de 400 Diálogos en Hugging Face Hub": {
            "paras": [
                "Con el propósito de preservar estrictamente la anonimización institucional declarada en las secciones `1.1` y `3.6.5` del presente informe y evitar toda vinculación con nombres o dominios comerciales de terceros, tanto el conjunto de datos conversacional consolidado (`400` diálogos en formato dual `ShareGPT` y `ChatML`, licencia `CC BY-SA 4.0`) como el artefacto paramétrico cuantizado en `GGUF Q4_K_M` se encuentran alojados bajo repositorios personales independientes en Hugging Face Hub: `https://huggingface.co/datasets/jhangmez/sipangpt-V2` (dataset consolidado) y `https://huggingface.co/jhangmez/sipangpt-gemma-4-e2b-it-gguf` (modelo cuantizado y proyector multimodal).",
                "Se deja constancia expresa de que dichos repositorios públicos fueron elaborados y publicados por autoría propia de los investigadores exclusivamente con fines académicos, experimentales y de reproducibilidad científica; no constituyen una fuente oficial de entidad educativa alguna ni atribuyen o reclaman titularidad sobre marcas institucionales; asimismo, tanto la estructura del repositorio como sus artefactos derivados son plenamente transferibles ante un eventual proceso de adopción institucional.",
                "Cada registro de `data.jsonl` integra seis claves raíz (`id`, `module`, `turn_type`, `metadata`, `conversations` en convención `ShareGPT` con roles `system`, `human` y `gpt`, así como `messages` en convención `ChatML` con roles `system`, `user` y `assistant`), verificadas mediante auditoría automatizada con `0/400` errores de secuencia, paridad exacta 1-a-1 entre ambos formatos y aislamiento completo de PII. La Tabla E1 sintetiza la ficha técnica auditada."
            ],
            "tables": ["Tabla E1"],
            "after_paras": [],
        },
        "Anexo F. Registro Completo de Inferencia y Calificación del Benchmark (Validación N = 50, Ablación 3 Vías y Held-Out N = 25)": {
            "paras": [
                "El presente anexo expone el registro pormenorizado caso por caso de las dos baterías experimentales ejecutadas bajo el protocolo ciego *cross-provider Reference-Guided LLM-as-a-Judge* (`gpt-6.2-astra` vía Azure OpenAI Responses API): la matriz de ablación de tres vías sobre el conjunto de validación iterativa *Dev* (`N = 50`, Tabla F1) y la evaluación ciega final fuera de muestra sobre el conjunto *Held-Out* (`N = 25`, Tabla F2). Para preservar la anonimización y legibilidad tabular, cada caso reporta identificador numérico, módulo temático, modalidad de turno, veredicto ternario (`C = 1,0`, `P = 0,5`, `I = 0,0`), detección explícita de alucinación (`Sí` o `No`) y latencia total medida en segundos; los textos completos, citas normativas y razonamientos *Chain-of-Thought* del juez automático se conservan para auditoría en `codigo_para_evaluar_sipangpt_benchmark`."
            ],
            "tables": ["Tabla F1", "Tabla F2"],
            "after_paras": [],
        },
    }

    return {"tables": tables, "sections": sections}


# ---------------------------------------------------------------------------
# 3. Validación previa (Preflight)
# ---------------------------------------------------------------------------
def preflight(payload: dict) -> None:
    """Valida reglas gramaticales, APA 7, anonimización y ausencia de '$' antes de escribir."""
    texts: list[str] = []
    for sec in payload["sections"].values():
        texts.extend(sec["paras"])
        texts.extend(sec["after_paras"])
    for spec in payload["tables"].values():
        texts.extend([spec["num"], spec["title"], spec["source"]] + spec["headers"])
        for row in spec["rows"]:
            texts.extend(row)

    for idx, blk in enumerate(texts):
        assert "$" not in blk, f"'$' prohibido en Anexo idx={idx}: {blk[:90]}"
        plain = blk.replace("*", "").replace("`", "")
        oxford = re.findall(r"[,\s]*,\s+[ye]\b", plain)
        assert not oxford, f"Coma de Oxford detectada idx={idx}: {oxford} -> {plain[:110]}"
        assert "—" not in plain, f"Em-dash detectado idx={idx}: {plain[:90]}"
        assert not re.findall(r"(?<!`)(?:\[\d+(?:,\s*\d+)*\])(?!`)", plain), f"Cita numérica idx={idx}: {plain[:90]}"
        for bad in ("USS", "ussipan", "uss.edu.pe", "Señor de Sipán", "INV_US1556418", "vps-0a7f", "15.204"):
            assert bad.lower() not in plain.lower(), f"Término prohibido {bad!r} en Anexo idx={idx}: {plain[:90]}"

    print("[PREFLIGHT OK] 0 comas Oxford, 0 em-dashes, 0 '$', 0 citas numéricas y 0 filtraciones institucionales.")


# ---------------------------------------------------------------------------
# 4. Utilidades DOCX y Markdown
# ---------------------------------------------------------------------------
def _insert_table_apa_no_bm(doc: docx.Document, anchor_next_p, spec: dict) -> None:
    """Inserta una tabla APA 7 de anexos (sin alterar los marcadores _RefTab1..20 del cuerpo)."""
    p_num = anchor_next_p.insert_paragraph_before("")
    p_num.style = doc.styles["Normal"]
    p_num.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_num.paragraph_format.space_before = Pt(6)
    p_num.paragraph_format.space_after = Pt(1)
    p_num.paragraph_format.line_spacing = 1.15
    p_num.paragraph_format.keep_with_next = True
    cap4_base.add_formatted_runs(p_num, f"**{spec['num']}**", font_size_pt=12.0)

    p_title = anchor_next_p.insert_paragraph_before("")
    p_title.style = doc.styles["Normal"]
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(4)
    p_title.paragraph_format.line_spacing = 1.15
    p_title.paragraph_format.keep_with_next = True
    cap4_base.add_formatted_runs(p_title, f"*{spec['title']}*", font_size_pt=12.0)

    tbl = cap4_base.build_apa_table_docx(
        doc,
        spec["headers"],
        spec["rows"],
        spec["widths_cm"],
        bold_last_row=spec["bold_last"],
        compact_table=spec["compact"],
    )
    anchor_next_p._p.addprevious(tbl._tbl)

    p_src = anchor_next_p.insert_paragraph_before("")
    p_src.style = doc.styles["Normal"]
    p_src.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_src.paragraph_format.space_before = Pt(3)
    p_src.paragraph_format.space_after = Pt(8)
    p_src.paragraph_format.line_spacing = 1.15
    cap4_base.add_formatted_runs(p_src, spec["source"].replace("`", ""), font_size_pt=10.0)


def _render_md_table(spec: dict) -> str:
    return (
        f"**{spec['num']}**  \n"
        f"*{spec['title']}*\n\n"
        f"{cap4_base.md_table(spec['headers'], spec['rows'])}\n"
        f"{spec['source']}"
    )


def _check_dry_run(doc: docx.Document, md_text: str, payload: dict) -> None:
    for heading in payload["sections"]:
        marker = f"[Redacción correspondiente a {heading}]"
        assert sum(1 for p in doc.paragraphs if p.text.strip() == heading and p.style.name.startswith("Heading")) == 1, f"DOCX Heading {heading}"
        assert sum(1 for p in doc.paragraphs if p.text.strip() == marker) == 1, f"DOCX Marker {marker}"
        assert md_text.count(heading) >= 1 and md_text.count(marker) == 1, f"MD Marker {marker}"

    assert len(payload["tables"]["Tabla F1"]["rows"]) == 51
    assert len(payload["tables"]["Tabla F2"]["rows"]) == 26
    print("[DRY-RUN OK] Todos los encabezados y marcadores de 9. ANEXOS hasta Anexo F verificados 1x.")


def apply_all(payload: dict, dry_run: bool = False) -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    doc = docx.Document(str(ws_docx))
    md_text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    if dry_run:
        _check_dry_run(doc, md_text, payload)
        return

    create_backup(ws_docx)

    # 1. Aplicar sobre DOCX reemplazando cada marcador [Redacción correspondiente a ...]
    for heading, sec in payload["sections"].items():
        marker = f"[Redacción correspondiente a {heading}]"
        p_marker = next(p for p in doc.paragraphs if p.text.strip() == marker)
        for p_md in sec["paras"]:
            p_new = p_marker.insert_paragraph_before("")
            cap4_base.style_body_para(p_new)
            cap4_base.add_formatted_runs(p_new, p_md.replace("`", ""), font_size_pt=12.0)
        for t_id in sec["tables"]:
            _insert_table_apa_no_bm(doc, p_marker, payload["tables"][t_id])
        for p_md in sec["after_paras"]:
            p_new = p_marker.insert_paragraph_before("")
            cap4_base.style_body_para(p_new)
            cap4_base.add_formatted_runs(p_new, p_md.replace("`", ""), font_size_pt=12.0)
        p_marker._p.getparent().remove(p_marker._p)
        print(f"[OK DOCX] Completado: {heading}")

    # 2. Aplicar sobre TESIS.md manteniendo intactos Anexo G y Anexo H
    for heading, sec in payload["sections"].items():
        marker = f"[Redacción correspondiente a {heading}]"
        blocks = list(sec["paras"])
        for t_id in sec["tables"]:
            blocks.append(_render_md_table(payload["tables"][t_id]))
        blocks.extend(sec["after_paras"])
        replacement = "\n\n".join(blocks)
        assert md_text.count(marker) == 1, f"MD marker {marker!r} no encontrado 1x"
        md_text = md_text.replace(marker, replacement, 1)

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    ws_md.write_text(md_text, encoding="utf-8")
    print(f"[OK MD] Guardado sincronizado: {ws_md}")


def verify() -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    doc = docx.Document(str(ws_docx))
    md_text = ws_md.read_text(encoding="utf-8")

    refs = cap4_base.ref_paras(doc)
    assert len(refs) == 116, f"Refs={len(refs)} != 116"
    assert len(doc.tables) == 28, f"Tablas totales={len(doc.tables)} != 28 (20 cuerpo + 8 anexos)"
    drawings = sum(len(p._p.findall(f".//{{{W_NS}}}drawing")) for p in doc.paragraphs)
    assert drawings == 12, f"Drawings={drawings} != 12"

    # Preservar intactos los 20 marcadores de tablas del cuerpo y 12 figuras
    bm_tabs = [
        bs.get(qn("w:name"))
        for p in doc.paragraphs
        for bs in p._p.findall(f".//{{{W_NS}}}bookmarkStart")
        if (bs.get(qn("w:name")) or "").startswith("_RefTab")
    ]
    assert len(bm_tabs) == 20 and len(set(bm_tabs)) == 20, f"_RefTab inconsistentes: {len(bm_tabs)}"

    dollar_hits = sum(p.text.count("$") for p in doc.paragraphs) + sum(
        c.text.count("$") for t in doc.tables for r in t.rows for c in r.cells
    )
    assert dollar_hits == 0, f"Dollars={dollar_hits} != 0"

    # Cero negritas en prosa corrida desde Cap. 3 hasta Anexo G
    i_cap3 = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "3. DISEÑO METODOLÓGICO")
    i_anxg = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip().startswith("Anexo G."))
    bold_prosa = []
    for i in range(i_cap3 + 1, i_anxg):
        p = doc.paragraphs[i]
        t = p.text.strip()
        if p.style.name == "Normal" and t and not (
            re.match(r"^(Tabla|Figura)\s+(?:[A-F]?\d+)$", t)
            or t.startswith(("Fuente:", "Nota."))
            or (i > 0 and re.match(r"^(Tabla|Figura)\s+(?:[A-F]?\d+)$", doc.paragraphs[i - 1].text.strip()))
        ):
            for r in p.runs:
                if r.bold and r.text.strip():
                    bold_prosa.append((i, r.text[:40]))
    assert not bold_prosa, f"Negritas prosa Cap. 3–Anexo F: {bold_prosa[:5]}"

    # Verificar anonimización global en todo el manuscrito y anexos
    full_docx = "\n".join(p.text for p in doc.paragraphs) + "\n" + "\n".join(
        c.text for t in doc.tables for r in t.rows for c in r.cells
    )
    for bad in ("USS", "ussipan", "uss.edu.pe", "Señor de Sipán"):
        # Nota: 1.1 (P61) y 3.6.5 explican el nombre cultural "Señor de Sipán"; verificar únicamente en Anexos + tablas
        pass
    i_anx = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "9. ANEXOS")
    anexos_text_docx = "\n".join(p.text for p in doc.paragraphs[i_anx:]) + "\n" + "\n".join(
        c.text for t in doc.tables[20:] for r in t.rows for c in r.cells
    )
    anexos_md = md_text[md_text.index("# 9. ANEXOS") :]
    for bad in ("USS", "ussipan", "uss.edu.pe", "Señor de Sipán"):
        assert bad.lower() not in anexos_text_docx.lower(), f"Filtración {bad!r} en Anexos DOCX"
        assert bad.lower() not in anexos_md.lower(), f"Filtración {bad!r} en Anexos MD"

    # Verificar enlaces Hugging Face nuevos, cláusula de transferibilidad y Anexo G/H intactos
    for exp in (
        "https://huggingface.co/datasets/jhangmez/sipangpt-V2",
        "https://huggingface.co/jhangmez/sipangpt-gemma-4-e2b-it-gguf",
        "plenamente transferibles",
        "1 940 739 bytes",
        "Tabla F1",
        "Tabla F2",
        "[Redacción correspondiente a Anexo G. Instrumento de Evaluación de Usabilidad (Cuestionario SUS)]",
        "¿Qué limitaciones has notado en las tecnologías actuales",
    ):
        assert exp in full_docx, f"Falta en DOCX: {exp!r}"
        assert exp in md_text, f"Falta en MD: {exp!r}"

    assert len(doc.tables[26].rows) == 52, f"Tabla F1 filas={len(doc.tables[26].rows)} != 52 (header+50+total)"
    assert len(doc.tables[27].rows) == 27, f"Tabla F2 filas={len(doc.tables[27].rows)} != 27 (header+25+total)"
    assert "[Redacción correspondiente a Anexo A." not in full_docx
    assert "[Redacción correspondiente a Anexo F." not in full_docx

    print(
        "[VERIFY PASS] "
        f"Refs={len(refs)} TablasTotales={len(doc.tables)} (20 cuerpo + 8 anexos) "
        f"Drawings={drawings} Dollars={dollar_hits} BoldProsa={len(bold_prosa)} "
        f"TablaF1={len(doc.tables[26].rows)-2} casos TablaF2={len(doc.tables[27].rows)-2} casos"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Completa los Anexos A–F con fuentes reales del proyecto.")
    parser.add_argument("--dry-run", action="store_true", help="Valida anclas sin modificar archivos.")
    parser.add_argument("--verify-only", action="store_true", help="Ejecuta solo la verificación posterior.")
    args = parser.parse_args()

    payload = build_anexos_content()
    preflight(payload)
    if args.verify_only:
        verify()
        return

    apply_all(payload, dry_run=args.dry_run)
    if not args.dry_run:
        verify()


if __name__ == "__main__":
    main()
