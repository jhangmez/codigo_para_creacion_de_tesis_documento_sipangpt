"""
Generador idempotente y reproducible de los 4 documentos oficiales del proyecto provisional (V2):
1. CONSTANCIA_ACEPTACION_ASESOR_PROVISIONAL.docx (desde plantilla oficial, asesor y firma en blanco)
2. SOLICITUD_ASIGNACION_JURADO_GOMEZ_PADILLA.docx (desde plantilla oficial + datos_personales.local.json)
3. SOLICITUD_ASIGNACION_JURADO_PANTALEON_SIRLOPU.docx (desde plantilla oficial + datos_personales.local.json)
4. PROYECTO_DE_INVESTIGACION_PROVISIONAL.docx + espejo .md (desde ESQUEMA DE PROYECTO DE INVESTIGACION.docx)

Todos los documentos administrativos se guardan en `projects/provisional/archivos_a_enviar/` (gitignored),
y el anteproyecto + su espejo Markdown se guardan en `projects/provisional/anteproyecto/`.
"""

from __future__ import annotations

import copy
import json
import re
import shutil
import sys
from pathlib import Path

import docx
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

PROJECT_DIR = Path(__file__).resolve().parent.parent
REPO_ROOT = PROJECT_DIR.parent.parent
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from core.audit import audit_text_content  # noqa: E402
from core.docx_builder import (  # noqa: E402
    add_formatted_runs,
    build_apa_table_docx,
    md_table,
    sort_key_apa,
    strip_all_children_except_ppr,
    style_body_para,
)
from core.hyperlinks import convert_all_urls_to_hyperlinks, verify_hyperlinks  # noqa: E402

PLANTILLAS_DIR = PROJECT_DIR / "plantillas"
OUTGOING_DIR = PROJECT_DIR / "archivos_a_enviar"
ANTEPROYECTO_DIR = PROJECT_DIR / "anteproyecto"
LOCAL_PII_PATH = PROJECT_DIR / "datos_personales.local.json"
LEGACY_TESIS_MD = REPO_ROOT / "projects" / "ISV24025" / "TESIS.md"

TITULO_OFICIAL = (
    "Asistente conversacional basado en recuperación jerárquica híbrida "
    "contrastado con ajuste fino local para soporte de TI en una universidad privada de Lambayeque"
)
TITULO_MAYUS = TITULO_OFICIAL.upper()


def load_personal_data() -> dict:
    """Carga los datos personales desde `datos_personales.local.json` (gitignored)."""
    if not LOCAL_PII_PATH.exists():
        raise FileNotFoundError(
            f"Falta {LOCAL_PII_PATH}. Copie datos_personales.example.json a "
            "datos_personales.local.json y complete los datos reales antes de generar las solicitudes."
        )
    return json.loads(LOCAL_PII_PATH.read_text(encoding="utf-8"))


def _set_cell_text_preserve_style(cell, lines: list[str], bold: bool = False, italic: bool = True) -> None:
    """Reemplaza el contenido textual de una celda preservando fuente base y estilo de la plantilla."""
    tpl_rpr = None
    if cell.paragraphs and cell.paragraphs[0].runs:
        tpl_rpr = copy.deepcopy(cell.paragraphs[0].runs[0]._r.find(qn("w:rPr")))

    while len(cell.paragraphs) > 1:
        cell._tc.remove(cell.paragraphs[-1]._p)

    for idx, line in enumerate(lines or [""]):
        p = cell.paragraphs[0] if idx == 0 else cell.add_paragraph()
        if idx == 0:
            strip_all_children_except_ppr(p)
        else:
            p.alignment = cell.paragraphs[0].alignment
        if not line:
            continue
        r = p.add_run(line)
        if tpl_rpr is not None:
            r._r.insert(0, copy.deepcopy(tpl_rpr))
        r.bold = bold
        r.italic = italic


def build_constancia_asesor(pdata: dict) -> Path:
    """Genera CONSTANCIA_ACEPTACION_ASESOR_PROVISIONAL.docx desde la plantilla oficial."""
    tpl = PLANTILLAS_DIR / "CONSTANCIA DE ACEPTACION COMO ASESOR DE PROYECTO DE INVESTIGACION.docx"
    doc = docx.Document(str(tpl))

    # P[4]: Título de la constancia sin paréntesis de instrucción
    p4 = doc.paragraphs[4]
    p4.text = ""
    r4 = p4.add_run(
        "CONSTANCIA DE ACEPTACION COMO ASESOR DE PROYECTO DE INVESTIGACION "
        "PARA OBTENER EL TÍTULO PROFESIONAL"
    )
    r4.bold = True
    r4.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)

    # P[5]: Número de constancia en blanco o con valor configurado
    p5 = doc.paragraphs[5]
    p5.text = ""
    num_const = pdata.get("numero_constancia", "").strip()
    r5 = p5.add_run(f"NÚMERO DE CONSTANCIA: {num_const}" if num_const else "NÚMERO DE CONSTANCIA: ")
    r5.bold = True
    r5.font.color.rgb = RGBColor(0x1F, 0x38, 0x64)

    tbl = doc.tables[0]
    autores_constancia = [a["nombre_constancia"] for a in pdata["autores"]]
    asesor = pdata.get("asesor_nombre", "").strip()

    # Fila 0: Nombre docente vacío si aún no se asigna asesor
    _set_cell_text_preserve_style(tbl.rows[0].cells[1], [asesor] if asesor else [""], bold=False, italic=True)
    # Fila 1: Acepto ser asesor de los bachilleres:
    _set_cell_text_preserve_style(tbl.rows[1].cells[0], ["Acepto ser asesor de los bachilleres:"], bold=True, italic=True)
    _set_cell_text_preserve_style(tbl.rows[1].cells[1], autores_constancia, bold=False, italic=True)
    # Fila 2: Escuela profesional
    _set_cell_text_preserve_style(tbl.rows[2].cells[1], ["Ingeniería de Sistemas"], bold=False, italic=True)
    # Fila 3: Quienes presentan el proyecto
    _set_cell_text_preserve_style(tbl.rows[3].cells[0], ["Quienes presentan el proyecto:"], bold=True, italic=True)
    _set_cell_text_preserve_style(tbl.rows[3].cells[1], [TITULO_MAYUS], bold=False, italic=True)
    # Fila 4: Requisito
    _set_cell_text_preserve_style(
        tbl.rows[4].cells[0],
        ["Como requisito para obtener el Título profesional en:"],
        bold=True,
        italic=True,
    )
    _set_cell_text_preserve_style(tbl.rows[4].cells[1], ["Ingeniero de Sistemas"], bold=False, italic=True)
    # Fila 6: Fecha
    _set_cell_text_preserve_style(tbl.rows[6].cells[1], [pdata["fecha_corta"]], bold=False, italic=True)
    # Fila 8: Rúbrica escaneada vacía
    _set_cell_text_preserve_style(tbl.rows[8].cells[1], [""], bold=False, italic=True)

    out_path = OUTGOING_DIR / "CONSTANCIA_ACEPTACION_ASESOR_PROVISIONAL.docx"
    doc.save(str(out_path))
    return out_path


def _set_solicitud_para(p, segments: list[tuple[str, bool, bool, bool]], align=None) -> None:
    """Reemplaza runs de un párrafo de Solicitud preservando fuente 10 pt."""
    strip_all_children_except_ppr(p)
    if align is not None:
        p.alignment = align
    for text, bold, italic, underline in segments:
        r = p.add_run(text)
        r.font.size = Pt(10)
        r.bold = bold
        r.italic = italic
        r.underline = underline


def build_solicitud_jurado(author: dict, pdata: dict) -> Path:
    """Genera una solicitud individual de asignación de jurado desde la plantilla oficial."""
    tpl = PLANTILLAS_DIR / "SOLICITUD ASIGNACION JURADO.docx"
    doc = docx.Document(str(tpl))
    ps = doc.paragraphs

    _set_solicitud_para(ps[0], [(pdata["anio_oficial"], True, False, False)], align=WD_ALIGN_PARAGRAPH.CENTER)
    _set_solicitud_para(ps[3], [("SOLICITO: ", True, False, False), ("DESIGNACION DE JURADO", False, False, False)], align=WD_ALIGN_PARAGRAPH.RIGHT)

    _set_solicitud_para(ps[5], [("Señor:", True, True, False)])
    director = pdata.get("director_ui_nombre", "").strip()
    if director:
        _set_solicitud_para(
            ps[6],
            [
                (f"{director}\n", True, True, False),
                ("DIRECTOR DE LA UNIDAD DE INVESTIGACIÓN", True, True, False),
            ],
        )
    else:
        _set_solicitud_para(ps[6], [("DIRECTOR DE LA UNIDAD DE INVESTIGACIÓN", True, True, False)])
    _set_solicitud_para(ps[7], [("FACULTAD DE INGENIERÍA CIVIL, DE SISTEMAS Y DE ARQUITECTURA (FICSA) - UNPRG", True, True, False)])
    _set_solicitud_para(ps[8], [("Presente.-", True, True, False)])

    _set_solicitud_para(ps[11], [(f"Yo {author['nombre_completo']}", False, False, False)])
    _set_solicitud_para(ps[12], [(f"Que soy {pdata['condicion']}", False, False, False)])
    _set_solicitud_para(ps[13], [("De la Escuela Profesional de Ingeniería de Sistemas,", False, False, False)])
    _set_solicitud_para(ps[14], [(f"Identificado con DNI. Nº {author['dni']},", False, False, False)])
    _set_solicitud_para(ps[15], [(f"con número telefónico N° {author['telefono']},", False, False, False)])
    _set_solicitud_para(ps[16], [(f"correo electrónico {author['correo']},", False, False, False)])
    _set_solicitud_para(ps[17], [("me presento ante usted con el debido respeto y expongo:", False, False, False)])

    # Eliminar texto de instrucción P[19]
    ps[19]._p.getparent().remove(ps[19]._p)

    # Refrescar lista de párrafos tras eliminar P[19] -> los índices >=20 bajaron en 1
    ps = doc.paragraphs
    _set_solicitud_para(ps[20], [("Que con la finalidad de poder obtener mi Título Profesional", False, False, False)])
    _set_solicitud_para(
        ps[21],
        [(
            f"por la modalidad de Proyecto de Investigación, presento mi Proyecto de Investigación Titulado: "
            f"{TITULO_MAYUS}, registrado con código de la Unidad de Investigación "
            f"{pdata['codigo_proyecto_solicitud']}, con la finalidad que se designe jurado para aprobar el proyecto.",
            False,
            False,
            False,
        )],
    )
    _set_solicitud_para(ps[24], [(pdata["fecha_texto"], False, False, False)], align=WD_ALIGN_PARAGRAPH.RIGHT)
    _set_solicitud_para(ps[28], [("_____________________________________", False, False, False)], align=WD_ALIGN_PARAGRAPH.CENTER)
    _set_solicitud_para(ps[29], [(author["nombre_completo"], False, False, False)], align=WD_ALIGN_PARAGRAPH.CENTER)
    _set_solicitud_para(ps[30], [(f"DNI N.° {author['dni']}", False, False, False)], align=WD_ALIGN_PARAGRAPH.CENTER)

    out_path = OUTGOING_DIR / f"SOLICITUD_ASIGNACION_JURADO_{author['slug_archivo']}.docx"
    doc.save(str(out_path))
    return out_path


# =========================================================================
# CONTENIDO DEL PROYECTO DE INVESTIGACIÓN (ANTEPROYECTO V2 — EN FUTURO)
# =========================================================================

CITED_REF_PREFIXES: list[str] = [
    "Adamopoulou, E., & Moussiades, L. (2020).",
    "Anaya Sánchez, J. D., & Rodríguez Mendoza, M. A. (2026).",
    "Apple Inc. (2024).",
    "Asgari, E., Montaña-Brown, N.,",
    "Auth.js. (2026, 11 de junio).",
    "AXELOS. (2019).",
    "Babar, Z., Paul, R.,",
    "Banu, A. (2023).",
    "Barati, I., Amiri, M., & Faili, H. (2025).",
    "Brooke, J. (1996).",
    "Brown, A., Roman, M., & Devereux, B. (2025).",
    "Campbell, S., Greenwood, M.,",
    "Cloudflare, Inc. (2026).",
    "Coleman, J., & Vacanti, D. (2025).",
    "Cormack, G. V., Clarke, C. L. A., & Büttcher, S. (2009).",
    "Dawadi, S., Shrestha, S., & Giri, R. A. (2021).",
    "Docker Inc. (2026a).",
    "Docker Inc. (2026b).",
    "Fawcett, T. (2006).",
    "Fielding, R. T. (2000).",
    "Følstad, A., Araujo, T.,",
    "Gao, Y., Xiong, Y.,",
    "Garg, S., & Mittal, G. (2026).",
    "Gelibolu, M. F. (2026).",
    "Gemma Team. (2024).",
    "Gerganov, G. (2024).",
    "GitHub, Inc. (2026).",
    "Google. (2026).",
    "Gu, J., Jiang, X.,",
    "Hannun, A., Digani, J.,",
    "Hartono, C., Pratama, A. R., & Wibirama, S. (2025).",
    "Hickson, I. (2015).",
    "Hu, E. J., Shen, Y.,",
    "InterNational Committee for Information Technology Standards. (2012).",
    "International Organization for Standardization. (2023).",
    "Kane, A. (2024).",
    "Kim, J. (2025, 9 de agosto).",
    "Kumar, V., Pulivarthi, M.,",
    "Lewis, P., Perez, E.,",
    "Lopez Huaringa, R. E., & Segura Ramos, E. J. (2023).",
    "Malkov, Y. A., & Yashunin, D. A. (2020).",
    "Martin, R. C. (2017).",
    "Meta Platforms. (2024, 5 de diciembre).",
    "Microsoft. (2026).",
    "Ministerio de Justicia y Derechos Humanos del Perú. (2024, 30 de noviembre).",
    "Musayón Huamán, J. (2023).",
    "Neumann, A. T., Yin, Y.,",
    "Neupane, S., Basyal, S., & Subedi, N. (2024).",
    "Okonkwo, C. W., & Ade-Ibijola, A. (2021).",
    "Ollama. (2024).",
    "OpenAI. (2026).",
    "Parrales-Bravo, C. E., Chamba-Eras, L., & García-Peñalvo, F. J. (2024).",
    "PostgreSQL Global Development Group. (2024).",
    "Prisma Data. (2024).",
    "Promsiri, T., Wuittipappinyo, N., & Keerativutisest, V. (2025).",
    "Pydantic Services Inc. (2025).",
    "Quispe Castro, J. C. (2024).",
    "Robertson, S., & Zaragoza, H. (2009).",
    "Sarthi, P., Abdullah, S.,",
    "Schwartz, R., Dodge, J., Smith, N. A., & Etzioni, O. (2020).",
    "Serrano, J., Faustino, J.,",
    "Studer, S., Bui, T. B.,",
    "Unión Europea. (2024).",
    "Unsloth AI. (2024).",
    "Vaswani, A., Shazeer, N.,",
    "Veliz Maza, J. E., & Velásquez Fernández, A. A. (2024).",
    "Vercel. (2024).",
    "Xu, R., Samia, N. I., & Liu, H. (2026).",
    "Yu, C., Yan, J., & Cai, N. (2024).",
    "Zheng, L., Chiang, W.-L.,",
    "Zhou, Z., Chen, X.,",
    "Ziegler, I., Köksal, A., Elliott, D., & Schütze, H. (2025).",
]


def load_verified_references() -> list[str]:
    """Extrae literalmente de ISV24025/TESIS.md las referencias APA 7 citadas en el anteproyecto."""
    lines = LEGACY_TESIS_MD.read_text(encoding="utf-8").splitlines()
    start_idx = lines.index("# 8. REFERENCIAS") + 1
    end_idx = lines.index("# 9. ANEXOS")
    all_refs = [
        l.strip()
        for l in lines[start_idx:end_idx]
        if l.strip() and not l.strip().startswith("---")
    ]

    selected: list[str] = []
    for prefix in CITED_REF_PREFIXES:
        matches = [r for r in all_refs if r.startswith(prefix)]
        assert len(matches) == 1, f"Referencia ambigua o ausente para prefijo {prefix!r}: {matches}"
        selected.append(matches[0])

    return sorted(selected, key=sort_key_apa)


def build_anteproyecto_content() -> dict:
    """Construye la especificación completa del anteproyecto en tiempo futuro."""
    refs = load_verified_references()

    tabla_1 = {
        "num": "Tabla 1",
        "title": "Operacionalización de las variables de investigación",
        "headers": ["Variable", "Conceptualización", "Dimensiones", "Indicadores", "Instrumentos"],
        "widths_cm": [4.2, 6.3, 3.0, 5.9, 5.3],
        "compact": True,
        "total_dxa": 14003,
        "rows": [
            [
                "Variable Independiente (X): Asistente conversacional basado en recuperación jerárquica híbrida contrastado con ajuste fino local",
                "Sistema conversacional sobre modelos Transformer que articula un motor RAG jerárquico híbrido en nube vía API (poda ToC, KNN + BM25 + RRF y expansión contextual) contrastado experimentalmente con un modelo compacto local adaptado con LoRA y un control Zero-Shot (Kumar et al., 2026; Lewis et al., 2020).",
                "Desempeño técnico y fidelidad algorítmica",
                "Exactitud fáctica global (C = 1,0; P = 0,5; I = 0,0); tasa de fallos (% I); tasa de alucinaciones explícitas (%); latencia media (s); recuperación documental (DocRecall@K, MRR).",
                "Suite automatizada de ablación de tres vías en dos etapas (validación N = 50 y prueba ciega held-out N = 25) con arbitraje Reference-Guided LLM-as-a-Judge y registros cronometrados.",
            ],
            [
                "Variable Independiente (X): Asistente conversacional basado en recuperación jerárquica híbrida contrastado con ajuste fino local",
                "Integración operativa de la rama paramétrica en borde (GGUF 4 bits) y la rama no paramétrica en plataforma web contenerizada.",
                "Arquitectura e integración tecnológica",
                "Cobertura de corpus estructurado en árbol ToC (13 documentos); operatividad comparada Rama A vs. Rama B; disponibilidad API REST, streaming SSE y control RBAC.",
                "Matriz de cobertura documental; pruebas de integración y seguridad RBAC; ficha técnica de arquitectura.",
            ],
            [
                "Variable Dependiente (Y): Eficiencia y calidad de la atención en operaciones de TI",
                "Capacidad del soporte tecnológico institucional para resolver consultas frecuentes de primer contacto de manera oportuna, fácticamente exacta y satisfactoria (AXELOS, 2019; Serrano et al., 2021).",
                "Eficiencia operativa en el soporte",
                "Tiempo promedio de primera respuesta (FRT en segundos) frente al piso diagnóstico tradicional (5 a 10 min dentro de una dispersión de hasta 72 h); disponibilidad continua (24/7).",
                "Registros de latencia de la suite experimental; guía de entrevista diagnóstica al personal de TI (Anexo 3).",
            ],
            [
                "Variable Dependiente (Y): Eficiencia y calidad de la atención en operaciones de TI",
                "Conformidad normativa y ausencia de desinformación procedimental en las respuestas emitidas.",
                "Calidad y fidelidad asistencial",
                "Tasa de resolución correcta con citación normativa verificable; reducción de respuestas erróneas frente a líneas base.",
                "Matriz comparativa de evaluación ciega Reference-Guided LLM-as-a-Judge contrastada contra manuales vigentes.",
            ],
            [
                "Variable Dependiente (Y): Eficiencia y calidad de la atención en operaciones de TI",
                "Percepción de facilidad de uso, aprendizaje y satisfacción global del usuario universitario final (Brooke, 1996; Gelibolu, 2026).",
                "Usabilidad y satisfacción del usuario final",
                "Puntaje global en la Escala de Usabilidad del Sistema (SUS, 0 a 100); nivel de satisfacción global (%).",
                "Cuestionario estandarizado SUS (10 ítems Likert 1 a 5) y encuesta de satisfacción en usuarios finales (n = 15 a 30).",
            ],
        ],
        "source": (
            "*Fuente:* Elaboración propia, adaptado de AXELOS (2019), Brooke (1996), Gelibolu (2026), "
            "Kumar et al. (2026), Lewis et al. (2020) y Serrano et al. (2021)."
        ),
    }

    tabla_2 = {
        "num": "Tabla 2",
        "title": "Cronograma de ejecución del proyecto de tesis (6 meses)",
        "gantt": True,
        "lead_cols": ["Id", "Etapas"],
        "month_labels": ["Mes 1", "Mes 2", "Mes 3", "Mes 4", "Mes 5", "Mes 6"],
        "headers": [
            "Id", "Etapas",
            "M1S1", "M1S2", "M1S3", "M1S4",
            "M2S1", "M2S2", "M2S3", "M2S4",
            "M3S1", "M3S2", "M3S3", "M3S4",
            "M4S1", "M4S2", "M4S3", "M4S4",
            "M5S1", "M5S2", "M5S3", "M5S4",
            "M6S1", "M6S2", "M6S3", "M6S4",
        ],
        "widths_cm": [0.9, 7.0] + [0.7] * 24,
        "font_size_pt": 8.5,
        "total_dxa": 14003,
        "rows": [
            ["1", "Análisis teórico y diseño metodológico", "X", "X", "X", "X", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
            ["2", "Ingesta multimodal y corpus ShareGPT (OE1)", "", "", "", "", "X", "X", "X", "X", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""],
            ["3", "Entrenamiento LoRA y GGUF local (OE2)", "", "", "", "", "", "", "", "", "X", "X", "X", "", "", "", "", "", "", "", "", "", "", "", "", ""],
            ["4", "Arquitectura RAG jerárquica híbrida (OE3)", "", "", "", "", "", "", "", "", "", "", "X", "X", "X", "X", "", "", "", "", "", "", "", "", "", ""],
            ["5", "Plataforma web SSE y despliegue (OE4)", "", "", "", "", "", "", "", "", "", "", "", "", "X", "X", "X", "X", "", "", "", "", "", "", "", ""],
            ["6", "Ablación 3 vías, Held-Out y SUS (OE5)", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "X", "X", "X", "X", "", "", "", ""],
            ["7", "Análisis estadístico e informe final", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "X", "X", "X", "X", "", ""],
            ["8", "Revisión, artículo y sustentación", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "X", "X"],
        ],
        "source": (
            "*Fuente:* Elaboración propia. Nota: el Mes 1 inicia el 06 de diciembre de 2026 y el Mes 6 concluye "
            "el 06 de junio de 2027 (ver desglose semanal en el Anexo 5)."
        ),
    }

    tabla_3 = {
        "num": "Tabla 3",
        "title": "Presupuesto proyectado del proyecto de investigación",
        "headers": ["Descripción", "Cantidad", "Precio unitario (S/)", "Precio total (S/)"],
        "widths_cm": [7.5, 2.3, 2.6, 2.6],
        "bold_last": True,
        "rows": [
            ["Personal investigador (dedicación parcial 6 meses)", "2", "1800,00", "3600,00"],
            ["Infraestructura local de cómputo y almacenamiento", "1", "4200,00", "4200,00"],
            ["Servidor privado virtual (VPS) y dominio por 6 meses", "6", "45,00", "270,00"],
            ["Consumo de APIs de modelos de lenguaje y evaluación", "1", "220,00", "220,00"],
            ["Servicio de internet y energía eléctrica (6 meses)", "6", "120,00", "720,00"],
            ["Movilización, impresiones y trámites administrativos", "1", "350,00", "350,00"],
            ["Total proyectado del proyecto (S/)", "", "", "9360,00"],
        ],
        "source": "*Fuente:* Elaboración propia.",
    }

    # Verificar suma presupuestal programáticamente
    total_calc = sum(float(r[3].replace(",", ".")) for r in tabla_3["rows"][:-1])
    assert abs(total_calc - 9360.0) < 1e-6, total_calc

    tabla_a1 = {
        "num": "Tabla A1",
        "title": "Catálogo individual de los 13 documentos oficiales vigentes seleccionados como muestra documental",
        "headers": ["N.°", "Documento institucional oficial", "Módulo temático", "Año", "Págs."],
        "widths_cm": [0.9, 6.8, 4.3, 1.4, 1.6],
        "bold_last": True,
        "compact": True,
        "rows": [
            ["1", "Manual de usuario del aula virtual docente", "Campus Virtual y Aprendizaje", "2026", "57"],
            ["2", "Manual de usuario del sistema de gestión docente del campus virtual", "Campus Virtual y Aprendizaje", "2025", "53"],
            ["3", "Manual de usuario del sistema de aprendizaje virtual para estudiantes", "Campus Virtual y Aprendizaje", "2024", "27"],
            ["4", "Manual de usuario del sistema de videoconferencia Zoom para docentes", "Campus Virtual y Aprendizaje", "2020", "24"],
            ["5", "Manual de usuario del sistema de videoconferencia Zoom para estudiantes", "Campus Virtual y Aprendizaje", "2020", "14"],
            ["6", "Manual de usuario de matrícula en línea", "Matrícula y Registros", "2026", "34"],
            ["7", "Manual de usuario del sistema de registros académicos orientado al estudiante y egresado", "Matrícula y Registros", "2025", "34"],
            ["8", "Reglamento de matrícula", "Matrícula y Registros", "2025", "15"],
            ["9", "Reglamento de cobranza", "Pagos y Cobranzas", "2026", "30"],
            ["10", "Manual de usuario de pagos virtuales", "Pagos y Cobranzas", "2026", "12"],
            ["11", "Reglamento de grados y títulos", "Normativa y Trámites", "2025", "22"],
            ["12", "Reglamento del estudiante", "Normativa y Trámites", "2025", "23"],
            ["13", "Manual de usuario del sistema de gestión de biblioteca y catálogo en línea", "Biblioteca Virtual", "2025", "15"],
            ["", "Total de muestra documental seleccionada (13 documentos)", "Cinco módulos operativos", "2020–2026", "360"],
        ],
        "source": "*Fuente:* Elaboración propia a partir del portal de transparencia pública de la institución.",
    }
    assert sum(int(r[4]) for r in tabla_a1["rows"][:-1]) == 360

    tabla_a2 = {
        "num": "Tabla A2",
        "title": "Cuadro comparativo de los 12 antecedentes científicos seleccionados (2023–2026)",
        "headers": ["Estudio", "Ámbito", "Arquitectura / Tecnologías", "Evaluación y hallazgos clave"],
        "widths_cm": [3.8, 2.5, 8.2, 10.2],
        "compact": True,
        "total_dxa": 14003,
        "rows": [
            ["Anaya y Rodríguez (2026)", "Nacional", "RAG con GPT-3.5 Turbo, OpenAI Assistants API, Node.js/Express y WhatsApp Cloud API", "75% de precisión (15/20 consultas) en atención de admisión y reducción a segundos"],
            ["Veliz y Velásquez (2024)", "Nacional", "Flask, Pandas, base tabular en árbol temático y Twilio/WhatsApp (Scrum + Kanban)", "Satisfacción estudiantil subió de 48,70% a 89,45% (n = 307); 86,80% en usabilidad"],
            ["Quispe (2024)", "Nacional", "Asistente web sobre Chatling para trámites de grados y títulos (SERVQUAL)", "Insatisfacción cayó de 81,5% a 1,9% (Wilcoxon p = 0,000; n = 54 egresados)"],
            ["Musayón (2023)", "Nacional", "LLM OpenAI integrado en portal web institucional con corpus de preguntas frecuentes", "FRT cayó de 626,72 min a 0,0909 min; satisfacción subió de 68,13% a 86,65%"],
            ["Lopez y Segura (2023)", "Nacional", "Node.js, JavaScript y Google Dialogflow gestionados con Kanban (ISO 25010 / SERVQUAL)", "Usabilidad de 8,89/10 y mejora de 83,52% en calidad de servicio"],
            ["Kumar et al. (2026)", "Internacional", "STAIR: recuperación guiada por tabla de contenidos con Mistral LoRA y decodificación restringida", "82,6% Recall@1, 90,8% Recall@3 y < 0,05% alucinación estructural en SearchTome"],
            ["Hartono et al. (2025)", "Internacional", "Contraste RAG (ChromaDB) vs. ajuste fino cuantizado a 4 bits sobre Gemma-2-2b-it", "RAG base alcanzó 0,72 RAGAS (fidelidad 0,78), superando al ajuste fino sobreajustado"],
            ["Neumann et al. (2025)", "Internacional", "MoodleBot con LangChain, LlamaIndex, GPT-4, Weaviate y MongoDB", "88% exactitud validada por asistentes y alta facilidad de uso (PEOU3 = 4,60)"],
            ["Neupane et al. (2024)", "Internacional", "BARKPLUG v.2: RAG multidepartamental con ChromaDB, GPT-3.5-Turbo y Django", "0,96 RAGAS global, 0,8923 exactitud y puntaje medio SUS de 67,75 (n = 50)"],
            ["Parrales-Bravo et al. (2024)", "Internacional", "CSM en Telegram con MLP, NLTK BoW, PostgreSQL y autenticación OTP en Render", "83,20% exactitud de clasificación y reducción significativa de tiempos frente a ventanilla"],
            ["Sarthi et al. (2024)", "Internacional", "RAPTOR: árbol recursivo con resúmenes abstractivos, GMM/UMAP y FAISS", "82,6% en QuALITY y F1 de 55,7% en QASPER superando recuperación plana"],
            ["Zheng et al. (2023)", "Internacional", "Paradigma LLM-as-a-Judge con MT-Bench y Chatbot Arena (arbitraje con referencia)", "85% de concordancia con evaluadores expertos, superior al acuerdo interhumano (81%)"],
        ],
        "source": "*Fuente:* Elaboración propia a partir de los estudios empíricos revisados.",
    }

    entrevista_qas = [
        (
            "Pregunta 1: ¿Podrías proporcionarme información sobre el tiempo promedio (o un estimado) de respuesta actual para las consultas de los usuarios en el sistema de TI?",
            "En relación con los tiempos de respuesta, depende mucho del nivel de requerimiento o incidencia que nos envían los diferentes tipos de usuario. Hay casos que se pueden resolver en un promedio de 5 a 10 minutos, otros que se resuelven en el transcurrir del día y otros que se resuelven hasta en 72 horas promedio.",
            [],
        ),
        (
            "Pregunta 2: ¿Existen tiempos de espera particularmente largos en ciertos periodos del ciclo universitario? Si es así, ¿cuáles son las causas más comunes?",
            "Sí, hay casos que toman más de 24 horas para ser resueltos. Las causas principales identificadas son las siguientes:",
            [
                "Se requiere una revisión técnica a profundidad por parte del área de desarrollo.",
                "Se requiere coordinar con otras áreas administrativas como Registros Académicos y Tesorería.",
                "El usuario no proporciona toda la información necesaria al momento de formular la consulta.",
                "No se obtiene respuesta inmediata a las consultas remitidas entre áreas internas.",
            ],
        ),
        (
            "Pregunta 3: ¿Cómo afecta el tiempo de respuesta a la satisfacción de los usuarios?",
            "El tiempo de respuesta es muy importante, ya que implica que el usuario nos otorgue su conformidad en relación con la respuesta brindada. Asimismo, influye directamente la urgencia con la que el usuario necesita la solución a su requerimiento.",
            [],
        ),
        (
            "Pregunta 4: ¿Cuáles son las principales quejas o comentarios negativos que reciben de los usuarios sobre la atención que brindan actualmente?",
            "No podemos considerar quejas severas por parte del usuario; sin embargo, lo que solicitan reiteradamente es contar con un medio donde se les pueda brindar respuestas más rápidas o dar solución inmediata a los inconvenientes presentados.",
            [],
        ),
        (
            "Pregunta 5: ¿Hay algún aspecto en el que el equipo de soporte de TI considere que podría mejorar la calidad del servicio?",
            "Sí, se podría mejorar sustancialmente implementando herramientas automatizadas que ayuden a los usuarios a encontrar respuestas más rápidas y oportunas durante las 24 horas del día.",
            [],
        ),
        (
            "Pregunta 6: ¿Cómo se mide actualmente la calidad de la atención en términos de satisfacción de los usuarios?",
            "Actualmente, a todos los usuarios atendidos se les envía una encuesta para que brinden sus comentarios y retroalimentación sobre la atención recibida.",
            [],
        ),
        (
            "Pregunta 7: ¿Cómo describirías la carga de trabajo del personal de TI en relación con las solicitudes de soporte que reciben durante un ciclo universitario?",
            "La carga es alta para el área, debido a que recibimos requerimientos e incidencias de todas las dependencias institucionales, incluyendo docentes, personal administrativo y estudiantes de diversas facultades.",
            [],
        ),
        (
            "Pregunta 8: ¿Cuántas solicitudes, en promedio, recibe el equipo de soporte de TI por ciclo universitario?",
            "Existe un promedio de entre 1400 y 1500 solicitudes recibidas en el área por cada ciclo académico.",
            [],
        ),
        (
            "Pregunta 9: ¿Qué limitaciones has notado en las tecnologías actuales que puedan estar afectando la eficiencia o la calidad de la atención?",
            "Actualmente no existe un solo medio unificado para recibir y canalizar los requerimientos institucionales, lo cual fragmenta los canales asistenciales.",
            [],
        ),
    ]

    tabla_a3 = {
        "num": "Tabla A3",
        "title": "Matriz de consistencia del proyecto de investigación",
        "headers": ["Problema", "Objetivos", "Hipótesis", "Metodología"],
        "widths_cm": [5.2, 7.3, 6.1, 6.1],
        "compact": True,
        "total_dxa": 14003,
        "rows": [
            [
                "¿En qué medida un asistente conversacional basado en recuperación jerárquica híbrida, contrastado con ajuste fino local y línea base Zero-Shot, optimiza el tiempo de primera respuesta, la exactitud fáctica normativa y la usabilidad percibida en el soporte de TI de una universidad privada de Lambayeque?",
                "General: Desarrollar y validar un asistente conversacional basado en recuperación jerárquica híbrida sobre modelos Transformer, contrastado con ajuste fino local (LoRA), para optimizar el soporte de TI.\nOE1: Construir corpus multimodal y dataset ShareGPT/ChatML.\nOE2: Entrenar modelo compacto local con LoRA y GGUF 4 bits.\nOE3: Implementar RAG jerárquico híbrido (ToC + KNN + BM25 + RRF).\nOE4: Desplegar plataforma web contenerizada con SSE, citas y RBAC.\nOE5: Contrastar ablación 3 vías, Held-Out y evaluar SUS.",
                "General: La arquitectura híbrida optimiza la eficiencia y calidad frente a esquemas sin recuperación.\nH1: Reduce el FRT en consultas Tier-0/Tier-1 a < 1 min frente al piso de 5 a 10 min.\nH2: Supera en exactitud fáctica y menor alucinación tanto al control Zero-Shot como al ajuste fino local LoRA.",
                "Enfoque: Mixto.\nTipo: Aplicada.\nAlcance: Explicativo-correlacional.\nDiseño: Cuasi-experimental con ablación de 3 vías en 2 etapas (N = 50 Dev, N = 25 Held-Out) bajo CRISP-ML(Q)/(QS) y validación humana SUS (n = 15 a 30).",
            ]
        ],
        "source": "*Fuente:* Elaboración propia.",
    }

    def _w(active: list[int]) -> list[str]:
        s = set(active)
        return ["X" if i in s else "" for i in range(24)]

    tabla_a4 = {
        "num": "Tabla A4",
        "title": "Calendario operativo detallado de actividades por semanas (24 semanas, diciembre 2026 a junio 2027)",
        "gantt": True,
        "lead_cols": ["Id", "Actividad específica (OE)", "Periodo est."],
        "month_labels": [
            "Mes 1 (Dic–Ene)", "Mes 2 (Ene–Feb)", "Mes 3 (Feb–Mar)",
            "Mes 4 (Mar–Abr)", "Mes 5 (Abr–May)", "Mes 6 (May–Jun)",
        ],
        "headers": [
            "Id", "Actividad específica (OE)", "Periodo est.",
            "M1S1", "M1S2", "M1S3", "M1S4",
            "M2S1", "M2S2", "M2S3", "M2S4",
            "M3S1", "M3S2", "M3S3", "M3S4",
            "M4S1", "M4S2", "M4S3", "M4S4",
            "M5S1", "M5S2", "M5S3", "M5S4",
            "M6S1", "M6S2", "M6S3", "M6S4",
        ],
        "widths_cm": [0.8, 7.5, 2.0] + [0.6] * 24,
        "font_size_pt": 7.5,
        "total_dxa": 14003,
        "rows": [
            ["1.1", "Revisión de literatura ITSM, RAG jerárquico y ajuste fino LoRA", "M1 S1–S2", *_w([0, 1])],
            ["1.2", "Operacionalización, matriz de consistencia e instrumentos", "M1 S3–S4", *_w([2, 3])],
            ["2.1", "Ingesta multimodal y normalización de los 13 manuales (OE1)", "M2 S1–S2", *_w([4, 5])],
            ["2.2", "Segmentación atómica y síntesis ShareGPT/ChatML (400 diálogos, OE1)", "M2 S3–S4", *_w([6, 7])],
            ["3.1", "Ajuste fino LoRA sobre estación local Apple Silicon (OE2)", "M3 S1–S2", *_w([8, 9])],
            ["3.2", "Fusión de pesos y cuantización GGUF a 4 bits en Ollama (OE2)", "M3 S2–S3", *_w([9, 10])],
            ["4.1", "Indexación ToC y búsqueda híbrida KNN + BM25 + RRF (OE3)", "M3 S3–M4 S1", *_w([10, 11, 12])],
            ["4.2", "Expansión contextual y trazabilidad normativa (OE3)", "M4 S1–S2", *_w([12, 13])],
            ["5.1", "Desarrollo Next.js, API REST, SSE, Auth.js RBAC y PostgreSQL (OE4)", "M4 S1–S3", *_w([12, 13, 14])],
            ["5.2", "Contenerización Docker multietapa, GHCR y despliegue seguro (OE4)", "M4 S3–S4", *_w([14, 15])],
            ["6.1", "Ablación de 3 vías en validación (N = 50) y Held-Out (N = 25) (OE5)", "M5 S1–S2", *_w([16, 17])],
            ["6.2", "Evaluación humana de usabilidad (SUS) y satisfacción (OE5)", "M5 S3–S4", *_w([18, 19])],
            ["7.1", "Análisis estadístico comparativo y contrastación de hipótesis", "M5 S3–M6 S1", *_w([18, 19, 20])],
            ["7.2", "Redacción y auditoría APA 7 del informe final completo", "M6 S1–S2", *_w([20, 21])],
            ["8.1", "Levantamiento de observaciones, similitud y artículo científico", "M6 S3", *_w([22])],
            ["8.2", "Trámite administrativo final y sustentación ante jurado", "M6 S4", *_w([23])],
        ],
        "source": (
            "*Fuente:* Elaboración propia. Nota: calendario de detalle semanal alineado con las ocho etapas "
            "de la Tabla 2 (inicio: 06/12/2026; término: 06/06/2027)."
        ),
    }

    return {
        "refs": refs,
        "tabla_1": tabla_1,
        "tabla_2": tabla_2,
        "tabla_3": tabla_3,
        "tabla_a1": tabla_a1,
        "tabla_a2": tabla_a2,
        "entrevista_qas": entrevista_qas,
        "tabla_a3": tabla_a3,
        "tabla_a4": tabla_a4,
    }


def _append_heading(doc, text: str, level: int, md_lines: list[str]) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_before = Pt(12 if level == 1 else 8)
    pf.space_after = Pt(4)
    pf.keep_with_next = True
    add_formatted_runs(p, f"**{text}**", font_size_pt=12.0)
    prefix = "#" * (level + 1)
    md_lines.append(f"{prefix} {text}\n")


def _append_body(doc, text: str, md_lines: list[str], indent_left_cm: float = 0.0) -> None:
    p = doc.add_paragraph()
    style_body_para(p)
    if indent_left_cm:
        p.paragraph_format.left_indent = Cm(indent_left_cm)
    add_formatted_runs(p, text, font_size_pt=12.0)
    md_lines.append(f"{text}\n")


def _append_bullet(doc, text: str, md_lines: list[str]) -> None:
    p = doc.add_paragraph()
    style_body_para(p)
    p.paragraph_format.left_indent = Cm(0.75)
    p.paragraph_format.first_line_indent = Cm(-0.35)
    add_formatted_runs(p, f"- {text}", font_size_pt=12.0)
    md_lines.append(f"- {text}\n")


def _switch_section(doc, landscape: bool) -> None:
    """Agrega una nueva sección A4 (horizontal o vertical) con numeración continua en pie de página."""
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    if landscape:
        sec.orientation = WD_ORIENT.LANDSCAPE
        sec.page_width = Cm(29.7)
        sec.page_height = Cm(21.0)
        sec.top_margin = Cm(1.5)
        sec.bottom_margin = Cm(1.5)
        sec.left_margin = Cm(2.5)
        sec.right_margin = Cm(2.5)
    else:
        sec.orientation = WD_ORIENT.PORTRAIT
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(2.5)
        sec.bottom_margin = Cm(2.5)
        sec.left_margin = Cm(3.0)
        sec.right_margin = Cm(3.0)

    sec.header.is_linked_to_previous = True
    sec.footer.is_linked_to_previous = True
    for old_pg in sec._sectPr.findall(qn("w:pgNumType")):
        sec._sectPr.remove(old_pg)


def _format_gantt_cell(
    cell,
    w_dxa: int,
    text: str,
    font_size_pt: float,
    bold: bool = False,
    align=WD_ALIGN_PARAGRAPH.LEFT,
    v_align=WD_ALIGN_VERTICAL.CENTER,
    fill_hex: str | None = None,
    borders: dict[str, tuple[str, str]] | None = None,
    keep_next: bool = False,
) -> None:
    """Formatea una celda de la matriz Gantt con ancho fijo, bordes y sombreado opcional."""
    ns_w = nsdecls("w")
    tc_pr = cell._tc.get_or_add_tcPr()
    for tag_name in ("tcW", "shd", "tcBorders"):
        old_el = tc_pr.find(qn(f"w:{tag_name}"))
        if old_el is not None:
            tc_pr.remove(old_el)

    tc_pr.append(parse_xml(f'<w:tcW {ns_w} w:w="{w_dxa}" w:type="dxa"/>'))
    if fill_hex:
        tc_pr.append(parse_xml(f'<w:shd {ns_w} w:val="clear" w:color="auto" w:fill="{fill_hex}"/>'))

    if borders:
        parts = []
        for edge in ("top", "left", "bottom", "right"):
            if edge in borders:
                sz, color = borders[edge]
                parts.append(f'<w:{edge} w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>')
        if parts:
            tc_pr.append(parse_xml(f'<w:tcBorders {ns_w}>{"".join(parts)}</w:tcBorders>'))

    cell.vertical_alignment = v_align
    p = cell.paragraphs[0]
    strip_all_children_except_ppr(p)
    p.alignment = align
    p.paragraph_format.line_spacing = 1.05
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    if keep_next:
        p.paragraph_format.keep_with_next = True
    if text:
        add_formatted_runs(p, text, font_size_pt=font_size_pt, force_bold=bold)


def _build_gantt_table_docx(doc, spec: dict) -> None:
    """Construye un cronograma Gantt APA 7 con encabezado agrupado de 2 filas (Mes 1–6 / S1–S4)."""
    lead_cols: list[str] = spec["lead_cols"]
    month_labels: list[str] = spec["month_labels"]
    widths_cm: list[float] = spec["widths_cm"]
    rows: list[list[str]] = spec["rows"]
    font_size_pt = float(spec.get("font_size_pt", 8.5))
    total_dxa = int(spec.get("total_dxa", 14003))

    n_lead = len(lead_cols)
    total_cols = n_lead + 24
    col_widths_dxa = [int(round(cm / 2.54 * 1440)) for cm in widths_cm]
    col_widths_dxa[-1] += total_dxa - sum(col_widths_dxa)

    tbl = doc.add_table(rows=2 + len(rows), cols=total_cols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    ns_w = nsdecls("w")
    tbl_pr = tbl._tbl.tblPr
    for old_tag in ("tblW", "tblLayout", "tblBorders", "tblCellMar"):
        found = tbl_pr.find(qn(f"w:{old_tag}"))
        if found is not None:
            tbl_pr.remove(found)

    tbl_pr.append(parse_xml(f'<w:tblW {ns_w} w:w="{sum(col_widths_dxa)}" w:type="dxa"/>'))
    tbl_pr.append(parse_xml(f'<w:tblLayout {ns_w} w:type="fixed"/>'))
    tbl_pr.append(
        parse_xml(
            f"""
            <w:tblBorders {ns_w}>
                <w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/>
                <w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>
                <w:insideH w:val="single" w:sz="4" w:space="0" w:color="D9D9D9"/>
                <w:left w:val="none"/>
                <w:right w:val="none"/>
                <w:insideV w:val="none"/>
            </w:tblBorders>
            """
        )
    )
    tbl_pr.append(
        parse_xml(
            f"""
            <w:tblCellMar {ns_w}>
                <w:top w:w="28" w:type="dxa"/>
                <w:bottom w:w="28" w:type="dxa"/>
                <w:left w:w="30" w:type="dxa"/>
                <w:right w:w="30" w:type="dxa"/>
            </w:tblCellMar>
            """
        )
    )

    tbl_grid = tbl._tbl.tblGrid
    for gc in list(tbl_grid):
        tbl_grid.remove(gc)
    for w_dxa in col_widths_dxa:
        tbl_grid.append(parse_xml(f'<w:gridCol {ns_w} w:w="{w_dxa}"/>'))

    # 1. Ejecutar TODOS los merges antes de escribir contenido o propiedades de celda
    for c in range(n_lead):
        tbl.cell(0, c).merge(tbl.cell(1, c))
    for m in range(6):
        c0 = n_lead + m * 4
        tbl.cell(0, c0).merge(tbl.cell(0, c0 + 3))

    # 2. Configurar repetición de encabezado en ambas filas del título
    for h_row_idx in (0, 1):
        tr_pr = tbl.rows[h_row_idx]._tr.get_or_add_trPr()
        tr_pr.append(parse_xml(f"<w:tblHeader {ns_w}/>"))
        tr_pr.append(parse_xml(f"<w:cantSplit {ns_w}/>"))

    # 3. Poblar columnas fijas del encabezado (verticalmente combinadas)
    for c, label in enumerate(lead_cols):
        align = WD_ALIGN_PARAGRAPH.CENTER if c != 1 else WD_ALIGN_PARAGRAPH.LEFT
        _format_gantt_cell(
            tbl.cell(0, c),
            col_widths_dxa[c],
            label,
            font_size_pt=font_size_pt,
            bold=True,
            align=align,
            fill_hex="F2F2F2",
            borders={"top": ("8", "000000"), "bottom": ("8", "000000")},
            keep_next=True,
        )

    # 4. Poblar fila superior de meses y fila secundaria S1..S4
    sub_sz = max(7.0, font_size_pt - 0.5)
    for m in range(6):
        c0 = n_lead + m * 4
        month_w = sum(col_widths_dxa[c0 : c0 + 4])
        _format_gantt_cell(
            tbl.cell(0, c0),
            month_w,
            month_labels[m],
            font_size_pt=font_size_pt,
            bold=True,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            fill_hex="F2F2F2",
            borders={
                "top": ("8", "000000"),
                "bottom": ("4", "999999"),
                "left": ("6", "999999"),
            },
            keep_next=True,
        )
        for s_off in range(4):
            w_idx = m * 4 + s_off
            col_idx = n_lead + w_idx
            left_b = ("6", "999999") if s_off == 0 else ("4", "D9D9D9")
            _format_gantt_cell(
                tbl.cell(1, col_idx),
                col_widths_dxa[col_idx],
                f"S{s_off + 1}",
                font_size_pt=sub_sz,
                bold=True,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                fill_hex="F2F2F2",
                borders={
                    "top": ("4", "999999"),
                    "bottom": ("8", "000000"),
                    "left": left_b,
                },
                keep_next=True,
            )

    # 5. Poblar filas de actividades / semanas
    for r_idx, row_data in enumerate(rows):
        row = tbl.rows[2 + r_idx]
        row._tr.get_or_add_trPr().append(parse_xml(f"<w:cantSplit {ns_w}/>"))
        is_last = r_idx == len(rows) - 1
        bottom_b = ("8", "000000") if is_last else ("4", "D9D9D9")

        for c in range(n_lead):
            val = row_data[c].strip()
            align = WD_ALIGN_PARAGRAPH.CENTER if (c == 0 or c == 2) else WD_ALIGN_PARAGRAPH.LEFT
            _format_gantt_cell(
                row.cells[c],
                col_widths_dxa[c],
                val,
                font_size_pt=font_size_pt,
                bold=(c == 0),
                align=align,
                fill_hex=None,
                borders={"bottom": bottom_b},
                keep_next=is_last,
            )

        for w_idx in range(24):
            col_idx = n_lead + w_idx
            mark = row_data[col_idx].strip()
            is_active = bool(mark)
            left_b = ("6", "999999") if (w_idx % 4 == 0) else ("4", "D9D9D9")
            _format_gantt_cell(
                row.cells[col_idx],
                col_widths_dxa[col_idx],
                mark,
                font_size_pt=sub_sz,
                bold=is_active,
                align=WD_ALIGN_PARAGRAPH.CENTER,
                fill_hex="D9E2F3" if is_active else None,
                borders={"left": left_b, "bottom": bottom_b},
                keep_next=is_last,
            )


def _append_table_end(doc, spec: dict, md_lines: list[str]) -> None:
    p_num = doc.add_paragraph()
    p_num.style = doc.styles["Normal"]
    p_num.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_num.paragraph_format.space_before = Pt(6)
    p_num.paragraph_format.space_after = Pt(2)
    p_num.paragraph_format.line_spacing = 1.15
    p_num.paragraph_format.keep_with_next = True
    add_formatted_runs(p_num, f"**{spec['num']}**", font_size_pt=12.0)

    p_title = doc.add_paragraph()
    p_title.style = doc.styles["Normal"]
    p_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(4)
    p_title.paragraph_format.line_spacing = 1.15
    p_title.paragraph_format.keep_with_next = True
    add_formatted_runs(p_title, f"*{spec['title']}*", font_size_pt=12.0)

    if spec.get("gantt"):
        _build_gantt_table_docx(doc, spec)
    else:
        build_apa_table_docx(
            doc,
            spec["headers"],
            spec["rows"],
            spec["widths_cm"],
            bold_last_row=spec.get("bold_last", False),
            compact_table=spec.get("compact", False),
            total_dxa=int(spec.get("total_dxa", 8504)),
        )

    p_src = doc.add_paragraph()
    p_src.style = doc.styles["Normal"]
    p_src.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_src.paragraph_format.space_before = Pt(4)
    p_src.paragraph_format.space_after = Pt(6)
    p_src.paragraph_format.line_spacing = 1.15
    add_formatted_runs(p_src, spec["source"], font_size_pt=10.0)

    md_lines.append(f"**{spec['num']}**  \n*{spec['title']}*\n")
    md_lines.append(md_table(spec["headers"], spec["rows"]) + "\n")
    md_lines.append(f"{spec['source']}\n")


def _add_footer_page_number(doc) -> None:
    sec = doc.sections[0]
    footer = sec.footer
    for child in list(footer._element):
        footer._element.remove(child)

    ns_w = nsdecls("w")
    footer_xml = f"""
    <w:p {ns_w}>
      <w:pPr>
        <w:pBdr>
          <w:top w:val="single" w:sz="6" w:space="4" w:color="000000"/>
        </w:pBdr>
        <w:jc w:val="right"/>
        <w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
          <w:sz w:val="20"/><w:szCs w:val="20"/>
        </w:rPr>
        <w:fldChar w:fldCharType="begin"/>
      </w:r>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
          <w:sz w:val="20"/><w:szCs w:val="20"/>
        </w:rPr>
        <w:instrText xml:space="preserve"> PAGE </w:instrText>
      </w:r>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
          <w:sz w:val="20"/><w:szCs w:val="20"/>
        </w:rPr>
        <w:fldChar w:fldCharType="separate"/>
      </w:r>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
          <w:sz w:val="20"/><w:szCs w:val="20"/>
        </w:rPr>
        <w:t>1</w:t>
      </w:r>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
          <w:sz w:val="20"/><w:szCs w:val="20"/>
        </w:rPr>
        <w:fldChar w:fldCharType="end"/>
      </w:r>
    </w:p>
    """
    footer._element.append(parse_xml(footer_xml))


def build_anteproyecto(pdata: dict) -> tuple[Path, Path, Path]:
    """Construye PROYECTO_DE_INVESTIGACION_PROVISIONAL.docx y su espejo Markdown."""
    tpl = PLANTILLAS_DIR / "ESQUEMA DE PROYECTO DE INVESTIGACION.docx"
    doc = docx.Document(str(tpl))

    # Conservar P[0]..P[5] (logos UNPRG/FICSA, encabezado y título PROYECTO DE INVESTIGACIÓN)
    # Ajustar P[0]..P[2] para que no se solapen con los escudos laterales
    for idx, sz in ((0, 10.5), (1, 8.5), (2, 10.0)):
        for r in doc.paragraphs[idx].runs:
            if r.text.strip():
                r.font.size = Pt(sz)

    keep_els = {doc.paragraphs[i]._p for i in range(6)}
    body = doc._body._element
    for child in list(body):
        if child.tag.endswith("sectPr"):
            continue
        if child not in keep_els:
            body.remove(child)

    # Configurar estilo Normal y actualización automática de campos
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(6)

    ns_w = nsdecls("w")
    if doc.settings.element.find(qn("w:updateFields")) is None:
        doc.settings.element.append(parse_xml(f'<w:updateFields {ns_w} w:val="true"/>'))

    _add_footer_page_number(doc)

    data = build_anteproyecto_content()
    md_lines: list[str] = [
        "# UNIVERSIDAD NACIONAL PEDRO RUIZ GALLO\n",
        "## FACULTAD DE INGENIERÍA CIVIL, DE SISTEMAS Y DE ARQUITECTURA\n",
        "### UNIDAD DE INVESTIGACIÓN\n",
        "# PROYECTO DE INVESTIGACIÓN\n",
    ]

    autores = pdata["autores"]
    asesor = pdata.get("asesor_nombre", "").strip()
    lugar_proyecto = pdata.get(
        "lugar_proyecto",
        "Universidad privada de la región Lambayeque (área de operaciones de TI)",
    )
    fecha_inicio = pdata.get("fecha_inicio", "06 de diciembre de 2026")
    fecha_termino = pdata.get("fecha_termino", "06 de junio de 2027")

    # I. INFORMACIÓN GENERAL
    _append_heading(doc, "I. INFORMACIÓN GENERAL", 1, md_lines)
    info_items = [
        ("1.1. Título", [TITULO_OFICIAL]),
        ("1.2. Autores", [f"{a['nombre_completo']} ({a['correo']})" for a in autores]),
        ("1.3. Asesor", [asesor or "[Por asignar]"]),
        ("1.4. Proyecto presentado para lograr el:", ["Título profesional de Ingeniero de Sistemas"]),
        ("1.5. Línea de investigación", ["Ingenierías y Tecnologías"]),
        ("1.6. Lugar", [lugar_proyecto]),
        ("1.7. Duración estimada del proyecto", ["6 meses"]),
        ("1.8. Fecha de inicio", [fecha_inicio]),
        ("1.9. Fecha de término", [fecha_termino]),
    ]
    for label, vals in info_items:
        _append_heading(doc, label, 2, md_lines)
        for v in vals:
            _append_body(doc, v, md_lines, indent_left_cm=1.0)

    # II. PLANTEAMIENTO DE LA INVESTIGACIÓN
    _append_heading(doc, "II. PLANTEAMIENTO DE LA INVESTIGACIÓN", 1, md_lines)
    _append_heading(doc, "2.1. Síntesis de la situación problemática", 2, md_lines)

    sit_probs = [
        (
            "En el contexto global contemporáneo, la acelerada transformación digital ha redefinido la operatividad "
            "y la gestión de servicios en las instituciones de educación superior. De acuerdo con Banu (2023), la "
            "integración estratégica de las tecnologías de la información (TI) en la administración educativa resulta "
            "determinante para garantizar la continuidad académica, optimizar la comunicación interdepartamental y "
            "simplificar procesos operativos complejos. No obstante, a medida que las universidades incorporan múltiples "
            "plataformas tecnológicas como campus virtuales, pasarelas de pago en línea, módulos de matrícula y "
            "bibliotecas digitales, la demanda asistencial dirigida a los equipos de soporte técnico experimenta un "
            "incremento sostenido (Serrano et al., 2021). Diversas investigaciones evidencian que los métodos "
            "tradicionales basados en ventanillas presenciales, correos electrónicos o sistemas estáticos de tickets "
            "resultan insuficientes para absorber volúmenes simultáneos de consultas, generando sobrecarga operativa "
            "y demoras significativas (Okonkwo & Ade-Ibijola, 2021)."
        ),
        (
            "En el ámbito regional, una universidad privada ubicada en la región Lambayeque opera múltiples aplicativos "
            "informáticos descentralizados para su gestión académica y administrativa. La coexistencia de estas "
            "plataformas independientes, sumada a la concurrencia masiva de usuarios durante hitos del calendario "
            "académico como matrículas, vencimientos de pensiones y evaluaciones, concentra una alta demanda de "
            "requerimientos sobre el equipo de operaciones de TI. Según el diagnóstico preliminar recabado en la unidad "
            "(ver Anexo 3), se gestionan entre 1400 y 1500 solicitudes por ciclo académico provenientes de estudiantes, "
            "docentes y personal administrativo."
        ),
        (
            "Asimismo, los tiempos de resolución presentan una amplia variabilidad que oscila entre 5 y 10 minutos para "
            "consultas simples y hasta 72 horas para casos que exigen coordinación interdepartamental o revisión "
            "técnica especializada. Esta dispersión temporal responde a la fragmentación de la normativa en decenas de "
            "manuales y reglamentos, así como a la ausencia de un canal centralizado de autoservicio disponible las 24 "
            "horas del día. Tal como demuestran Promsiri et al. (2025), la prontitud de respuesta y la entrega oportuna "
            "de información precisa constituyen determinantes centrales de la satisfacción en servicios conversacionales."
        ),
        (
            "Frente a este escenario, ampliar indefinidamente el personal de soporte para cubrir jornadas continuas "
            "resulta económicamente inviable, mientras que los asistentes convencionales basados en árboles de decisión "
            "o palabras clave rígidas carecen de flexibilidad semántica para comprender el lenguaje natural de los "
            "usuarios (Adamopoulou & Moussiades, 2020; Okonkwo & Ade-Ibijola, 2021). Por otra parte, utilizar modelos "
            "generativos de lenguaje de manera aislada conlleva el riesgo de alucinación fáctica, emitiendo respuestas "
            "verosímiles pero normativamente incorrectas en trámites y pagos (Lewis et al., 2020)."
        ),
        (
            "Por consiguiente, se plantea investigar una arquitectura conversacional basada en recuperación jerárquica "
            "híbrida guiada por estructura documental sobre modelos Transformer en nube vía API, contrastada "
            "experimentalmente con un modelo Transformer compacto entrenado localmente mediante ajuste fino eficiente "
            "de bajo rango (LoRA) y con un control sin recuperación (Zero-Shot). Cabe precisar que las denominaciones "
            "técnicas «SipánGPT» (plataforma web) y «Sipán-STAIR» (motor de recuperación jerárquica) se adoptarán "
            "como nombres clave en homenaje al patrimonio histórico y cultural de la región Lambayeque, desvinculándose "
            "de cualquier marca comercial o entidad educativa particular."
        ),
    ]
    for ptxt in sit_probs:
        _append_body(doc, ptxt, md_lines)

    _append_heading(doc, "2.2. Formulación del problema de investigación", 2, md_lines)
    _append_body(
        doc,
        "¿En qué medida un asistente conversacional basado en recuperación jerárquica híbrida, contrastado con un "
        "modelo Transformer compacto con ajuste fino local y una línea base sin recuperación (Zero-Shot), optimiza "
        "el tiempo de primera respuesta, la exactitud fáctica normativa y la usabilidad percibida en el soporte de "
        "operaciones de TI de una universidad privada de Lambayeque?",
        md_lines,
    )

    _append_heading(doc, "2.3. Hipótesis o solución del problema", 2, md_lines)
    _append_body(
        doc,
        "Hipótesis general: La implementación de un asistente conversacional basado en recuperación jerárquica "
        "híbrida sobre modelos Transformer optimizará significativamente la eficiencia operativa y la calidad fáctica "
        "de la atención de consultas frecuentes de soporte en operaciones de TI en una universidad privada de "
        "Lambayeque, superando de manera sustancial a la adaptación paramétrica local aislada y a la generación "
        "directa sin recuperación documental.",
        md_lines,
    )
    _append_body(
        doc,
        "Hipótesis específica 1 (H1): El asistente conversacional basado en recuperación jerárquica híbrida "
        "reducirá el tiempo promedio de primera respuesta (FRT) en consultas informativas y procedimentales de "
        "primer contacto (Tier-0 y Tier-1) a menos de un minuto por requerimiento, frente al piso diagnóstico "
        "de 5 a 10 minutos registrado en los canales tradicionales.",
        md_lines,
    )
    _append_body(
        doc,
        "Hipótesis específica 2 (H2): La arquitectura de recuperación jerárquica híbrida alcanzará una exactitud "
        "fáctica normativa significativamente superior y una menor tasa de alucinaciones en comparación tanto con "
        "el control sin recuperación (Zero-Shot) sobre el mismo modelo vía API como con el modelo Transformer "
        "compacto local ajustado mediante LoRA.",
        md_lines,
    )

    _append_heading(doc, "2.4. Objetivo general", 2, md_lines)
    _append_body(
        doc,
        "Desarrollar y validar un asistente conversacional basado en recuperación jerárquica híbrida sobre modelos "
        "Transformer, contrastado experimentalmente con ajuste fino local (LoRA), para optimizar la atención de "
        "consultas de soporte en operaciones de TI en una universidad privada de Lambayeque.",
        md_lines,
    )

    _append_heading(doc, "2.5. Objetivos específicos", 2, md_lines)
    oes = [
        (
            "1. Construir y estructurar un corpus documental multimodal y un conjunto de datos conversacional sintético "
            "en formato ShareGPT/ChatML a partir de los manuales de usuario y reglamentos vigentes de soporte en "
            "operaciones de TI."
        ),
        (
            "2. Implementar y entrenar un modelo Transformer compacto mediante ajuste fino eficiente de bajo rango "
            "(LoRA) con cuantización a 4 bits en formato GGUF sobre infraestructura local de borde como línea base de "
            "adaptación paramétrica."
        ),
        (
            "3. Diseñar e implementar una arquitectura de recuperación jerárquica híbrida guiada por tabla de "
            "contenidos sobre un modelo de lenguaje Transformer en nube vía API, integrando poda estructural en "
            "memoria, búsqueda denso-léxica (KNN + BM25 + RRF) y expansión contextual de fragmentos."
        ),
        (
            "4. Desarrollar y desplegar una plataforma web conversacional contenerizada con transmisión reactiva en "
            "tiempo real (SSE), panel de citación normativa verificable, soporte multimodelo y control de acceso "
            "basado en roles (RBAC)."
        ),
        (
            "5. Contrastar experimentalmente mediante un diseño de ablación de tres vías (ajuste fino local LoRA, "
            "control Zero-Shot vía API sin recuperación y recuperación jerárquica híbrida) la exactitud fáctica, tasa "
            "de alucinación, recuperación documental y latencia en validación y prueba fuera de muestra (held-out) "
            "bajo arbitraje ciego Reference-Guided LLM-as-a-Judge, así como evaluar la usabilidad percibida (escala "
            "SUS) y satisfacción con usuarios finales."
        ),
    ]
    for oe in oes:
        _append_body(doc, oe, md_lines)

    # III. DISEÑO TEÓRICO
    _append_heading(doc, "III. DISEÑO TEÓRICO", 1, md_lines)
    _append_heading(doc, "3.1. Antecedentes", 2, md_lines)
    _append_heading(doc, "3.1.1. Antecedentes nacionales", 3, md_lines)

    ant_nac = [
        (
            "Anaya y Rodríguez (2026) desarrollaron un chatbot conversacional basado en inteligencia artificial para "
            "el Área de Admisión de la Universidad Nacional Pedro Ruiz Gallo con el objetivo de optimizar la atención "
            "de consultas frecuentes de los postulantes. Implementaron el modelo GPT-3.5 Turbo mediante la API de "
            "Asistentes de OpenAI bajo un esquema RAG con almacén vectorial, articulado con Node.js, Express y la API "
            "de WhatsApp Cloud. En la validación comparativa frente a documentos oficiales alcanzaron una precisión del "
            "75% en respuestas correctas (15 de 20 consultas evaluadas) y tiempos de respuesta de pocos segundos, "
            "recomendando estructurar la base documental en texto plano normalizado para elevar la fidelidad semántica."
        ),
        (
            "Veliz y Velásquez (2024) implementaron un asistente virtual integrado a WhatsApp para la atención de "
            "consultas sobre gestión académica en la Universidad Nacional Pedro Ruiz Gallo bajo Scrum y tableros "
            "Kanban. Construido con Python, Flask, Pandas y Twilio, organizó la información en árboles temáticos sobre "
            "matrículas, convalidaciones y grados. En una muestra de 307 estudiantes post-implementación, la "
            "satisfacción estudiantil se elevó de 48,70% a 89,45% y la usabilidad alcanzó un promedio del 86,80%, "
            "demostrando el impacto positivo de automatizar dudas recurrentes universitarias."
        ),
        (
            "Quispe (2024) implementó el chatbot web «Upcito» para orientar a egresados sobre trámites de grados y "
            "títulos en la Universidad Peruana de Ciencias e Informática. Con un diseño preexperimental sobre 54 "
            "egresados y cuestionario SERVQUAL (Alfa de Cronbach entre 0,834 y 0,850), la prueba de Wilcoxon confirmó "
            "mejoras significativas (p = 0,000), elevando la calidad percibida de 2,0370 a 3,7963 sobre 5 puntos y "
            "reduciendo la insatisfacción inicial de 81,5% a 1,9%."
        ),
        (
            "Musayón (2023) evaluó el impacto de un agente conversacional basado en modelos de lenguaje de OpenAI en "
            "una muestra probabilística de 132 estudiantes de la Universidad Nacional Toribio Rodríguez de Mendoza de "
            "Amazonas. Mediante la prueba de rangos con signo de Wilcoxon (p = 0,000), el primer tiempo promedio de "
            "respuesta descendió de 626,72 minutos a 0,0909 minutos (mediana de 5,4 segundos) y la satisfacción "
            "estudiantil aumentó de 68,13% a 86,65%, subrayando la necesidad de mantener actualizada la base documental."
        ),
        (
            "Lopez y Segura (2023) desarrollaron un asistente con Node.js, JavaScript y Google Dialogflow gestionado "
            "bajo Kanban para atender consultas sobre grados académicos y títulos en la Universidad de San Martín de "
            "Porres. Bajo la norma ISO/IEC 25010 y el modelo SERVQUAL alcanzaron una usabilidad de 8,89 sobre 10 "
            "puntos y una mejora del 83,52% en calidad de atención, resolviendo dudas en lapsos de 1 a 2 minutos."
        ),
    ]
    for txt in ant_nac:
        _append_body(doc, txt, md_lines)

    _append_heading(doc, "3.1.2. Antecedentes internacionales", 3, md_lines)
    ant_int = [
        (
            "Kumar et al. (2026) propusieron STAIR (STructure Aware Information Retriever), un sistema que indexa "
            "y recupera secciones aprovechando la tabla de contenidos global de documentos extensos mediante ajuste "
            "fino de Mistral Instruct v0.2 con adaptadores LoRA y decodificación restringida. En el benchmark SearchTome, "
            "STAIR obtuvo 82,6% en Recall@1 y 90,8% en Recall@3, reduciendo la alucinación estructural por debajo del "
            "0,05% frente a recuperadores planos como BM25 (59,5%) o DPR (68,7%)."
        ),
        (
            "Hartono et al. (2025) contrastaron RAG con ChromaDB frente a ajuste fino con cuantización a 4 bits sobre "
            "Gemma-2-2b-it para servicios académicos universitarios en Indonesia a partir de reglamentos y consultas "
            "estudiantiles. Utilizando el marco RAGAS, el esquema RAG sobre el modelo base obtuvo el mejor desempeño "
            "global (0,72 RAGAS y 0,78 de fidelidad), mientras que el ajuste fino previo sufrió pérdida severa de "
            "fidelidad ante información cambiante, recomendando combinar recuperación robusta y mecanismos de ordenamiento."
        ),
        (
            "Neumann et al. (2025) diseñaron y evaluaron «MoodleBot», un agente RAG de código abierto integrado a "
            "Moodle con LangChain, LlamaIndex, GPT-4 y base vectorial Weaviate en la Universidad RWTH Aachen. "
            "En una muestra de 46 estudiantes evaluados bajo TAM, reportaron alta facilidad de uso (PEOU3 = 4,60) y "
            "una exactitud técnica del 88% validada por asistentes docentes sobre 100 respuestas, recomendando estudiar "
            "alternativas de menor costo operativo."
        ),
        (
            "Neupane et al. (2024) desarrollaron BARKPLUG v.2 en la Mississippi State University integrando contenido "
            "de 42 dependencias universitarias en ChromaDB con LangChain, GPT-3.5-Turbo y Django. El sistema alcanzó "
            "una media armónica RAGAS de 0,96, una exactitud de respuesta de 0,8923 y una usabilidad media de 67,75 "
            "puntos en la escala SUS aplicada a 50 estudiantes."
        ),
        (
            "Parrales-Bravo et al. (2024) construyeron «CSM» en la Universidad de Guayaquil empleando un perceptrón "
            "multicapa con NLTK y PostgreSQL integrado a Telegram para consultas sobre pagos y matrícula, logrando "
            "83,20% de exactitud en validación cruzada y tiempos de atención entre 3,16 y 3,50 minutos frente a la "
            "atención presencial."
        ),
        (
            "Sarthi et al. (2024) presentaron RAPTOR, un sistema de indexación jerárquica ascendente basado en "
            "agrupamiento suave y resúmenes recursivos sobre FAISS, alcanzando 82,6% de precisión en QuALITY y "
            "F1 de 55,7% en QASPER, demostrando la superioridad de la recuperación jerárquica sobre el particionado "
            "plano tradicional en documentos largos."
        ),
        (
            "Zheng et al. (2023) formalizaron el paradigma LLM-as-a-Judge mediante MT-Bench y Chatbot Arena, "
            "demostrando que un juez LLM de frontera con arbitraje guiado por referencia y cadena de pensamiento "
            "alcanza un 85% de concordancia con evaluadores humanos expertos (superando el acuerdo interhumano de 81%) "
            "y mitiga sesgos de posición y verbosidad."
        ),
    ]
    for txt in ant_int:
        _append_body(doc, txt, md_lines)

    _append_body(
        doc,
        "Criterios de selección de antecedentes y brecha científica: Los 12 antecedentes presentados (2023–2026) "
        "fueron seleccionados por su pertinencia directa con asistentes conversacionales en educación superior, "
        "recuperación aumentada jerárquica, contraste empírico entre RAG y ajuste fino eficiente y evaluación "
        "automatizada mediante árbitros LLM. La revisión revela que los estudios nacionales suelen emplear flujos "
        "estáticos o RAG plano sin jerarquía documental, mientras que la literatura internacional carece de estudios "
        "que contrasten en ablación de tres vías (ajuste fino local LoRA en hardware de borde, control Zero-Shot "
        "sin recuperación y RAG jerárquico híbrido guiado por tabla de contenidos) sobre operaciones de TI "
        "universitarias reales. El cuadro comparativo detallado se incluye en el Anexo 2.",
        md_lines,
    )

    _append_heading(doc, "3.2. Bases teóricas", 2, md_lines)
    bases = [
        (
            "3.2.1. Operaciones de TI e ITSM en educación superior: La gestión de servicios de tecnologías de la "
            "información (ITSM) bajo el marco ITIL 4 estructura el ciclo de vida de incidentes y solicitudes de "
            "primer contacto (Tier-0 y Tier-1) para maximizar la resolución temprana y liberar capacidad especializada "
            "hacia escalamientos complejos de segundo y tercer nivel (AXELOS, 2019; Babar et al., 2025; Serrano et al., "
            "2021). En entornos universitarios, los canales digitales de autoservicio reducen los tiempos de espera y "
            "elevan la calidad percibida cuando entregan información normativa precisa (Banu, 2023; Promsiri et al., 2025)."
        ),
        (
            "3.2.2. Modelos Transformer, ajuste fino local LoRA y RAG jerárquico híbrido: La arquitectura Transformer "
            "sustentada en autoatención multi-cabeza constituye la base de los modelos de lenguaje actuales (Vaswani "
            "et al., 2017). Para adaptar modelos compactos en hardware limitado, el método LoRA congela los pesos "
            "preentrenados e introduce matrices entrenables de bajo rango (Hu et al., 2021), permitiendo exportar "
            "artefactos cuantizados a 4 bits en formato GGUF (Gerganov, 2024; Unsloth AI, 2024). En contraste, la "
            "Generación Aumentada por Recuperación (RAG) acopla una memoria no paramétrica externa para mitigar "
            "alucinaciones y desactualización (Brown et al., 2025; Gao et al., 2023; Lewis et al., 2020). Al incorporar "
            "navegación estructural por tabla de contenidos (Kumar et al., 2026) junto con búsqueda híbrida exacta "
            "vectorial y léxica BM25 fusionada mediante Reciprocal Rank Fusion (RRF; Cormack et al., 2009; Robertson "
            "& Zaragoza, 2009), se preserva la jerarquía de artículos y procedimientos. La evaluación se fundamentará "
            "en exactitud fáctica categórica, tasa de alucinaciones explícitas (Asgari et al., 2025; Fawcett, 2006), "
            "métricas de recuperación y arbitraje ciego entre proveedores (Gu et al., 2026; Zheng et al., 2023)."
        ),
        (
            "3.2.3. Infraestructura de borde y ejecución local: Los principios de computación en el borde (Zhou et al., "
            "2019) y Green AI (Schwartz et al., 2020) promueven el entrenamiento e inferencia de modelos compactos "
            "sobre estaciones locales de memoria unificada con aceleración por GPU integrada mediante Apple MLX y "
            "Metal Performance Shaders (Apple Inc., 2024; Gemma Team, 2024; Hannun et al., 2023), ejecutados "
            "localmente con Ollama y llama.cpp (Gerganov, 2024; Ollama, 2024)."
        ),
        (
            "3.2.4. Arquitectura de software, persistencia y metodologías de proceso: La plataforma web seguirá el "
            "patrón Clean Architecture y los atributos de calidad ISO/IEC 25010:2023 (ISO, 2023; Martin, 2017), "
            "combinando Next.js App Router, React 19 y Vercel AI SDK sobre API REST, transmisión Server-Sent Events "
            "(SSE), autenticación segura con Auth.js y control de acceso basado en roles RBAC (Auth.js, 2026; Fielding, "
            "2000; Hickson, 2015; INCITS, 2012; Meta Platforms, 2024; Vercel, 2024). La persistencia se alojará en "
            "PostgreSQL 16 con Prisma ORM y la extensión pgvector provisionada para escalabilidad futura hacia índices "
            "HNSW (Kane, 2024; Malkov & Yashunin, 2020; PostgreSQL Global Development Group, 2024; Prisma Data, 2024), "
            "desplegada mediante contenedores Docker multietapa, GitHub Actions/GHCR y túneles cifrados Cloudflare "
            "(Cloudflare, Inc., 2026; Docker Inc., 2026a, 2026b; GitHub, Inc., 2026). El ciclo de desarrollo e "
            "investigación se regirá por CRISP-ML(Q), CRISP-ML(QS) y tableros ágiles Kanban (Coleman & Vacanti, 2025; "
            "Garg & Mittal, 2026; Studer et al., 2021)."
        ),
    ]
    for b in bases:
        _append_body(doc, b, md_lines)

    # IV. DISEÑO METODOLÓGICO
    _append_heading(doc, "IV. DISEÑO METODOLÓGICO", 1, md_lines)
    _append_heading(doc, "4.1. Tipificación de la investigación", 2, md_lines)

    tipos = [
        (
            "A. Enfoque (cuantitativa o cualitativa): La investigación adoptará un enfoque mixto (cuantitativo y "
            "cualitativo) (Dawadi et al., 2021). El componente cuantitativo medirá la exactitud fáctica, la tasa de "
            "alucinaciones explícitas, las métricas de recuperación documental, la latencia en segundos y los puntajes "
            "de usabilidad SUS y satisfacción. El componente cualitativo comprenderá el análisis diagnóstico previo al "
            "personal de TI y la inspección explicativa de fallos y omisiones emitida por el árbitro evaluador (Gu et al., 2026)."
        ),
        (
            "B. Diseño (experimental o no experimental): Corresponderá a un diseño cuasi-experimental con post-prueba "
            "en entorno real (Følstad et al., 2021), articulado mediante una ablación controlada de tres vías: ajuste "
            "fino local (LoRA en GGUF de 4 bits), control sin recuperación (Zero-Shot) sobre el modelo Transformer "
            "en nube vía API y arquitectura de recuperación jerárquica híbrida sobre el mismo modelo en nube."
        ),
        (
            "C. Alcance de la investigación: Tendrá un alcance explicativo-correlacional, orientado a explicar causalmente "
            "cómo la recuperación jerárquica híbrida incide en la mejora de la exactitud normativa, la mitigación de "
            "alucinaciones y la reducción de los tiempos de primera respuesta frente a las líneas base."
        ),
        (
            "D. Finalidad (básica o aplicada): Será una investigación aplicada, enfocada en diseñar, construir y "
            "desplegar una plataforma web conversacional verificable para resolver una necesidad operativa real del "
            "soporte de TI universitario (ver síntesis en la matriz de consistencia del Anexo 4)."
        ),
    ]
    for t in tipos:
        _append_body(doc, t, md_lines)

    _switch_section(doc, landscape=True)
    _append_heading(doc, "4.2. Tabla de operacionalización de variable", 2, md_lines)
    _append_body(
        doc,
        "Las variables independiente (X) y dependiente (Y) del estudio se operacionalizan en la Tabla 1.",
        md_lines,
    )
    _append_table_end(doc, data["tabla_1"], md_lines)

    _switch_section(doc, landscape=False)
    _append_heading(doc, "4.3. Población y muestra", 2, md_lines)
    pob_items = [
        (
            "Población y muestra documental: Del acervo público de transparencia de la institución (98 documentos "
            "institucionales), se seleccionará mediante muestreo intencional por criterios operativos (Campbell et al., "
            "2020) una muestra de 13 manuales de usuario y reglamentos oficiales vigentes agrupados en cinco módulos "
            "temáticos de soporte de TI (ver Anexo 1), excluyendo documentos administrativos ajenos al soporte estudiantil "
            "y docente."
        ),
        (
            "Muestra de entrenamiento y evaluación experimental: A partir de la segmentación estructural del corpus "
            "se sintetizarán 400 diálogos en formato dual ShareGPT/ChatML (70% monoturno y 30% multiturno) bajo "
            "esquemas validados con Pydantic v2 (Barati et al., 2025; Kim, 2025; Pydantic Services Inc., 2025; "
            "Xu et al., 2026; Ziegler et al., 2025), estratificados en 350 casos para ajuste fino local y 50 casos "
            "para validación iterativa (Dev). Adicionalmente, se conformará un conjunto de prueba ciego fuera de muestra "
            "(Held-Out) de 25 consultas inéditas verificadas contra fuga semántica para la evaluación final congelada."
        ),
        (
            "Muestra de usuarios finales: Para la validación de usabilidad y satisfacción en producción se trabajará "
            "con una muestra intencional de entre 15 y 30 usuarios universitarios voluntarios mediante tareas guiadas "
            "en la plataforma web desplegada."
        ),
    ]
    for pi in pob_items:
        _append_body(doc, pi, md_lines)

    _append_heading(doc, "4.4. Técnicas, instrumentos, equipos y materiales", 2, md_lines)
    tec_items = [
        (
            "Técnicas e instrumentos: Se emplearán el análisis documentario sobre los 13 documentos oficiales vigentes, "
            "la entrevista diagnóstica estructurada al personal de TI (ver Anexo 3), pruebas automatizadas de ablación de tres vías "
            "arbitradas a ciegas mediante Reference-Guided LLM-as-a-Judge entre proveedores distintos (Microsoft, 2026; "
            "OpenAI, 2026; Zheng et al., 2023) y una encuesta estructurada basada en la Escala de Usabilidad del "
            "Sistema (SUS; Brooke, 1996) junto con reactivos de satisfacción asistencial (Gelibolu, 2026; Yu et al., 2024)."
        ),
        (
            "Equipos e infraestructura: El entrenamiento local LoRA y la cuantización GGUF a 4 bits se ejecutarán en "
            "una estación de borde Apple Silicon M4 con 16 GB de memoria unificada mediante Unsloth, Apple MLX y "
            "Ollama. La plataforma web contenerizada y el motor RAG jerárquico híbrido se desplegarán en un Servidor "
            "Privado Virtual (VPS) Linux mediante Docker Compose, GitHub Actions/GHCR, PostgreSQL 16 (con pgvector "
            "provisionado para escalabilidad futura) y Cloudflare."
        ),
        (
            "Materiales y aspectos éticos: Se utilizarán APIs de modelos de lenguaje y embeddings vía Google Gemini API "
            "(Google, 2026), frameworks Next.js 16, React 19, Vercel AI SDK, Prisma ORM y Pydantic v2. Toda la "
            "información se restringirá a manuales públicos, aplicando anonimización estricta y consentimiento "
            "informado conforme al Decreto Supremo N.° 016-2024-JUS sobre protección de datos personales (Ministerio "
            "de Justicia y Derechos Humanos del Perú, 2024) y los lineamientos de inteligencia artificial responsable "
            "(Unión Europea, 2024)."
        ),
    ]
    for ti in tec_items:
        _append_body(doc, ti, md_lines)

    # V. ACTIVIDADES Y RECURSOS (Sección horizontal para Tabla 2)
    _switch_section(doc, landscape=True)
    _append_heading(doc, "V. ACTIVIDADES Y RECURSOS", 1, md_lines)
    _append_heading(doc, "5.1. Cronograma", 2, md_lines)
    _append_body(
        doc,
        "El desarrollo del proyecto se ejecutará en un horizonte de seis meses (24 semanas), distribuido en ocho "
        "etapas alineadas con los cinco objetivos específicos y el marco CRISP-ML(Q) / CRISP-ML(QS) (ver Tabla 2 y el "
        "desglose operativo en el Anexo 5).",
        md_lines,
    )
    _append_table_end(doc, data["tabla_2"], md_lines)

    _switch_section(doc, landscape=False)
    _append_heading(doc, "5.2. Presupuesto", 2, md_lines)
    _append_table_end(doc, data["tabla_3"], md_lines)
    _append_body(
        doc,
        "Total del proyecto: S/ 9360,00 (nueve mil trescientos sesenta con 00/100 soles).",
        md_lines,
    )

    _append_heading(doc, "5.3. Financiamiento", 2, md_lines)
    _append_body(
        doc,
        "El presupuesto integral del proyecto será asumido en su totalidad con recursos propios de los autores de la "
        "investigación.",
        md_lines,
    )

    _append_heading(doc, "5.4. Productos y difusión de resultados", 2, md_lines)
    _append_body(
        doc,
        "Al concluir la investigación se entregará el informe final de tesis y un artículo científico para su "
        "difusión académica en la UNPRG, junto con los artefactos reproducibles del corpus estructurado, el "
        "modelo compacto cuantizado, el código fuente de la plataforma web contenerizada y los conjuntos de "
        "evaluación debidamente anonimizados.",
        md_lines,
    )

    # BIBLIOGRAFÍA
    _append_heading(doc, "BIBLIOGRAFÍA", 1, md_lines)
    refs = data["refs"]
    for ref in refs:
        p = doc.add_paragraph()
        p.style = doc.styles["Normal"]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        pf = p.paragraph_format
        pf.left_indent = Cm(1.27)
        pf.first_line_indent = Cm(-1.27)
        pf.line_spacing = 1.5
        pf.space_after = Pt(6)
        add_formatted_runs(p, ref, font_size_pt=12.0)
        md_lines.append(f"{ref}\n")

    # FECHA Y FIRMAS DE CONFORMIDAD
    _append_body(doc, "", md_lines)
    p_fecha = doc.add_paragraph()
    p_fecha.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fecha_firma_str = f"Fecha: {pdata['fecha_texto']}"
    add_formatted_runs(p_fecha, fecha_firma_str, font_size_pt=12.0)
    md_lines.append(f"\n{fecha_firma_str}\n")

    p_sig_lines = doc.add_paragraph()
    p_sig_lines.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sig_lines.paragraph_format.space_before = Pt(24)
    p_sig_lines.paragraph_format.space_after = Pt(2)
    add_formatted_runs(
        p_sig_lines,
        "__________________________________        __________________________________",
        font_size_pt=11.0,
    )
    p_sig_names = doc.add_paragraph()
    p_sig_names.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sig_names.paragraph_format.space_after = Pt(18)
    add_formatted_runs(
        p_sig_names,
        f"{autores[0]['nombre_completo']}                  {autores[1]['nombre_completo']}",
        font_size_pt=11.0,
    )

    p_adv_line = doc.add_paragraph()
    p_adv_line.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_adv_line.paragraph_format.space_before = Pt(14)
    p_adv_line.paragraph_format.space_after = Pt(2)
    add_formatted_runs(p_adv_line, "__________________________________", font_size_pt=11.0)
    p_adv_name = doc.add_paragraph()
    p_adv_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_adv_name.paragraph_format.space_after = Pt(0)
    add_formatted_runs(p_adv_name, asesor or "[Asesor por asignar]", font_size_pt=11.0)
    p_adv_role = doc.add_paragraph()
    p_adv_role.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_adv_role.paragraph_format.space_before = Pt(0)
    add_formatted_runs(p_adv_role, "Asesor", font_size_pt=11.0)

    # ANEXOS
    doc.add_page_break()
    _append_heading(doc, "ANEXOS", 1, md_lines)
    _append_heading(doc, "Anexo 1. Relación de los 13 manuales y reglamentos oficiales vigentes seleccionados", 2, md_lines)
    _append_table_end(doc, data["tabla_a1"], md_lines)

    _switch_section(doc, landscape=True)
    _append_heading(doc, "Anexo 2. Cuadro comparativo de los 12 antecedentes científicos seleccionados", 2, md_lines)
    _append_table_end(doc, data["tabla_a2"], md_lines)

    _switch_section(doc, landscape=False)
    _append_heading(doc, "Anexo 3. Guía de entrevista diagnóstica aplicada al personal de operaciones de TI", 2, md_lines)
    _append_body(
        doc,
        "*Objetivo del instrumento:* Diagnosticar la situación operativa preliminar, el volumen de solicitudes, "
        "los tiempos de respuesta y las limitaciones tecnológicas del área de soporte de TI de la universidad bajo estudio.",
        md_lines,
    )
    _append_body(
        doc,
        "*Informante:* Personal técnico del área de operaciones de TI de la universidad privada de la región Lambayeque.",
        md_lines,
    )
    for q_text, a_text, bullets in data["entrevista_qas"]:
        _append_body(doc, f"*{q_text}*", md_lines)
        _append_body(doc, f"*Respuesta:* {a_text}", md_lines)
        for blt in bullets:
            _append_bullet(doc, blt, md_lines)

    _switch_section(doc, landscape=True)
    _append_heading(doc, "Anexo 4. Matriz de consistencia del proyecto de investigación", 2, md_lines)
    _append_table_end(doc, data["tabla_a3"], md_lines)

    doc.add_page_break()
    _append_heading(doc, "Anexo 5. Calendario operativo detallado de actividades (24 semanas)", 2, md_lines)
    _append_table_end(doc, data["tabla_a4"], md_lines)

    # Preflight de estilo antes de guardar
    full_md = "\n".join(md_lines)
    issues = audit_text_content("ANTEPROYECTO_MD", full_md, allow_drafts=False, check_dollars=False)
    assert not issues, f"Errores de estilo detectados en anteproyecto: {issues}"

    # Verificar que no haya citas de resultados ya ejecutados ni términos prohibidos
    forbidden_terms = (
        "77,00%",
        "68,00%",
        "2,00%",
        "132 pasos",
        "eval_loss",
        "QLoRA",
        "cuantización binaria",
        "Gómez Padilla",
        "89 907",
        "267 secciones",
        "606,0 KB",
    )
    for forbidden in forbidden_terms:
        assert forbidden not in full_md, f"Término prohibido detectado en anteproyecto: {forbidden}"

    # Verificar que cada referencia esté citada en el cuerpo del anteproyecto
    body_text = full_md.split("## BIBLIOGRAFÍA")[0]
    for ref in refs:
        first_author = re.split(r"[,(]", ref)[0].strip()
        surname = first_author.rstrip(".").split()[0]
        year_m = re.search(r"\((\d{4})", ref)
        year = year_m.group(1) if year_m else ""
        if first_author.startswith("InterNational"):
            assert "INCITS" in body_text and year in body_text, f"Cita faltante en cuerpo para {ref}"
        elif first_author.startswith("International Organization"):
            assert "ISO" in body_text and year in body_text, f"Cita faltante en cuerpo para {ref}"
        else:
            assert (surname in body_text and year in body_text), f"Cita faltante en cuerpo para {ref}"

    # Convertir URLs en hipervínculos OpenXML nativos
    converted = convert_all_urls_to_hyperlinks(doc)
    hl_report = verify_hyperlinks(doc)
    assert not hl_report["errors"], f"Errores en hipervínculos: {hl_report['errors']}"
    print(f"[ANTEPROYECTO] Hipervínculos OpenXML nativos convertidos: {converted}")

    ANTEPROYECTO_DIR.mkdir(parents=True, exist_ok=True)
    OUTGOING_DIR.mkdir(parents=True, exist_ok=True)

    docx_out = ANTEPROYECTO_DIR / "PROYECTO_DE_INVESTIGACION_PROVISIONAL.docx"
    md_out = ANTEPROYECTO_DIR / "PROYECTO_DE_INVESTIGACION_PROVISIONAL.md"
    outgoing_docx = OUTGOING_DIR / "PROYECTO_DE_INVESTIGACION_PROVISIONAL.docx"

    doc.save(str(docx_out))
    md_out.write_text(full_md, encoding="utf-8", newline="\n")
    shutil.copy2(docx_out, outgoing_docx)

    return docx_out, md_out, outgoing_docx


def main() -> int:
    OUTGOING_DIR.mkdir(parents=True, exist_ok=True)
    pdata = load_personal_data()

    c_path = build_constancia_asesor(pdata)
    print(f"[OK] Generada constancia: {c_path}")

    for author in pdata["autores"]:
        s_path = build_solicitud_jurado(author, pdata)
        print(f"[OK] Generada solicitud: {s_path}")

    a_docx, a_md, a_out = build_anteproyecto(pdata)
    print(f"[OK] Generado anteproyecto DOCX: {a_docx}")
    print(f"[OK] Generado anteproyecto MD:   {a_md}")
    print(f"[OK] Copia en archivos_a_enviar: {a_out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
