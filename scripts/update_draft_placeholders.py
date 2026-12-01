"""
Script idempotente para enriquecer los nueve marcadores en borrador
([Redacción correspondiente a ...]) en TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
y TESIS.md con la hoja de ruta exacta destilada para Fases 4 y 5, manteniendo
todos los apartados estrictamente en calidad de borrador sin fabricar resultados.
"""

from __future__ import annotations

import argparse
import copy
import re
import sys
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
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
import apply_native_hyperlinks as hl_mod  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# ---------------------------------------------------------------------------
# Marcadores exactos en borrador (DOCX + TESIS.md)
# ---------------------------------------------------------------------------
DRAFT_APROBACION = (
    "[Redacción correspondiente a APROBACIÓN DEL JURADO. Por completar antes de la "
    "entrega final con las firmas y nombres oficiales exactos según la Resolución "
    "Decanal N.° 749-2024: Presidente (Dr. Ing. Alberto Enrique Samillán Ayala), "
    "Secretario (MSc. Ing. Omar Wilton Saavedra Salazar), Vocal (MSc. Ing. Oscar "
    "Efraín Capuñay Uceda) y Asesor (Dr. Ing. Juan Elías Villegas Cubas).]"
)

DRAFT_DEDICATORIA = (
    "[Redacción correspondiente a DEDICATORIA. Por completar con la dedicatoria "
    "personal de ambos tesistas (Bach. Jhan Carlos Gómez Padilla y Bach. Anthony "
    "Guillermo Pantaleón Sirlopú) antes de la entrega final.]"
)

DRAFT_AGRADECIMIENTOS = (
    "[Redacción correspondiente a AGRADECIMIENTOS. Por completar con los "
    "agradecimientos a la Universidad Nacional Pedro Ruiz Gallo (UNPRG), al asesor "
    "Dr. Ing. Juan Elías Villegas Cubas, al personal de TI colaborador y a los "
    "participantes anónimos de la evaluación de usabilidad.]"
)

OLD_455 = "[Redacción correspondiente a 4.5.5. Validación de usabilidad y satisfacción con usuarios finales (Escala SUS)]"
NEW_455 = (
    "[Redacción correspondiente a 4.5.5. Validación de usabilidad y satisfacción con "
    "usuarios finales (Escala SUS). Guía obligatoria por completar tras el trabajo "
    "de campo en sipangpt.com: "
    "1) Muestra y consentimiento: aplicar el instrumento completo del Anexo G a "
    "n = 15 a 30 usuarios reales (meta recomendada n = 20 a 25 entre estudiantes, "
    "egresados, docentes y personal de TI) bajo consentimiento informado anónimo "
    "conforme al D.S. N.° 016-2024-JUS tras ejecutar 3 tareas guiadas (Campus Virtual, "
    "Pagos/Matrícula y Normativa/Trámites). "
    "2) Cálculo reproducible en Python: computar el puntaje individual mediante "
    "SUS_i = 2,5 × (suma de ítems impares (x - 1) + suma de ítems pares (5 - x)) "
    "(Brooke, 1996); reportar en tabla APA 7 y una o dos figuras a 300 DPI media, "
    "mediana, desviación estándar, mínimo, máximo, intervalo de confianza al 95%, "
    "subfactores de Usabilidad (8 ítems) y Facilidad de aprendizaje (ítems 4 y 10; "
    "Khan et al., 2025), junto con el porcentaje de satisfacción global y calidad "
    "informativa a partir de los ítems Likert 1 a 5 adaptados de Gelibolu (2026), "
    "Promsiri et al. (2025) y Yu et al. (2024) (claridad y utilidad de citas "
    "normativas, rapidez percibida, satisfacción global y disposición de uso futuro). "
    "3) Confiabilidad interna: calcular el alfa de Cronbach (α) sobre los 10 ítems "
    "SUS invirtiendo previamente los 5 ítems pares (6 - x) antes del cálculo, "
    "contrastando con el rango 0,86 a 0,91 reportado en 2.2.1.4 (Khan et al., 2025; "
    "Mol et al., 2020). "
    "4) Contraste inferencial contra baremo SUS = 68: aplicar prueba de normalidad "
    "Shapiro-Wilk; si p ≥ 0,05 ejecutar prueba t de Student unilateral de una "
    "muestra o, si p < 0,05, prueba de Wilcoxon de una muestra frente al umbral "
    "referencial de 68 puntos (Brooke, 1996; Lorincz et al., 2026). "
    "5) Cierre editorial obligatorio: reemplazar los marcadores Z, X e Y en RESUMEN "
    "y ABSTRACT manteniendo exactamente 1 página por idioma e incorporar al Capítulo 8 "
    "en orden alfabético APA 7 cualquier nueva referencia estadística citada.]"
)

OLD_456 = "[Redacción correspondiente a 4.5.6. Contrastación de las hipótesis de investigación]"
NEW_456 = (
    "[Redacción correspondiente a 4.5.6. Contrastación de las hipótesis de "
    "investigación. Guía obligatoria por completar con script Python reproducible "
    "sobre los registros JSON de Dev (N = 50), Held-Out (N = 25) y la matriz de 4.5.5: "
    "1) Hipótesis específica H1 (eficiencia temporal): ejecutar prueba unilateral de "
    "Wilcoxon de una muestra sobre las latencias de Sipán-STAIR RAG en Dev (N = 50; "
    "media 12,46 s; mediana 12,74 s; máximo 17,85 s) y Held-Out (N = 25; media "
    "12,63 s; mediana 9,78 s; picos puntuales de 39,83 s y 43,07 s) frente al umbral "
    "objetivo de 60 s y al piso diagnóstico conservador de 300 s (5 min; p < 0,001), "
    "precisando explícitamente el alcance sobre consultas Tier-0/Tier-1 frente a los "
    "escalamientos humanos de 24 a 72 h. "
    "2) Hipótesis específica H2 (exactitud fáctica y alucinaciones en Dev N = 50 y "
    "Held-Out N = 25): aplicar prueba pareada de rangos con signo de Wilcoxon sobre "
    "puntuaciones ordinales (0,0; 0,5; 1,0) reportando tamaño del efecto r = |Z| / "
    "raíz(N) al contrastar Sipán-STAIR frente a Gemma-4 LoRA y frente al Control "
    "Zero-Shot; aplicar prueba exacta de McNemar sobre tasas binarias pareadas de "
    "respuestas útiles (C+P) y alucinaciones explícitas; y calcular intervalos de "
    "confianza al 95% (Wilson para proporciones y bootstrap para exactitud ponderada), "
    "tratando los subgrupos modulares n = 5 del Held-Out con cautela exploratoria. "
    "3) Hipótesis general: articular los resultados inferenciales de H1, H2 y la "
    "prueba SUS > 68 (4.5.5) en una tabla APA 7 síntesis de decisión estadística. "
    "4) Limpieza obligatoria al cerrar Fase 4: retirar la frase provisional sobre "
    "apartados 4.5.5 y 4.5.6 reservados al final del segundo párrafo introductorio "
    "del Capítulo 4 y actualizar índices TOC y PAGEREF en Word.]"
)

OLD_CAP5 = "[Redacción correspondiente a 5. DISCUSIÓN DE RESULTADOS]"
NEW_CAP5 = (
    "[Redacción correspondiente a 5. DISCUSIÓN DE RESULTADOS. Guía estructurada en "
    "cuatro bloques obligatorios tras cerrar 4.5.5 y 4.5.6: "
    "1) Contraste técnico frente a antecedentes: discutir la ablación de tres vías "
    "(2,00% frente a 11,00% frente a 77,00% en Dev; 2,00% frente a 8,00% frente a "
    "68,00% en Held-Out) y recuperación IR (DocRecall@8 = 100,00%; MRR@8 = 0,8708 a "
    "0,9033; Article-Level Hit@8 = 92,86%; Full Recall@8 = 35,71%) frente a Hartono "
    "et al. (2025) sobre superioridad de RAG frente a QLoRA en Gemma 2B, Dahl et al. "
    "(2024) sobre alucinaciones Zero-Shot, Kumar et al. (2026) aclarando la "
    "adaptación heurística léxica frente al STAIR generativo diferenciable, Majri "
    "(2026), Neupane et al. (2024), Neumann et al. (2025; costo 1,65 USD por "
    "estudiante frente al TCO propio de 0,032 a 0,037 USD por consulta) y Anaya y "
    "Rodríguez (2026). "
    "2) Contraste de latencia, usabilidad SUS y satisfacción: contrastar los "
    "resultados humanos de 4.5.5 y latencias medias (12,46 a 12,63 s) con Choque "
    "(2018; 81,875 SUS), Neupane et al. (2024; 67,75 SUS), Espinosa-Luna et al. "
    "(2023; 73,40 CUQ), Musayón (2023), Gelibolu (2026), Promsiri et al. (2025) y Yu "
    "et al. (2024). "
    "3) Análisis crítico de ingeniería: documentar el desplome de Pagos y Cobranzas "
    "(79,17% en Dev a 30,00% en Held-Out con 60% de alucinaciones en #12, #13 y #15) "
    "como evidencia empírica del límite de heurísticas fijas calibradas en Dev "
    "(impulso +0,11 a tarifarios y expansión chunkIndex ± 1 que saturó hasta 5 de 8 "
    "ranuras con el Art. 27°) frente a un reranker neuronal cross-encoder; asimismo, "
    "sustentar el trade-off Green AI frente a rigor normativo explicando el descarte "
    "del nodo Edge paramétrico (~37,8 Wh con 96% de alucinaciones) y las prácticas de "
    "software sostenible conservadas en el VPS de 6,56 USD mensuales. "
    "4) Subapartado de ocho Limitaciones Metodológicas explícitas: "
    "a) ausencia de la cuarta celda factorial 2×2 (Gemma-4 local acoplado a "
    "Sipán-STAIR RAG) y de línea base Naive/Flat RAG; "
    "b) ausencia de ablación aislada de la poda ToC activada frente a desactivada; "
    "c) desbalance intra-documento por heurísticas fijas (saturación del Art. 27°); "
    "d) opacidad energética de APIs comerciales en la nube (black-box emissions; "
    "Schwartz et al., 2020) junto a ausencia de telemetría directa con powermetrics y "
    "Time-to-First-Token (TTFT); "
    "e) sesgo benigno del consenso coautor en la meta-evaluación de 4.5.4 (sin "
    "evaluadores externos ni personal de TI), ausencia de panel externo en preguntas "
    "Held-Out y cautela exploratoria en subgrupos modulares con n = 5; "
    "f) línea base diagnóstica sustentada en una entrevista cualitativa sin "
    "bitácoras internas de tickets (D.S. N.° 016-2024-JUS) ni medición empírica de "
    "tasa de desvío real (deflection rate) al operar en modo solo lectura; "
    "g) tasa de error o circularidad no auditada píxel a píxel en los 39 casos "
    "restantes de Dev y 350 diálogos de Train frente a los manuales PDF nativos; y "
    "h) índice vectorial Float32Array en RAM diseñado para una sola instancia VPS, "
    "precisando que escalar a múltiples réplicas concurrentes exigiría activar "
    "consultas nativas pgvector HNSW para evitar duplicación de memoria e "
    "invalidación de caché distribuida.]"
)

OLD_CAP6 = "[Redacción correspondiente a 6. CONCLUSIONES]"
NEW_CAP6 = (
    "[Redacción correspondiente a 6. CONCLUSIONES. Por completar tras cerrar Cap. 4 y "
    "Cap. 5 redactando exactamente 1 conclusión general y 5 conclusiones específicas "
    "en correspondencia 1-a-1 con los cinco Objetivos Específicos de la Resolución "
    "Decanal N.° 749-2024 (OE1: corpus de 13 manuales y 400 diálogos ShareGPT/ChatML "
    "sin PII; OE2: contraste empírico LoRA vs. Zero-Shot vs. Sipán-STAIR en Dev "
    "N = 50 y Held-Out N = 25; OE3: plataforma web contenerizada e índice híbrido "
    "en RAM; OE4: contrastación inferencial H1/H2, recuperación IR y TCO productivo; "
    "OE5: usabilidad SUS, alfa de Cronbach y satisfacción reportados en 4.5.5), "
    "respaldando cada conclusión exclusivamente con cifras definitivas verificadas.]"
)

OLD_CAP7 = "[Redacción correspondiente a 7. RECOMENDACIONES]"
NEW_CAP7 = (
    "[Redacción correspondiente a 7. RECOMENDACIONES. Por completar formulando seis "
    "recomendaciones técnicas y metodológicas derivadas directamente de las "
    "limitaciones del Capítulo 5: "
    "1) sustituir heurísticas fijas por un reranker neuronal cross-encoder y "
    "desacoplar tablas tarifarias (Art. 27°) del articulado jurídico normativo; "
    "2) ejecutar un diseño factorial 2×2 completo acoplando Gemma-4 local al motor "
    "Sipán-STAIR RAG e incluir una línea base Naive/Flat RAG para validar soberanía "
    "y Green AI; "
    "3) ejecutar una ablación controlada de la poda ToC activada frente a "
    "desactivada para cuantificar su aporte causal aislado; "
    "4) migrar desde JSONB/RAM hacia columnas vector(3072) con índices HNSW nativos "
    "en pgvector cuando el acervo supere decenas de miles de fragmentos o el "
    "despliegue requiera múltiples réplicas horizontales concurrentes; "
    "5) replicar la meta-evaluación ciega con al menos dos anotadores externos "
    "independientes (incluido personal de TI), auditar una muestra ampliada del "
    "corpus de entrenamiento contra PDF nativos e instrumentar telemetría directa "
    "de TTFT, powermetrics y tasa real de desvío (deflection rate); y "
    "6) integrar a futuro la derivación controlada de incidencias transaccionales "
    "Tier-2 y Tier-3 hacia la mesa de ayuda institucional.]"
)

OLD_ANXG = "[Redacción correspondiente a Anexo G. Instrumento de Evaluación de Usabilidad (Cuestionario SUS)]"
NEW_ANXG = (
    "[Redacción correspondiente a Anexo G. Instrumento de Evaluación de Usabilidad "
    "(Cuestionario SUS). Por completar adjuntando la transcripción limpia y anónima "
    "del instrumento aplicado en campo: "
    "1) consentimiento informado breve anónimo conforme al D.S. N.° 016-2024-JUS "
    "(sin nombres, códigos institucionales ni correos); "
    "2) selector de perfil general no identificable (estudiante, egresado, docente o "
    "personal de TI); "
    "3) las 3 tareas guiadas ejecutadas en sipangpt.com alineadas a 3.5.2.d "
    "(Campus Virtual, Pagos/Matrícula y Normativa/Trámites); "
    "4) los 10 ítems estándar de la Escala SUS en formato Likert de 1 a 5 (5 ítems "
    "impares positivos y 5 ítems pares negativos; Brooke, 1996); y "
    "5) de 3 a 4 ítems Likert de satisfacción y calidad informativa adaptados de "
    "Gelibolu (2026), Promsiri et al. (2025) y Yu et al. (2024) más 1 pregunta "
    "abierta opcional de mejora, verificando al cierre 0 ocurrencias residuales de "
    "marcadores en corchetes o filtraciones institucionales.]"
)

BODY_REPLACEMENTS: list[tuple[str, str, str]] = [
    ("4.5.5", OLD_455, NEW_455),
    ("4.5.6", OLD_456, NEW_456),
    ("Cap. 5", OLD_CAP5, NEW_CAP5),
    ("Cap. 6", OLD_CAP6, NEW_CAP6),
    ("Cap. 7", OLD_CAP7, NEW_CAP7),
    ("Anexo G", OLD_ANXG, NEW_ANXG),
]

MD_PRELIM_INSERTIONS: list[tuple[str, str]] = [
    ("# APROBACIÓN DEL JURADO", DRAFT_APROBACION),
    ("# DEDICATORIA", DRAFT_DEDICATORIA),
    ("# AGRADECIMIENTOS", DRAFT_AGRADECIMIENTOS),
]

DOCX_PRELIM_INSERTIONS: list[tuple[str, int, str]] = [
    ("APROBACIÓN DEL JURADO", 7, DRAFT_APROBACION),
    ("DEDICATORIA", 9, DRAFT_DEDICATORIA),
    ("AGRADECIMIENTOS", 11, DRAFT_AGRADECIMIENTOS),
]


def _make_normal_run(text: str) -> OxmlElement:
    """Crea un <w:r> limpio Times New Roman 12 pt sin negritas ni cursivas."""
    r_el = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(attr), "Times New Roman")
    rpr.append(r_fonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "24")
    sz_cs = OxmlElement("w:szCs")
    sz_cs.set(qn("w:val"), "24")
    lang = OxmlElement("w:lang")
    lang.set(qn("w:val"), "es-PE")
    rpr.append(sz)
    rpr.append(sz_cs)
    rpr.append(lang)
    r_el.append(rpr)
    t_el = OxmlElement("w:t")
    if text.startswith(" ") or text.endswith(" ") or "  " in text:
        t_el.set(qn("xml:space"), "preserve")
    t_el.text = text
    r_el.append(t_el)
    return r_el


def preflight() -> None:
    """Valida todos los borradores contra las reglas de estilo, APA 7 y anonimización."""
    all_texts = [DRAFT_APROBACION, DRAFT_DEDICATORIA, DRAFT_AGRADECIMIENTOS] + [
        new for _, _, new in BODY_REPLACEMENTS
    ]
    for idx, txt in enumerate(all_texts):
        assert txt.startswith("[Redacción correspondiente a ") and txt.endswith("]"), f"Borrador inválido idx={idx}"
        assert txt.count("[") == 1 and txt.count("]") == 1, f"Corchetes anidados en idx={idx}: {txt[:80]}"
        assert "$" not in txt, f"'$' prohibido en idx={idx}"
        assert "—" not in txt, f"Em-dash prohibido en idx={idx}"
        oxford = re.findall(r"[,\s]*,\s+[ye]\b", txt)
        assert not oxford, f"Coma de Oxford en idx={idx}: {oxford}"
        assert not re.findall(r"(?<!`)(?:\[\d+(?:,\s*\d+)*\])(?!`)", txt), f"Cita numérica en idx={idx}"
        assert not re.findall(r"\b(?:PENDIENTE|BORRADOR)\b", txt), f"Palabra bloqueada por auditor en idx={idx}"
        for bad in ("USS", "ussipan", "uss.edu.pe", "Señor de Sipán", "Jev", "INV_US", "vps-0a7f"):
            assert bad.lower() not in txt.lower(), f"Término restringido {bad!r} en idx={idx}"

    print("[PREFLIGHT OK] 9 guías de borrador validadas (0 comas Oxford, 0 em-dashes, 0 '$', 0 corchetes anidados).")


def _check_anchors(doc: docx.Document, md_text: str) -> None:
    """Verifica todas las anclas en DOCX y TESIS.md exactamente una vez."""
    for heading, idx, _ in DOCX_PRELIM_INSERTIONS:
        assert doc.paragraphs[idx - 1].text.strip() == heading, (
            f"P[{idx - 1}]={doc.paragraphs[idx - 1].text.strip()!r} != {heading!r}"
        )
        p = doc.paragraphs[idx]
        assert p.text.strip() == "", f"P[{idx}] no está vacío: {p.text!r}"
        brs = p._p.findall(f".//{{{W_NS}}}br")
        assert len(brs) == 1 and brs[0].get(qn("w:type")) == "page", f"P[{idx}] sin salto de página único"

    for heading, _ in MD_PRELIM_INSERTIONS:
        pat = f"{heading}\n\n---"
        cnt = md_text.count(pat)
        assert cnt == 1, f"MD prelim pat {pat!r} count={cnt} != 1"

    for label, old_txt, _ in BODY_REPLACEMENTS:
        docx_hits = [i for i, p in enumerate(doc.paragraphs) if p.text.strip() == old_txt]
        assert len(docx_hits) == 1, f"DOCX {label} hits={len(docx_hits)}: {docx_hits}"
        md_hits = md_text.count(old_txt)
        assert md_hits == 1, f"MD {label} hits={md_hits} != 1"


def apply_all(dry_run: bool = False) -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    doc = docx.Document(str(ws_docx))
    md_text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    _check_anchors(doc, md_text)
    if dry_run:
        print("[DRY-RUN OK] Las 9 anclas preliminares y de cuerpo verificadas exactamente 1x.")
        return

    create_backup(ws_docx)

    # 1. Preliminares DOCX (insertar texto ANTES del <w:r> con <w:br w:type="page"/>)
    for heading, idx, new_txt in DOCX_PRELIM_INSERTIONS:
        p = doc.paragraphs[idx]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing = 1.5
        br_run = p.runs[0]._r
        br_run.addprevious(_make_normal_run(new_txt))
        print(f"[OK DOCX] Preliminar enriquecido: {heading} (P[{idx}], salto de página preservado)")

    # 2. Marcadores de cuerpo y Anexo G en DOCX
    for label, old_txt, new_txt in BODY_REPLACEMENTS:
        p = next(par for par in doc.paragraphs if par.text.strip() == old_txt)
        tpl_rpr = copy.deepcopy(p.runs[0]._r.find(qn("w:rPr"))) if p.runs else None
        for r_el in list(p._p.findall(qn("w:r"))):
            p._p.remove(r_el)
        new_r = _make_normal_run(new_txt)
        if tpl_rpr is not None and len(tpl_rpr) > 0:
            # Conservar atributos adicionales si existieran manteniendo Times New Roman 12 pt sin negrita
            lang_el = tpl_rpr.find(qn("w:lang"))
            if lang_el is not None and new_r.find(qn("w:rPr")) is not None:
                pass
        p._p.append(new_r)
        print(f"[OK DOCX] Borrador enriquecido: {label}")

    # 3. Sincronización sobre TESIS.md
    for heading, new_txt in MD_PRELIM_INSERTIONS:
        old_block = f"{heading}\n\n---"
        new_block = f"{heading}\n\n{new_txt}\n\n---"
        assert md_text.count(old_block) == 1
        md_text = md_text.replace(old_block, new_block, 1)

    for label, old_txt, new_txt in BODY_REPLACEMENTS:
        assert md_text.count(old_txt) == 1, f"MD falta {label}"
        md_text = md_text.replace(old_txt, new_txt, 1)

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    ws_md.write_text(md_text, encoding="utf-8")
    print(f"[OK MD] Guardado sincronizado: {ws_md}")


def _count_external_hyperlinks(doc: docx.Document) -> int:
    rels = doc.part.rels
    total = 0
    for p in hl_mod._iter_target_paragraphs(doc):
        for hl in p._p.findall(qn("w:hyperlink")):
            rid = hl.get(qn("r:id"))
            if rid and rid in rels and rels[rid].reltype == RT.HYPERLINK:
                total += 1
    return total


def _count_pageref(doc: docx.Document) -> tuple[int, int]:
    fig_cnt = 0
    tab_cnt = 0
    for p in doc.paragraphs:
        for instr in p._p.findall(f".//{{{W_NS}}}instrText"):
            txt = (instr.text or "").strip()
            if "PAGEREF _RefFig" in txt:
                fig_cnt += 1
            elif "PAGEREF _RefTab" in txt:
                tab_cnt += 1
    return fig_cnt, tab_cnt


def verify() -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    doc = docx.Document(str(ws_docx))
    md_text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    refs = cap4_base.ref_paras(doc)
    assert len(refs) == 116, f"Refs={len(refs)} != 116"
    assert len(doc.tables) == 28, f"Tablas={len(doc.tables)} != 28"
    drawings = sum(len(p._p.findall(f".//{{{W_NS}}}drawing")) for p in doc.paragraphs)
    assert drawings == 12, f"Drawings={drawings} != 12"

    hl_ext = _count_external_hyperlinks(doc)
    assert hl_ext == 111, f"HyperlinksExternos={hl_ext} != 111"
    plain_urls = hl_mod._collect_plain_urls(doc)
    assert len(plain_urls) == 0, f"PlainURLs={len(plain_urls)} != 0"

    fig_ref, tab_ref = _count_pageref(doc)
    assert fig_ref == 12 and tab_ref == 20, f"PAGEREF=(Fig:{fig_ref}, Tab:{tab_ref})"

    dollar_hits = sum(p.text.count("$") for p in doc.paragraphs) + sum(
        c.text.count("$") for t in doc.tables for r in t.rows for c in r.cells
    )
    assert dollar_hits == 0, f"Dollars={dollar_hits} != 0"

    # Cero negritas en prosa corrida desde Cap. 3 hasta Anexo G inclusive
    i_cap3 = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip() == "3. DISEÑO METODOLÓGICO")
    i_anxh = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip().startswith("Anexo H."))
    bold_prosa = []
    for i in range(i_cap3 + 1, i_anxh):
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
    assert not bold_prosa, f"BoldProsaCap34={bold_prosa[:5]}"

    # Verificar preservación de RESUMEN y ABSTRACT con [Z], [X], [Y]
    p_resumen = doc.paragraphs[13].text
    p_abstract = doc.paragraphs[16].text
    for tok in ("[Z]", "[X]", "[Y]%"):
        assert tok in p_resumen and tok in p_abstract, f"Falta {tok} en RESUMEN/ABSTRACT"
        assert md_text.count(tok) == 2, f"Conteo de {tok} en TESIS.md != 2"

    # Verificar saltos de página preservados en P[7], P[9], P[11] y presencia exacta de los 9 borradores
    for heading, idx, new_txt in DOCX_PRELIM_INSERTIONS:
        p = doc.paragraphs[idx]
        assert p.text.strip() == new_txt, f"Texto inesperado en P[{idx}] ({heading})"
        brs = p._p.findall(f".//{{{W_NS}}}br")
        assert len(brs) == 1 and brs[0].get(qn("w:type")) == "page", f"Salto perdido en P[{idx}]"
        assert md_text.count(new_txt) == 1, f"Falta en TESIS.md: {heading}"

    full_docx_text = "\n".join(p.text for p in doc.paragraphs)
    for label, old_txt, new_txt in BODY_REPLACEMENTS:
        assert old_txt not in full_docx_text, f"Marcador antiguo aún presente en DOCX: {label}"
        assert full_docx_text.count(new_txt) == 1, f"Falta nuevo borrador en DOCX: {label}"
        assert old_txt not in md_text, f"Marcador antiguo aún presente en MD: {label}"
        assert md_text.count(new_txt) == 1, f"Falta nuevo borrador en MD: {label}"

    print(
        "[VERIFY PASS] "
        f"Refs={len(refs)} Tablas={len(doc.tables)} Drawings={drawings} "
        f"HyperlinksExternos={hl_ext} PlainURLs={len(plain_urls)} "
        f"PAGEREF=(Fig:{fig_ref}, Tab:{tab_ref}) Dollars={dollar_hits} "
        f"BoldProsaCap34={len(bold_prosa)} BorradoresEnriquecidos=9"
    )


def main() -> None:
    parser = argparse.ArgumentParser(description="Enriquece los 9 borradores pendientes manteniendo corchetes.")
    parser.add_argument("--dry-run", action="store_true", help="Valida anclas sin modificar archivos.")
    parser.add_argument("--verify-only", action="store_true", help="Ejecuta solo la verificación posterior.")
    args = parser.parse_args()

    preflight()
    if args.verify_only:
        verify()
        return

    apply_all(dry_run=args.dry_run)
    if not args.dry_run:
        verify()


if __name__ == "__main__":
    main()
