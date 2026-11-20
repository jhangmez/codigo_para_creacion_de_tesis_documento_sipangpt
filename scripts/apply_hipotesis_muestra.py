"""
Script quirúrgico para aplicar:
1. Reincorporación de la Hipótesis en el Capítulo 1 (Sección 1.3) y renumeración a 1.4 Objetivos, 1.5 Justificación, 1.6 Estructura.
2. Aclaración de la muestra intencional operativa de 13 documentos de soporte de TI en RESUMEN y ABSTRACT.
3. Actualización de las entradas de la Tabla de Contenidos (SDT TOC).
"""

import sys
from pathlib import Path

repo_root = Path(__file__).resolve().parent.parent
if str(repo_root) not in sys.path:
    sys.path.insert(0, str(repo_root))

import docx
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
import scripts.platform_utils as pu

def apply_hipotesis_muestra():
    docx_path = pu.get_workspace_path()
    print(f"[CARGA] Abriendo documento Word: {docx_path}")
    doc = docx.Document(str(docx_path))

    # =========================================================================
    # 1. ACTUALIZAR RESUMEN (P13) Y ABSTRACT (P17)
    # =========================================================================
    p13 = doc.paragraphs[13]
    old_res_sample = "La muestra documental estuvo conformada por trece manuales de usuario y reglamentos oficiales vigentes organizados en cinco módulos operativos."
    new_res_sample = "La muestra documental estuvo conformada por trece manuales de usuario y reglamentos oficiales vigentes correspondientes a la muestra intencional operativa de soporte de TI seleccionada a partir del acervo normativo público de la institución, organizados en cinco módulos operativos."
    if old_res_sample in p13.text:
        for r in p13.runs:
            if old_res_sample in r.text:
                r.text = r.text.replace(old_res_sample, new_res_sample)
                print("[RESUMEN] Aclaración de muestra incorporada exitosamente en runs.")
                break
        else:
            p13.text = p13.text.replace(old_res_sample, new_res_sample)
            print("[RESUMEN] Aclaración de muestra incorporada en paragraph text.")
    else:
        print("[RESUMEN] Aviso: No se encontró texto exacto en P13, verificando presencia.")

    p17 = doc.paragraphs[17]
    old_abs_sample = "The documentary sample comprised thirteen active official user manuals and university regulations organized into five operational modules."
    new_abs_sample = "The documentary sample comprised thirteen active official user manuals and university regulations, selected as a purposive IT operational sample from the institution's public regulatory corpus, organized into five operational modules."
    if old_abs_sample in p17.text:
        for r in p17.runs:
            if old_abs_sample in r.text:
                r.text = r.text.replace(old_abs_sample, new_abs_sample)
                print("[ABSTRACT] Aclaración de muestra incorporada exitosamente en runs.")
                break
        else:
            p17.text = p17.text.replace(old_abs_sample, new_abs_sample)
            print("[ABSTRACT] Aclaración de muestra incorporada en paragraph text.")
    else:
        print("[ABSTRACT] Aviso: No se encontró texto exacto en P17, verificando presencia.")

    # =========================================================================
    # 2. LOCALIZAR PÁRRAFO ANCLA (P39: PREGUNTA DEL PROBLEMA)
    # =========================================================================
    anchor_idx = None
    for i, p in enumerate(doc.paragraphs):
        if "¿Cómo puede un Chatbot basado en Transformers mejorar la eficiencia y calidad de la atención" in p.text:
            anchor_idx = i
            print(f"[ANCLA] Pregunta de investigación localizada en P{i}: {p.text[:70]}...")
            break

    if anchor_idx is None:
        raise ValueError("No se pudo localizar el párrafo ancla de la formulación del problema.")

    anchor_p = doc.paragraphs[anchor_idx]

    # =========================================================================
    # 3. CREAR PÁRRAFOS DE LA HIPÓTESIS E INSERTAR QUIRÚRGICAMENTE TRAS EL ANCLA
    # =========================================================================
    # Definición de párrafos a insertar: (estilo, texto)
    parrafos_hipotesis = [
        ("Heading 2", "1.3. Hipótesis de la investigación"),
        ("Normal", "A partir de la formulación del problema de investigación y de las necesidades asistenciales diagnosticadas en la mesa de ayuda universitaria, se establecen las siguientes hipótesis de trabajo:"),
        ("Heading 3", "1.3.1. Hipótesis general"),
        ("Normal", "La implementación de un asistente conversacional basado en la arquitectura Transformer y recuperación jerárquica guiada por estructura documental (Sipán-STAIR) mejora significativamente la eficiencia y la calidad de la atención en las operaciones de soporte de TI de una universidad privada en la región Lambayeque, automatizando la resolución de consultas procedimentales de primer contacto y alcanzando una superioridad sustancial en exactitud fáctica normativa frente a esquemas de ajuste fino aislado sin recuperación."),
        ("Heading 3", "1.3.2. Hipótesis específicas"),
        ("Normal", "• Hipótesis específica 1 (H1): La integración de un asistente conversacional basado en Transformers y recuperación jerárquica estructurada reduce el tiempo promedio de atención y resolución de consultas frecuentes de soporte de TI a menos de un minuto por requerimiento, frente a los tiempos de espera de hasta 72 horas registrados en los canales asistenciales tradicionales de la universidad."),
        ("Normal", "• Hipótesis específica 2 (H2): La arquitectura conversacional de recuperación jerárquica sobre Transformers (Sipán-STAIR) alcanza una exactitud fáctica significativamente superior y una reducción sustancial de la tasa de alucinación frente a un modelo de lenguaje adaptado mediante ajuste fino por adaptación de bajo rango (LoRA) en la resolución de consultas basadas en los manuales de usuario y reglamentos oficiales de la institución.")
    ]

    curr_p = anchor_p
    for style_name, text in parrafos_hipotesis:
        new_p = doc.add_paragraph(style=style_name)
        new_p.text = text
        # Formatear tipografía según estilo
        if style_name == "Normal":
            new_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            new_p.paragraph_format.line_spacing = 1.5
            new_p.paragraph_format.space_after = Pt(6)
            for r in new_p.runs:
                r.font.name = "Times New Roman"
                r.font.size = Pt(12)
                r.font.color.rgb = RGBColor(0, 0, 0)
        elif style_name == "Heading 2":
            new_p.paragraph_format.space_before = Pt(12)
            new_p.paragraph_format.space_after = Pt(4)
            new_p.paragraph_format.keep_with_next = True
            for r in new_p.runs:
                r.font.name = "Times New Roman"
                r.font.size = Pt(12)
                r.font.bold = True
                r.font.color.rgb = RGBColor(0, 0, 0)
        elif style_name == "Heading 3":
            new_p.paragraph_format.space_before = Pt(6)
            new_p.paragraph_format.space_after = Pt(2)
            new_p.paragraph_format.keep_with_next = True
            for r in new_p.runs:
                r.font.name = "Times New Roman"
                r.font.size = Pt(12)
                r.font.bold = True
                r.font.italic = True
                r.font.color.rgb = RGBColor(0, 0, 0)

        # Inserción quirúrgica en el árbol XML
        curr_p._p.addnext(new_p._p)
        curr_p = new_p

    print("[HIPOTESIS] 7 párrafos de Hipótesis insertados exitosamente tras el ancla.")

    # =========================================================================
    # 4. RENUMERAR SECCIONES POSTERIORES EN EL CAPÍTULO 1
    # =========================================================================
    for p in doc.paragraphs:
        t = p.text.strip()
        if t == "1.3. Objetivos":
            p.text = "1.4. Objetivos"
            p.style = "Heading 2"
            print("  Renumerado: 1.3. Objetivos -> 1.4. Objetivos")
        elif t == "1.3.1. Objetivo General":
            p.text = "1.4.1. Objetivo General"
            p.style = "Heading 3"
            print("  Renumerado: 1.3.1. Objetivo General -> 1.4.1. Objetivo General")
        elif t == "1.3.2. Objetivos específicos":
            p.text = "1.4.2. Objetivos específicos"
            p.style = "Heading 3"
            print("  Renumerado: 1.3.2. Objetivos específicos -> 1.4.2. Objetivos específicos")
        elif t == "1.4. Justificación de la investigación":
            p.text = "1.5. Justificación de la investigación"
            p.style = "Heading 2"
            print("  Renumerado: 1.4. Justificación -> 1.5. Justificación")
        elif t == "1.5. Estructura del informe":
            p.text = "1.6. Estructura del informe"
            p.style = "Heading 2"
            print("  Renumerado: 1.5. Estructura -> 1.6. Estructura")
        elif t.startswith("El presente informe de tesis se organiza formalmente en siete capítulos estructurados"):
            p.text = (
                "El presente informe de tesis se organiza formalmente en siete capítulos estructurados de la siguiente manera: "
                "El Capítulo 1 presenta la introducción, que integra la síntesis de la situación problemática en las operaciones de soporte de TI, "
                "la formulación del problema, las hipótesis de la investigación, el objetivo general, los objetivos específicos y las justificaciones teórica, "
                "práctica, social y ambiental. El Capítulo 2 desarrolla el marco teórico, articulando los antecedentes de investigación (nacionales e "
                "internacionales), las bases teóricas de la gestión de operaciones de TI, la arquitectura Transformer, el ajuste fino con LoRA, la "
                "generación aumentada por recuperación jerárquica (Sipán-STAIR) y la evaluación automatizada. El Capítulo 3 describe el marco metodológico, "
                "especificando el tipo y diseño de investigación, las variables de estudio, la población y muestra documental, el corpus de entrenamiento y "
                "los instrumentos de validación. El Capítulo 4 expone los resultados empíricos derivados del desarrollo de la solución, el entrenamiento local "
                "del modelo, la implementación de la plataforma web y los hallazgos cuantitativos del benchmark de exactitud y latencia. El Capítulo 5 aborda "
                "la discusión de resultados contrastando los hallazgos con la literatura científica. Los Capítulos 6 y 7 presentan las conclusiones y "
                "recomendaciones de la investigación, respectivamente, complementándose el documento con las referencias bibliográficas en formato APA 7 "
                "y los anexos metodológicos correspondientes."
            )
            print("  Texto de 1.6. Estructura del informe actualizado.")

    # =========================================================================
    # 5. ACTUALIZAR ENTRADAS EN LA TABLA DE CONTENIDO (SDT TOC)
    # =========================================================================
    W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    ns_w = nsdecls("w")
    for child in doc._body._element:
        if child.tag.endswith("sdt"):
            sdt_content = child.find(f"{{{W_NS}}}sdtContent")
            if sdt_content is None:
                continue

            for p in list(sdt_content):
                text_content = "".join(p.itertext())

                # Renumeraciones en SDT TOC
                if "1.3. Objetivos" in text_content and "1.3.1" not in text_content and "1.3.2" not in text_content:
                    for t_elem in p.iter(f"{{{W_NS}}}t"):
                        if t_elem.text and "1.3. Objetivos" in t_elem.text:
                            t_elem.text = t_elem.text.replace("1.3. Objetivos", "1.4. Objetivos")
                    print("  SDT TOC: 1.3. Objetivos -> 1.4. Objetivos")

                elif "1.3.1. Objetivo General" in text_content:
                    for t_elem in p.iter(f"{{{W_NS}}}t"):
                        if t_elem.text and "1.3.1. Objetivo General" in t_elem.text:
                            t_elem.text = t_elem.text.replace("1.3.1. Objetivo General", "1.4.1. Objetivo General")
                    print("  SDT TOC: 1.3.1. Objetivo General -> 1.4.1. Objetivo General")

                elif "1.3.2. Objetivos específicos" in text_content:
                    for t_elem in p.iter(f"{{{W_NS}}}t"):
                        if t_elem.text and "1.3.2. Objetivos específicos" in t_elem.text:
                            t_elem.text = t_elem.text.replace("1.3.2. Objetivos específicos", "1.4.2. Objetivos específicos")
                    print("  SDT TOC: 1.3.2. Objetivos específicos -> 1.4.2. Objetivos específicos")

                elif "1.4. Justificación de la investigación" in text_content:
                    for t_elem in p.iter(f"{{{W_NS}}}t"):
                        if t_elem.text and "1.4. Justificación de la investigación" in t_elem.text:
                            t_elem.text = t_elem.text.replace("1.4. Justificación de la investigación", "1.5. Justificación de la investigación")
                    print("  SDT TOC: 1.4. Justificación -> 1.5. Justificación")

                elif "1.5. Estructura del informe" in text_content:
                    for t_elem in p.iter(f"{{{W_NS}}}t"):
                        if t_elem.text and "1.5. Estructura del informe" in t_elem.text:
                            t_elem.text = t_elem.text.replace("1.5. Estructura del informe", "1.6. Estructura del informe")
                    print("  SDT TOC: 1.5. Estructura -> 1.6. Estructura")

                # Insertar entrada 1.3 Hipótesis tras 1.2
                if "1.2. Formulación del problema de investigación" in text_content:
                    xml_hip_toc = f"""
                    <w:p {ns_w}>
                        <w:pPr>
                            <w:pStyle w:val="TDC2"/>
                            <w:rPr>
                                <w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/>
                                <w:noProof/>
                                <w:color w:val="auto"/>
                                <w:kern w:val="2"/>
                                <w:lang w:val="es-PE" w:eastAsia="es-PE"/>
                            </w:rPr>
                        </w:pPr>
                        <w:hyperlink w:anchor="_Toc_Hipotesis" w:history="1">
                            <w:r>
                                <w:rPr>
                                    <w:rStyle w:val="Hipervnculo"/>
                                    <w:noProof/>
                                </w:rPr>
                                <w:t>1.3. Hipótesis de la investigación</w:t>
                            </w:r>
                            <w:r>
                                <w:rPr><w:noProof/><w:webHidden/></w:rPr>
                                <w:tab/>
                            </w:r>
                            <w:r>
                                <w:rPr><w:noProof/><w:webHidden/></w:rPr>
                                <w:fldChar w:fldCharType="begin"/>
                            </w:r>
                            <w:r>
                                <w:rPr><w:noProof/><w:webHidden/></w:rPr>
                                <w:instrText xml:space="preserve"> PAGEREF _Toc_Hipotesis \\h </w:instrText>
                            </w:r>
                            <w:r>
                                <w:rPr><w:noProof/><w:webHidden/></w:rPr>
                                <w:fldChar w:fldCharType="separate"/>
                            </w:r>
                            <w:r>
                                <w:rPr><w:noProof/><w:webHidden/></w:rPr>
                                <w:t>3</w:t>
                            </w:r>
                            <w:r>
                                <w:rPr><w:noProof/><w:webHidden/></w:rPr>
                                <w:fldChar w:fldCharType="end"/>
                            </w:r>
                        </w:hyperlink>
                    </w:p>
                    """
                    new_toc_p = parse_xml(xml_hip_toc)
                    p.addnext(new_toc_p)
                    print("  SDT TOC: Inyectada entrada para 1.3. Hipótesis de la investigación.")

    # =========================================================================
    # 6. GUARDADO DUAL
    # =========================================================================
    ws_path, od_path = pu.dual_save(doc)
    print(f"[FINALIZADO] Documento Word actualizado y guardado en: {ws_path}")

if __name__ == "__main__":
    apply_hipotesis_muestra()
