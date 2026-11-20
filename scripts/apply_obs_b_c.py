import sys, os
sys.path.insert(0, os.path.abspath("."))
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import scripts.platform_utils as pu

def apply_changes():
    doc_path = pu.get_workspace_path()
    print(f"Loading document: {doc_path}")
    doc = docx.Document(doc_path)
    
    # 1. Update Resumen (P13)
    p_res = doc.paragraphs[13]
    old_res = "La muestra documental estuvo conformada por trece manuales de usuario y reglamentos oficiales vigentes correspondientes a la muestra intencional operativa de soporte de TI seleccionada a partir del acervo normativo público de la institución, organizados en cinco módulos operativos."
    new_res = "La muestra documental comprendió trece manuales de usuario y reglamentos oficiales vigentes, seleccionados intencionalmente para el soporte de TI a partir del acervo normativo público institucional y organizados en cinco módulos."
    
    if old_res in p_res.text:
        updated_res_text = p_res.text.replace(old_res, new_res)
        p_res.text = updated_res_text
        p_res.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        for r in p_res.runs:
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
            r.font.color.rgb = RGBColor(0, 0, 0)
        print("-> Resumen (P13) updated with concise sample sentence.")
    else:
        print("-> WARNING: Old Resumen sentence not found in P13. Text starts with:", repr(p_res.text[:60]))
        
    # 2. Update Abstract (P17)
    p_abs = doc.paragraphs[17]
    old_abs = "The documentary sample comprised thirteen active official user manuals and university regulations, selected as a purposive IT operational sample from the institution's public regulatory corpus, organized into five operational modules."
    new_abs = "The documentary sample comprised thirteen active official user manuals and university regulations, purposively selected for IT support from the institution's public regulatory corpus and organized into five modules."
    
    if old_abs in p_abs.text:
        updated_abs_text = p_abs.text.replace(old_abs, new_abs)
        p_abs.text = updated_abs_text
        p_abs.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        for r in p_abs.runs:
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
            r.font.color.rgb = RGBColor(0, 0, 0)
        print("-> Abstract (P17) updated with concise English sample sentence.")
    else:
        print("-> WARNING: Old Abstract sentence not found in P17. Text starts with:", repr(p_abs.text[:60]))

    # 3. Redundant page break (Blank Page 8)
    # Check paragraph 18, 19, 20
    body = doc._body._element
    p18 = doc.paragraphs[18]
    p19 = doc.paragraphs[19]
    p20 = doc.paragraphs[20]
    
    print(f"P18 text: {repr(p18.text[:40])}")
    print(f"P19 text: {repr(p19.text[:40])}, xml has br: {'w:br' in p19._p.xml}")
    print(f"P20 text: {repr(p20.text[:40])}")
    
    if "Keywords" in p18.text and p19.text == "" and "Tabla de contenido" in p20.text:
        # Eliminate P19 (the redundant break paragraph) and set page_break_before on P20
        body.remove(p19._p)
        p20.paragraph_format.page_break_before = True
        print("-> Redundant page break paragraph (P19) removed; page_break_before set to True on Tabla de contenido (P20).")
    else:
        print("-> WARNING: Paragraphs 18-20 structure does not match expected pattern.")

    # 4. Update Neumann reference in Capítulo 8 (Referencias)
    neumann_found = False
    for i, p in enumerate(doc.paragraphs):
        if "Neumann" in p.text and ("MoodleBot" in p.text or "LLM" in p.text) and i > 250:
            print(f"Found Neumann reference at P{i}: {repr(p.text[:80])}")
            # Clear runs
            p.text = ""
            p.style = doc.styles["Normal"]
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.left_indent = Pt(36)
            p.paragraph_format.first_line_indent = Pt(-36)
            p.paragraph_format.line_spacing = 1.5
            p.paragraph_format.space_after = Pt(6)
            
            # Run 1: Authors and article title
            r1 = p.add_run("Neumann, A. T., Yin, Y., Sowe, S., Decker, S., & Jarke, M. (2025). An LLM-driven chatbot in higher education for databases and information systems. ")
            r1.font.name = "Times New Roman"
            r1.font.size = Pt(12)
            r1.font.color.rgb = RGBColor(0, 0, 0)
            
            # Run 2: Journal name in italics
            r2 = p.add_run("IEEE Transactions on Education")
            r2.font.name = "Times New Roman"
            r2.font.size = Pt(12)
            r2.font.italic = True
            r2.font.color.rgb = RGBColor(0, 0, 0)
            
            # Run 3: Volume, pages, DOI
            r3 = p.add_run(", 68(1), 103–116. https://doi.org/10.1109/TE.2024.3467912")
            r3.font.name = "Times New Roman"
            r3.font.size = Pt(12)
            r3.font.color.rgb = RGBColor(0, 0, 0)
            
            neumann_found = True
            print("-> Neumann reference successfully updated to IEEE Transactions on Education (APA 7).")
            break
            
    if not neumann_found:
        print("-> ERROR: Neumann reference not found in Chapter 8!")

    # 5. Dual Save
    workspace_saved, onedrive_saved = pu.dual_save(doc)
    print(f"Dual save completed:\n  Workspace: {workspace_saved}\n  OneDrive: {onedrive_saved}")

if __name__ == "__main__":
    apply_changes()
