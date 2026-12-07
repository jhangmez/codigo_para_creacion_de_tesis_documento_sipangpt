import sys
from pathlib import Path
repo_root = Path(__file__).resolve().parent.parent
if str(repo_root) not in sys.path:
    sys.path.insert(0, str(repo_root))

import docx
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
ns_w = nsdecls("w")

doc = docx.Document("TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx")

def inject_bookmark(p, b_id, b_name):
    # Remove existing bookmarks if any
    for el in list(p._p):
        if el.tag.endswith('bookmarkStart') or el.tag.endswith('bookmarkEnd'):
            p._p.remove(el)
    bm_start = parse_xml(f'<w:bookmarkStart {ns_w} w:id="{b_id}" w:name="{b_name}"/>')
    bm_end = parse_xml(f'<w:bookmarkEnd {ns_w} w:id="{b_id}"/>')
    p_pr = p._p.pPr
    if p_pr is not None:
        p_pr.addnext(bm_start)
    else:
        p._p.insert(0, bm_start)
    p._p.append(bm_end)

# Inject into the paragraphs that need bookmarks
target_headings = [
    (40, 101, "_Toc246068028_H"),
    (42, 102, "_Toc246068028_HG"),
    (44, 103, "_Toc246068028_HE"),
    (47, 104, "_Toc246068029"),
    (48, 105, "_Toc246068030"),
    (50, 106, "_Toc246068031"),
    (56, 107, "_Toc246068032"),
    (68, 108, "_Toc246068037")
]

for idx, b_id, b_name in target_headings:
    p = doc.paragraphs[idx]
    inject_bookmark(p, b_id, b_name)
    print(f"Injected bookmark {b_name} into P{idx}: {p.text}")

# Also update the SDT TOC anchor for 1.3
for child in doc._body._element:
    if child.tag.endswith("sdt"):
        sdt_content = child.find(f"{{{W_NS}}}sdtContent")
        if sdt_content is not None:
            for p in sdt_content.iter(f"{{{W_NS}}}p"):
                t = "".join(p.itertext())
                if "1.3. Hipótesis de la investigación" in t:
                    for hl in p.iter(f"{{{W_NS}}}hyperlink"):
                        hl.attrib[f"{{{W_NS}}}anchor"] = "_Toc246068028_H"
                    for instr in p.iter(f"{{{W_NS}}}instrText"):
                        instr.text = " PAGEREF _Toc246068028_H \\h "
                    # Replace '¡Error! Marcador no definido.' or initial number with 3
                    for t_elem in p.iter(f"{{{W_NS}}}t"):
                        if "¡Error" in t_elem.text:
                            t_elem.text = "3"
                elif "1.4. Objetivos" in t:
                    for t_elem in p.iter(f"{{{W_NS}}}t"):
                        if "¡Error" in t_elem.text:
                            t_elem.text = "3"
                elif "1.4.1. Objetivo General" in t:
                    for t_elem in p.iter(f"{{{W_NS}}}t"):
                        if "¡Error" in t_elem.text:
                            t_elem.text = "3"
                elif "1.4.2. Objetivos específicos" in t:
                    for t_elem in p.iter(f"{{{W_NS}}}t"):
                        if "¡Error" in t_elem.text:
                            t_elem.text = "4"
                elif "1.5. Justificación de la investigación" in t:
                    for t_elem in p.iter(f"{{{W_NS}}}t"):
                        if "¡Error" in t_elem.text:
                            t_elem.text = "4"
                elif "1.6. Estructura del informe" in t:
                    for t_elem in p.iter(f"{{{W_NS}}}t"):
                        if "¡Error" in t_elem.text:
                            t_elem.text = "6"

import scripts.platform_utils as pu
ws_path = pu.get_workspace_path()
try:
    doc.save(str(ws_path))
    print(f"Saved directly to: {ws_path}")
except PermissionError:
    updated_path = ws_path.parent / "TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.updated.docx"
    doc.save(str(updated_path))
    print(f"[BLOQUEO WORD] Word está abierto. Se guardó copia corregida en: {updated_path}")

