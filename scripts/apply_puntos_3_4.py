"""
Script quirúrgico para aplicar Punto 3 y Punto 4 en TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx:
1. Punto 3.1: Carrizales y Ramirez (2019) -> Carrizales y Ramírez (2019)
2. Punto 3.2: muestras muestrales representativas -> muestras representativas
3. Punto 4.1: Asgari et al. (2025): 'of llms for' -> 'of LLMs for'
4. Punto 4.2: Babar et al. (2025): 'human-ai' -> 'human-AI'
5. Punto 4.3: Chavan et al. (2024): 'lighter llms:' -> 'lighter LLMs:'
"""

import sys
from pathlib import Path

# Asegurar raíz del repo en sys.path
repo_root = Path(__file__).resolve().parent.parent
if str(repo_root) not in sys.path:
    sys.path.insert(0, str(repo_root))

import docx
import scripts.platform_utils as pu

def apply_puntos_3_4():
    docx_path = pu.get_workspace_path()
    print(f"[CARGA] Abriendo documento: {docx_path}")
    doc = docx.Document(str(docx_path))

    # 1. Punto 3.1: Carrizales y Ramirez -> Ramírez
    found_carrizales = False
    for i, p in enumerate(doc.paragraphs):
        if "Carrizales y Ramirez" in p.text:
            for r in p.runs:
                if "Carrizales y Ramirez" in r.text:
                    r.text = r.text.replace("Carrizales y Ramirez", "Carrizales y Ramírez")
                    found_carrizales = True
                    print(f"[PUNTO 3.1] P{i}: 'Carrizales y Ramirez' -> 'Carrizales y Ramírez'")
                    break
    if not found_carrizales:
        print("[AVISO] No se encontró 'Carrizales y Ramirez' en el docx.")

    # 2. Punto 3.2: muestras muestrales representativas -> muestras representativas
    found_muestras = False
    for i, p in enumerate(doc.paragraphs):
        if "muestras muestrales representativas" in p.text:
            for r in p.runs:
                if "muestras muestrales representativas" in r.text:
                    r.text = r.text.replace("muestras muestrales representativas", "muestras representativas")
                    found_muestras = True
                    print(f"[PUNTO 3.2] P{i}: 'muestras muestrales representativas' -> 'muestras representativas'")
                    break
    if not found_muestras:
        print("[AVISO] No se encontró 'muestras muestrales representativas' en el docx.")

    # 3. Punto 4.1: Asgari et al. llms -> LLMs
    found_asgari = False
    for i, p in enumerate(doc.paragraphs):
        if "Asgari, E." in p.text and "llms" in p.text:
            for r in p.runs:
                if "llms" in r.text:
                    r.text = r.text.replace("of llms for", "of LLMs for")
                    found_asgari = True
                    print(f"[PUNTO 4.1] P{i}: Asgari 'of llms for' -> 'of LLMs for'")
                    break
    if not found_asgari:
        print("[AVISO] No se encontró 'llms' en referencia Asgari.")

    # 4. Punto 4.2: Babar et al. human-ai -> human-AI
    found_babar = False
    for i, p in enumerate(doc.paragraphs):
        if "Babar, Z." in p.text and "human-ai" in p.text:
            for r in p.runs:
                if "human-ai" in r.text:
                    r.text = r.text.replace("human-ai", "human-AI")
                    found_babar = True
                    print(f"[PUNTO 4.2] P{i}: Babar 'human-ai' -> 'human-AI'")
                    break
    if not found_babar:
        print("[AVISO] No se encontró 'human-ai' en referencia Babar.")

    # 5. Punto 4.3: Chavan et al. llms -> LLMs
    found_chavan = False
    for i, p in enumerate(doc.paragraphs):
        if "Chavan, A." in p.text and "llms" in p.text:
            for r in p.runs:
                if "llms" in r.text:
                    r.text = r.text.replace("lighter llms:", "lighter LLMs:")
                    found_chavan = True
                    print(f"[PUNTO 4.3] P{i}: Chavan 'lighter llms:' -> 'lighter LLMs:'")
                    break
    if not found_chavan:
        print("[AVISO] No se encontró 'llms' en referencia Chavan.")

    # Guardado dual
    ws_path, od_path = pu.dual_save(doc)
    print("[FINALIZADO] Edición quirúrgica aplicada con éxito.")

if __name__ == "__main__":
    apply_puntos_3_4()
