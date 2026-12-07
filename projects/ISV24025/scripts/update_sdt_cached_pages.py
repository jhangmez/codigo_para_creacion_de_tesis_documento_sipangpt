import sys, os
sys.path.insert(0, os.path.abspath("."))
import docx
import scripts.platform_utils as pu

def update_sdt_cached_pages():
    doc_path = pu.get_workspace_path()
    print(f"Loading doc: {doc_path}")
    doc = docx.Document(doc_path)
    
    body = doc._body._element
    sdt = None
    for child in body:
        if child.tag.endswith('sdt'):
            sdt = child
            break
            
    if sdt is None:
        print("ERROR: SDT not found")
        return
        
    w_ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    
    # Map of anchor -> new cached page string
    page_updates = {
        "_Toc246068022": "6",   # ABSTRACT
        "_Toc246068023": "7",   # Tabla de contenido
        "_Toc246068024": "11",  # Índice de figuras
        "_Toc246068025": "12",  # Índice de tablas
    }
    
    count = 0
    for hl in sdt.findall(f'.//{{{w_ns}}}hyperlink'):
        anchor = hl.attrib.get(f'{{{w_ns}}}anchor')
        if anchor in page_updates:
            new_page = page_updates[anchor]
            # find the run after fldChar type="separate"
            in_separate = False
            for r in hl.findall(f'{{{w_ns}}}r'):
                fldChar = r.find(f'{{{w_ns}}}fldChar')
                if fldChar is not None:
                    fc_type = fldChar.attrib.get(f'{{{w_ns}}}fldCharType')
                    if fc_type == 'separate':
                        in_separate = True
                        continue
                    elif fc_type == 'end':
                        in_separate = False
                        continue
                if in_separate:
                    t = r.find(f'{{{w_ns}}}t')
                    if t is not None and t.text and t.text.strip().isdigit():
                        print(f"Updating cached page for {anchor}: {t.text} -> {new_page}")
                        t.text = new_page
                        count += 1
                        
    print(f"Total cached pages updated: {count}")
    pu.dual_save(doc)

if __name__ == "__main__":
    update_sdt_cached_pages()
