"""
Script quirúrgico para actualizar la infraestructura real y arquitectura de despliegue en el Capítulo 2:
- Renombra 2.2.4.7 en Índice (TESIS.md y SDT DOCX) y en encabezado P172 (preservando _Toc246085170).
- Actualiza 2.2.3.2 (nodo Edge Mac Mini M4 + Ollama Gemma-4 Fine-Tuned + ai-desa.sipangpt.com vía Cloudflare Tunnels).
- Agrega 3.er párrafo en 2.2.4.5 explicando la separación Dev (Neon) vs. Prod (PostgreSQL + pgvector db-prod en Docker Compose / VPS OVHcloud).
- Redacta 3 párrafos en 2.2.4.7: Docker multi-stage (node:22-alpine), CI/CD (GitHub Actions / GHCR + VPS OVHcloud) y Redes de Borde (Cloudflare).
- Inserta en modo solo-inserción alfabética 5 nuevas referencias APA 7 verificadas (82 -> 87), manteniendo intactas las 82 existentes.
- Respeta estrictamente la advertencia de seguridad: cero IPs, hostnames OVH exactos, IDs de Cloudflare o correos personales.
"""

from __future__ import annotations

import re
import sys
import unicodedata
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from platform_utils import (
    DOCUMENT_DEFAULT_NAME,
    MARKDOWN_DEFAULT_NAME,
    create_backup,
    dual_save,
    get_workspace_path,
)

try:
    import docx
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.shared import Cm, Pt, RGBColor
except ImportError:
    print("Error: python-docx no está instalado. Ejecute: pip install -r requirements.txt")
    sys.exit(1)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

OLD_2247_TITLE = "2.2.4.7. Integración y Despliegue Continuos (CI/CD con Vercel y Neon)"
NEW_2247_TITLE = "2.2.4.7. Contenerización con Docker, CI/CD (GitHub Actions / GHCR) y Redes de Borde (Cloudflare)"

NEW_2232_PARA2 = (
    "Sobre esta base de bajo nivel, Ollama (2024) estructura una capa de orquestación, empaquetado declarativo "
    "(*Modelfile*) y servicio de interfaz REST y línea de comandos que estandariza la gestión del ciclo de vida de "
    "modelos abiertos como la familia Gemma (Gemma Team, 2024). En la arquitectura híbrida *Edge-Cloud* del presente "
    "estudio, el equipo Mac Mini Apple Silicon M4 opera como nodo *Edge* de inferencia local ejecutando Ollama con el "
    "modelo Gemma-4 adaptado mediante *Fine-Tuning*, expuesto de forma cifrada hacia la red de producción "
    "(`ai-desa.sipangpt.com`) mediante túneles seguros de *Cloudflare Tunnels* (*Zero Trust*) sin abrir puertos "
    "públicos entrantes en el entorno local (Cloudflare, Inc., 2026), otorgando sustento operativo verificable a la "
    "contrastación empírica frente a la arquitectura RAG en la nube."
)

NEW_2245_PARA3 = (
    "En términos de despliegue operativo, la plataforma adopta una separación estricta entre los entornos de desarrollo "
    "y producción. Durante las etapas de desarrollo y pruebas aisladas se utiliza Neon (2024), arquitectura PostgreSQL "
    "*serverless* con desacople entre cómputo y almacenamiento que facilita la ramificación lógica ágil (*database "
    "branching*) y validación de migraciones sin afectar datos operativos. En contraste, el entorno de producción "
    "ejecuta un contenedor dedicado de PostgreSQL con `pgvector` (`db-prod`) orquestado mediante Docker Compose "
    "(Docker Inc., 2026a) dentro del mismo servidor privado virtual (VPS en OVHcloud con Ubuntu 22.04 LTS, 2 vCores, "
    "4 GB de RAM y 40 GB de almacenamiento SSD en la región US-West) que aloja la aplicación web, minimizando la "
    "latencia interna de red y consolidando la administración productiva."
)

NEW_2247_PARAS = [
    (
        "Para asegurar portabilidad determinística entre desarrollo y producción, la aplicación adopta la contenerización "
        "mediante Docker, tecnología fundada sobre mecanismos de aislamiento del núcleo Linux como grupos de control "
        "(*cgroups*) y espacios de nombres (*namespaces*) estandarizados mediante `runc` y `containerd` bajo la *Open "
        "Container Initiative* (Merkel, 2014; Docker Inc., 2026b). A diferencia de las máquinas virtuales tradicionales que "
        "emulan hardware e incluyen un sistema operativo invitado completo por instancia, los contenedores comparten el "
        "núcleo del anfitrión ejecutando procesos aislados en espacio de usuario con mínima sobrecarga de memoria y "
        "arranque casi instantáneo (Docker Inc., 2026b). En la construcción de la imagen aplicacional se implementa el "
        "patrón de compilación multietapa (*multi-stage builds*; Docker Inc., 2026a) sobre la base ligera `node:22-alpine` "
        "dividida en tres fases: `deps` para la instalación controlada de dependencias, `builder` para la generación del "
        "cliente Prisma y compilación optimizada de Next.js en modo `standalone` y `runner` como imagen final mínima "
        "ejecutada bajo un usuario no privilegiado (`nextjs`), reduciendo el peso del artefacto y la superficie de ataque."
    ),
    (
        "La automatización de la entrega se soporta en un flujo de Integración y Despliegue Continuos (CI/CD) sobre "
        "GitHub Actions y el registro de contenedores *GitHub Container Registry* (`ghcr.io`; GitHub, Inc., 2026). Ante "
        "cada evento *push* hacia las ramas `main` o `feature/V2`, etiquetas de versión semántica (`v*.*.*`) o activación "
        "manual, el flujo compila la imagen multietapa, etiqueta el artefacto con metadatos trazables y lo publica en "
        "`ghcr.io`. Posteriormente, una etapa de despliegue remoto vía SSH sobre el servidor privado virtual productivo "
        "(OVHcloud, Ubuntu 22.04 LTS, 2 vCores, 4 GB de RAM y 40 GB SSD en región US-West) actualiza el clúster mediante "
        "`docker compose pull` y `docker compose up -d --remove-orphans`, verifica la disponibilidad del motor PostgreSQL "
        "con `pg_isready`, habilita idempotentemente `pgvector` mediante `CREATE EXTENSION IF NOT EXISTS vector`, "
        "sincroniza el esquema relacional con `prisma db push` y depura imágenes obsoletas con `docker image prune` "
        "(Docker Inc., 2026a; GitHub, Inc., 2026)."
    ),
    (
        "En la capa perimetral y de entrega global de tráfico, la plataforma gestiona el dominio público `sipangpt.com` "
        "a través de la infraestructura de red de borde de Cloudflare, Inc. (2026), integrando resolución DNS autoritativa, "
        "cifrado SSL/TLS de extremo a extremo y almacenamiento en caché de activos estáticos en el borde para optimizar "
        "los tiempos de carga hacia la comunidad académica. De forma articulada, la comunicación hacia el nodo local de "
        "inferencia alojado en el equipo Apple Silicon M4 se encapsula mediante *Cloudflare Tunnels* bajo el modelo *Zero "
        "Trust* (Cloudflare, Inc., 2026), estableciendo un conducto cifrado saliente que expone el subdominio de "
        "inferencia (`ai-desa.sipangpt.com`) hacia el flujo productivo sin exponer direcciones IP locales ni abrir puertos "
        "públicos en la red del nodo."
    ),
]

NEW_REFERENCES_5 = [
    "Cloudflare, Inc. (2026). *Cloudflare Tunnel and SSL/TLS edge network documentation*. Cloudflare Developers. https://developers.cloudflare.com/tunnel/",
    "Docker Inc. (2026a). *Multi-stage builds and Docker Compose documentation*. Docker Docs. https://docs.docker.com/build/building/multi-stage/",
    "Docker Inc. (2026b). *Use containers to build, share and run your applications*. https://www.docker.com/resources/what-container/",
    "GitHub, Inc. (2026). *GitHub Actions and Container Registry (GHCR) documentation*. GitHub Docs. https://docs.github.com/en/actions",
    "Merkel, D. (2014). Docker: Lightweight Linux containers for consistent development and deployment. *Linux Journal*, 2014(239), Artículo 2.",
]


def sort_key(text: str) -> str:
    """Normaliza acentos para ordenamiento alfabético APA 7."""
    plain = text.replace("*", "")
    return unicodedata.normalize("NFKD", plain.lower()).encode("ASCII", "ignore").decode("utf-8")


def md_to_docx_clean(text: str) -> str:
    """Convierte tokens Markdown inline ($, `) a texto limpio para Word."""
    out = text.replace("`", "")
    out = out.replace("$", "")
    return out


def add_formatted_runs(p, md_text: str, font_size_pt: float = 12.0) -> None:
    """Analiza **negrita** y *cursiva* y añade runs en Times New Roman."""
    clean = md_to_docx_clean(md_text)
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", clean)
    for tok in tokens:
        if not tok:
            continue
        is_bold = False
        is_italic = False
        content = tok
        if tok.startswith("**") and tok.endswith("**"):
            content = tok[2:-2]
            is_bold = True
        elif tok.startswith("*") and tok.endswith("*"):
            content = tok[1:-1]
            is_italic = True
        r = p.add_run(content)
        r.font.name = "Times New Roman"
        r.font.size = Pt(font_size_pt)
        r.font.color.rgb = RGBColor(0, 0, 0)
        if is_bold:
            r.bold = True
        if is_italic:
            r.italic = True


def get_bookmarks(p) -> list[str]:
    return [b.attrib.get(f"{{{W_NS}}}name") for b in p._p.findall(f".//{{{W_NS}}}bookmarkStart")]


def apply_to_docx(docx_path: Path) -> list[str]:
    print(f"\n[DOCX] Cargando {docx_path}...")
    doc = docx.Document(str(docx_path))

    # 0. Snapshot inmutable de las 82 referencias existentes
    orig_ref_paras = []
    in_ref = False
    for p in doc.paragraphs:
        t = p.text.strip()
        if t == "8. REFERENCIAS":
            in_ref = True
            continue
        if in_ref:
            if t.startswith("9. ANEXOS"):
                break
            if t:
                orig_ref_paras.append(p)

    assert len(orig_ref_paras) == 82, f"Se esperaban 82 referencias previas en DOCX, hay {len(orig_ref_paras)}"
    orig_ref_snapshot = [p.text.strip() for p in orig_ref_paras]

    # Localizar encabezados ancla
    idx_2232 = idx_2245 = idx_2247 = None
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        if t == "2.2.3.2. Motor de inferencia local: Ollama y Llama.cpp":
            idx_2232 = i
        elif t == "2.2.4.5. PostgreSQL y Extensión pgvector":
            idx_2245 = i
        elif t == OLD_2247_TITLE:
            idx_2247 = i

    assert idx_2232 is not None and idx_2245 is not None and idx_2247 is not None, (
        f"Encabezados no encontrados: 2232={idx_2232}, 2245={idx_2245}, 2247={idx_2247}"
    )
    assert "_Toc246085170" in get_bookmarks(doc.paragraphs[idx_2247]), "Falta marcador _Toc246085170 en 2.2.4.7"

    # Capturar referencias directas a objetos Paragraph antes de insertar nodos
    p_h2247 = doc.paragraphs[idx_2247]
    p_2232_p2 = doc.paragraphs[idx_2232 + 2]
    p_2245_p2 = doc.paragraphs[idx_2245 + 2]
    p_2247_p1 = doc.paragraphs[idx_2247 + 1]
    p_2247_p2 = doc.paragraphs[idx_2247 + 2]

    # 1. Renombrar 2.2.4.7 en SDT TOC
    sdt_updated = 0
    for elem in doc._body._element:
        if elem.tag.endswith("sdt"):
            for t_el in elem.findall(f".//{{{W_NS}}}t"):
                if t_el.text == OLD_2247_TITLE:
                    t_el.text = NEW_2247_TITLE
                    sdt_updated += 1
    assert sdt_updated == 1, f"Se esperaba actualizar 1 entrada SDT para 2.2.4.7, actualizadas={sdt_updated}"
    print("  [DOCX] SDT TOC actualizado para 2.2.4.7.")

    # 2. Renombrar encabezado P(idx_2247) preservando runs[0] y marcador _Toc246085170
    assert len(p_h2247.runs) >= 1 and OLD_2247_TITLE in p_h2247.runs[0].text
    p_h2247.runs[0].text = NEW_2247_TITLE
    for extra_r in p_h2247.runs[1:]:
        extra_r.text = ""
    print("  [DOCX] Encabezado 2.2.4.7 renombrado preservando _Toc246085170.")

    # 3. Actualizar 2.2.3.2 segundo párrafo
    assert p_2232_p2.text.strip().startswith("Sobre esta base de bajo nivel, Ollama")
    p_2232_p2.text = ""
    p_2232_p2.style = doc.styles["Normal"]
    p_2232_p2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_2232_p2.paragraph_format.line_spacing = 1.5
    p_2232_p2.paragraph_format.space_after = Pt(6)
    add_formatted_runs(p_2232_p2, NEW_2232_PARA2, font_size_pt=12.0)
    print("  [DOCX] 2.2.3.2 párrafo 2 actualizado (nodo Edge M4 + Ollama + Cloudflare Tunnels).")

    # 4. Insertar 3.er párrafo en 2.2.4.5 tras p_2245_p2
    assert p_2245_p2.text.strip().startswith("Para escalar la recuperación semántica")
    p_2245_p3 = doc.add_paragraph()
    p_2245_p3.style = doc.styles["Normal"]
    p_2245_p3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_2245_p3.paragraph_format.line_spacing = 1.5
    p_2245_p3.paragraph_format.space_after = Pt(6)
    add_formatted_runs(p_2245_p3, NEW_2245_PARA3, font_size_pt=12.0)
    p_2245_p2._p.addnext(p_2245_p3._p)
    print("  [DOCX] 2.2.4.5 párrafo 3 insertado (Dev Neon vs Prod Docker Compose db-prod).")

    # 5. Reemplazar los 2 párrafos de 2.2.4.7 e insertar el 3.ro
    assert "Vercel (2024)" in p_2247_p1.text and "Neon (2024)" in p_2247_p2.text

    for target_p, content_md in ((p_2247_p1, NEW_2247_PARAS[0]), (p_2247_p2, NEW_2247_PARAS[1])):
        target_p.text = ""
        target_p.style = doc.styles["Normal"]
        target_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        target_p.paragraph_format.line_spacing = 1.5
        target_p.paragraph_format.space_after = Pt(6)
        add_formatted_runs(target_p, content_md, font_size_pt=12.0)

    p_2247_p3 = doc.add_paragraph()
    p_2247_p3.style = doc.styles["Normal"]
    p_2247_p3.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_2247_p3.paragraph_format.line_spacing = 1.5
    p_2247_p3.paragraph_format.space_after = Pt(6)
    add_formatted_runs(p_2247_p3, NEW_2247_PARAS[2], font_size_pt=12.0)
    p_2247_p2._p.addnext(p_2247_p3._p)
    print("  [DOCX] 2.2.4.7 actualizado con 3 párrafos (Docker / GitHub Actions-GHCR / Cloudflare).")

    # 6. Insertar 5 nuevas referencias en orden alfabético SIN tocar las 82 existentes
    ordered_refs: list[tuple[str, object]] = [(sort_key(p.text.strip()), p._p) for p in orig_ref_paras]
    for ref_md in sorted(NEW_REFERENCES_5, key=sort_key):
        new_p = doc.add_paragraph()
        new_p.style = doc.styles["Normal"]
        new_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        new_p.paragraph_format.line_spacing = 1.5
        new_p.paragraph_format.space_after = Pt(6)
        new_p.paragraph_format.left_indent = Cm(1.27)
        new_p.paragraph_format.first_line_indent = Cm(-1.27)
        add_formatted_runs(new_p, ref_md, font_size_pt=12.0)

        sk = sort_key(ref_md)
        ins_idx = len(ordered_refs)
        for k, (existing_sk, _) in enumerate(ordered_refs):
            if sk < existing_sk:
                ins_idx = k
                break
        if ins_idx == len(ordered_refs):
            ordered_refs[-1][1].addnext(new_p._p)
        else:
            ordered_refs[ins_idx][1].addprevious(new_p._p)
        ordered_refs.insert(ins_idx, (sk, new_p._p))

    print("  [DOCX] 5 nuevas referencias insertadas alfabéticamente (total: 87).")

    ws_saved, od_saved = dual_save(doc, docx_path.name)
    print(f"  [DOCX] Guardado en workspace: {ws_saved} (OneDrive: {od_saved})")

    # Verificación directa tras recarga
    vdoc = docx.Document(str(ws_saved))
    assert any(p.text.strip() == NEW_2247_TITLE and "_Toc246085170" in get_bookmarks(p) for p in vdoc.paragraphs)
    assert all(p.text.strip() != OLD_2247_TITLE for p in vdoc.paragraphs)
    for elem in vdoc._body._element:
        if elem.tag.endswith("sdt"):
            sdt_texts = [t.text for t in elem.findall(f".//{{{W_NS}}}t")]
            assert NEW_2247_TITLE in sdt_texts
            assert OLD_2247_TITLE not in sdt_texts

    final_refs = []
    in_r = False
    for p in vdoc.paragraphs:
        t = p.text.strip()
        if t == "8. REFERENCIAS":
            in_r = True
            continue
        if in_r:
            if t.startswith("9. ANEXOS"):
                break
            if t:
                final_refs.append(t)

    assert len(final_refs) == 87, f"Esperadas 87 refs en DOCX, hay {len(final_refs)}"
    for orig in orig_ref_snapshot:
        assert orig in final_refs, f"Referencia previa alterada en DOCX: {orig!r}"
    assert final_refs == sorted(final_refs, key=sort_key), "Referencias DOCX desordenadas"
    print("  [DOCX] Verificación posguardado PASSED (82 previas intactas, 87 totales, _Toc246085170 preservado).")
    return orig_ref_snapshot


def apply_to_markdown(md_path: Path, orig_docx_refs: list[str]) -> None:
    print(f"\n[MD] Cargando {md_path}...")
    with open(md_path, "r", encoding="utf-8") as f:
        content = f.read()

    # 1. Renombrar 2.2.4.7 en TOC y encabezado
    assert content.count(OLD_2247_TITLE) == 2, f"Se esperaban 2 ocurrencias de {OLD_2247_TITLE!r} en TESIS.md"
    content = content.replace(OLD_2247_TITLE, NEW_2247_TITLE)

    # 2. Actualizar 2.2.3.2 párrafo 2
    old_2232_p2 = (
        "Sobre esta base de bajo nivel, Ollama (2024) estructura una capa de orquestación, empaquetado declarativo "
        "(*Modelfile*) y servicio de interfaz REST y línea de comandos que estandariza la gestión del ciclo de vida de "
        "modelos abiertos como la familia Gemma (Gemma Team, 2024). Al encapsular el ajuste de la plantilla del sistema, "
        "la ventana de contexto y los parámetros de muestreo en puntos de acceso HTTP reproducibles, Ollama facilita tanto "
        "las pruebas locales controladas como el desacoplamiento de la inferencia del modelo adaptado hacia servidores "
        "remotos dedicados para su contrastación empírica frente a arquitecturas RAG."
    )
    assert content.count(old_2232_p2) == 1
    content = content.replace(old_2232_p2, NEW_2232_PARA2)

    # 3. Agregar 3.er párrafo en 2.2.4.5
    anchor_2245 = "recuperación y tiempo de respuesta en la arquitectura Sipán-STAIR."
    assert content.count(anchor_2245) == 1
    content = content.replace(anchor_2245, anchor_2245 + "\n\n" + NEW_2245_PARA3)

    # 4. Reemplazar los 2 párrafos de 2.2.4.7 por los 3 nuevos
    old_2247_block_pat = rf"(#### {re.escape(NEW_2247_TITLE)}\s*\n\n)(.*?)(\n\n## 2\.3\. Operacionalización de variables)"
    new_2247_body = "\n\n".join(NEW_2247_PARAS)
    content, n_rep = re.subn(
        old_2247_block_pat,
        lambda m: m.group(1) + new_2247_body + m.group(3),
        content,
        count=1,
        flags=re.DOTALL,
    )
    assert n_rep == 1, "No se pudo actualizar bloque 2.2.4.7 en TESIS.md"

    # 5. Insertar las 5 nuevas referencias alfabéticamente sin tocar las 82 existentes
    ref_sec_pat = r"(# 8\. REFERENCIAS\s*\n\n)(.*?)(\n---\s*\n\n# 9\. ANEXOS)"
    m_ref = re.search(ref_sec_pat, content, flags=re.DOTALL)
    assert m_ref is not None
    orig_md_refs = [x.strip() for x in m_ref.group(2).strip().split("\n\n") if x.strip()]
    assert len(orig_md_refs) == 82
    assert [x.replace("*", "") for x in orig_md_refs] == orig_docx_refs

    merged = list(orig_md_refs)
    for new_ref in NEW_REFERENCES_5:
        sk = sort_key(new_ref)
        ins_at = len(merged)
        for k, cur in enumerate(merged):
            if sk < sort_key(cur):
                ins_at = k
                break
        merged.insert(ins_at, new_ref)

    content = content[: m_ref.start(2)] + "\n\n".join(merged) + "\n" + content[m_ref.end(2) :]

    with open(md_path, "w", encoding="utf-8") as f:
        f.write(content)

    # Verificación tras recarga
    with open(md_path, "r", encoding="utf-8") as f:
        v_md = f.read()
    assert OLD_2247_TITLE not in v_md
    assert v_md.count(NEW_2247_TITLE) == 2
    vm_ref = re.search(ref_sec_pat, v_md, flags=re.DOTALL)
    final_md_refs = [x.strip() for x in vm_ref.group(2).strip().split("\n\n") if x.strip()]
    assert len(final_md_refs) == 87
    for orig in orig_md_refs:
        assert orig in final_md_refs
    assert final_md_refs == sorted(final_md_refs, key=sort_key)
    print("  [MD] Verificación posguardado PASSED (82 previas intactas, 87 totales).")


def main() -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)

    backup = create_backup(ws_docx)
    print(f"[BACKUP] Respaldo previo creado en: {backup}")

    orig_refs = apply_to_docx(ws_docx)
    apply_to_markdown(ws_md, orig_refs)
    print("\n[COMPLETADO] Infraestructura real y 5 referencias APA 7 aplicadas con éxito.")


if __name__ == "__main__":
    main()
