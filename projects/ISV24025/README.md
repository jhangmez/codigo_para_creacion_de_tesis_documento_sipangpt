# Proyecto Legacy — SipánGPT (`IS_V_2024_025`)

> **Estado:** `legacy` (archivado como referencia histórica)  
> **Código Unidad de Investigación FICSA-UNPRG:** `IS_V_2024_025`  
> **Título registrado:** *Chatbot basado en Transformers como asistente de soporte en operaciones de TI en una universidad privada en la región Lambayeque* (adaptado en el informe como *«Chatbot basado en Transformers como asistente en las operaciones de TI en una universidad privada en la región Lambayeque»*)  
> **Motivo de archivo:** El proyecto iniciado en octubre de 2024 venció administrativamente y fue dado de baja para presentar un nuevo planteamiento desde cero en `projects/provisional/`. Se conserva íntegro este expediente técnico y documental como respaldo histórico y base de consulta.

---

## Resumen de Avance Alcanzado en `IS_V_2024_025`

- **Espejo Dual completo:** `TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx` ↔ `TESIS.md`.
- **Referencias bibliográficas:** **116 fuentes** en APA 7ma edición con sangría francesa `1,27 cm` y orden alfabético estricto.
- **Elementos visuales y tabulares:** **12 figuras a 300 DPI** (`figures/`) y **28 tablas APA 7** (`20` en el cuerpo + `8` en los Anexos `A–F`), calibradas al ancho útil fijo de `15,0 cm` (`8504 dxa`).
- **Hipervínculos nativos OpenXML:** **111 hipervínculos externos** (`<w:hyperlink r:id="...">`, `0` URLs planas).
- **Auditoría académica:** `0` comas de Oxford, `0` guiones largos (`—`), `0` citas numéricas `[1]`, `0` residuos LaTeX `$` en el `.docx` y `0` negritas inline en prosa corrida de los Capítulos 3–4.
- **Bitácora histórica detallada (Hitos 1–43):** Ver [BITACORA_HISTORICA.md](BITACORA_HISTORICA.md).

---

## Estado Documental por Sección al Momento del Archivo

| Sección de la Tesis | Estado | Contenido Incorporado |
| :--- | :---: | :--- |
| **Páginas Preliminares** | 🟡 En progreso (`RESUMEN`/`ABSTRACT` e índices completos; `P2–P4` en borrador guiado) | Portada institucional UNPRG, `APROBACIÓN DEL JURADO`, `DEDICATORIA` y `AGRADECIMIENTOS` en borrador guiado, **Resumen** y **Abstract** de 1 página con ablación de tres vías en *Dev* (`N = 50`) y *Held-Out* (`N = 25`), Índice General automático (`TOC`), Índice de Figuras (`12` `PAGEREF`) e Índice de Tablas (`20` `PAGEREF`). |
| **Capítulo 1: Introducción** | ✅ Completo | `1.1`–`1.6`: situación problemática, formulación, hipótesis (`H1` alineada a Tier-0/Tier-1), objetivo general y 5 específicos, justificación cuatridimensional y estructura en 7 capítulos. |
| **Capítulo 2: Marco Teórico** | ✅ Completo (`tanda_10`) | `2.1` Antecedentes (10 nacionales + 15 internacionales), `2.2` Bases Teóricas (`2.2.1.1`–`2.2.4.8`), `2.3` Operacionalización en dos etapas y `Tabla 1`. |
| **Capítulo 3: Metodología** | ✅ Completo (`tanda_10` + `Held-Out`) | Diseño cuasi-experimental con ablación *ceteris paribus* de 3 vías (`Dev` `N = 50` + *Held-Out* `N = 25`), auditoría de fuga semántica, juez `gpt-6.2-astra`, **Figura 1** (300 DPI) y `Tablas 2–5`. |
| **Capítulo 4: Resultados** | 🟡 En progreso (`4.1`–`4.5.4` completos; `4.5.5`–`4.5.6` en borrador guiado) | Bloque técnico integral (`4.1`–`4.5.4`) con `Tablas 6–20` y `Figuras 2–12` a 300 DPI; pendientes de trabajo de campo con usuarios las secciones `4.5.5` (Escala SUS) y `4.5.6` (Contrastación H1/H2). |
| **Capítulos 5, 6 y 7** | ⏳ Borrador guiado | Guías estructuradas para Discusión, Conclusiones y Recomendaciones. |
| **Capítulo 8: Referencias** | ✅ Completo | **116 fuentes** APA 7 con hipervínculos nativos OpenXML. |
| **Anexos** | 🟡 Casi completo (`A–F` y `H` completos; `G` en borrador guiado) | Anexos `A–F` con `Tablas A1–F2` y Anexo `H` completo; Anexo `G` (SUS) en borrador guiado. |

---

## Verificación desde la Raíz del Repositorio

```bash
python3 manage.py audit --project ISV24025
python3 manage.py hyperlinks --project ISV24025 --verify-only
```
