"""Implementa los Puntos 4.1 (Métricas IR), 3.2 (Meta-evaluación Humana) y 4.3 (Costos y TCO).

Aplica de forma sincronizada y reversible sobre TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
(con respaldo previo y guardado dual) y TESIS.md:
1. Punto 4.1 (4.3.2 y 4.5.2): aclara la naturaleza heurística sub-milisegundo (< 1 ms) de
   routeQueryToToCBranches frente a Majri (2026) e incorpora la Tabla 15 de métricas IR
   (Hit@1/3/5, DocRecall@8, MRR@8, nDCG@8, Chunk-P@3/5/8), la micro-corrección de Chunk-P@8,
   la trazabilidad de source_doc sin "Reglamento USS", Article-Level Hit@8 = 92,86% (13/14)
   y el diagnóstico intra-documento del Art. 27° en Pagos y Cobranzas.
2. Punto 4.3 (4.4.1, Tabla 11 y nueva Tabla 12): amplía la fila 4 de la Tabla 11 e incorpora
   costos reales de producción en Paid Tier y TCO consolidado (78,66 USD/año VPS Essential 2-4-40
   en OVHcloud, 0,03 USD ingesta única, 0,01495 a 0,01922 USD/consulta, 48,64 a 55,05 USD/ciclo
   de 1500 consultas y 130,98 a 145,94 USD/año para 3500 consultas), sin exponer códigos de factura
   ni hostnames privados, declarando el modelo analítico de dos cotas sin Implicit Context Caching.
3. Punto 3.2 (4.5.3 y 8. REFERENCIAS): posiciona como evidencia principal la meta-evaluación humana
   por consenso (20 C / 5 P / 0 I; 90,00%) frente a gpt-6.2-astra (13 C / 8 P / 4 I; 68,00%) sobre
   Sipán-STAIR RAG (Held-Out, N = 25), incorporando Tabla 16 (concordancia y 0/25 indulgencia),
   Tabla 17 (matriz de confusión 3x3), la segunda paradoja de sesgo marginal (Feinstein & Cicchetti,
   1990), κ_quad = 0,4248 (Landis & Koch, 1977) y caso #12 (S/ 10/crédito), dejando la concordancia
   inter-LLM en FT como verificación secundaria e insertando Landis y Koch (1977) en 8. REFERENCIAS
   (115 -> 116).
4. Renumeración íntegra de Tablas (14 -> 18) y actualización del Índice de Tablas (PAGEREF).
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

sys.path.insert(0, str(Path(__file__).resolve().parent))
import apply_cap3_tanda10 as cap3_base  # noqa: E402
import apply_cap4_bloque_tecnico as cap4_base  # noqa: E402
import apply_obs_3_a_6 as obs36  # noqa: E402
from platform_utils import (  # noqa: E402
    DOCUMENT_DEFAULT_NAME,
    MARKDOWN_DEFAULT_NAME,
    create_backup,
    dual_save,
    get_workspace_path,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# --- PUNTO 4.1a: 4.3.2 ---
OLD_432_END_DOCX = "explícita de 0,22 a resoluciones aprobatorias de directorio e impulso de 0,11 a fragmentos que contienen tablas de costos y tarifarios."
OLD_432_END_MD = OLD_432_END_DOCX

ADD_432_MD = (
    " Desde el punto de vista arquitectónico, `routeQueryToToCBranches` constituye una adaptación heurística "
    "determinista de latencia sub-milisegundo (`< 1 ms` en memoria RAM), diseñada deliberadamente para evitar "
    "una llamada LLM adicional de enrutamiento sobre el árbol ToC como la propuesta en arquitecturas puras "
    "(Majri, 2026), ahorrando costo y latencia operativa mientras sostiene un 100,00% de `DocRecall@8` y un "
    "`MRR@8` de 0,8708 en validación iterativa a 0,9033 en la prueba ciega *held-out*."
)
ADD_432_DOCX = ADD_432_MD.replace("`", "")

# --- PUNTO 4.3: 4.4.1, Tabla 11 fila 4 y nueva Tabla 12 ---
OLD_TAB11_R4C2 = (
    "Tarifa mensual fija y acotada en VPS Ubuntu 22.04 LTS (2 vCores, 4 GB RAM, 40 GB SSD) "
    "con respaldos automatizados y alta viabilidad institucional."
)
NEW_TAB11_R4C2 = (
    "Tarifa fija verificada de 78,66 USD anuales (6,56 USD/mes; 26,22 USD por ciclo de 4 meses) en plan "
    "VPS Essential 2-4-40 de OVHcloud (2 vCores, 4 GB RAM, 40 GB SSD) con respaldos automatizados."
)

NEW_441_P3_MD = (
    "En el plano financiero operativo, la facturación anual verificada del plan VPS Essential 2-4-40 en OVHcloud "
    "asciende a `78,66 USD/año` (`6,56 USD/mes` o `26,22 USD` por ciclo académico de cuatro meses, incluyendo "
    "descuento por compromiso anual e impuestos en `0,00 USD`). Sobre esta infraestructura fija se contabilizó "
    "una ingesta inicial única de los trece documentos oficiales (`~150 201` tokens totales a razón conservadora "
    "de `4,0` caracteres por token en `gemini-embedding-2`) con un costo de apenas `0,03 USD`. Para el consumo "
    "recurrente en producción se adoptaron las tarifas vigentes de *Paid Tier* (Google, 2026) con el fin de "
    "asegurar la política de cero entrenamiento sobre datos institucionales, combinando la vectorización de "
    "consulta (`gemini-embedding-2` a `0,20 USD` por millón de tokens), el reescritor multiturno "
    "(`gemini-3.1-flash-lite` a `0,25 USD` entrada y `1,50 USD` salida por millón) y el generador RAG "
    "(`gemini-4-hydrogen` con `thinking_level='low'` a `1,50 USD` entrada y `7,50 USD` salida por millón). "
    "Por transparencia metodológica, dado que el cliente de pruebas registró longitudes reales promedio de "
    "respuesta (`1730,4` caracteres en validación iterativa y `1528,2` caracteres en *held-out*) sin exponer "
    "en los registros JSON externos el desglose crudo de `TokenUsageLog`, el costo variable corresponde a un "
    "modelo analítico de dos cotas calibrado con dichas longitudes reales y tarifas de *Paid Tier* (sin descontar "
    "aún el ahorro adicional del *Implicit Context Caching*), arrojando entre `0,01495 USD` (escenario base) y "
    "`0,01922 USD` (cota conservadora alta) por consulta, equivalente a `22,42` a `28,83 USD` por ciclo "
    "académico de `1500` consultas (ver Tabla 12)."
)

NEW_441_P4_MD = (
    "Como consolida la Tabla 12, el Costo Total de Propiedad (TCO) asciende a `48,64` a `55,05 USD` por ciclo "
    "académico (`0,032` a `0,037 USD` por consulta resuelta) y a `130,98` a `145,94 USD` anuales (`~10,92` a "
    "`12,16 USD/mes` totales para una proyección anual de `3500` consultas, asumiendo dos ciclos regulares de "
    "`1500` consultas más un ciclo de verano y nivelación de `500` consultas). Cabe precisar que el arbitraje "
    "con `gpt-6.2-astra` constituye una herramienta científica ejecutada exclusivamente fuera de línea durante "
    "la validación y no genera gasto recurrente en operación productiva."
)

# --- TABLAS NUEVAS ---
TABLES_NEW: dict[str, dict] = {
    "Tabla 12": {
        "num": "Tabla 12",
        "bm": "_RefTab12",
        "title": "Estructura de costos reales de producción en Paid Tier y Costo Total de Propiedad (TCO) de Sipán-STAIR RAG",
        "headers": [
            "Componente u horizonte operativo",
            "Base de cálculo verificada",
            "Monto fijo o unitario (USD)",
            "Proyección consolidada (USD)",
        ],
        "widths_cm": [4.1, 4.9, 3.0, 3.0],
        "bold_last": True,
        "compact": True,
        "rows": [
            [
                "Infraestructura fija (VPS OVHcloud)",
                "Facturación anual verificada del plan VPS Essential 2-4-40 (2 vCores, 4 GB RAM, 40 GB SSD)",
                "6,56 USD/mes (26,22 USD/ciclo)",
                "78,66 USD/año",
            ],
            [
                "Ingesta inicial única (13 manuales)",
                "~150 201 tokens totales vectorizados con gemini-embedding-2 (0,20 USD por 1M tokens)",
                "0,03 USD (pago único)",
                "0,03 USD (re-indexación anual)",
            ],
            [
                "Costo variable por consulta (Paid Tier)",
                "Modelo analítico de dos cotas (embedding + rewriter + gemini-4-hydrogen low; 1730,4 y 1528,2 caracteres medios)",
                "0,01495 a 0,01922 USD/consulta",
                "22,42 a 28,83 USD por ciclo (1500)",
            ],
            [
                "TCO por ciclo académico (4 meses)",
                "Prorrateo fijo VPS (26,22 USD) más consumo variable para 1500 consultas diagnosticadas (Anexo H)",
                "0,032 a 0,037 USD/consulta resuelta",
                "48,64 a 55,05 USD/ciclo",
            ],
            [
                "TCO anual consolidado (12 meses)",
                "VPS anual (78,66 USD) más 3500 consultas (dos ciclos regulares de 1500 más un ciclo verano/nivelación de 500)",
                "~10,92 a 12,16 USD/mes totales",
                "130,98 a 145,94 USD/año",
            ],
        ],
        "source": (
            "*Fuente:* Elaboración propia a partir de la facturación anual verificada del plan VPS Essential 2-4-40 en "
            "OVHcloud, tarifario vigente de Google Gemini API en *Paid Tier* (Google, 2026) y diagnóstico de demanda "
            "institucional (Anexo H), sin descontar el ahorro adicional por *Implicit Context Caching*."
        ),
        "cached_page": "95",
    },
    "Tabla 15": {
        "num": "Tabla 15",
        "bm": "_RefTab15",
        "title": "Métricas de recuperación documental (IR) de Sipán-STAIR RAG en validación iterativa (N = 50) y prueba ciega final held-out (N = 25)",
        "headers": [
            "Métrica de recuperación documental",
            "Validación iterativa (Dev, N = 50)",
            "Prueba ciega final (Held-Out, N = 25)",
            "Interpretación técnica",
        ],
        "widths_cm": [4.2, 2.9, 3.0, 4.9],
        "bold_last": False,
        "compact": True,
        "rows": [
            ["Document HitRate@1 (Hit@1 / P@1)", "80,00% (40 / 50)", "84,00% (21 / 25)", "Más de 4 de cada 5 consultas aciertan la fuente en el puesto 1."],
            ["Document HitRate@3 (Hit@3)", "92,00% (46 / 50)", "96,00% (24 / 25)", "Cobertura casi total dentro de los tres primeros resultados."],
            ["Document HitRate@5 (Hit@5)", "98,00% (49 / 50)", "100,00% (25 / 25)", "Cero fallos de alcance documental en Top-5 del Held-Out."],
            ["Document Recall@8 (DocRecall@8)", "1,0000 (100,00%)", "1,0000 (100,00%)", "Recupera el 100% de las fuentes esperadas (incluye 3/3 multi-doc)."],
            ["Document MRR@8", "0,8708", "0,9033", "Rango promedio del primer acierto cercano al puesto 1,1."],
            ["Document nDCG@8", "0,9026", "0,9284", "Ordenamiento jerárquico altamente concentrado en el tope del ranking."],
            ["Chunk Precision@3 (P@3)", "0,7133", "0,7867", "Entre 2,1 y 2,4 de los tres primeros fragmentos provienen del documento objetivo."],
            ["Chunk Precision@5 (P@5)", "0,5240", "0,6320", "Transición controlada hacia fragmentos complementarios."],
            ["Chunk Precision@8 (P@8)", "0,4025", "0,5200", "Supera el techo inicial 0,3750 por expansión chunkIndex ± 1 y casos multi-doc."],
        ],
        "source": (
            "*Fuente:* Auditoría determinista sin re-inferencia sobre las 8 citas ordenadas registradas en "
            "`run_sipan_stair_rag.json` de `tanda_10` (N = 50) y `heldout_ciego` (N = 25), contrastadas contra "
            "`data.jsonl` y los 13 manuales oficiales (Kumar et al., 2026; Manning et al., 2008)."
        ),
        "cached_page": "104",
    },
    "Tabla 16": {
        "num": "Tabla 16",
        "bm": "_RefTab16",
        "title": "Métricas de meta-evaluación entre el consenso humano del equipo tesista y el juez ciego gpt-6.2-astra sobre Sipán-STAIR RAG (held-out, N = 25)",
        "headers": [
            "Métrica de meta-evaluación (N = 25)",
            "Resultado observado",
            "Interpretación metodológica",
        ],
        "widths_cm": [5.1, 3.1, 6.8],
        "bold_last": False,
        "compact": True,
        "rows": [
            ["Acuerdo exacto (C=C, P=P, I=I)", "15 / 25 (60,00%)", "10 discrepancias totales entre consenso humano y juez LLM."],
            ["Acuerdo ordinal adyacente (|Δ| ≤ 1 escalón)", "24 / 25 (96,00%)", "Solo el caso #12 difiere en dos escalones (C humano vs. I del juez)."],
            ["Acuerdo binario Útil (C/P) vs. Fallida (I)", "21 / 25 (84,00%)", "Alta convergencia al discriminar respuestas operativamente útiles."],
            ["Kappa de Cohen no ponderado (κ)", "0,2308", "Atenuado por el desplazamiento asimétrico de severidad marginal (0 I vs. 4 I)."],
            ["Kappa ponderado lineal (κ_lin)", "0,3210", "Concordancia ordinal aceptable según Landis y Koch (1977)."],
            ["Kappa ponderado cuadrático (κ_quad)", "0,4248", "Concordancia ordinal moderada apropiada para la escala C > P > I (Landis & Koch, 1977)."],
            ["Sesgo de indulgencia del LLM (LLM > Humano)", "0 / 25 (0,00%)", "Cero inflación: en 10/10 discrepancias el juez automático fue más estricto."],
        ],
        "source": (
            "*Fuente:* Contrastación ciega entre la evaluación humana por consenso del equipo tesista (20 C / 5 P / 0 I; "
            "90,00%) y `heldout_judge_cache.json` de `gpt-6.2-astra` (13 C / 8 P / 4 I; 68,00%) (Feinstein & "
            "Cicchetti, 1990; Gu et al., 2026; Landis & Koch, 1977)."
        ),
        "cached_page": "106",
    },
    "Tabla 17": {
        "num": "Tabla 17",
        "bm": "_RefTab17",
        "title": "Matriz de confusión 3×3 entre el consenso humano del equipo tesista y el juez independiente ciego gpt-6.2-astra (held-out RAG, N = 25)",
        "headers": [
            "Consenso humano \\ gpt-6.2-astra",
            "C",
            "P",
            "I",
            "Total humano",
        ],
        "widths_cm": [4.2, 2.0, 4.0, 2.6, 2.2],
        "bold_last": True,
        "compact": True,
        "rows": [
            ["C (Correcta)", "13", "6 (#2, #3, #9, #14, #20, #22)", "1 (#12)", "20"],
            ["P (Parcial)", "0", "2 (#7, #25)", "3 (#13, #15, #16)", "5"],
            ["I (Incorrecta)", "0", "0", "0", "0"],
            ["Total gpt-6.2-astra", "13", "8", "4", "25"],
        ],
        "source": (
            "*Fuente:* Registros pareados caso por caso de la meta-evaluación humana ciega sobre "
            "`run_sipan_stair_rag.json` y `heldout_judge_cache.json` (N = 25; Gu et al., 2026; Landis & Koch, 1977)."
        ),
        "cached_page": "107",
    },
}

# --- PUNTO 4.1b: BLOQUE IR EN 4.5.2 ---
NEW_452_IR_P1_MD = (
    "En coherencia con las métricas de Recuperación de Información fundamentadas en la sección 2.2.2.2.c, "
    "se auditaron de forma determinista las ocho citas ordenadas devueltas por Sipán-STAIR en "
    "`run_sipan_stair_rag.json` sobre ambas baterías experimentales: en el conjunto de validación iterativa "
    "(N = 50), aunque los registros serializados conservaban el marcador genérico institucional como etiqueta "
    "agrupada, los 50 casos emparejaron exactamente con `data.jsonl` recuperando el atributo real `source_doc` "
    "en el 100,00% de los casos; en el conjunto *held-out* (N = 25), cada instancia ya incluía su documento de "
    "origen esperado, incorporando tres escenarios multi-documento. Como consolida la Tabla 15, el motor "
    "alcanzó `Document Recall@8 = 100,00%` en ambos bancos (`50/50` en validación iterativa y `25/25` en "
    "*held-out*, cubriendo `3/3` casos multi-documento), con `Document HitRate@1` de `80,00%` a `84,00%`, "
    "`Document MRR@8` de `0,8708` a `0,9033` y `Document nDCG@8` de `0,9026` a `0,9284`, demostrando que más "
    "de cuatro de cada cinco consultas sitúan la fuente exacta en la primera posición (Kumar et al., 2026; "
    "Manning et al., 2008)."
)

NEW_452_IR_P2_MD = (
    "En cuanto a la precisión de fragmentos (`Chunk-P@8`), cabe precisar arquitectónicamente que el límite de "
    "diversidad documental (`RAG_MAX_CHUNKS_PER_DOC = 3`, techo teórico `0,3750` en consultas mono-documento) "
    "actúa exclusivamente en la selección inicial del Top-8, pero la etapa posterior de expansión de vecinos "
    "contiguos (`chunkIndex ± 1`) y los tres casos multi-documento permiten superar `0,3750` (alcanzando "
    "`0,4025` en validación iterativa y `0,5200` en *held-out*, con pico de `0,7250` en *Pagos y Cobranzas*). "
    "Adicionalmente, la auditoría granular sobre los catorce casos del *held-out* que especifican artículos "
    "normativos concretos verificó un `Article-Level Hit@8 = 92,86%` (`13/14`, único fallo de artículo en `#15`), "
    "revelando el origen exacto de los tres fallos residuales en *Pagos y Cobranzas* (`#12`, `#13` y `#15`): "
    "pese a obtener `DocRecall@8 = 100,00%` y `MRR@8 = 1,0000`, el Artículo 27° del reglamento de cobranza "
    "(Tarifario de Tasas), potenciado por el impulso a tablas tarifarias (`0,11`) y la expansión `chunkIndex ± 1`, "
    "ocupó `5/8` ranuras en `#12`, `3/8` en `#11`, `2/8` en `#15` y `1/8` en `#13`, desplazando fuera del Top-8 "
    "a los Artículos 15° y 17° en `#13` y a los Artículos 19° y 20° en `#15`, lo que demuestra un desbalance "
    "de granularidad intra-documento antes que un fallo del enrutamiento ToC o del índice híbrido."
)

# --- PUNTO 3.2: BLOQUE META-EVALUACIÓN HUMANA EN 4.5.3 ---
NEW_453_HUM_P1_MD = (
    "En cumplimiento de las directrices metodológicas de meta-evaluación frente a criterio humano propuestas por "
    "Gu et al. (2026, pp. 13, 18) y Zheng et al. (2023), se ejecutó como evidencia principal una auditoría "
    "humana ciega sobre las 25 respuestas reales emitidas por Sipán-STAIR RAG en el conjunto *held-out* frente "
    "al *Ground Truth verbatim* de los trece manuales oficiales, ocultando los veredictos y razonamientos de "
    "`gpt-6.2-astra`. Por rigor científico y transparencia ante el jurado examinador, dado que las planillas "
    "independientes de ambos coautores coincidieron exactamente en `25/25` casos (`20 C`, `5 P` y `0 I`; "
    "exactitud global de `90,00%`), el bloque humano se reporta formalmente como evaluación por consenso del "
    "equipo tesista frente a las calificaciones del árbitro ciego `gpt-6.2-astra` (`13 C`, `8 P` y `4 I`; "
    "exactitud global de `68,00%`). Tal como muestran las Tablas 16 y 17, ambos juicios alcanzaron un "
    "`60,00%` de acuerdo exacto (`15/25`), un `96,00%` de acuerdo ordinal adyacente (`±1` escalón, `24/25`) y "
    "un `84,00%` de concordancia binaria entre respuestas operativamente útiles (`C`/`P`) y fallidas (`I`, "
    "`21/25`). Si bien el coeficiente kappa no ponderado descendió a `κ = 0,2308`, dicho valor responde al "
    "desplazamiento asimétrico de severidad marginal (`0 I` en consenso humano frente a `4 I` en el juez LLM, "
    "segunda paradoja de sesgo marginal descrita por Feinstein & Cicchetti, 1990), por lo que la métrica "
    "metodológicamente adecuada para la escala ordinal `C > P > I` es el kappa ponderado cuadrático "
    "`κ_quad = 0,4248` (*concordancia moderada* según Landis & Koch, 1977; con `κ_lin = 0,3210`) acompañado "
    "de `0/25` (`0,00%`) de sesgo de indulgencia del modelo evaluador."
)

NEW_453_HUM_P2_MD = (
    "El análisis caso por caso de las diez discrepancias registradas confirma que en el `100,00%` de ellas "
    "(`10/10`) `gpt-6.2-astra` emitió un dictamen más estricto que el consenso humano (`−22,00` puntos "
    "porcentuales en exactitud global). De manera ilustrativa, el caso `#12` (única discrepancia de dos "
    "escalones entre `C` humano e `I` del juez automático) demuestra que `gpt-6.2-astra` fue incluso más "
    "riguroso que el consenso humano al detectar una cifra de recargo (`S/ 10` por crédito) ausente en el "
    "Artículo 9° del reglamento oficial (`alucinacion_detectada = True`), validando empíricamente el `68,00%` "
    "obtenido en *held-out* (y el `77,00%` de calibración iterativa) como una cota inferior conservadora "
    "libre de auto-indulgencia."
)

OLD_453_SEC_OPEN = (
    "En concordancia con las directrices de meta-evaluación inter-evaluador propuestas por Gu et al. (2026, pp. 13, 23), "
    "se verificó la estabilidad del juicio automatizado"
)
NEW_453_SEC_OPEN = (
    "Como verificación secundaria complementaria sobre la Rama A, en concordancia con las directrices de "
    "meta-evaluación inter-evaluador propuestas por Gu et al. (2026, pp. 13, 23), se contrastó la estabilidad "
    "del juicio automatizado"
)

# --- REFERENCIA NUEVA: Landis & Koch (1977) ---
LANDIS_MD = (
    "Landis, J. R., & Koch, G. G. (1977). The measurement of observer agreement for categorical data. "
    "*Biometrics, 33*(1), 159–174. https://doi.org/10.2307/2529310"
)
LANDIS_SEGMENTS = [
    ("Landis, J. R., & Koch, G. G. (1977). The measurement of observer agreement for categorical data. ", False),
    ("Biometrics, 33", True),
    ("(1), 159–174. https://doi.org/10.2307/2529310", False),
]

# --- RENUMERACIÓN CRUZADA DE TABLAS (12->13, 13->14, 14->18) ---
# (etiqueta, old_md, new_md, old_docx, new_docx)
CROSSREF_UPDATES = [
    (
        "4.5.2 ref Tabla 12 -> 13",
        "(`tanda_5` a `tanda_10`; ver Tabla 12).",
        "(`tanda_5` a `tanda_10`; ver Tabla 13).",
        "(tanda_5 a tanda_10; ver Tabla 12).",
        "(tanda_5 a tanda_10; ver Tabla 13).",
    ),
    (
        "4.5.2 ref Tabla 13 -> 14 (intro)",
        "En la Décima Tanda oficial (Tabla 13 y Figura 8)",
        "En la Décima Tanda oficial (Tabla 14 y Figura 8)",
        "En la Décima Tanda oficial (Tabla 13 y Figura 8)",
        "En la Décima Tanda oficial (Tabla 14 y Figura 8)",
    ),
    (
        "4.5.2 ref Tabla 13 -> 14 (analisis)",
        "modalidades de diálogo (Tabla 13 y Figura 8)",
        "modalidades de diálogo (Tabla 14 y Figura 8)",
        "modalidades de diálogo (Tabla 13 y Figura 8)",
        "modalidades de diálogo (Tabla 14 y Figura 8)",
    ),
    (
        "4.5.3 ref Tabla 14 -> 18",
        "calidad del corpus (resumidas en la Tabla 14),",
        "calidad del corpus (resumidas en la Tabla 18),",
        "calidad del corpus (resumidas en la Tabla 14),",
        "calidad del corpus (resumidas en la Tabla 18),",
    ),
]


def _insert_table_before(doc: docx.Document, anchor_next_p, spec: dict, bm_id: int) -> None:
    """Inserta una tabla APA 7 completa con su marcador _RefTab* antes de `anchor_next_p`."""
    p_num = anchor_next_p.insert_paragraph_before("")
    p_num.style = doc.styles["Normal"]
    p_num.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_num.paragraph_format.space_before = Pt(6)
    p_num.paragraph_format.space_after = Pt(1)
    p_num.paragraph_format.line_spacing = 1.15
    p_num.paragraph_format.keep_with_next = True
    cap4_base.add_formatted_runs(p_num, f"**{spec['num']}**", font_size_pt=12.0)
    cap4_base.wrap_para_with_bookmark(p_num, spec["bm"], bm_id)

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


def _insert_body_para_before(anchor_next_p, markup_md: str) -> None:
    """Inserta un párrafo de cuerpo académico APA 7 antes de `anchor_next_p`."""
    p = anchor_next_p.insert_paragraph_before("")
    cap4_base.style_body_para(p)
    cap4_base.add_formatted_runs(p, markup_md.replace("`", ""), font_size_pt=12.0)


def _rename_table_label_and_bm(doc: docx.Document, old_num: str, old_bm: str, new_num: str, new_bm: str) -> None:
    """Renombra etiqueta 'Tabla X' y su marcador w:bookmarkStart/@w:name sin tocar orden."""
    hits = [p for p in doc.paragraphs if p.text.strip() == old_num and p.style.name == "Normal"]
    assert len(hits) == 1, f"Etiqueta '{old_num}' esperada 1 vez, halladas={len(hits)}"
    p = hits[0]
    p.runs[0].text = new_num
    for r in p.runs[1:]:
        r.text = ""
    bm_hits = 0
    for bs in p._p.findall(f".//{{{W_NS}}}bookmarkStart"):
        if bs.get(qn("w:name")) == old_bm:
            bs.set(qn("w:name"), new_bm)
            bm_hits += 1
    assert bm_hits == 1, f"Bookmark '{old_bm}' esperado 1 vez en '{old_num}', hallados={bm_hits}"


def _render_md_table(spec: dict) -> str:
    """Genera bloque de tabla APA 7 en Markdown."""
    return (
        f"**{spec['num']}**  \n"
        f"*{spec['title']}*\n\n"
        f"{cap4_base.md_table(spec['headers'], spec['rows'])}\n"
        f"{spec['source']}"
    )


def _insert_landis_docx(doc: docx.Document) -> list[str]:
    """Inserta alfabéticamente a Landis y Koch (1977) en 8. REFERENCIAS (115 -> 116)."""
    refs = cap4_base.ref_paras(doc)
    assert len(refs) == 115, f"Se esperaban 115 referencias iniciales, hay {len(refs)}"
    orig_texts = [p.text.strip() for p in refs]
    new_full = "".join(t for t, _ in LANDIS_SEGMENTS)
    assert not any(t == new_full for t in orig_texts), "Landis & Koch (1977) ya existe en DOCX"
    new_key = obs36._sort_key(new_full)
    anchor_p = next((p for p in refs if obs36._sort_key(p.text) > new_key), None)
    assert anchor_p is not None, "No se halló ancla posterior a Landis & Koch (1977)"

    p_new = anchor_p.insert_paragraph_before("")
    p_new.style = doc.styles["Normal"]
    pf = p_new.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf.left_indent = Cm(1.27)
    pf.first_line_indent = Cm(-1.27)
    pf.line_spacing = 1.5
    pf.space_after = Pt(6)
    for txt, is_it in LANDIS_SEGMENTS:
        r = p_new.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(12)
        r.font.color.rgb = RGBColor(0, 0, 0)
        if is_it:
            r.italic = True
    return orig_texts


def _insert_landis_md(md_text: str) -> str:
    """Inserta alfabéticamente Landis & Koch (1977) en 8. REFERENCIAS de TESIS.md."""
    marker_start = "# 8. REFERENCIAS\n"
    marker_end = "\n# 9. ANEXOS"
    i1 = md_text.index(marker_start) + len(marker_start)
    i2 = md_text.index(marker_end)
    block = md_text[i1:i2].strip("\n")
    entries = [e.strip() for e in block.split("\n\n") if e.strip()]
    assert len(entries) == 115, f"MD Referencias iniciales={len(entries)} != 115"
    assert not any("Landis, J. R." in e for e in entries), "Landis & Koch ya existe en MD"
    new_key = obs36._sort_key(LANDIS_MD.replace("*", ""))
    idx = next((k for k, e in enumerate(entries) if obs36._sort_key(e.replace("*", "")) > new_key), len(entries))
    entries.insert(idx, LANDIS_MD)
    return md_text[:i1] + "\n" + "\n\n".join(entries) + "\n\n---\n" + md_text[i2:]


def _update_index_tables_docx(doc: docx.Document) -> None:
    """Actualiza el Índice de Tablas del documento Word con Tabla 12..Tabla 18 y campos PAGEREF."""
    p_idx_list = [i for i, p in enumerate(doc.paragraphs[:85]) if p.text.strip().startswith("Tabla 12:")]
    assert len(p_idx_list) == 1, f"Entrada Tabla 12 en Índice esperada 1 vez: {len(p_idx_list)}"
    start_i = p_idx_list[0]
    p12_old = doc.paragraphs[start_i]
    p13_old = doc.paragraphs[start_i + 1]
    p14_old = doc.paragraphs[start_i + 2]
    assert p13_old.text.strip().startswith("Tabla 13:") and p14_old.text.strip().startswith("Tabla 14:")
    anchor_after = p14_old._p.getnext()
    assert anchor_after is not None

    # Obtener títulos exactos de todas las tablas 12..18 desde el cuerpo ya actualizado
    body_titles: dict[str, tuple[str, str]] = {}
    for num in ("12", "13", "14", "15", "16", "17", "18"):
        lbl = f"Tabla {num}"
        idx = next(i for i, p in enumerate(doc.paragraphs) if p.text.strip() == lbl and p.style.name == "Normal" and i > 100)
        title = doc.paragraphs[idx + 1].text.strip()
        cached = TABLES_NEW[lbl]["cached_page"] if lbl in TABLES_NEW else {
            "Tabla 13": "101",
            "Tabla 14": "102",
            "Tabla 18": "108",
        }[lbl]
        body_titles[lbl] = (title, cached)

    for old_p in (p12_old, p13_old, p14_old):
        old_p._p.getparent().remove(old_p._p)

    for num in ("12", "13", "14", "15", "16", "17", "18"):
        lbl = f"Tabla {num}"
        title, cached_page = body_titles[lbl]
        new_p = cap4_base.make_index_pageref_para(doc, f"{lbl}: {title}", f"_RefTab{num}", cached_page)
        anchor_after.addprevious(new_p._p)
    print("[OK DOCX] Índice de tablas actualizado (Tabla 12 a Tabla 18 con PAGEREF)")


def preflight() -> None:
    """Valida reglas gramaticales, APA 7, anonimización y seguridad antes de cualquier escritura."""
    blocks: list[str] = [
        ADD_432_MD,
        ADD_432_DOCX,
        NEW_TAB11_R4C2,
        NEW_441_P3_MD,
        NEW_441_P4_MD,
        NEW_452_IR_P1_MD,
        NEW_452_IR_P2_MD,
        NEW_453_HUM_P1_MD,
        NEW_453_HUM_P2_MD,
        NEW_453_SEC_OPEN,
        LANDIS_MD,
    ]
    for spec in TABLES_NEW.values():
        blocks.extend([spec["num"], spec["title"], spec["source"]] + spec["headers"] + [c for r in spec["rows"] for c in r])

    for idx, blk in enumerate(blocks):
        assert "$" not in blk, f"'$' prohibido en bloque {idx}: {blk[:80]}"
        plain = blk.replace("*", "").replace("`", "")
        oxford = re.findall(r"[,\s]*,\s+[ye]\b", plain)
        assert not oxford, f"Coma antes de y/e en bloque {idx}: {oxford} -> {plain[:120]}"
        assert "—" not in plain, f"Em-dash en bloque {idx}: {plain[:80]}"
        assert not re.findall(r"(?<!`)(?:\[\d+(?:,\s*\d+)*\])(?!`)", plain), f"Cita numérica en bloque {idx}"
        for bad in ("USS", "ussipan", "uss.edu.pe", "INV_US1556418", "vps-0a7f", "15.204"):
            assert bad not in plain, f"Término prohibido {bad!r} en bloque {idx}: {plain[:80]}"
    print("[PREFLIGHT OK] 0 comas Oxford, 0 em-dashes, 0 '$', 0 citas numéricas, 0 filtraciones/marcas.")


def _check_dry_run(doc: docx.Document, md_text: str) -> None:
    """Verifica todos los anclas 1x en DOCX y TESIS.md."""
    assert sum(1 for p in doc.paragraphs if OLD_432_END_DOCX in p.text) == 1, "DOCX 4.3.2"
    assert md_text.count(OLD_432_END_MD) == 1, "MD 4.3.2"

    assert doc.tables[10].rows[4].cells[2].text.strip() == OLD_TAB11_R4C2, "DOCX Tabla 11 R4C2"
    assert md_text.count(OLD_TAB11_R4C2) == 1, "MD Tabla 11 R4C2"

    for head in (
        "4.4.2. Arquitectura general del sistema SipánGPT",
        "4.5.3. Meta-evaluación del árbitro, dificultades técnicas resueltas y auditoría ética documental",
    ):
        assert sum(1 for p in doc.paragraphs if p.text.strip() == head and p.style.name.startswith("Heading")) == 1, f"DOCX {head}"
        assert md_text.count(f"### {head}") == 1, f"MD ### {head}"

    for _, old_md, _, old_docx, _ in CROSSREF_UPDATES:
        assert sum(1 for p in doc.paragraphs if old_docx in p.text) == 1, f"DOCX crossref: {old_docx}"
        assert md_text.count(old_md) == 1, f"MD crossref: {old_md}"

    assert sum(1 for p in doc.paragraphs if OLD_453_SEC_OPEN in p.text) == 1, "DOCX 4.5.3 open"
    assert md_text.count(OLD_453_SEC_OPEN) == 1, "MD 4.5.3 open"
    assert len(cap4_base.ref_paras(doc)) == 115, "DOCX refs != 115"
    print("[DRY-RUN OK] Anclas 4.3.2, 4.4.1/Tabla 11, 4.5.2, 4.5.3 y 115 referencias verificadas.")


def apply_docx(dry_run: bool = False) -> tuple[Path, list[str]] | tuple[None, None]:
    """Aplica los Puntos 4.1, 3.2 y 4.3 sobre .docx con respaldo previo y guardado dual."""
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    assert ws_docx.exists(), f"No existe documento base: {ws_docx}"
    doc = docx.Document(str(ws_docx))

    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    md_text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    if dry_run:
        _check_dry_run(doc, md_text)
        return None, None

    create_backup(ws_docx)

    # 1. Punto 4.1a: 4.3.2
    hits_432 = sum(
        1
        for p in doc.paragraphs
        if cap3_base._replace_span_in_para(
            p, OLD_432_END_DOCX, OLD_432_END_DOCX + ADD_432_DOCX, allow_formatted=True
        )
    )
    assert hits_432 == 1, f"DOCX 4.3.2 hits={hits_432}"
    print("[OK DOCX] 4.3.2 naturaleza heurística < 1 ms de routeQueryToToCBranches")

    # 2. Renumerar en orden inverso old Tabla 14->18, 13->14, 12->13 + referencias en prosa
    _rename_table_label_and_bm(doc, "Tabla 14", "_RefTab14", "Tabla 18", "_RefTab18")
    _rename_table_label_and_bm(doc, "Tabla 13", "_RefTab13", "Tabla 14", "_RefTab14")
    _rename_table_label_and_bm(doc, "Tabla 12", "_RefTab12", "Tabla 13", "_RefTab13")
    for lbl, _, _, old_docx, new_docx in CROSSREF_UPDATES:
        hits = sum(1 for p in doc.paragraphs if cap3_base._replace_span_in_para(p, old_docx, new_docx))
        assert hits == 1, f"DOCX {lbl}: {hits}"
    print("[OK DOCX] Renumeradas Tablas 12->13, 13->14, 14->18 y citas internas")

    # 3. Punto 4.3: Tabla 11 fila 4 + cierre de 4.4.1 con Tabla 12 antes de 4.4.2
    c_t11 = doc.tables[10].rows[4].cells[2]
    assert c_t11.text.strip() == OLD_TAB11_R4C2
    c_t11.paragraphs[0].runs[0].text = NEW_TAB11_R4C2
    for r in c_t11.paragraphs[0].runs[1:]:
        r.text = ""
    h_442 = next(
        p for p in doc.paragraphs if p.text.strip() == "4.4.2. Arquitectura general del sistema SipánGPT" and p.style.name.startswith("Heading")
    )
    bm_id = cap4_base.next_bookmark_id(doc)
    _insert_body_para_before(h_442, NEW_441_P3_MD)
    _insert_table_before(doc, h_442, TABLES_NEW["Tabla 12"], bm_id)
    bm_id += 1
    _insert_body_para_before(h_442, NEW_441_P4_MD)
    print("[OK DOCX] 4.4.1 + Tabla 11 + nueva Tabla 12 (TCO producción)")

    # 4. Punto 4.1b: cierre de 4.5.2 con Tabla 15 antes de 4.5.3
    h_453 = next(
        p
        for p in doc.paragraphs
        if p.text.strip() == "4.5.3. Meta-evaluación del árbitro, dificultades técnicas resueltas y auditoría ética documental"
        and p.style.name.startswith("Heading")
    )
    _insert_body_para_before(h_453, NEW_452_IR_P1_MD)
    _insert_table_before(doc, h_453, TABLES_NEW["Tabla 15"], bm_id)
    bm_id += 1
    _insert_body_para_before(h_453, NEW_452_IR_P2_MD)
    print("[OK DOCX] 4.5.2 bloque IR + nueva Tabla 15 (Hit@1/3/5, DocRecall@8, MRR@8, nDCG@8, Chunk-P@8)")

    # 5. Punto 3.2: inicio de 4.5.3 con Tabla 16 y Tabla 17 + ajuste verificación secundaria
    p_ft_agreement = next(p for p in doc.paragraphs if OLD_453_SEC_OPEN in p.text)
    ok_open = cap3_base._replace_span_in_para(p_ft_agreement, OLD_453_SEC_OPEN, NEW_453_SEC_OPEN)
    assert ok_open, "No se pudo actualizar apertura de verificación secundaria en 4.5.3"
    _insert_body_para_before(p_ft_agreement, NEW_453_HUM_P1_MD)
    _insert_table_before(doc, p_ft_agreement, TABLES_NEW["Tabla 16"], bm_id)
    bm_id += 1
    _insert_table_before(doc, p_ft_agreement, TABLES_NEW["Tabla 17"], bm_id)
    bm_id += 1
    _insert_body_para_before(p_ft_agreement, NEW_453_HUM_P2_MD)
    print("[OK DOCX] 4.5.3 meta-evaluación humana + Tabla 16 + Tabla 17")

    # 6. Referencia Landis & Koch (1977) + Índice de tablas
    orig_refs = _insert_landis_docx(doc)
    print("[OK DOCX] Landis y Koch (1977) insertada en 8. REFERENCIAS (115 -> 116)")

    _update_index_tables_docx(doc)

    dual_save(doc, DOCUMENT_DEFAULT_NAME)
    return ws_docx, orig_refs


def apply_md() -> Path:
    """Sincroniza Puntos 4.1, 3.2, 4.3, Índice de tablas y 8. REFERENCIAS en TESIS.md."""
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)
    text = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")

    # 1. 4.3.2
    assert text.count(OLD_432_END_MD) == 1
    text = text.replace(OLD_432_END_MD, OLD_432_END_MD + ADD_432_MD, 1)

    # 2. Renumeración inversa en títulos/citas (Tabla 14 -> 18, Tabla 13 -> 14, Tabla 12 -> 13)
    assert text.count("**Tabla 14**") == 1 and text.count("**Tabla 13**") == 1 and text.count("**Tabla 12**") == 1
    text = text.replace("**Tabla 14**", "**Tabla 18**", 1)
    text = text.replace("**Tabla 13**", "**Tabla 14**", 1)
    text = text.replace("**Tabla 12**", "**Tabla 13**", 1)
    for lbl, old_md, new_md, _, _ in CROSSREF_UPDATES:
        assert text.count(old_md) == 1, f"MD {lbl}"
        text = text.replace(old_md, new_md, 1)

    # 3. 4.4.1 + Tabla 11 + Tabla 12
    assert text.count(OLD_TAB11_R4C2) == 1
    text = text.replace(OLD_TAB11_R4C2, NEW_TAB11_R4C2, 1)
    anchor_442 = "### 4.4.2. Arquitectura general del sistema SipánGPT"
    assert text.count(anchor_442) == 1
    text = text.replace(
        anchor_442,
        f"{NEW_441_P3_MD}\n\n{_render_md_table(TABLES_NEW['Tabla 12'])}\n\n{NEW_441_P4_MD}\n\n{anchor_442}",
        1,
    )

    # 4. 4.5.2 bloque IR + Tabla 15
    anchor_453 = "### 4.5.3. Meta-evaluación del árbitro, dificultades técnicas resueltas y auditoría ética documental"
    assert text.count(anchor_453) == 1
    text = text.replace(
        anchor_453,
        f"{NEW_452_IR_P1_MD}\n\n{_render_md_table(TABLES_NEW['Tabla 15'])}\n\n{NEW_452_IR_P2_MD}\n\n{anchor_453}",
        1,
    )

    # 5. 4.5.3 meta-evaluación humana + Tablas 16 y 17
    assert text.count(OLD_453_SEC_OPEN) == 1
    text = text.replace(
        OLD_453_SEC_OPEN,
        (
            f"{NEW_453_HUM_P1_MD}\n\n"
            f"{_render_md_table(TABLES_NEW['Tabla 16'])}\n\n"
            f"{_render_md_table(TABLES_NEW['Tabla 17'])}\n\n"
            f"{NEW_453_HUM_P2_MD}\n\n"
            f"{NEW_453_SEC_OPEN}"
        ),
        1,
    )

    # 6. Índice de tablas en TESIS.md
    idx_pat = re.compile(
        r"\| Tabla 12:[^\n]+\n\| Tabla 13:[^\n]+\n\| Tabla 14:[^\n]+"
    )
    assert len(idx_pat.findall(text)) == 1, "MD Índice de tablas 12..14"
    new_idx_rows = "\n".join(
        [
            f"| Tabla 12: {TABLES_NEW['Tabla 12']['title']} | {TABLES_NEW['Tabla 12']['cached_page']} |",
            "| Tabla 13: Progresión experimental comparativa en dos fases: exploratoria histórica (Tandas 1 a 4) y oficial bajo juez ciego independiente gpt-6.2-astra (Tandas 5 a 10) | 101 |",
            "| Tabla 14: Resultados oficiales vigentes (Décima Tanda): métricas globales, desglose por módulo temático y tipo de turno bajo juez ciego gpt-6.2-astra (N = 50) | 102 |",
            f"| Tabla 15: {TABLES_NEW['Tabla 15']['title']} | {TABLES_NEW['Tabla 15']['cached_page']} |",
            f"| Tabla 16: {TABLES_NEW['Tabla 16']['title']} | {TABLES_NEW['Tabla 16']['cached_page']} |",
            f"| Tabla 17: {TABLES_NEW['Tabla 17']['title']} | {TABLES_NEW['Tabla 17']['cached_page']} |",
            "| Tabla 18: Registro consolidado de las ocho dificultades técnicas y metodológicas resueltas entre la Cuarta y la Décima Tanda | 108 |",
        ]
    )
    text = idx_pat.sub(new_idx_rows, text, count=1)

    # 7. Landis & Koch (1977) en 8. REFERENCIAS
    text = _insert_landis_md(text)

    ws_md.write_text(text, encoding="utf-8", newline="\n")
    print("[OK MD]   4.3.2, 4.4.1 (Tabla 11–12), 4.5.2 (Tabla 13–15), 4.5.3 (Tabla 16–18), Índice y Referencias actualizados")
    return ws_md


def verify(ws_docx: Path, ws_md: Path, orig_refs: list[str] | None = None) -> None:
    """Verifica 116 refs ordenadas, 18 tablas, PAGEREF=(10,18), cifras clave, seguridad e invariantes."""
    d = docx.Document(str(ws_docx))
    md = ws_md.read_text(encoding="utf-8").replace("\r\n", "\n")
    full_docx = "\n".join(p.text for p in d.paragraphs) + "\n" + "\n".join(
        c.text for tbl in d.tables for row in tbl.rows for c in row.cells
    )

    refs = cap4_base.ref_paras(d)
    assert len(refs) == 116, f"Refs={len(refs)} != 116"
    left_count = sum(1 for p in refs if p.paragraph_format.alignment in (WD_ALIGN_PARAGRAPH.LEFT, None))
    assert left_count == 116, f"LEFT/None={left_count}/116"

    ref_texts = [p.text.strip() for p in refs]
    assert any(t.startswith("Landis, J. R., & Koch, G. G. (1977)") for t in ref_texts), "Falta Landis & Koch en DOCX"
    assert LANDIS_MD in md, "Falta Landis & Koch en MD"
    if orig_refs is not None:
        for old_r in orig_refs:
            assert old_r in ref_texts, f"Referencia previa alterada: {old_r[:60]}"
    keys = [obs36._sort_key(t) for t in ref_texts]
    assert keys == sorted(keys), "8. REFERENCIAS no está en orden alfabético estricto"

    for bad in ("INV_US1556418", "vps-0a7f1e1f", "Reglamento USS", "ussipan"):
        assert bad not in full_docx, f"Prohibido en DOCX: {bad}"
        assert bad not in md, f"Prohibido en MD: {bad}"

    for must in (
        "78,66", "6,56", "26,22", "150 201", "0,01495", "0,01922",
        "48,64", "55,05", "130,98", "145,94", "1730,4", "1528,2", "3500",
        "DocRecall@8", "0,8708", "0,9033", "92,86%", "0,7250",
        "60,00%", "96,00%", "84,00%", "0,2308", "0,3210", "0,4248", "S/ 10",
        "Tabla 15", "Tabla 16", "Tabla 17", "Tabla 18",
    ):
        assert must in full_docx, f"Falta '{must}' en DOCX"
        assert must in md, f"Falta '{must}' en MD"

    for cap_marker in (
        "[Redacción correspondiente a 5. DISCUSIÓN DE RESULTADOS]",
        "[Redacción correspondiente a 6. CONCLUSIONES]",
        "[Redacción correspondiente a 7. RECOMENDACIONES]",
    ):
        assert cap_marker in full_docx and cap_marker in md, f"Marcador alterado: {cap_marker}"

    in_c34 = False
    bold_c34 = 0
    for p in d.paragraphs:
        t = p.text.strip()
        if t == "3. DISEÑO METODOLÓGICO":
            in_c34 = True
            continue
        if in_c34 and t == "5. DISCUSIÓN DE RESULTADOS":
            break
        if not in_c34 or p.style.name.startswith("Heading") or re.match(r"^(Tabla|Figura) \d+$", t):
            continue
        if any(r.bold for r in p.runs):
            bold_c34 += 1
    assert bold_c34 == 0, f"BoldProsaCap34={bold_c34}"

    drawings = len(d.element.body.findall(f".//{{{W_NS}}}drawing"))
    tables = len(d.tables)
    all_instr = " ".join(el.text or "" for el in d.element.body.findall(f".//{{{W_NS}}}instrText"))
    fig_refs = len(re.findall(r"PAGEREF _RefFig\d+", all_instr))
    tab_refs = len(re.findall(r"PAGEREF _RefTab\d+", all_instr))
    dollars = sum(1 for p in d.paragraphs if "$" in p.text)
    all_bms = [b.get(qn("w:name")) for b in d.element.body.iter(qn("w:bookmarkStart"))]
    for num in range(1, 19):
        assert all_bms.count(f"_RefTab{num}") == 1, f"Bookmark _RefTab{num} count={all_bms.count(f'_RefTab{num}')}"
    assert drawings == 10 and tables == 18 and fig_refs == 10 and tab_refs == 18 and dollars == 0, (
        f"Invariantes: Drawings={drawings}, Tablas={tables}, Fig={fig_refs}, Tab={tab_refs}, Dollars={dollars}"
    )

    print(
        f"[VERIFICACION OK] Refs={len(refs)} (LEFT/None={left_count}/116, orden OK), Drawings={drawings}, "
        f"Tablas={tables}, PAGEREF=(Fig:{fig_refs}, Tab:{tab_refs}), Dollars={dollars}, BoldProsaCap34={bold_c34}."
    )


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--verify-only", action="store_true")
    args = parser.parse_args()

    preflight()
    if args.dry_run:
        apply_docx(dry_run=True)
        return

    if args.verify_only:
        verify(
            get_workspace_path(DOCUMENT_DEFAULT_NAME),
            get_workspace_path(MARKDOWN_DEFAULT_NAME),
        )
        return

    ws_docx, orig_refs = apply_docx(dry_run=False)
    ws_md = apply_md()
    assert ws_docx is not None
    verify(ws_docx, ws_md, orig_refs)


if __name__ == "__main__":
    main()
