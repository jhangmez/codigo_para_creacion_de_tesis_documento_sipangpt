"""
Script maestro reproducible para completar íntegramente el Capítulo 2:
- Redacta la introducción de 2.2 y las 19 subsecciones pendientes de Bases Teóricas.
- Redacta 2.3. Operacionalización de variables (2.3, 2.3.1, 2.3.2) y construye la Tabla 2.
- Inserta (en modo solo-inserción alfabética) las 28 nuevas referencias canónicas APA 7
  en la Sección 8 sin alterar ni reescribir ninguna de las 54 referencias ya validadas.
- Mantiene paridad Dual Mirror al 100% entre TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx y TESIS.md.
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
    from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls, qn
    from docx.shared import Cm, Pt, RGBColor
except ImportError:
    print("Error: python-docx no está instalado. Ejecute: pip install -r requirements.txt")
    sys.exit(1)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def sort_key(text: str) -> str:
    """Normaliza acentos y puntuación para ordenamiento alfabético APA 7."""
    plain = text.replace("*", "")
    return unicodedata.normalize("NFKD", plain.lower()).encode("ASCII", "ignore").decode("utf-8")


# =========================================================================
# 1. CONTENIDOS DEL CAPÍTULO 2 (SOLO FUENTES CANÓNICAS + PARÁMETROS DEL PROYECTO)
# Cada entrada es una lista de párrafos en Markdown limpio (convertidos a runs en DOCX).
# =========================================================================

SECTIONS_2_2_AND_2_3: dict[str, list[str]] = {
    "2.2. Bases teóricas": [
        (
            "Las bases teóricas que sustentan la presente investigación se articulan en cuatro ejes conceptuales y "
            "tecnológicos complementarios que fundamentan la concepción, el entrenamiento, la arquitectura de recuperación "
            "y la validación del asistente conversacional para las operaciones de TI de la institución bajo estudio. En primer "
            "término, se examinan los fundamentos de la gestión de servicios de tecnologías de la información (ITSM), los "
            "canales digitales de autoservicio estudiantil y los modelos de calidad del soporte técnico. En segundo lugar, se "
            "desarrollan los principios de la inteligencia artificial, el procesamiento del lenguaje natural, las métricas de "
            "evaluación de modelos de lenguaje, la arquitectura Transformer, el ajuste fino eficiente mediante LoRA, la "
            "Generación Aumentada por Recuperación jerárquica (Sipán-STAIR) y la evaluación automatizada guiada por "
            "referencias. Finalmente, se fundamentan las bases computacionales del entorno de inferencia local en el borde y "
            "los estándares de arquitectura, seguridad y despliegue continuo de software web."
        )
    ],
    "2.2.1.3. Canales digitales de autoservicio estudiantil": [
        (
            "La incorporación de canales digitales de autoservicio en instituciones de educación superior responde a la "
            "necesidad de trasladar consultas operativas rutinarias desde mostradores presenciales hacia interfaces "
            "disponibles de forma ininterrumpida. De acuerdo con la conceptualización clásica de Meuter et al. (2000) sobre "
            "tecnologías de autoservicio (*Self-Service Technologies*, SST), estos canales constituyen interfaces tecnológicas "
            "que facultan al usuario para producir y resolver un servicio sin interacción directa con el personal de atención. "
            "Meuter et al. (2000) demostraron que la satisfacción con las SST se sustenta primordialmente en la inmediatez "
            "de la resolución, la conveniencia espacial y la disponibilidad continua durante las 24 horas del día, mientras que "
            "la insatisfacción emerge ante fallos tecnológicos del sistema, diseños poco intuitivos o respuestas imprecisas "
            "que obligan al usuario a escalar su solicitud por vías tradicionales."
        ),
        (
            "En el contexto universitario contemporáneo, los asistentes conversacionales inteligentes representan una "
            "evolución cualitativa frente a portales estáticos de preguntas frecuentes o formularios de tickets unidireccionales. "
            "Tal como documentan Adamopoulou y Moussiades (2020) así como Okonkwo y Ade-Ibijola (2021), la adopción de "
            "chatbots institucionales permite democratizar el acceso a información académica y procedimental mediante "
            "lenguaje natural, reduciendo la sobrecarga administrativa de las mesas de ayuda durante hitos críticos de "
            "demanda concurrente. En convergencia con los hallazgos de Babar et al. (2025) sobre colaboración entre humanos "
            "e inteligencia artificial en soporte de TI, un canal digital de autoservicio bien diseñado absorbe los "
            "requerimientos repetitivos de primer nivel (*Tier-1*) y reserva la capacidad cognitiva del equipo técnico para "
            "la atención de incidentes de infraestructura de mayor complejidad."
        ),
    ],
    "2.2.1.4. Calidad del servicio de soporte y tiempos de respuesta": [
        (
            "La calidad del servicio en las operaciones de soporte tecnológico universitario depende de la correspondencia "
            "entre las expectativas de los usuarios finales y el desempeño efectivamente percibido en cada interacción. El "
            "modelo SERVQUAL formulado por Parasuraman et al. (1988) establece cinco dimensiones evaluativas transversales "
            "para cuantificar la calidad del servicio: fiabilidad (capacidad de ejecutar el servicio prometido de forma "
            "precisa y confiable), capacidad de respuesta (disposición para ayudar a los usuarios y proveer un servicio "
            "pronto), seguridad (conocimiento y veracidad transmitida), empatía y elementos tangibles. En los servicios de "
            "soporte de TI institucional, la fiabilidad de la información normativa y la capacidad de respuesta oportuna "
            "constituyen determinantes directos de la confianza comunitaria."
        ),
        (
            "Desde la perspectiva operativa de la gestión de servicios, el marco ITIL 4 (AXELOS, 2019) define indicadores "
            "temporales críticos para monitorear la eficiencia de la mesa de ayuda, destacando el Tiempo de Primera Respuesta "
            "(*First Response Time*, FRT), entendido como el intervalo transcurrido desde el registro de la consulta hasta la "
            "recepción de una orientación inicial útil, así como el Tiempo Medio de Resolución (*Mean Time to Resolve*, MTTR), que "
            "mide el tiempo total hasta el cierre efectivo del requerimiento. Como demostraron empíricamente Noguchi et al. "
            "(2016), la variabilidad e indeterminación en la longitud del tiempo de espera degradan significativamente la "
            "satisfacción global del usuario respecto a la operación completa del servicio. Por consiguiente, Serrano et al. "
            "(2021) destacan que la automatización estandarizada del primer contacto mediante sistemas conversacionales "
            "reduce drásticamente el FRT y homogeniza la calidad asistencial en organizaciones educativas."
        ),
    ],
    "2.2.2. Bases teóricas de Inteligencia Artificial y Procesamiento de Lenguaje Natural": [
        (
            "El Procesamiento de Lenguaje Natural (PLN) comprende el conjunto de teorías computacionales, representaciones "
            "matemáticas y algoritmos orientados a capacitar a los sistemas informáticos para analizar, interpretar y generar "
            "lenguaje humano con coherencia contextual y semántica (Jurafsky & Martin, 2025). Históricamente, la disciplina "
            "transitó desde sistemas simbólicos basados en reglas gramaticales y gramáticas formales hacia modelos "
            "estadísticos probabilísticos y posteriormente hacia representaciones vectoriales distribuidas entrenadas sobre "
            "grandes corpus textuales. Con la irrupción del aprendizaje profundo (*Deep Learning*), descrito formalmente por "
            "Goodfellow et al. (2016), las arquitecturas secuenciales basadas en redes neuronales recurrentes (RNN y LSTM) "
            "permitieron modelar dependencias temporales, aunque exhibieron severas limitaciones de paralelización y pérdida "
            "de contexto en secuencias extensas. La formulación de la arquitectura Transformer basada íntegramente en "
            "mecanismos de autoatención (Vaswani et al., 2017) superó estos cuellos de botella computacionales y consolidó "
            "el paradigma actual de la inteligencia artificial generativa conversacional (Jurafsky & Martin, 2025)."
        )
    ],
    "2.2.2.1. Inteligencia Artificial y Machine Learning": [
        (
            "Dentro de la taxonomía de la inteligencia artificial, el aprendizaje automático (*Machine Learning*) agrupa los "
            "métodos computacionales capaces de extraer patrones regulares a partir de datos empíricos sin requerir "
            "programación explícita para cada regla de decisión (Goodfellow et al., 2016). En el aprendizaje automático "
            "clásico, tanto bajo esquemas supervisados como no supervisados, el desempeño del modelo depende estrechamente de "
            "la calidad de las representaciones o características diseñadas manualmente por especialistas del dominio. Esta "
            "dependencia motivó la consolidación del aprendizaje profundo, el cual resuelve la extracción de atributos "
            "mediante jerarquías multicapa de representaciones no lineales en las que conceptos complejos se construyen "
            "progresivamente a partir de representaciones más simples (Goodfellow et al., 2016)."
        ),
        (
            "En las tareas de lenguaje natural, la transición hacia el modelado generativo autorregresivo permitió entrenar "
            "modelos neuronales que estiman la distribución de probabilidad condicional del siguiente token dado todo el "
            "contexto precedente (Jurafsky & Martin, 2025). A diferencia de los clasificadores discriminativos convencionales "
            "restringidos a categorías discretas predefinidas, los modelos generativos preentrenados a gran escala adquieren "
            "capacidad para seguir instrucciones complejas, mantener coherencia en diálogos multiturno y adaptar su estilo "
            "discursivo mediante técnicas de ajuste fino supervisado o integración con sistemas de recuperación documental "
            "externa."
        ),
    ],
    "2.2.2.2. Métricas de Evaluación de Modelos de Lenguaje": [
        (
            "La validación científica de asistentes conversacionales basados en modelos de lenguaje de gran escala aplicados a "
            "dominios normativos cerrados exige un enfoque de evaluación multidimensional que trascienda las métricas de "
            "superposición léxica superficial como BLEU o ROUGE (Zheng et al., 2023). En entornos de soporte técnico "
            "universitario, una respuesta puede compartir alta similitud terminológica con la normativa institucional y aun "
            "así invertir una condición reglamentaria crítica. En consecuencia, resulta indispensable articular tres familias "
            "complementarias de métricas: indicadores categóricos de exactitud fáctica sustentados en matrices de confusión y "
            "rúbricas guiadas por referencia (Fawcett, 2006; Zheng et al., 2023), métricas de seguridad generativa orientadas "
            "a cuantificar tasas de alucinación y omisión (Dahl et al., 2024; Asgari et al., 2025) y métricas formales de "
            "recuperación de información para auditar la pertinencia del contexto recuperado (Manning et al., 2008)."
        )
    ],
    "a. Matriz de confusión y Exactitud Fáctica (C / P / I)": [
        (
            "La matriz de confusión constituye la estructura analítica fundamental para evaluar el desempeño de modelos "
            "clasificadores mediante el contraste cruzado entre las etiquetas predichas y las clases reales de referencia, "
            "desglosando verdaderos positivos, falsos positivos, verdaderos negativos y falsos negativos para derivar métricas "
            "de exactitud, sensibilidad y precisión (Fawcett, 2006). Al trasladar este rigor evaluativo a la auditoría de "
            "respuestas abiertas en lenguaje natural mediante el protocolo *Reference-Guided LLM-as-a-Judge* formulado por "
            "Zheng et al. (2023), el veredicto respecto a la respuesta canónica certificada (*ground truth*) se discretiza en "
            "una rúbrica categórica ordinal de tres niveles mutuamente excluyentes: Correcta (`C`, equivalente a `1,0` punto), "
            "cuando la respuesta entrega el dato fáctico exacto y suficiencia operativa completa conforme a la fuente oficial "
            "con citas verificadas; Parcial (`P`, equivalente a `0,5` puntos), cuando ofrece orientación coherente pero omite "
            "un paso secundario sin incurrir en falsedad grave; e Incorrecta (`I`, equivalente a `0,0` puntos), cuando genera "
            "una alucinación fáctica, contradice la normativa vigente o emite una evasiva inoperante."
        ),
        (
            "A partir de esta escala ponderada sobre un banco de pruebas estructurado de $N = 50$ casos representativos, la "
            "exactitud fáctica global porcentual del sistema se calcula formalmente como: Exactitud Fáctica Global (%) = "
            "(Σ Puntos Obtenidos / (N × 1,0)) × 100. Esta formulación permite discriminar con rigor cuantitativo la suficiencia "
            "operativa real de arquitecturas generativas puras frente a sistemas asistidos por recuperación documental "
            "jerárquica, registrando en una matriz comparativa paralela tanto el acierto fáctico como la severidad de las "
            "desviaciones normativas."
        ),
    ],
    "c. Métricas de Recuperación de Información (Recall@K y Precisión)": [
        (
            "En los sistemas de Generación Aumentada por Recuperación, la calidad final de la respuesta generada está "
            "condicionada directamente por la eficacia de la etapa previa de búsqueda documental. Siguiendo las formulaciones "
            "matemáticas canónicas de Manning et al. (2008), la métrica *Precision@K* cuantifica la proporción de fragmentos o "
            "documentos recuperados dentro de las primeras $K$ posiciones que resultan efectivamente relevantes para la "
            "consulta formulada, evaluando la pureza del conjunto contextual entregado al modelo generador. Complementariamente, "
            "*Recall@K* mide la fracción del total de documentos relevantes existentes en el corpus que logran ser capturados "
            "dentro de los primeros $K$ resultados devueltos, constituyendo un indicador crítico para garantizar que ningún "
            "artículo o requisito reglamentario indispensable quede excluido de la ventana de contexto."
        ),
        (
            "Adicionalmente, Manning et al. (2008) formalizan métricas sensibles al ordenamiento jerárquico de los resultados, "
            "entre las que destacan el Rango Recíproco Medio (*Mean Reciprocal Rank*, MRR), que promedia el inverso de la "
            "posición en que aparece el primer documento pertinente, así como la Ganancia Acumulada Descontada Normalizada (*nDCG@K*), "
            "que asigna mayor peso a los pasajes altamente relevantes ubicados en las posiciones iniciales mediante un "
            "descuento logarítmico posicional. Como señalan Gao et al. (2023), Sarthi et al. (2024) y Kumar et al. (2026), el "
            "seguimiento conjunto de *Recall@K*, *Precision@K* y *nDCG@K* resulta determinante para validar estrategias de "
            "poda de árbol de contenidos y reordenamiento semántico (*reranking*) en arquitecturas RAG avanzadas como "
            "Sipán-STAIR."
        ),
    ],
    "2.2.2.4. Modelos de Lenguaje de Gran Escala (LLMs) y Modo de Razonamiento": [
        (
            "Los Modelos de Lenguaje de Gran Escala (LLMs) son arquitecturas neuronales basadas en decodificadores "
            "Transformer preentrenadas sobre corpus masivos de texto mediante aprendizaje autosupervisado para adquirir "
            "amplias capacidades de comprensión semántica, seguimiento de instrucciones y síntesis discursiva (Vaswani et al., "
            "2017; Jurafsky & Martin, 2025). Paralelamente a los modelos propietarios de gran escala alojados en la nube, han "
            "emergido familias de modelos abiertos ligeros y compactos derivadas de investigación de frontera, como la familia "
            "Gemma (Gemma Team, 2024), cuya eficiencia paramétrica viabiliza la adaptación y el despliegue en hardware de "
            "cómputo local o servidores dedicados manteniendo sólidos estándares de coherencia lingüística."
        ),
        (
            "Sin embargo, los modelos autorregresivos estándar tienden a cometer errores lógicos cuando emiten respuestas "
            "inmediatas ante consultas procedimentales con múltiples restricciones condicionales. Para superar esta limitación, "
            "Wei et al. (2022) demostraron que la elicitación de cadenas de pensamiento (*Chain-of-Thought*) descompone un "
            "problema complejo en pasos intermedios explícitos de inferencia antes de formular la conclusión final, elevando "
            "sustancialmente la precisión en tareas de razonamiento aritmético, simbólico y lógico. En los LLMs modernos con "
            "modo de razonamiento integrado (*thinking process*) y en modelos aumentados con herramientas externas (Mialon "
            "et al., 2023), esta capacidad deliberativa permite contrastar los fragmentos normativos recuperados, verificar "
            "condiciones de elegibilidad reglamentaria y suprimir contradicciones antes de emitir la respuesta al usuario."
        ),
    ],
    "2.2.3.1. Unidad de cómputo local: Apple Silicon M4 y Memoria Unificada": [
        (
            "La ejecución local de flujos de ajuste fino supervisado e inferencia cuantizada de modelos de lenguaje demanda "
            "un ancho de banda de memoria elevado y baja latencia de transferencia entre unidades de procesamiento. La "
            "arquitectura de memoria unificada (*Unified Memory Architecture*, UMA) implementada en los procesadores Apple "
            "Silicon sobre arquitectura ARM64 integra la unidad central de procesamiento (CPU), la unidad de procesamiento "
            "gráfico (GPU) y el motor neuronal en un único espacio físico de direccionamiento de alta velocidad, eliminando la "
            "necesidad de duplicar tensores entre memoria principal y memoria de video a través del bus PCIe. A través del "
            "marco de trabajo *Metal Performance Shaders* (MPS), Apple Inc. (2024) provee primitivas de cómputo altamente "
            "optimizadas para multiplicar matrices densas y cuantizadas directamente sobre los núcleos gráficos unificados."
        ),
        (
            "Desde el enfoque de computación en el borde (*Edge Intelligence*) fundamentado por Zhou et al. (2019) y "
            "Wang et al. (2025), esta convergencia entre memoria unificada y aceleración local por hardware habilita un "
            "entrenamiento e inferencia autosuficientes con preservación estricta de la privacidad documental institucional. "
            "Asimismo, en coherencia con los principios de *Green AI* expuestos por Schwartz et al. (2020), el aprovechamiento "
            "de unidades de borde de bajo requerimiento energético reduce sustancialmente el costo computacional y la huella "
            "de carbono asociada al entrenamiento de modelos adaptados frente a clústeres convencionales de tarjetas gráficas "
            "discretas."
        ),
    ],
    "2.2.3.2. Motor de inferencia local: Ollama y Llama.cpp": [
        (
            "El despliegue eficiente de modelos de lenguaje en infraestructura local o servidores institucionales dedicados "
            "requiere motores de ejecución ligeros libres de dependencias pesadas de entornos de entrenamiento. El proyecto de "
            "código abierto `llama.cpp`, desarrollado por Gerganov (2024), proporciona un motor de inferencia escrito en C y C++ "
            "optimizado para conjuntos de instrucciones vectoriales de procesador y aceleración por GPU mediante Metal y CUDA. "
            "Su contribución arquitectónica central radica en la especificación binaria GGUF (*GPT-Generated Unified Format*), "
            "la cual encapsula en un único archivo autocontenido los tensores cuantizados del modelo (como el esquema de 4 bits "
            "`Q4_K_M`), los hiperparámetros arquitectónicos y el vocabulario del tokenizador, habilitando carga rápida mediante "
            "mapeo directo en memoria (*mmap*) y reducción significativa del consumo de RAM (Chavan et al., 2024)."
        ),
        (
            "Sobre esta base de bajo nivel, Ollama (2024) estructura una capa de orquestación, empaquetado declarativo "
            "(*Modelfile*) y servicio de interfaz REST y línea de comandos que estandariza la gestión del ciclo de vida de "
            "modelos abiertos como la familia Gemma (Gemma Team, 2024). Al encapsular el ajuste de la plantilla del sistema, "
            "la ventana de contexto y los parámetros de muestreo en puntos de acceso HTTP reproducibles, Ollama facilita tanto "
            "las pruebas locales controladas como el desacoplamiento de la inferencia del modelo adaptado hacia servidores "
            "remotos dedicados para su contrastación empírica frente a arquitecturas RAG."
        ),
    ],
    "2.2.3.3. Plataforma de Fine-Tuning: Unsloth": [
        (
            "El ajuste fino supervisado de modelos fundacionales mediante Adaptación de Bajo Rango (LoRA, Hu et al., 2021) y su "
            "variante cuantizada de 4 bits QLoRA (Dettmers et al., 2023) reduce drásticamente el número de parámetros entrenables "
            "al congelar los pesos preentrenados e inyectar matrices adaptadoras compactas. No obstante, las implementaciones "
            "estándar de retropropagación en marcos de alto nivel incurren frecuentemente en sobrecargas de asignación de "
            "memoria y transferencias intermedias durante el cálculo del gradiente. Para optimizar este proceso, Unsloth AI "
            "(2024) reimplementó manualmente las derivadas analíticas de retropropagación y fusionó operaciones matemáticas "
            "críticas (como la normalización RMSNorm, las incrustaciones rotatorias RoPE y las proyecciones de atención y "
            "capas *feed-forward* MLP) en núcleos (*kernels*) personalizados escritos en Triton y CUDA."
        ),
        (
            "Esta ingeniería de bajo nivel acelera el entrenamiento y minimiza el consumo pico de memoria manteniendo exactitud "
            "numérica sin aproximaciones degradantes respecto al estándar QLoRA de Dettmers et al. (2023). Adicionalmente, "
            "Unsloth AI (2024) ofrece compatibilidad nativa con formatos conversacionales estructurados como ShareGPT para "
            "entrenamiento monoturno y multiturno, así como exportación directa del modelo adaptado y fusionado hacia el "
            "formato binario GGUF cuantizado, integrando de manera continua la fase experimental de adaptación con el entorno "
            "de inferencia basado en `llama.cpp` y Ollama."
        ),
    ],
    "2.2.4. Bases teóricas de desarrollo de software": [
        (
            "La construcción de una plataforma web conversacional institucional capaz de articular recuperación jerárquica de "
            "documentos, transmisión reactiva de respuestas y gestión segura de usuarios exige cimentarse en principios "
            "formales de ingeniería de software. De acuerdo con el estándar internacional ISO/IEC 25010:2023 (International "
            "Organization for Standardization [ISO], 2023), la calidad de un producto de software se define a través de "
            "características medibles entre las que destacan la adecuación funcional, la eficiencia de desempeño, la "
            "compatibilidad, la capacidad de interacción, la fiabilidad, la seguridad y la mantenibilidad. Para satisfacer "
            "estos atributos sin generar acoplamiento rígido con proveedores específicos de modelos de lenguaje o bases de "
            "datos, la ingeniería del sistema adopta arquitecturas modulares limpias con clara separación de responsabilidades "
            "(Martin, 2017), garantizando que las reglas del dominio institucional permanezcan aisladas y verificables a lo "
            "largo de la evolución tecnológica del proyecto."
        )
    ],
    "2.2.4.1. Arquitectura de Software y Clean Architecture": [
        (
            "El patrón arquitectónico *Clean Architecture*, sistematizado por Martin (2017), propone organizar los sistemas "
            "de software complejos en capas concéntricas gobernadas por la Regla de Dependencia, según la cual todas las "
            "dependencias del código fuente deben apuntar exclusivamente hacia el interior, desde los detalles técnicos "
            "periféricos hacia las políticas y reglas de negocio centrales. En el núcleo residen las entidades y los casos de "
            "uso aplicacionales, rodeados por una capa de adaptadores de interfaz que traduce los formatos de datos entre el "
            "dominio interno y las capas externas de marcos web, motores de inferencia y sistemas de almacenamiento (Martin, "
            "2017)."
        ),
        (
            "Apoyado en los principios de diseño SOLID (especialmente el Principio de Responsabilidad Única y el Principio de "
            "Inversión de Dependencias), este enfoque desacopla la lógica de enrutamiento jerárquico y auditoría normativa de "
            "Sipán-STAIR respecto a las implementaciones concretas de almacenamiento vectorial o consumo de APIs generativas. "
            "En plena concordancia con las subcaracterísticas de modularidad, analizabilidad y capacidad de modificación del "
            "estándar ISO/IEC 25010:2023 (ISO, 2023), la separación de incumbencias permite sustituir modelos fundacionales, "
            "incorporar nuevos instrumentos de evaluación o escalar módulos académicos sin comprometer la integridad operativa "
            "del sistema."
        ),
    ],
    "2.2.4.2. API REST y Protocolo SSE (Server-Sent Events)": [
        (
            "La comunicación desacoplada entre la interfaz de usuario del navegador y la lógica de recuperación y generación en "
            "el servidor se fundamenta en el estilo arquitectónico *Representational State Transfer* (REST), formalizado por "
            "Fielding (2000). REST restringe la arquitectura distribuida mediante principios como la interfaz uniforme sobre HTTP, "
            "la identificación inequívoca de recursos, la interacción sin estado (*stateless*) entre peticiones y la separación "
            "estricta cliente-servidor, propiedades que favorecen la escalabilidad, la visibilidad de trazas y la interoperabilidad "
            "de servicios web modernos."
        ),
        (
            "No obstante, la naturaleza secuencial de generación de texto de los modelos de lenguaje requiere entregar los "
            "tokens progresivamente al usuario a medida que se producen para evitar esperas opacas hasta el término completo de "
            "la inferencia. Para resolver este flujo unidireccional en tiempo real, el sistema emplea el protocolo estándar "
            "*Server-Sent Events* (SSE), especificado por la recomendación W3C de Hickson (2015), el cual establece un canal "
            "persistente sobre HTTP estándar mediante el tipo de contenido `text/event-stream`. A diferencia de *WebSockets*, "
            "diseñados para comunicación bidireccional de estado complejo con mayor sobrecarga de infraestructura en entornos "
            "serverless, SSE opera de forma nativa sobre HTTP/1.1 y HTTP/2, ofrece reconexión automática integrada y reduce la "
            "latencia percibida de primera respuesta en aplicaciones conversacionales."
        ),
    ],
    "2.2.4.3. Control de Acceso Basado en Roles (RBAC)": [
        (
            "Dado que una plataforma institucional de soporte asistencial administra documentación normativa vigente, registros "
            "de conversaciones estudiantiles, métricas de auditoría y paneles de ingestión documental, resulta crítico gobernar "
            "estrictamente los permisos operativos dentro de la aplicación. El estándar ANSI/INCITS 359-2012 (InterNational "
            "Committee for Information Technology Standards [INCITS], 2012) formaliza el modelo de Control de Acceso Basado en "
            "Roles (*Role-Based Access Control*, RBAC), mediante el cual las autorizaciones no se asignan individualmente a "
            "cada cuenta sino a roles funcionales definidos dentro de la organización, simplificando la administración de "
            "seguridad y garantizando el principio de mínimo privilegio."
        ),
        (
            "La aplicación rigurosa de políticas RBAC segregadas en servidor para perfiles diferenciados (usuarios finales "
            "consultantes, administradores del repositorio documental y agentes automatizados de evaluación) mitiga de manera "
            "directa la vulnerabilidad crítica *A01:2021 – Broken Access Control*, clasificada en la primera posición de riesgo "
            "por OWASP Foundation (2021). De este modo, cada ruta de la API REST y cada acción de mutación documental verifica "
            "la identidad autenticada y la autorización explícita del rol antes de ejecutar consultas sobre los repositorios "
            "institucionales."
        ),
    ],
    "2.2.4.4. Next.js y React": [
        (
            "La capa de presentación e interfaz web interactiva del asistente conversacional se sustenta en React 19 (Meta "
            "Platforms, 2024) integrado sobre el marco de aplicación completo *Next.js App Router* (Vercel, 2024). React 19 "
            "consolida un modelo declarativo de componentes reutilizables enriquecido con soporte nativo para acciones "
            "asíncronas, estados optimistas y renderizado progresivo mediante límites *Suspense*, optimizando la fluidez visual "
            "de hilos conversacionales extensos, citas desplegables y tablas administrativas en el navegador."
        ),
        (
            "Por su parte, la arquitectura híbrida de Next.js App Router (Vercel, 2024) introduce *React Server Components* "
            "(RSC) y *Route Handlers* ejecutados íntegramente en el servidor, permitiendo separar el código de interfaz interactiva "
            "en el cliente respecto al acceso privilegiado a la base de datos y a las credenciales de modelos generativos. Esta "
            "división arquitectónica reduce el volumen de JavaScript enviado al navegador, habilita *Streaming SSR* para carga "
            "inicial veloz y centraliza los puntos de enlace `/api/chat` con soporte directo para transmisión de eventos SSE."
        ),
    ],
    "2.2.4.5. PostgreSQL y Extensión pgvector": [
        (
            "La persistencia transaccional y la indexación vectorial del sistema se unifican sobre PostgreSQL 16 (PostgreSQL "
            "Global Development Group, 2024), sistema gestor de bases de datos objeto-relacional de código abierto reconocido "
            "por su cumplimiento estricto de propiedades ACID (atomicidad, consistencia, aislamiento y durabilidad), integridad "
            "referencial y extensibilidad arquitectónica. Al integrar la extensión `pgvector` desarrollada por Kane (2024), "
            "PostgreSQL incorpora tipos de datos vectoriales nativos y operadores algebraicos de similitud (producto interno, "
            "distancia euclidiana L2 y distancia de coseno) dentro del mismo motor donde residen los metadatos del árbol de "
            "contenidos institucional (ToC), historiales conversacionales y usuarios, evitando la complejidad operativa de "
            "sincronizar bases vectoriales externas independientes."
        ),
        (
            "Para escalar la recuperación semántica con baja latencia sin degradar la precisión ante miles de fragmentos "
            "normativos, `pgvector` (Kane, 2024) implementa búsqueda aproximada de vecinos más cercanos (ANN) mediante dos "
            "estrategias de indexación, destacando los grafos jerárquicos navegables de mundo pequeño (*Hierarchical Navigable "
            "Small World*, HNSW), formulados por Malkov y Yashunin (2020). El algoritmo HNSW construye una estructura multicapa "
            "de grafos de proximidad que permite navegar desde saltos de largo alcance en capas superiores hasta vecindarios "
            "locales finos en la capa base con complejidad logarítmica, logrando un compromiso óptimo entre *Recall* de "
            "recuperación y tiempo de respuesta en la arquitectura Sipán-STAIR."
        ),
    ],
    "2.2.4.6. Prisma ORM": [
        (
            "La comunicación estructurada entre la aplicación backend en TypeScript y el motor relacional PostgreSQL se "
            "gestiona mediante Prisma ORM (Prisma Data, 2024), un mapeador objeto-relacional de nueva generación centrado en "
            "seguridad de tipos estática (*type-safety*). A partir de un archivo de esquema declarativo único que describe "
            "modelos, relaciones e índices institucionales, Prisma genera automáticamente un cliente de consultas fuertemente "
            "tipado que valida en tiempo de compilación la estructura de cada lectura y escritura, previniendo errores "
            "silenciosos de discrepancia entre tipos de dominio y columnas de base de datos."
        ),
        (
            "Adicionalmente, Prisma ORM (Prisma Data, 2024) incorpora un sistema determinístico de migraciones versionadas "
            "que garantiza la reproducibilidad exacta del esquema entre entornos de desarrollo, pruebas y producción, junto "
            "con un motor de consultas compilado en Rust y gestión eficiente de agrupamiento de conexiones (*connection pooling*). "
            "En sistemas *serverless* donde coexisten invocaciones concurrentes de consultas vectoriales y auditorías de "
            "diálogos, el manejo tipado de transacciones y la compatibilidad con consultas nativas parametrizadas para "
            "operadores de `pgvector` fortalecen la mantenibilidad y seguridad ante inyección SQL."
        ),
    ],
    "2.2.4.7. Integración y Despliegue Continuos (CI/CD con Vercel y Neon)": [
        (
            "La entrega continua de una plataforma conversacional académica requiere flujos automatizados que aseguren la "
            "trazabilidad entre cada revisión de código fuente y su puesta en producción sin interrupciones del servicio. La "
            "infraestructura de despliegue basada en Vercel (2024) automatiza la compilación, ejecución de validaciones de "
            "tipos y publicación inmutable sobre su red distribuida (*Vercel Edge Network*), generando entornos de vista previa "
            "aislados por cada rama de desarrollo para validar funcionalmente nuevas versiones del pipeline RAG antes de su "
            "promoción a producción."
        ),
        (
            "De manera complementaria, la capa de persistencia en la nube se apoya en Neon (2024), una arquitectura PostgreSQL "
            "*serverless* diseñada bajo la separación explícita entre unidades de cómputo sin estado y un almacenamiento "
            "distribuido basado en páginas de registro (*copy-on-write*). Esta arquitectura posibilita el escalamiento elástico "
            "automático de cómputo según la demanda académica, la activación instantánea y la ramificación lógica de bases de "
            "datos (*database branching*) sincronizada con las ramas de código en Git, consolidando un ecosistema CI/CD "
            "integral, costo-eficiente y de alta disponibilidad para el asistente institucional."
        ),
    ],
    "2.3. Operacionalización de variables": [
        (
            "La presente investigación se articula en torno a un esquema bivariable de relación causal-explicativa, conformado "
            "por una variable independiente ($X$: *Chatbot basado en Transformers*) y una variable dependiente ($Y$: *Eficiencia "
            "y calidad de la atención en operaciones de TI*). Tomando como punto de partida la matriz preliminar declarada en el "
            "proyecto de investigación aprobado, se actualizaron y precisaron sus dimensiones, indicadores e instrumentos para "
            "corresponder fielmente con la arquitectura experimental ejecutada y las mediciones empíricas reales del sistema: "
            "evaluación objetiva de Exactitud Fáctica (`C` / `P` / `I`), Tasa de Alucinación y Latencia Media en segundos sobre "
            "un banco de pruebas de 50 casos, complementada con evaluación de usabilidad en la escala SUS y satisfacción del "
            "usuario final."
        )
    ],
    "2.3.1. Definición conceptual": [
        (
            "**Variable Independiente ($X$): Chatbot basado en Transformers.** Se define conceptualmente como un sistema de "
            "diálogo inteligente sustentado en arquitecturas neuronales de autoatención Transformer (Vaswani et al., 2017; "
            "Adamopoulou & Moussiades, 2020), diseñado para interpretar consultas en lenguaje natural y generar respuestas "
            "técnicas fundamentadas en conocimiento institucional oficial mediante estrategias de adaptación paramétrica por "
            "ajuste fino eficiente o Generación Aumentada por Recuperación documental (Lewis et al., 2020)."
        ),
        (
            "**Variable Dependiente ($Y$): Eficiencia y calidad de la atención en operaciones de TI.** Se define conceptualmente "
            "como la capacidad organizacional y técnica de los servicios asistenciales de tecnologías de la información para "
            "resolver consultas, requerimientos e incidencias estudiantiles o administrativas de manera oportuna, fácticamente "
            "exacta, verificable y satisfactoria, en alineación con prácticas estructuradas de gestión de servicios de TI "
            "(AXELOS, 2019; Serrano et al., 2021) y dimensiones de calidad percibida del servicio (Parasuraman et al., 1988)."
        ),
    ],
    "2.3.2. Definición operativa": [
        (
            "La variable independiente ($X$) se operacionaliza mediante dos dimensiones observables: en primer lugar, la "
            "*Funcionalidad y desempeño técnico del chatbot*, evaluada sobre un banco ciego de 50 consultas representativas "
            "(70% monoturno y 30% multiturno distribuidas en cinco módulos operativos de TI) mediante el protocolo "
            "*Reference-Guided LLM-as-a-Judge* (Zheng et al., 2023) y validación experimental auxiliar *System One* (TypeSafe AI "
            "Jev), cuantificando la Exactitud Fáctica Global (`C = 1,0`, `P = 0,5`, `I = 0,0`), la Tasa de Alucinación (% de "
            "veredictos `I`) y la Latencia Media de respuesta en segundos; y en segundo lugar, la *Arquitectura e integración "
            "tecnológica*, verificada a través de la cobertura documental estructurada en árbol ToC (*Sipán-STAIR*) sobre los "
            "13 manuales y reglamentos vigentes, la operatividad comparada entre el modelo adaptado con LoRA cuantizado a "
            "GGUF y el pipeline RAG modular sobre PostgreSQL con `pgvector`, así como la validación automatizada de API REST, "
            "flujo SSE y control de acceso RBAC."
        ),
        (
            "La variable dependiente ($Y$) se operacionaliza mediante tres dimensiones alineadas con los instrumentos "
            "efectivamente ejecutados en el estudio: (i) *Eficiencia operativa en el soporte*, medida por la reducción del "
            "tiempo de atención de primer contacto (FRT y latencia media en segundos frente al rango diagnóstico histórico de "
            "5 minutos a 72 horas registrado en el Anexo H) junto con la disponibilidad continua 24/7 del canal digital; "
            "(ii) *Calidad y fidelidad de la atención asistencial*, medida por la tasa de resolución correcta en primer "
            "contacto con citación normativa verificable (Anexo F) y control efectivo de desinformación procedimental; y (iii) "
            "*Usabilidad y satisfacción del usuario final*, medida directamente en usuarios reales mediante la Escala de "
            "Usabilidad del Sistema (SUS, puntaje de 0 a 100; Brooke, 1996; Anexo G) y la encuesta de satisfacción del usuario "
            "final (Winkler et al., 2020)."
        ),
    ],
}

TABLA_2_HEADERS = ["Variable", "Dimensiones", "Indicadores", "Escala / Unidad", "Instrumentos"]

TABLA_2_ROWS = [
    [
        "**Variable Independiente ($X$):** Chatbot basado en Transformers",
        "Funcionalidad y desempeño técnico del chatbot",
        "Exactitud Fáctica Global por rúbrica categórica (Correcta C = 1,0; Parcial P = 0,5; Incorrecta I = 0,0); Tasa de Alucinación fáctica (% de veredictos I); Latencia media de respuesta por consulta (s); Capacidad de manejo de diálogos monoturno (70%) y multiturno (30%) en cinco módulos de TI",
        "Porcentaje (0% a 100%); Segundos (s) y milisegundos (ms); Conteo de casos y módulos (Razón)",
        "Suite de evaluación Reference-Guided LLM-as-a-Judge (Zheng et al., 2023) sobre banco de pruebas de 50 casos; Validación auxiliar System One (TypeSafe AI Jev); Registros cronometrados (logs) de inferencia",
    ],
    [
        "**Variable Independiente ($X$):** Chatbot basado en Transformers",
        "Arquitectura e integración tecnológica",
        "Cobertura documental estructurada en árbol ToC (Sipán-STAIR); Operatividad comparada entre ajuste fino LoRA cuantizado (GGUF Q4_K_M) y RAG modular (PostgreSQL + pgvector); Integración web vía API REST, flujo SSE y control RBAC",
        "Conteo de documentos (13) y módulos (5); Verificación binaria de pruebas automatizadas (Nominal)",
        "Matriz de cobertura documental institucional; Pruebas unitarias y de integración automatizadas; Ficha técnica de arquitectura",
    ],
    [
        "**Variable Dependiente ($Y$):** Eficiencia y calidad de la atención en operaciones de TI",
        "Eficiencia operativa en el soporte",
        "Tiempo promedio de respuesta en consultas de primer contacto (FRT / latencia media) frente a canales tradicionales (5 min a 72 h); Disponibilidad continua del canal de autoservicio (24/7)",
        "Segundos (s) y horas (h) (Razón); Porcentaje de disponibilidad (%)",
        "Registros cronometrados del benchmark de 50 casos; Guía de entrevista diagnóstica al personal de operaciones de TI (Anexo H)",
    ],
    [
        "**Variable Dependiente ($Y$):** Eficiencia y calidad de la atención en operaciones de TI",
        "Calidad y fidelidad de la atención asistencial",
        "Tasa de resolución fáctica correcta en primer contacto (etiqueta C con citación normativa); Reducción de respuestas erróneas o desinformación procedimental",
        "Porcentaje (0% a 100%) (Razón); Escala categórica ordinal (C / P / I)",
        "Matriz comparativa de evaluación Reference-Guided LLM-as-a-Judge (Anexo F); Contraste con manuales y reglamentos institucionales vigentes",
    ],
    [
        "**Variable Dependiente ($Y$):** Eficiencia y calidad de la atención en operaciones de TI",
        "Usabilidad y satisfacción del usuario final",
        "Puntuación de usabilidad percibida en la Escala de Usabilidad del Sistema (SUS); Nivel global de satisfacción del usuario final con la atención automatizada",
        "Puntaje continuo de 0 a 100 (Intervalo, ítems Likert 1 a 5); Porcentaje de satisfacción (0% a 100%)",
        "Cuestionario estandarizado System Usability Scale (SUS, Brooke, 1996; Anexo G); Encuesta de satisfacción del usuario final (Winkler et al., 2020)",
    ],
]

TABLA_2_SOURCE = "*Fuente:* Elaboración propia, adaptado de Adamopoulou y Moussiades (2020), Brooke (1996), Serrano et al. (2021) y Zheng et al. (2023)."

# =========================================================================
# 2. 28 NUEVAS REFERENCIAS APA 7 CANÓNICAS (MODO SOLO-INSERCIÓN ALFABÉTICA)
# =========================================================================

NEW_REFERENCES_28 = [
    "Apple Inc. (2024). *Metal Performance Shaders framework documentation*. Apple Developer Documentation. https://developer.apple.com/documentation/metalperformanceshaders",
    "AXELOS. (2019). *ITIL Foundation: ITIL 4 edition*. The Stationery Office (TSO).",
    "Brooke, J. (1996). SUS: A quick and dirty usability scale. En P. W. Jordan, B. Thomas, B. A. Weerdmeester, & I. L. McClelland (Eds.), *Usability evaluation in industry* (pp. 189–194). Taylor & Francis.",
    "Dettmers, T., Pagnoni, A., Holtzman, A., & Zettlemoyer, L. (2023). QLoRA: Efficient finetuning of quantized LLMs. *Advances in Neural Information Processing Systems (NeurIPS 2023)*, 36, 10088–10115. https://doi.org/10.48550/arXiv.2305.14314",
    "Fawcett, T. (2006). An introduction to ROC analysis. *Pattern Recognition Letters*, 27(8), 861–874. https://doi.org/10.1016/j.patrec.2005.10.010",
    "Fielding, R. T. (2000). *Architectural styles and the design of network-based software architectures* [Tesis doctoral, University of California, Irvine]. https://roy.gbiv.com/pubs/dissertation/fielding_dissertation.pdf",
    "Gemma Team. (2024). Gemma: Open models based on Gemini research and technology. *arXiv preprint arXiv:2403.08295*. https://doi.org/10.48550/arXiv.2403.08295",
    "Gerganov, G. (2024). *llama.cpp: LLM inference in C/C++ and GGUF specification* [Software de computadora]. GitHub. https://github.com/ggml-org/llama.cpp",
    "Goodfellow, I., Bengio, Y., & Courville, A. (2016). *Deep learning*. MIT Press. http://www.deeplearningbook.org",
    "Hickson, I. (2015). *Server-Sent Events* (W3C Recommendation). World Wide Web Consortium (W3C). https://www.w3.org/TR/eventsource/",
    "InterNational Committee for Information Technology Standards. (2012). *Information technology – Role based access control* (Estándar ANSI/INCITS 359-2012). American National Standards Institute.",
    "International Organization for Standardization. (2023). *Systems and software engineering: Systems and software Quality Requirements and Evaluation (SQuaRE) – Product quality model* (Estándar ISO/IEC 25010:2023). ISO.",
    "Jurafsky, D., & Martin, J. H. (2025). *Speech and language processing: An introduction to natural language processing, computational linguistics, and speech recognition with language models* (3.ª ed.). Stanford University. https://web.stanford.edu/~jurafsky/slp3/",
    "Kane, A. (2024). *pgvector: Open-source vector similarity search for Postgres* [Software de computadora]. GitHub. https://github.com/pgvector/pgvector",
    "Malkov, Y. A., & Yashunin, D. A. (2020). Efficient and robust approximate nearest neighbor search using hierarchical navigable small world graphs. *IEEE Transactions on Pattern Analysis and Machine Intelligence*, 42(4), 824–836. https://doi.org/10.1109/TPAMI.2018.2889473",
    "Manning, C. D., Raghavan, P., & Schütze, H. (2008). *Introduction to information retrieval*. Cambridge University Press.",
    "Martin, R. C. (2017). *Clean architecture: A craftsman's guide to software structure and design*. Prentice Hall.",
    "Meta Platforms. (2024, 5 de diciembre). *React v19*. React Documentation. https://react.dev/blog/2024/12/05/react-19",
    "Meuter, M. L., Ostrom, A. L., Roundtree, R. I., & Bitner, M. J. (2000). Self-service technologies: Understanding customer satisfaction with technology-based service encounters. *Journal of Marketing*, 64(3), 50–64. https://doi.org/10.1509/jmkg.64.3.50.18024",
    "Neon. (2024). *Serverless Postgres architecture documentation*. Neon Inc. https://neon.com/docs/introduction/serverless-postgres",
    "Ollama. (2024). *Ollama: Get up and running with large language models locally* [Software de computadora]. GitHub. https://github.com/ollama/ollama",
    "OWASP Foundation. (2021). *OWASP Top 10:2021*. Open Worldwide Application Security Project. https://owasp.org/www-project-top-ten/",
    "Parasuraman, A., Zeithaml, V. A., & Berry, L. L. (1988). SERVQUAL: A multiple-item scale for measuring consumer perceptions of service quality. *Journal of Retailing*, 64(1), 12–40.",
    "PostgreSQL Global Development Group. (2024). *PostgreSQL 16 documentation*. https://www.postgresql.org/docs/16/index.html",
    "Prisma Data. (2024). *Prisma ORM documentation: Type-safe database access for TypeScript and Node.js*. https://www.prisma.io/docs",
    "Unsloth AI. (2024). *Unsloth: Fast and memory-efficient LLM fine-tuning with 4-bit LoRA and GGUF export* [Software de computadora]. GitHub. https://github.com/unslothai/unsloth",
    "Vercel. (2024). *Next.js App Router and Vercel deployment documentation*. Vercel Inc. https://nextjs.org/docs/app",
    "Wei, J., Wang, X., Schuurmans, D., Bosma, M., Ichter, B., Xia, F., Chi, E., Le, Q. V., & Zhou, D. (2022). Chain-of-thought prompting elicits reasoning in large language models. *Advances in Neural Information Processing Systems (NeurIPS 2022)*, 35, 24824–24837. https://doi.org/10.48550/arXiv.2201.11903",
]


# =========================================================================
# 3. UTILIDADES DE CONVERSIÓN MARKDOWN -> DOCX LIMPIO (SIN $, SIN `, SIN *)
# =========================================================================

def md_to_docx_clean(text: str) -> str:
    """Convierte tokens Markdown inline ($, `) a texto limpio con Unicode para Word."""
    out = text.replace("`", "")
    out = out.replace("$H_1$", "H₁").replace("$H_2$", "H₂")
    out = out.replace("$X$", "X").replace("$Y$", "Y")
    out = out.replace("$N = 50$", "N = 50").replace("$K$", "K")
    out = out.replace("$", "")
    return out


def add_formatted_runs(p, md_text: str, font_size_pt: float = 12.0, force_bold: bool = False) -> None:
    """Analiza **negrita** y *cursiva* y añade runs en Times New Roman."""
    clean = md_to_docx_clean(md_text)
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", clean)
    for tok in tokens:
        if not tok:
            continue
        is_bold = force_bold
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


def build_apa_tabla_2_docx(doc: docx.Document) -> docx.table.Table:
    """Construye la Tabla 2 con formato OpenXML APA 7, ancho fijo 15,0 cm y celdas fusionadas."""
    tbl = doc.add_table(rows=1 + len(TABLA_2_ROWS), cols=5)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    ns_w = nsdecls("w")
    col_widths_cm = [2.7, 2.5, 4.2, 2.2, 3.4]
    col_widths_dxa = [int(round(cm / 2.54 * 1440)) for cm in col_widths_cm]
    total_dxa = sum(col_widths_dxa)  # ~8504 dxa = 15,0 cm

    # Configurar tblPr: ancho total, layout fijo, bordes APA 7 y márgenes de celda
    tbl_pr = tbl._tbl.tblPr
    for old_tag in ("tblW", "tblLayout", "tblBorders", "tblCellMar"):
        found = tbl_pr.find(f"{{{W_NS}}}{old_tag}")
        if found is not None:
            tbl_pr.remove(found)

    tbl_pr.append(parse_xml(f'<w:tblW {ns_w} w:w="{total_dxa}" w:type="dxa"/>'))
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
                <w:top w:w="80" w:type="dxa"/>
                <w:bottom w:w="80" w:type="dxa"/>
                <w:left w:w="100" w:type="dxa"/>
                <w:right w:w="100" w:type="dxa"/>
            </w:tblCellMar>
            """
        )
    )

    # Ajustar tblGrid
    tbl_grid = tbl._tbl.tblGrid
    for gc in list(tbl_grid):
        tbl_grid.remove(gc)
    for w_dxa in col_widths_dxa:
        tbl_grid.append(parse_xml(f'<w:gridCol {ns_w} w:w="{w_dxa}"/>'))

    def set_cell_width_and_style(cell, w_dxa: int, text: str, header: bool = False, align=WD_ALIGN_PARAGRAPH.LEFT) -> None:
        tc_pr = cell._tc.get_or_add_tcPr()
        old_w = tc_pr.find(f"{{{W_NS}}}tcW")
        if old_w is not None:
            tc_pr.remove(old_w)
        tc_pr.append(parse_xml(f'<w:tcW {ns_w} w:w="{w_dxa}" w:type="dxa"/>'))

        if header:
            tc_pr.append(parse_xml(f'<w:shd {ns_w} w:val="clear" w:color="auto" w:fill="F2F2F2"/>'))
            tc_pr.append(
                parse_xml(
                    f"""
                    <w:tcBorders {ns_w}>
                        <w:top w:val="single" w:sz="8" w:space="0" w:color="000000"/>
                        <w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>
                    </w:tcBorders>
                    """
                )
            )

        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER if header else WD_ALIGN_VERTICAL.TOP
        p = cell.paragraphs[0]
        p.text = ""
        p.alignment = align
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        add_formatted_runs(p, text, font_size_pt=10.0, force_bold=header)

    # Fila 0: encabezados con tblHeader y cantSplit
    row0 = tbl.rows[0]
    tr_pr0 = row0._tr.get_or_add_trPr()
    tr_pr0.append(parse_xml(f"<w:tblHeader {ns_w}/>"))
    tr_pr0.append(parse_xml(f"<w:cantSplit {ns_w}/>"))
    for c_idx, h_text in enumerate(TABLA_2_HEADERS):
        set_cell_width_and_style(row0.cells[c_idx], col_widths_dxa[c_idx], h_text, header=True, align=WD_ALIGN_PARAGRAPH.LEFT)

    # Filas de datos (1..5)
    for r_offset, row_data in enumerate(TABLA_2_ROWS, start=1):
        row = tbl.rows[r_offset]
        row._tr.get_or_add_trPr().append(parse_xml(f"<w:cantSplit {ns_w}/>"))
        for c_idx, cell_text in enumerate(row_data):
            # Evitar concatenar texto duplicado al fusionar col 0 en filas 2, 4, 5
            txt_to_write = "" if (c_idx == 0 and r_offset in (2, 4, 5)) else cell_text
            set_cell_width_and_style(row.cells[c_idx], col_widths_dxa[c_idx], txt_to_write, header=False)

    # Fusionar verticalmente columna 0 para Variable X (filas 1-2) y Variable Y (filas 3-5)
    c_x = tbl.cell(1, 0).merge(tbl.cell(2, 0))
    for extra_p in c_x.paragraphs[1:]:
        extra_p._p.getparent().remove(extra_p._p)
    c_x.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    c_y = tbl.cell(3, 0).merge(tbl.cell(5, 0))
    for extra_p in c_y.paragraphs[1:]:
        extra_p._p.getparent().remove(extra_p._p)
    c_y.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # Borde inferior negro en última fila (y también en c_y para cierre limpio)
    for c_idx in range(5):
        tc_pr = tbl.cell(5, c_idx)._tc.get_or_add_tcPr()
        tc_pr.append(
            parse_xml(
                f"""
                <w:tcBorders {ns_w}>
                    <w:bottom w:val="single" w:sz="8" w:space="0" w:color="000000"/>
                </w:tcBorders>
                """
            )
        )
    # Separador sutil entre bloque X (fila 2) y bloque Y (fila 3)
    for c_idx in range(5):
        tc_pr = tbl.cell(2, c_idx)._tc.get_or_add_tcPr()
        tc_pr.append(
            parse_xml(
                f"""
                <w:tcBorders {ns_w}>
                    <w:bottom w:val="single" w:sz="6" w:space="0" w:color="999999"/>
                </w:tcBorders>
                """
            )
        )

    return tbl


# =========================================================================
# 4. APLICACIÓN AL DOCX (MODO QUIRÚRGICO + SOLO-INSERCIÓN EN REFERENCIAS)
# =========================================================================

def apply_to_docx(docx_path: Path) -> list[str]:
    print(f"\n[DOCX] Cargando {docx_path}...")
    doc = docx.Document(str(docx_path))

    # 0. Capturar instantánea inmutable de las 54 referencias existentes ANTES de editar
    orig_ref_paras: list[docx.text.paragraph.Paragraph] = []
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

    assert len(orig_ref_paras) == 54, f"Se esperaban 54 referencias originales en DOCX, hay {len(orig_ref_paras)}"
    orig_ref_texts_snapshot = [p.text.strip() for p in orig_ref_paras]

    # Capturar bookmarks del Cap. 2 antes de editar
    def get_bm(p) -> list[str]:
        return [b.attrib.get(f"{{{W_NS}}}name") for b in p._p.findall(f".//{{{W_NS}}}bookmarkStart")]

    cap2_bms_before = []
    in_cap2 = False
    for p in doc.paragraphs:
        t = p.text.strip()
        if t == "2.2. Bases teóricas":
            in_cap2 = True
        if t == "3. DISEÑO METODOLÓGICO":
            cap2_bms_before.extend(get_bm(p))
            break
        if in_cap2:
            cap2_bms_before.extend(get_bm(p))

    # 1. Inyectar 2.2 (20 entradas) y 2.3 / 2.3.1 / 2.3.2
    updated_sections = 0
    for heading_text, paragraphs_list in SECTIONS_2_2_AND_2_3.items():
        anchor_idx = None
        for i, p in enumerate(doc.paragraphs):
            if p.text.strip() == heading_text:
                anchor_idx = i
                break
        if anchor_idx is None:
            raise RuntimeError(f"No se encontró el encabezado en DOCX: {heading_text!r}")

        marker_p = doc.paragraphs[anchor_idx + 1]
        assert marker_p.text.strip().startswith("[Redacción correspondiente a"), (
            f"El párrafo siguiente a {heading_text!r} no es marcador: {marker_p.text!r}"
        )

        # Actualizar marker_p con el primer párrafo (limpiando runs y formato Normal)
        marker_p.text = ""
        marker_p.style = doc.styles["Normal"]
        marker_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        marker_p.paragraph_format.line_spacing = 1.5
        marker_p.paragraph_format.space_after = Pt(6)
        add_formatted_runs(marker_p, paragraphs_list[0], font_size_pt=12.0)

        curr_p = marker_p
        for extra_para in paragraphs_list[1:]:
            new_p = doc.add_paragraph()
            new_p.style = doc.styles["Normal"]
            new_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            new_p.paragraph_format.line_spacing = 1.5
            new_p.paragraph_format.space_after = Pt(6)
            add_formatted_runs(new_p, extra_para, font_size_pt=12.0)
            curr_p._p.addnext(new_p._p)
            curr_p = new_p

        updated_sections += 1

    print(f"  [DOCX] Subsecciones 2.2 y 2.3 actualizadas: {updated_sections}/{len(SECTIONS_2_2_AND_2_3)}")

    # 2. Insertar Tabla 2 tras P(Tabla 2 heading) y reemplazar marcador por Fuente
    p_tabla2_head = None
    p_tabla2_marker = None
    p_cap3_head = None
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        if t == "Tabla 2: Operacionalización de variables del proyecto":
            p_tabla2_head = p
            p_tabla2_marker = doc.paragraphs[i + 1]
        elif t == "3. DISEÑO METODOLÓGICO":
            p_cap3_head = p
            break

    assert p_tabla2_head is not None and p_tabla2_marker is not None and p_cap3_head is not None
    assert p_tabla2_marker.text.strip().startswith("[Redacción correspondiente a Tabla 2")

    # Evitar salto huérfano del título de Tabla 2
    p_tabla2_head.paragraph_format.keep_with_next = True

    # Construir Tabla 2 y moverla justo después de p_tabla2_head (antes de p_tabla2_marker)
    tbl = build_apa_tabla_2_docx(doc)
    p_tabla2_head._p.addnext(tbl._tbl)

    # Limpiar runs y cualquier <w:br w:type="page"/> en p_tabla2_marker y poner nota Fuente
    p_tabla2_marker.text = ""
    p_tabla2_marker.style = doc.styles["Normal"]
    p_tabla2_marker.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_tabla2_marker.paragraph_format.line_spacing = 1.15
    p_tabla2_marker.paragraph_format.space_before = Pt(4)
    p_tabla2_marker.paragraph_format.space_after = Pt(6)
    add_formatted_runs(p_tabla2_marker, TABLA_2_SOURCE, font_size_pt=10.0)

    # Garantizar salto limpio en 3. DISEÑO METODOLÓGICO sin páginas en blanco
    p_cap3_head.paragraph_format.page_break_before = True
    print("  [DOCX] Tabla 2 (6x5 APA 7), nota Fuente y transición limpia a Cap. 3 aplicados.")

    # 3. Insertar las 28 nuevas referencias en Sección 8 SIN modificar ni borrar las 54 existentes
    ordered_ref_items: list[tuple[str, object]] = [(sort_key(p.text.strip()), p._p) for p in orig_ref_paras]

    inserted_count = 0
    for new_ref_md in sorted(NEW_REFERENCES_28, key=sort_key):
        new_p = doc.add_paragraph()
        new_p.style = doc.styles["Normal"]
        new_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        new_p.paragraph_format.line_spacing = 1.5
        new_p.paragraph_format.space_after = Pt(6)
        new_p.paragraph_format.left_indent = Cm(1.27)
        new_p.paragraph_format.first_line_indent = Cm(-1.27)
        add_formatted_runs(new_p, new_ref_md, font_size_pt=12.0)

        new_sk = sort_key(new_ref_md)
        insert_idx = len(ordered_ref_items)
        for idx, (existing_sk, _) in enumerate(ordered_ref_items):
            if new_sk < existing_sk:
                insert_idx = idx
                break

        if insert_idx == len(ordered_ref_items):
            ordered_ref_items[-1][1].addnext(new_p._p)
        else:
            ordered_ref_items[insert_idx][1].addprevious(new_p._p)

        ordered_ref_items.insert(insert_idx, (new_sk, new_p._p))
        inserted_count += 1

    print(f"  [DOCX] Nuevas referencias insertadas en orden alfabético: {inserted_count} (total esperado: 82).")

    # Guardado dual
    ws_saved, od_saved = dual_save(doc, docx_path.name)
    print(f"  [DOCX] Guardado en workspace: {ws_saved} (OneDrive: {od_saved})")

    # 4. Recargar y verificar invarianzas críticas
    vdoc = docx.Document(str(ws_saved))

    # Verificar marcadores residuales en Cap. 2 y bookmarks
    cap2_bms_after = []
    in_c2 = False
    leftover_markers = []
    leak_hits = []
    raw_syntax_hits = []
    for p in vdoc.paragraphs:
        t = p.text.strip()
        if t == "2.2. Bases teóricas":
            in_c2 = True
        if t == "3. DISEÑO METODOLÓGICO":
            cap2_bms_after.extend(get_bm(p))
            break
        if in_c2:
            cap2_bms_after.extend(get_bm(p))
            if "[Redacción correspondiente a" in t:
                leftover_markers.append(t)
            for forbidden in ("Universidad Señor de Sipán", "USS", "ussipan"):
                if forbidden in t:
                    leak_hits.append((forbidden, t[:80]))
            if "$" in t or "`" in t:
                raw_syntax_hits.append(t[:80])

    assert not leftover_markers, f"Quedaron marcadores en Cap. 2 DOCX: {leftover_markers}"
    assert cap2_bms_before == cap2_bms_after, f"Bookmarks alterados: {cap2_bms_before} vs {cap2_bms_after}"
    assert not leak_hits, f"Fugas institucionales en Cap. 2 DOCX: {leak_hits}"
    assert not raw_syntax_hits, f"Sintaxis Markdown residual ($ o `) en Cap. 2 DOCX: {raw_syntax_hits}"
    assert len(vdoc.tables) == 1 and len(vdoc.tables[0].rows) == 6 and len(vdoc.tables[0].columns) == 5

    # Verificar que las 54 referencias originales permanecen 100% intactas byte a byte y total = 82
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

    assert len(final_refs) == 82, f"Se esperaban 82 referencias en DOCX, hay {len(final_refs)}"
    for orig_t in orig_ref_texts_snapshot:
        assert orig_t in final_refs, f"Referencia original alterada o faltante en DOCX: {orig_t!r}"
    assert final_refs == sorted(final_refs, key=sort_key), "Las 82 referencias en DOCX no quedaron ordenadas alfabéticamente"

    return orig_ref_texts_snapshot


# =========================================================================
# 5. APLICACIÓN AL MARKDOWN (PARIDAD ESPEJO DUAL)
# =========================================================================

def apply_to_markdown(md_path: Path, orig_docx_refs: list[str]) -> None:
    print(f"\n[MD] Cargando {md_path}...")
    with open(md_path, "r", encoding="utf-8") as f:
        content = f.read()

    # 1. Reemplazar marcadores de 2.2 y 2.3 / 2.3.1 / 2.3.2
    replaced_md = 0
    for heading_text, paragraphs_list in SECTIONS_2_2_AND_2_3.items():
        escaped = re.escape(heading_text)
        pattern = rf"(#+\s+{escaped}\s*\n\n)\[Redacción correspondiente a [^\]]+\]"
        replacement_body = "\n\n".join(paragraphs_list)
        new_content, n = re.subn(pattern, lambda m: m.group(1) + replacement_body, content, count=1)
        assert n == 1, f"No se pudo reemplazar marcador MD para {heading_text!r}"
        content = new_content
        replaced_md += 1

    print(f"  [MD] Subsecciones 2.2 y 2.3 actualizadas: {replaced_md}/{len(SECTIONS_2_2_AND_2_3)}")

    # 2. Reemplazar marcador de Tabla 2 por tabla Markdown + Nota Fuente
    md_header_line = "| " + " | ".join(TABLA_2_HEADERS) + " |"
    md_align_line = "| " + " | ".join([":---"] * 5) + " |"
    md_rows_lines = ["| " + " | ".join(r) + " |" for r in TABLA_2_ROWS]
    md_table_block = "\n".join([md_header_line, md_align_line, *md_rows_lines, "", TABLA_2_SOURCE])

    t2_pattern = r"(###\s+Tabla 2: Operacionalización de variables del proyecto\s*\n\n)\[Redacción correspondiente a Tabla 2: Operacionalización de variables del proyecto\]"
    content, n_t2 = re.subn(t2_pattern, lambda m: m.group(1) + md_table_block, content, count=1)
    assert n_t2 == 1, "No se pudo reemplazar marcador de Tabla 2 en TESIS.md"
    print("  [MD] Tabla 2 y nota Fuente actualizadas.")

    # 3. Insertar las 28 nuevas referencias en orden alfabético SIN reescribir las 54 originales
    ref_sec_pattern = r"(# 8\. REFERENCIAS\s*\n\n)(.*?)(\n---\s*\n\n# 9\. ANEXOS)"
    m_ref = re.search(ref_sec_pattern, content, flags=re.DOTALL)
    assert m_ref is not None, "No se encontró sección # 8. REFERENCIAS en TESIS.md"

    orig_md_refs = [line.strip() for line in m_ref.group(2).strip().split("\n\n") if line.strip()]
    assert len(orig_md_refs) == 54, f"Se esperaban 54 referencias originales en MD, hay {len(orig_md_refs)}"
    assert [r.replace("*", "") for r in orig_md_refs] == orig_docx_refs, "Desajuste previo entre referencias MD y DOCX"

    merged_md_refs = list(orig_md_refs)
    for new_ref in NEW_REFERENCES_28:
        new_sk = sort_key(new_ref)
        ins_at = len(merged_md_refs)
        for idx, cur in enumerate(merged_md_refs):
            if new_sk < sort_key(cur):
                ins_at = idx
                break
        merged_md_refs.insert(ins_at, new_ref)

    new_refs_block = "\n\n".join(merged_md_refs) + "\n"
    content = content[: m_ref.start(2)] + new_refs_block + content[m_ref.end(2) :]

    with open(md_path, "w", encoding="utf-8") as f:
        f.write(content)

    # Verificación directa tras recargar TESIS.md
    with open(md_path, "r", encoding="utf-8") as f:
        v_md = f.read()

    cap2_slice = v_md[v_md.index("## 2.2. Bases teóricas") : v_md.index("# 3. DISEÑO METODOLÓGICO")]
    assert "[Redacción correspondiente a" not in cap2_slice, "Quedaron marcadores en Cap. 2 de TESIS.md"
    for forbidden in ("Universidad Señor de Sipán", "USS", "ussipan"):
        assert forbidden not in cap2_slice, f"Fuga institucional {forbidden!r} en Cap. 2 de TESIS.md"

    vm_ref = re.search(ref_sec_pattern, v_md, flags=re.DOTALL)
    final_md_refs = [line.strip() for line in vm_ref.group(2).strip().split("\n\n") if line.strip()]
    assert len(final_md_refs) == 82, f"Se esperaban 82 referencias en MD, hay {len(final_md_refs)}"
    for orig_r in orig_md_refs:
        assert orig_r in final_md_refs, f"Referencia MD original alterada: {orig_r!r}"
    assert final_md_refs == sorted(final_md_refs, key=sort_key), "Referencias MD no ordenadas alfabéticamente"

    print("  [MD] Verificación completada: 0 marcadores en Cap. 2, 54 originales intactas, 82 referencias totales.")


def main() -> None:
    ws_docx = get_workspace_path(DOCUMENT_DEFAULT_NAME)
    ws_md = get_workspace_path(MARKDOWN_DEFAULT_NAME)

    backup_path = create_backup(ws_docx)
    print(f"[BACKUP] Creado respaldo previo en: {backup_path}")

    orig_docx_refs = apply_to_docx(ws_docx)
    apply_to_markdown(ws_md, orig_docx_refs)
    print("\n[COMPLETADO] Capítulo 2 y Sección 8 actualizados con éxito en DOCX y TESIS.md.")


if __name__ == "__main__":
    main()
