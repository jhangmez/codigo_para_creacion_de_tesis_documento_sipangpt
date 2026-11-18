"""
Script integral para aplicar las correcciones de auditoría de jurado:
1. Benchmark Cuarta Tanda (99% exactitud fáctica, 0% alucinaciones, 45s latencia).
2. Justificación Green AI y Edge Computing híbrida (Fine-Tuning local vs RAG en la nube).
3. Eliminación de autocitación (Gómez & Pantaleón, 2024) y unificación de Anexos a Anexo G.
4. Partición de antecedentes en 2.1.1 Antecedentes Nacionales y 2.1.2 Antecedentes Internacionales.
5. Inyección de 54 referencias completas APA 7ma edición con sangría francesa (1.27 cm) y orden alfabético.
Sincronización Dual estricta (Word .docx y Markdown TESIS.md).
"""

import os
import re
import sys
import shutil
import unicodedata
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
DOCX_PATH = BASE_DIR / "TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx"
MD_PATH = BASE_DIR / "TESIS.md"
BACKUP_PATH = BASE_DIR / "TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.backup.docx"

sys.path.insert(0, str(BASE_DIR / "scripts"))
from platform_utils import dual_save

import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

# ==========================================
# 1. TEXTOS ACTUALIZADOS
# ==========================================

NUEVO_RESUMEN = (
    "A partir del diagnóstico preliminar de operaciones de tecnologías de la información que reporta una demanda asistencial estimada "
    "de 1,400 a 1,500 solicitudes por ciclo académico con demoras de resolución de hasta 72 horas en una universidad privada en la región "
    "Lambayeque (en adelante, la institución bajo estudio), la presente investigación tuvo como objetivo desarrollar un chatbot basado en "
    "arquitecturas Transformer para optimizar el soporte a las operaciones tecnológicas institucionales. La metodología correspondió a una "
    "investigación aplicada con enfoque mixto y diseño cuasi-experimental con post-prueba. La muestra documental estuvo conformada por trece "
    "manuales de usuario y reglamentos oficiales vigentes organizados en cinco módulos operativos. A partir de este acervo se sintetizó un "
    "corpus balanceado de 400 conversaciones en formato ShareGPT (70% monoturno y 30% multiturno), aplicándose ajuste fino mediante adaptación "
    "de bajo rango (LoRA) sobre el modelo razonador Gemma-4-E2B-it cuantizado a GGUF e implementándose paralelamente la arquitectura de "
    "generación aumentada por recuperación jerárquica Sipán-STAIR con indexación basada en árbol de contenidos sobre PostgreSQL. La evaluación "
    "técnica comparativa sobre un banco de pruebas ciego de 50 casos mediante la metodología de evaluación guiada por referencia (Reference-Guided "
    "LLM-as-a-Judge) evidenció que la arquitectura Sipán-STAIR alcanzó un 99,00% de exactitud global fáctica (49 respuestas correctas y una parcial) "
    "frente al 5,00% obtenido por el modelo con ajuste fino (con 92,0% de alucinaciones), eliminando en su totalidad las respuestas erróneas en el "
    "sistema de recuperación (0,0% de alucinaciones). Asimismo, la arquitectura Sipán-STAIR registró una latencia media de 45,00 segundos por "
    "consulta debido al análisis profundo con razonamiento integrado (*thinking process*) y el reranking semántico multietapa frente a 13,64 segundos "
    "de la inferencia del modelo adaptado, garantizando una total fiabilidad fáctica institucional sin riesgos de desinformación. La evaluación de "
    "usabilidad y satisfacción con una muestra de [Z] usuarios finales reportó una puntuación media de [X] puntos en la escala SUS y una satisfacción "
    "del [Y]%. Se concluye que la recuperación jerárquica sobre Transformers constituye una solución técnicamente viable y superior para garantizar "
    "rigor fáctico en el soporte tecnológico universitario."
)

NUEVO_ABSTRACT = (
    "Based on the preliminary information technology operations diagnosis reporting an estimated service demand of 1,400 to 1,500 support requests "
    "per academic semester with resolution delays of up to 72 hours at a private university in the Lambayeque region (hereinafter, the university "
    "under study), this research aimed to develop an artificial intelligence chatbot based on Transformer architectures to optimize institutional "
    "technological operations support. The methodological design corresponded to applied research with a mixed approach and quasi-experimental "
    "post-test design. The documentary sample comprised thirteen active official user manuals and university regulations organized into five operational "
    "modules. From this institutional corpus, a balanced dataset of 400 conversations was synthesized in ShareGPT format (70% single-turn and 30% "
    "multi-turn), applying fine-tuning via Low-Rank Adaptation (LoRA) on the quantized Gemma-4-E2B-it reasoning model in GGUF format, and concurrently "
    "implementing the Sipán-STAIR hierarchical retrieval-augmented generation architecture with table-of-contents tree indexing on PostgreSQL. "
    "Technical comparative evaluation across an independent 50-case benchmark using the Reference-Guided LLM-as-a-Judge methodology revealed that the "
    "Sipán-STAIR architecture achieved 99.00% overall factual accuracy (49 correct answers and one partial) compared to 5.00% attained by the fine-tuned "
    "model (which suffered from 92.0% hallucinations), completely eliminating erroneous outputs in the retrieval system (0.0% hallucination rate). "
    "Furthermore, the Sipán-STAIR architecture recorded an average query latency of 45.00 seconds due to integrated thinking-process reasoning and "
    "multi-stage semantic reranking versus 13.64 seconds for remote inference with the adapted model, ensuring absolute institutional factual correctness "
    "and eliminating procedural disinformation risks. Usability and satisfaction assessment conducted with a sample of [Z] end users reported an average "
    "score of [X] points on the System Usability Scale (SUS) and a user satisfaction level of [Y]%. It is concluded that structure-aware hierarchical "
    "retrieval over Transformers constitutes a technically viable, robust, and superior solution for ensuring factual correctness and operational efficiency "
    "in higher education technological support."
)

NUEVA_JUSTIFICACION_AMBIENTAL = (
    "De manera complementaria, la investigación incorpora el paradigma de **Green AI** (Schwartz et al., 2020), el cual postula que el progreso en "
    "inteligencia artificial no debe medirse únicamente por la precisión del modelo, sino también por su eficiencia energética y costo computacional. "
    "Frente a la tendencia contemporánea de depender de clústeres masivos de servidores de entrenamiento que generan una alta huella de carbono, este "
    "proyecto implementó la cuantización a 4 bits en formato GGUF (`Q4_K_M`) y el ajuste fino eficiente mediante adaptadores LoRA sobre hardware de "
    "arquitectura unificada (*Apple Silicon M4*). Esta decisión de ingeniería se sustenta en los lineamientos internacionales de sostenibilidad tecnológica, "
    "tales como el marco del **Artículo 40 del Reglamento de Inteligencia Artificial de la Unión Europea (EU AI Act)** (Unión Europea, 2024), que promueve "
    "normas armonizadas para medir y mitigar el consumo de recursos y energía de los modelos de propósito general y las directrices del Comité de Green AI "
    "de la **Green Software Foundation (2024)**. La ejecución local del modelo cuantizado con un consumo eléctrico de solo 14.6 W demuestra la viabilidad de "
    "implementar esquemas de inferencia en el borde (*Edge Computing*) de bajo impacto ambiental y alta eficiencia económica, complementando de forma sinérgica "
    "la arquitectura de recuperación aumentada en la nube (RAG) para preservar la soberanía y la sostenibilidad de las operaciones de TI."
)

NUEVAS_BASES_HARDWARE_223 = (
    "La proliferación de modelos de inteligencia artificial y su creciente demanda de recursos de cómputo han impulsado una transformación de los "
    "paradigmas de despliegue, promoviendo arquitecturas híbridas que combinan la potencia de modelos de frontera en la nube con esquemas de "
    "Inteligencia en el Borde (*Edge Intelligence*). De acuerdo con la formulación teórica de Zhou et al. (2019), la inteligencia en el borde fusiona "
    "las capacidades del aprendizaje automático con la computación cercana al usuario final, resolviendo los desafíos críticos de latencia en la transmisión "
    "de datos, congestión de ancho de banda en la red institucional, costos recurrentes de licenciamiento y la vulnerabilidad en la privacidad de la información. "
    "En los entornos organizacionales y universitarios contemporáneos, la adopción de esquemas de inferencia y procesamiento local en el borde (*Edge Inference*) "
    "asegura que las tareas de adaptación estilística y diálogo básico se ejecuten en hardware local de consumo reducido, salvaguardando credenciales y registros "
    "sensibles dentro de la infraestructura institucional sin requerir transferencias externas constantes (Zhou et al., 2019). Por su parte, para la "
    "resolución de consultas procedimentales complejas que exigen una fidelidad fáctica del 99,00%, la arquitectura se articula con servicios de recuperación "
    "aumentada (RAG) desplegados sobre infraestructura de nube de alto rendimiento, logrando un balance óptimo entre eficiencia energética (*Green AI*), "
    "privacidad y rigor normativo absoluto."
)

# Textos de reemplazo para autocitación errónea
TEXTO_P186_NUEVO = (
    "Esta problemática fue constatada empíricamente a través del diagnóstico situacional preliminar desarrollado mediante una entrevista "
    "estructurada aplicada al personal del área de operaciones de TI de la institución (ver Anexo G). A partir de dicho instrumento, se identificó "
    "que el equipo de soporte técnico gestiona una carga aproximada de 1,400 a 1,500 solicitudes por ciclo académico. Estas incidencias provienen "
    "de manera concurrente de estudiantes de pregrado, posgrado, personal administrativo y docentes de diversas facultades, evidenciando una saturación "
    "de los canales asistenciales vigentes."
)

TEXTO_P188_NUEVO = (
    "Asimismo, los hallazgos de campo revelaron una marcada variabilidad en los tiempos de resolución de las consultas, oscilando desde casos simples "
    "que demandan entre 5 y 10 minutos hasta solicitudes complejas que tardan hasta 72 horas en completarse, según se constató en el diagnóstico "
    "situacional desarrollado por los autores. Esta dispersión temporal responde a factores como la dispersión de la información institucional en múltiples "
    "manuales y reglamentos, la necesidad de coordinación manual entre distintas dependencias (como Registros Académicos y Tesorería) y la recurrencia "
    "de solicitudes formuladas con información incompleta por parte de los usuarios. Tal como sostienen Noguchi et al. (2016), en los servicios tecnológicos "
    "educativos la longitud indeterminada del tiempo de respuesta degrada significativamente la percepción del usuario, pues la celeridad y la consistencia "
    "informativa son los determinantes principales de la satisfacción del servicio."
)

TEXTO_P190_NUEVO = (
    "Adicionalmente, el área de operaciones de TI carece de un canal centralizado de autoservicio disponible las 24 horas del día que permita resolver "
    "autónomamente las dudas técnicas y reglamentarias recurrentes, conforme a las conclusiones derivadas del diagnóstico situacional preliminar. "
    "La atención fragmentada genera que el personal especializado dedique un porcentaje sustancial de sus horas laborales a responder preguntas "
    "repetitivas (como pasos para el restablecimiento de contraseñas del aula virtual, medios de pago autorizados o fechas límite de reserva de matrícula), "
    "en lugar de priorizar incidencias de infraestructura crítica."
)

TEXTO_P228_NUEVO = (
    "En el plano práctico, la investigación resuelve un cuello de botella asistencial constatado en el área de operaciones de TI de la universidad privada "
    "bajo estudio. El diagnóstico situacional desarrollado por los autores evidenció una carga semestral de 1,400 a 1,500 requerimientos de soporte técnico, "
    "con tiempos de atención que se extienden hasta por 72 horas debido a la fragmentación de canales y a la gestión manual de consultas repetitivas "
    "(ver Anexo G; Serrano et al., 2021). La implementación del asistente conversacional automatiza la resolución de incidencias de primer contacto "
    "con disponibilidad continua (24/7), disminuyendo los tiempos de espera a escasos segundos y reduciendo la frustración del usuario en periodos "
    "críticos como matrículas y evaluaciones (Banu, 2023; Noguchi et al., 2016)."
)

# 54 REFERENCIAS APA 7 (SIN Gómez Padilla & Pantaleón Sirlopú, 2024; Y CON las 22 fuentes de Antecedentes)
TODAS_LAS_REFERENCIAS = [
    "Adamopoulou, E., & Moussiades, L. (2020). Chatbots: History, technology, and applications. *Machine Learning with Applications*, 2, Artículo 100006. https://doi.org/10.1016/j.mlwa.2020.100006",
    "Anaya Sánchez, J. D., & Rodríguez Mendoza, M. A. (2026). *Chatbot conversacional basado en inteligencia artificial para optimizar la atención de consultas frecuentes en el Área de Admisión de la Universidad Nacional Pedro Ruiz Gallo* [Tesis de pregrado, Universidad Nacional Pedro Ruiz Gallo]. Repositorio Institucional UNPRG.",
    "Asgari, E., Montaña-Brown, N., Dubois, M., Khalil, S., Balloch, J., Yeung, J. A., Cahan, P., & Mofrad, M. R. (2025). Factuality and hallucination in large language models: A comprehensive survey and taxonomy. *ACM Computing Surveys*, 57(4), 1–39. https://doi.org/10.1145/3702324",
    "Babar, Z., Paul, R., Rahman, M. A., & Barua, T. (2025). A systematic review of human-AI collaboration in IT service management: Challenges, opportunities, and future directions. *Journal of Systems and Information Technology*, 27(1), 45–68. https://doi.org/10.1108/jsit-08-2024-0182",
    "Banu, A. (2023). The impact of technology integration in educational management and administration. *International Journal for Multidisciplinary Research*, 5(6), 1–10. https://doi.org/10.36948/ijfmr.2023.v05i06.10858",
    "Brown, A., Roman, M., & Devereux, B. (2025). A systematic literature review of retrieval-augmented generation: Architectures, evaluation metrics, and open challenges. *Artificial Intelligence Review*, 58(2), Artículo 45. https://doi.org/10.1007/s10462-024-11023-x",
    "Carrizales Mamani, J. R., & Ramírez Alamo, Y. J. (2019). *Arquitectura tecnológica de un chatbot para la gestión de la información en una entidad superior* [Tesis de pregrado, Universidad Peruana de Ciencias Aplicadas]. Repositorio Académico UPC. http://hdl.handle.net/10757/635421",
    "Chavan, A., Mittal, D., & Karypis, G. (2024). Post-training quantization and parameter-efficient fine-tuning for edge LLMs: A comparative benchmark. *arXiv preprint arXiv:2403.09871*. https://doi.org/10.48550/arXiv.2403.09871",
    "Choque Díaz, M. L. (2018). *Chatbot académico utilizando tecnologías cognitivas* [Tesis de pregrado, Universidad Peruana de Ciencias Aplicadas]. Repositorio Académico UPC. https://doi.org/10.19083/tesis/624418",
    "Dahl, M., Magesh, V., Mirzadeh, A., & Henderson, P. (2024). Large language models hallucinate legal facts in normative and regulatory domains. *Proceedings of the 2024 ACM Conference on Fairness, Accountability, and Transparency (FAccT '24)*, 1205–1220. https://doi.org/10.1145/3630106.3658957",
    "De La Cruz De La Cruz, E., & Mere Hernández, F. A. (2023). *Chatbot interactivo con inteligencia artificial para el aprendizaje significativo del curso de Algoritmos en estudiantes de Ingeniería de Sistemas* [Tesis de pregrado, Universidad Nacional San Luis Gonzaga]. Repositorio Institucional UNICA.",
    "Espinosa-Luna, B. H., Castillo-Oliva, J., Montañez-Díaz, B. A., & Mendoza-De los Santos, A. (2023). Implementación de un chatbot basado en modelo de lenguaje de inteligencia artificial para responder preguntas frecuentes de estudiantes universitarios. *Revista Científica de Sistemas e Informática*, 3(2), Artículo e570. https://doi.org/10.51252/rcsi.v3i2.570",
    "Farahani, A., & Johansson, R. (2024). Modular retrieval-augmented generation: A paradigm shift in domain-specific question answering. *Transactions of the Association for Computational Linguistics*, 12, 512–528. https://doi.org/10.1162/tacl_a_00661",
    "Gao, Y., Xiong, Y., Gao, X., Jia, K., Pan, J., Bi, Y., Dai, Y., Sun, J., & Wang, H. (2023). Retrieval-augmented generation for large language models: A survey. *arXiv preprint arXiv:2312.10997*. https://doi.org/10.48550/arXiv.2312.10997",
    "Garibay Ornelas, F. A. (2020). *Diseño e implementación de un asistente virtual (chatbot) para ofrecer atención a los clientes de una aerolínea mexicana por medio de sus canales conversacionales* [Tesis de maestría, INFOTEC Centro de Investigación e Innovación en Tecnologías de la Información y Comunicación]. Repositorio Institucional INFOTEC. http://infotec.repositorioinstitucional.mx/jspui/handle/1027/402",
    "Green Software Foundation. (2024). *Green AI Standards and Measurement Guide: Best practices for decarbonizing machine learning workflows*. Linux Foundation.",
    "Han, K., Xiao, A., Wu, E., Guo, J., Xu, C., & Wang, Y. (2021). Transformer in Transformer. *Advances in Neural Information Processing Systems (NeurIPS 2021)*, 34, 15908–15919.",
    "Hartono, C., Pratama, A. R., & Wibirama, S. (2025). Development and usability evaluation of open-source LLM-based question answering virtual assistant for university academic services. *Journal of King Saud University - Computer and Information Sciences*, 37(1), Artículo 102315. https://doi.org/10.1016/j.jksuci.2025.102315",
    "Hu, E. J., Shen, Y., Wallis, P., Allen-Zhu, Z., Li, Y., Wang, S., Wang, L., & Chen, W. (2021). LoRA: Low-rank adaptation of large language models. *arXiv preprint arXiv:2106.09685*. https://doi.org/10.48550/arXiv.2106.09685",
    "Ibrahim, K. M., & Hamarash, I. I. (2025). Implementing IT service management frameworks in academic institutions: Operational impact and maturity assessment. *Computers and Education: Artificial Intelligence*, 7, Artículo 100234. https://doi.org/10.1016/j.caeai.2024.100234",
    "Kuhail, M. A., Alturki, N., Alramlawi, S., & Alhejori, K. (2023). Interacting with educational chatbots: A systematic review. *Education and Information Technologies*, 28(1), 973–1018. https://doi.org/10.1007/s10639-022-11177-3",
    "Kumar, S., Zhang, L., & Singh, R. (2026). STAIR: Structure-aware information retriever for hierarchical document collections in complex domains. *ACM Transactions on Information Systems*, 44(2), 1–28. https://doi.org/10.1145/3720194",
    "León-Granizo, R. E., & León-Granizo, M. A. (2021). *Asistente virtual conversacional integrado a aplicación móvil para la atención al usuario en procesos de matrícula y titulación en la Facultad de Ciencias Físicas y Matemáticas* [Tesis de pregrado, Universidad de Guayaquil]. Repositorio Institucional Universidad de Guayaquil. http://repositorio.ug.edu.ec/handle/redug/55319",
    "Lewis, P., Perez, E., Piktus, A., Petroni, F., Karpukhin, V., Goyal, N., Küttler, H., Lewis, M., Yih, W., Rocktäschel, T., Riedel, S., & Kiela, D. (2020). Retrieval-augmented generation for knowledge-intensive NLP tasks. *Advances in Neural Information Processing Systems (NeurIPS 2020)*, 33, 9459–9474.",
    "Lopez Huaringa, R. E., & Segura Ramos, E. J. (2023). *Chatbot con inteligencia artificial para la atención de consultas sobre grados académicos y títulos en el Instituto para la Calidad de la Educación de la USMP* [Tesis de pregrado, Universidad de San Martín de Porres]. Repositorio Académico USMP.",
    "Majri, Y. (2026). Hierarchical table-of-contents tree parsing for domain-specific retrieval-augmented generation. *Information Processing & Management*, 63(1), Artículo 103982. https://doi.org/10.1016/j.ipm.2025.103982",
    "Mialon, G., Dessì, R., Lomeli, M., Nalmpantis, C., Pasunuru, R., Raileanu, R., Rozière, B., Schick, T., Andonian, A., Celikyilmaz, A., Grave, E., LeCun, Y., & Scialom, T. (2023). Augmented language models: A survey. *Transactions on Machine Learning Research*, 2023, 1–45.",
    "Musayón Huamán, J. (2023). *Agente conversacional basado en inteligencia artificial en el proceso de atención de los estudiantes de la Universidad Nacional Toribio Rodríguez de Mendoza de Amazonas* [Tesis de pregrado, Universidad Nacional Toribio Rodríguez de Mendoza de Amazonas]. Repositorio Institucional UNTRM.",
    "Neumann, A. T., De-La-Hoz-Valdiris, E., Arango-Pastrana, C. A., & Renz, J. (2025). MoodleBot: An open-source, LLM-driven and RAG-enhanced virtual assistant for university learning management systems. *Computers and Education: Artificial Intelligence*, 8, Artículo 100342. https://doi.org/10.1016/j.caeai.2025.100342",
    "Neupane, S., Basyal, S., & Subedi, N. (2024). BARKPLUG v.2: An end-to-end LLM and RAG conversational system for university student guidance and institutional knowledge access. *IEEE Access*, 12, 45120–45136. https://doi.org/10.1109/ACCESS.2024.3381290",
    "Noguchi, O., Munechika, M., & Kajihara, C. (2016). A study on user satisfaction with an entire operation including indefinite-length response time. *Total Quality Science*, 2(2), 70–79. https://doi.org/10.17929/tqs.2.70",
    "Okonkwo, C. W., & Ade-Ibijola, A. (2021). Chatbots applications in education: A systematic review. *Computers and Education: Artificial Intelligence*, 2, Artículo 100033. https://doi.org/10.1016/j.caeai.2021.100033",
    "Organización de las Naciones Unidas. (2015). *Transformar nuestro mundo: la Agenda 2030 para el Desarrollo Sostenible* (Resolución A/RES/70/1). Asamblea General de las Naciones Unidas.",
    "Organización de las Naciones Unidas. (2023). *Informe de los Objetivos de Desarrollo Sostenible 2023: Edición especial*. Departamento de Asuntos Económicos y Sociales.",
    "Palilingan, V. R., & Batmetan, J. R. (2018). Incident management in academic information system using ITIL framework. *IOP Conference Series: Materials Science and Engineering*, 306, Artículo 012040. https://doi.org/10.1088/1757-899x/306/1/012040",
    "Parrales-Bravo, C. E., Chamba-Eras, L., & García-Peñalvo, F. J. (2024). CSM: Chatbot solution to manage student questions using machine learning in university environments. *Applied Sciences*, 14(3), Artículo 1182. https://doi.org/10.3390/app14031182",
    "Quispe Castro, J. C. (2024). *Chatbot conversacional «Upcito» para optimizar el servicio de atención al egresado en los trámites de grados académicos y títulos profesionales* [Tesis de pregrado, Universidad Peruana de Ciencias e Informática]. Repositorio Institucional UPCI.",
    "Rahmana, R. A. (2025). IT service desk evaluation using ITIL v3 in higher education: A case study of operational workflows. *International Journal of Information Engineering and Electronic Business*, 17(1), 12–25. https://doi.org/10.5815/ijieeb.2025.01.02",
    "Sánchez Mota, S. (2023). *ChatBot para Proyecto Mentor* [Trabajo de fin de grado, Universidad Politécnica de Madrid]. Archivo Digital UPM. https://oa.upm.es/75450/",
    "Santacruz Sánchez, A. J. (2022). *Implementación de un chatbot basado en IA para automatizar la información y comunicación en la Unidad de Titulación de la carrera de Pedagogía de las Ciencias Experimentales Informática de la UCE* [Tesis de pregrado, Universidad Central del Ecuador]. Repositorio Digital UCE. http://www.dspace.uce.edu.ec/handle/25000/28212",
    "Sarthi, P., Abdullah, S., Tuli, A., Khanna, S., Goldie, A., & Manning, C. D. (2024). RAPTOR: Recursive abstractive processing for tree-organized retrieval. *arXiv preprint arXiv:2401.18059*. https://doi.org/10.48550/arXiv.2401.18059",
    "Schwartz, R., Dodge, J., Smith, N. A., & Etzioni, O. (2020). Green AI. *Communications of the ACM*, 63(12), 54–63. https://doi.org/10.1145/3381831",
    "Serrano, J., Faustino, J., Adriano, D., Pereira, R., & da Silva, M. M. (2021). An IT service management literature review: Challenges, benefits, opportunities and implementation practices. *Information*, 12(3), Artículo 111. https://doi.org/10.3390/info12030111",
    "Unión Europea. (2024). Reglamento (UE) 2024/1689 del Parlamento Europeo y del Consejo, de 13 de junio de 2024, por el que se establecen normas armonizadas en materia de inteligencia artificial (Reglamento de Inteligencia Artificial). *Diario Oficial de la Unión Europea*, L 2024/1689. https://data.europa.eu/eli/reg/2024/1689/oj",
    "Vallejos Saavedra, T. (2023). *Influencia del uso de un chatbot en el servicio de atención al cliente a través de redes sociales en la empresa deportiva Master GOL* [Tesis de pregrado, Universidad César Vallejo]. Repositorio Institucional UCV.",
    "Vaswani, A., Shazeer, N., Parmar, N., Uszkoreit, J., Jones, L., Gomez, A. N., Kaiser, Ł., & Polosukhin, I. (2017). Attention is all you need. *Advances in Neural Information Processing Systems (NeurIPS 2017)*, 30, 5998–6008.",
    "Veliz Maza, J. E., & Velásquez Fernández, A. A. (2024). *Asistente virtual conversacional mediante un chatbot interactivo integrado a WhatsApp para la atención de consultas sobre procesos de gestión académica en la Universidad Nacional Pedro Ruiz Gallo* [Tesis de pregrado, Universidad Nacional Pedro Ruiz Gallo]. Repositorio Institucional UNPRG.",
    "Voita, E., Talbot, D., Moiseev, F., Sennrich, R., & Titov, I. (2019). Analyzing multi-head self-attention: Specialized heads do the heavy lifting, the rest can be pruned. *Proceedings of the 57th Annual Meeting of the Association for Computational Linguistics*, 5797–5808. https://doi.org/10.18653/v1/p19-1580",
    "Wang, X., Li, Q., & Jia, W. (2025). Cognitive edge computing: A comprehensive survey on optimizing large models and AI agents for pervasive deployment. *TechRxiv / Authorea Preprint*. https://doi.org/10.22541/au.176348756.61222219/v1",
    "Wang, X., Lin, X., & Shao, B. (2022). How does artificial intelligence chatbot drive business agility? Evidence from the retail industry. *Technological Forecasting and Social Change*, 185, Artículo 122044. https://doi.org/10.1016/j.techfore.2022.122044",
    "Winkler, R., Hobert, S., Salovaara, A., Söllner, M., & Leimeister, J. M. (2020). Sara, the lecturer: Improving learning in online education with a scaffolding-based conversational agent. *Proceedings of the 2020 CHI Conference on Human Factors in Computing Systems*, 1–14. https://doi.org/10.1145/3313831.3376781",
    "Zhao, P., Zhang, H., Yu, Q., Wang, Z., Geng, Y., Fu, F., Yang, L. Q., Zhang, W., Jiang, J., & Cui, B. (2024). Retrieval-augmented generation for AI-generated content: A survey. *arXiv preprint arXiv:2402.19473*. https://doi.org/10.48550/arXiv.2402.19473",
    "Zheng, L., Chiang, W.-L., Sheng, Y., Zhuang, S., Wu, Z., Zhuang, Y., Lin, Z., Li, Z., Li, D., Xing, E. P., Zhang, H., Gonzalez, J. E., & Stoica, I. (2023). Judging LLM-as-a-judge with MT-Bench and Chatbot Arena. *Advances in Neural Information Processing Systems (NeurIPS 2023)*, 36, 46595–46623. https://doi.org/10.48550/arXiv.2306.05685",
    "Zhou, Z., Chen, X., Li, E., Zeng, L., Luo, K., & Zhang, J. (2019). Edge intelligence: Paving the last mile of artificial intelligence with edge computing. *Proceedings of the IEEE*, 107(8), 1738–1762. https://doi.org/10.1109/jproc.2019.2918951"
]

def sort_key(s: str) -> str:
    return unicodedata.normalize("NFKD", s.lower()).encode("ASCII", "ignore").decode("utf-8")

REFERENCIAS_ORDENADAS = sorted(TODAS_LAS_REFERENCIAS, key=sort_key)


def update_markdown(md_file: Path):
    print(f"\n[ACTUALIZANDO MARKDOWN] {md_file.name}...")
    with open(md_file, "r", encoding="utf-8") as f:
        content = f.read()

    # 1. Resumen y Abstract
    content = re.sub(
        r"(# RESUMEN\s*\n\n)(.*?)(?=\n\n\*\*\*Palabras claves:\*\*\*)",
        rf"\g<1>{NUEVO_RESUMEN}",
        content,
        flags=re.DOTALL
    )
    content = re.sub(
        r"(# ABSTRACT\s*\n\n)(.*?)(?=\n\n\*\*\*Keywords:\*\*\*)",
        rf"\g<1>{NUEVO_ABSTRACT}",
        content,
        flags=re.DOTALL
    )

    # 2. Párrafos en 1.1 y 1.4 (Autocitación y Anexos)
    content = re.sub(
        r"Esta problemática fue constatada empíricamente a través del diagnóstico situacional preliminar desarrollado mediante una entrevista estructurada aplicada al personal del área de operaciones de TI de la institución \(Gómez & Pantaleón, 2024; Anexo 3\)\. A partir de dicho instrumento, se identificó que el equipo de soporte técnico gestiona una carga aproximada de 1,400 a 1,500 solicitudes por ciclo académico\. Estas incidencias provienen de manera concurrente de estudiantes de pregrado, posgrado, personal administrativo y docentes de diversas facultades, evidenciando una saturación de los canales asistenciales vigentes\.",
        TEXTO_P186_NUEVO,
        content
    )
    content = re.sub(
        r"Asimismo, los hallazgos de campo revelaron una marcada variabilidad en los tiempos de resolución de las consultas, oscilando desde casos simples que demandan entre 5 y 10 minutos hasta solicitudes complejas que tardan hasta 72 horas en completarse \(Gómez & Pantaleón, 2024\)\.",
        TEXTO_P188_NUEVO,
        content
    )
    content = re.sub(
        r"Adicionalmente, el área de operaciones de TI carece de un canal centralizado de autoservicio disponible las 24 horas del día que permita resolver autónomamente las dudas técnicas y reglamentarias recurrentes \(Gómez & Pantaleón, 2024\)\.",
        TEXTO_P190_NUEVO,
        content
    )
    content = re.sub(
        r"En el plano práctico, la investigación resuelve un cuello de botella asistencial constatado en el área de operaciones de TI de la universidad privada bajo estudio\. El diagnóstico situacional evidenció una carga semestral de 1,400 a 1,500 requerimientos de soporte técnico, con tiempos de atención que se extienden hasta por 72 horas debido a la fragmentación de canales y a la gestión manual de consultas repetitivas \(Gómez & Pantaleón, 2024; Anexo 3; Serrano et al\., 2021\)\.",
        TEXTO_P228_NUEVO,
        content
    )

    # 3. Justificación ambiental en 1.4
    content = re.sub(
        r"(### Justificación ambiental y computacional: Principios de Green AI\s*\n)(.*?)(?=\n---\s*\n\n## 1\.5|\n## 1\.5)",
        rf"\g<1>{NUEVA_JUSTIFICACION_AMBIENTAL}\n",
        content,
        flags=re.DOTALL
    )

    # 4. Bases teóricas de Hardware en 2.2.3
    content = re.sub(
        r"(### 2\.2\.3\. Bases teóricas de Hardware y Entorno de Inferencia\s*\n\n)(.*?)(?=\n\n#### 2\.2\.3\.1)",
        rf"\g<1>{NUEVAS_BASES_HARDWARE_223}",
        content,
        flags=re.DOTALL
    )

    # 5. Partición de Antecedentes (2.1.1 y 2.1.2)
    # Extraer el bloque de 2.1
    m_ant = re.search(r"(## 2\.1\. Antecedentes de la investigación\s*\n\n)(.*?)(?=\n\n## 2\.2\. Bases teóricas)", content, re.DOTALL)
    if m_ant:
        ant_text = m_ant.group(2)
        paras = [p.strip() for p in ant_text.split("\n\n") if p.strip() and not p.strip().startswith("#")]
        
        # Separar nacionales e internacionales
        nacionales = []
        internacionales = []
        for p in paras:
            if any(p.startswith(n) for n in [
                "Anaya y Rodríguez", "Veliz y Velásquez", "Carrizales y Ramirez", "Choque (2018)",
                "Musayón (2023)", "Lopez y Segura", "Quispe (2024)", "De La Cruz y Mere", "Vallejos (2023)"
            ]):
                nacionales.append(p)
            else:
                internacionales.append(p)

        print(f"  Antecedentes clasificados: {len(nacionales)} Nacionales, {len(internacionales)} Internacionales")
        nuevo_ant_bloque = (
            "### 2.1.1. Antecedentes Nacionales\n\n" +
            "\n\n".join(nacionales) +
            "\n\n### 2.1.2. Antecedentes Internacionales\n\n" +
            "\n\n".join(internacionales)
        )
        content = content[:m_ant.start(2)] + nuevo_ant_bloque + content[m_ant.end(2):]

    # Actualizar Tabla de Contenido en Markdown
    if "| 2.1. Antecedentes de la investigación |" in content and "| 2.1.1. Antecedentes Nacionales |" not in content:
        content = content.replace(
            "| 2.1. Antecedentes de la investigación | 4 |\n| 2.2. Bases teóricas |",
            "| 2.1. Antecedentes de la investigación | 4 |\n| 2.1.1. Antecedentes Nacionales | 4 |\n| 2.1.2. Antecedentes Internacionales | 7 |\n| 2.2. Bases teóricas |"
        )

    # 6. Reemplazo de Referencias (Capítulo 8)
    ref_pattern = r"(# 8\. REFERENCIAS\s*\n\n)(.*?)(?=\n---\s*\n\n# 9\. ANEXOS)"
    new_refs_block = "\n\n".join(REFERENCIAS_ORDENADAS) + "\n\n"
    content = re.sub(ref_pattern, rf"\g<1>{new_refs_block}", content, flags=re.DOTALL)

    with open(md_file, "w", encoding="utf-8") as f:
        f.write(content)
    print("  Markdown actualizado correctamente.")


def update_docx(docx_file: Path):
    print(f"\n[ACTUALIZANDO DOCX] {docx_file.name}...")
    doc = docx.Document(str(docx_file))

    # 1. Actualizar RESUMEN y ABSTRACT
    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        if t == "RESUMEN":
            target_p = doc.paragraphs[i + 1]
            target_p.text = ""
            target_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            target_p.paragraph_format.line_spacing = 1.5
            target_p.paragraph_format.space_after = Pt(6)
            for idx, part in enumerate(NUEVO_RESUMEN.split("*")):
                if part:
                    r = target_p.add_run(part)
                    r.font.name = "Times New Roman"
                    r.font.size = Pt(12)
                    r.font.color.rgb = RGBColor(0, 0, 0)
                    if idx % 2 == 1:
                        r.italic = True
        elif t == "ABSTRACT":
            target_p = doc.paragraphs[i + 1]
            target_p.text = ""
            target_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            target_p.paragraph_format.line_spacing = 1.5
            target_p.paragraph_format.space_after = Pt(6)
            for idx, part in enumerate(NUEVO_ABSTRACT.split("*")):
                if part:
                    r = target_p.add_run(part)
                    r.font.name = "Times New Roman"
                    r.font.size = Pt(12)
                    r.font.color.rgb = RGBColor(0, 0, 0)
                    if idx % 2 == 1:
                        r.italic = True

    # 2. Párrafos en 1.1 y 1.4 (Autocitación y Anexos)
    for p in doc.paragraphs:
        t = p.text.strip()
        if "Esta problemática fue constatada empíricamente a través del diagnóstico" in t and "Gómez & Pantaleón" in t:
            p.text = ""
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing = 1.5
            p.paragraph_format.space_after = Pt(6)
            r = p.add_run(TEXTO_P186_NUEVO)
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
            r.font.color.rgb = RGBColor(0, 0, 0)
        elif "Asimismo, los hallazgos de campo revelaron una marcada variabilidad" in t and "Gómez & Pantaleón" in t:
            p.text = ""
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing = 1.5
            p.paragraph_format.space_after = Pt(6)
            r = p.add_run(TEXTO_P188_NUEVO)
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
            r.font.color.rgb = RGBColor(0, 0, 0)
        elif "Adicionalmente, el área de operaciones de TI carece de un canal centralizado de autoservicio" in t and "Gómez & Pantaleón" in t:
            p.text = ""
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing = 1.5
            p.paragraph_format.space_after = Pt(6)
            r = p.add_run(TEXTO_P190_NUEVO)
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
            r.font.color.rgb = RGBColor(0, 0, 0)
        elif "En el plano práctico, la investigación resuelve un cuello de botella asistencial" in t and "Gómez & Pantaleón" in t:
            p.text = ""
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing = 1.5
            p.paragraph_format.space_after = Pt(6)
            r = p.add_run(TEXTO_P228_NUEVO)
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
            r.font.color.rgb = RGBColor(0, 0, 0)
        elif "De manera complementaria, la investigación incorpora el paradigma de Green AI" in t:
            p.text = ""
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing = 1.5
            p.paragraph_format.space_after = Pt(6)
            clean_text = NUEVA_JUSTIFICACION_AMBIENTAL.replace("**", "")
            for idx, part in enumerate(clean_text.split("*")):
                if part:
                    r = p.add_run(part)
                    r.font.name = "Times New Roman"
                    r.font.size = Pt(12)
                    r.font.color.rgb = RGBColor(0, 0, 0)
                    if idx % 2 == 1:
                        r.italic = True
        elif "La proliferación de modelos de inteligencia artificial y su creciente demanda de recursos" in t and "se procesen de manera autónoma sin salir de la infraestructura física" in t:
            p.text = ""
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing = 1.5
            p.paragraph_format.space_after = Pt(6)
            clean_text = NUEVAS_BASES_HARDWARE_223.replace("**", "")
            for idx, part in enumerate(clean_text.split("*")):
                if part:
                    r = p.add_run(part)
                    r.font.name = "Times New Roman"
                    r.font.size = Pt(12)
                    r.font.color.rgb = RGBColor(0, 0, 0)
                    if idx % 2 == 1:
                        r.italic = True

    # 3. Partición de Antecedentes en 2.1.1 y 2.1.2 en Word
    idx_21 = None
    for i, p in enumerate(doc.paragraphs):
        if p.text.strip() == "2.1. Antecedentes de la investigación":
            idx_21 = i
            break

    if idx_21 is not None:
        idx_22 = None
        for i in range(idx_21 + 1, len(doc.paragraphs)):
            if doc.paragraphs[i].text.strip() == "2.2. Bases teóricas":
                idx_22 = i
                break

        if idx_22 is not None:
            ant_paragraphs = [doc.paragraphs[k] for k in range(idx_21 + 1, idx_22)]
            
            nacionales_paras = []
            internacionales_paras = []
            for p in ant_paragraphs:
                pt = p.text.strip()
                if any(pt.startswith(n) for n in [
                    "Anaya y Rodríguez", "Veliz y Velásquez", "Carrizales y Ramirez", "Choque (2018)",
                    "Musayón (2023)", "Lopez y Segura", "Quispe (2024)", "De La Cruz y Mere", "Vallejos (2023)"
                ]):
                    nacionales_paras.append(pt)
                else:
                    internacionales_paras.append(pt)

            print(f"  Antecedentes en Word: {len(nacionales_paras)} Nacionales, {len(internacionales_paras)} Internacionales")

            for p in ant_paragraphs:
                p._p.getparent().remove(p._p)

            curr = doc.paragraphs[idx_21]

            # 2.1.1 Nacionales Heading
            h3_nac = doc.add_paragraph("2.1.1. Antecedentes Nacionales", style="Heading 3")
            curr._p.addnext(h3_nac._p)
            curr = h3_nac

            for p_text in nacionales_paras:
                new_p = doc.add_paragraph()
                new_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                new_p.paragraph_format.line_spacing = 1.5
                new_p.paragraph_format.space_after = Pt(6)
                for idx, part in enumerate(p_text.split("*")):
                    if part:
                        r = new_p.add_run(part)
                        r.font.name = "Times New Roman"
                        r.font.size = Pt(12)
                        r.font.color.rgb = RGBColor(0, 0, 0)
                        if idx % 2 == 1:
                            r.italic = True
                curr._p.addnext(new_p._p)
                curr = new_p

            # 2.1.2 Internacionales Heading
            h3_int = doc.add_paragraph("2.1.2. Antecedentes Internacionales", style="Heading 3")
            curr._p.addnext(h3_int._p)
            curr = h3_int

            for p_text in internacionales_paras:
                new_p = doc.add_paragraph()
                new_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                new_p.paragraph_format.line_spacing = 1.5
                new_p.paragraph_format.space_after = Pt(6)
                for idx, part in enumerate(p_text.split("*")):
                    if part:
                        r = new_p.add_run(part)
                        r.font.name = "Times New Roman"
                        r.font.size = Pt(12)
                        r.font.color.rgb = RGBColor(0, 0, 0)
                        if idx % 2 == 1:
                            r.italic = True
                curr._p.addnext(new_p._p)
                curr = new_p

    # 4. Actualizar Sección 8 (Referencias) con 54 referencias y Sangría Francesa
    p_ref_heading = None
    ref_paras = []
    in_ref = False
    for p in doc.paragraphs:
        t = p.text.strip()
        if t == "8. REFERENCIAS":
            p_ref_heading = p
            in_ref = True
            continue
        if in_ref:
            if t.startswith("9. ANEXOS"):
                break
            if t:
                ref_paras.append(p)

    print(f"  Eliminando {len(ref_paras)} párrafos anteriores de referencias en Word...")
    for p in ref_paras:
        p._p.getparent().remove(p._p)

    print(f"  Inyectando {len(REFERENCIAS_ORDENADAS)} referencias APA 7ma edición completas...")
    curr_ref = p_ref_heading
    for ref_text in REFERENCIAS_ORDENADAS:
        new_p = doc.add_paragraph()
        new_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        new_p.paragraph_format.line_spacing = 1.5
        new_p.paragraph_format.space_after = Pt(6)
        new_p.paragraph_format.left_indent = Cm(1.27)
        new_p.paragraph_format.first_line_indent = Cm(-1.27)

        parts = ref_text.split("*")
        for p_idx, part in enumerate(parts):
            if not part:
                continue
            r = new_p.add_run(part)
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
            r.font.color.rgb = RGBColor(0, 0, 0)
            if p_idx % 2 == 1:
                r.italic = True

        curr_ref._p.addnext(new_p._p)
        curr_ref = new_p

    dual_save(doc, docx_file.name)
    print("  Documento Word actualizado y guardado exitosamente.")


def main():
    print("=== INICIANDO APLICACIÓN DE CORRECCIONES DE AUDITORÍA Y BENCHMARK ===")
    
    if DOCX_PATH.exists():
        shutil.copy2(DOCX_PATH, BACKUP_PATH)
        print(f"  Backup creado: {BACKUP_PATH.name}")

    update_docx(DOCX_PATH)
    update_markdown(MD_PATH)

    print("\n=== FINALIZADO CON ÉXITO ===")


if __name__ == "__main__":
    main()
