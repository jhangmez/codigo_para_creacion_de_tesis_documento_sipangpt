# UNIVERSIDAD NACIONAL PEDRO RUIZ GALLO
## FACULTAD DE INGENIERÍA CIVIL, DE SISTEMAS Y DE ARQUITECTURA
### ESCUELA PROFESIONAL DE INGENIERÍA DE SISTEMAS

---

# "Chatbot basado en Transformers como asistente de soporte en operaciones de TI en una universidad privada en la región Lambayeque"

**TESIS PARA OPTAR EL TÍTULO PROFESIONAL DE INGENIERO DE SISTEMAS**

**Autores:**  
Bach. Jhan Carlos Gómez Padilla  
Bach. Anthony Guillermo Pantaleón Sirlopú  

**Asesor:**  
Dr. Ing. Juan Elías Villegas Cubas  

**Lambayeque – Perú**  
**2026**

---

# APROBACIÓN DEL JURADO

---

# DEDICATORIA

---

# AGRADECIMIENTOS

---

# RESUMEN

A partir del diagnóstico preliminar de operaciones de tecnologías de la información que reporta una demanda asistencial estimada de 1400 a 1500 solicitudes por ciclo académico con demoras de resolución de hasta 72 horas en una universidad privada en la región Lambayeque (en adelante, la institución bajo estudio), la presente investigación tuvo como objetivo desarrollar un chatbot basado en arquitecturas Transformer para optimizar el soporte a las operaciones tecnológicas institucionales. La metodología correspondió a una investigación aplicada con enfoque mixto y diseño cuasi-experimental con post-prueba. La muestra documental comprendió trece manuales de usuario y reglamentos oficiales vigentes, seleccionados intencionalmente para el soporte de TI a partir del acervo normativo público institucional y organizados en cinco módulos. A partir de este acervo se sintetizó un corpus balanceado de 400 conversaciones en formato ShareGPT (70% monoturno y 30% multiturno), aplicándose ajuste fino mediante adaptación de bajo rango (LoRA) sobre el modelo razonador Gemma-4-E2B-it cuantizado a GGUF e implementándose paralelamente la arquitectura de generación aumentada por recuperación jerárquica Sipán-STAIR con indexación basada en árbol de contenidos sobre PostgreSQL. La evaluación técnica comparativa sobre un banco de pruebas ciego de 50 casos mediante la metodología de evaluación guiada por referencia (Reference-Guided LLM-as-a-Judge) evidenció que la arquitectura Sipán-STAIR alcanzó un 99,00% de exactitud global fáctica (49 respuestas correctas y una parcial) frente al 5,00% obtenido por el modelo con ajuste fino (con 92,0% de alucinaciones), eliminando en su totalidad las respuestas erróneas en el sistema de recuperación (0,0% de alucinaciones). Asimismo, la arquitectura Sipán-STAIR registró una latencia media de 45,00 segundos por consulta debido al análisis profundo con razonamiento integrado (*thinking process*) y el reranking semántico multietapa frente a 13,64 segundos de la inferencia del modelo adaptado, garantizando una total fiabilidad fáctica institucional sin riesgos de desinformación. La evaluación de usabilidad y satisfacción con una muestra de [Z] usuarios finales reportó una puntuación media de [X] puntos en la escala SUS y una satisfacción del [Y]%. Se concluye que la recuperación jerárquica sobre Transformers constituye una solución técnicamente viable y superior para garantizar rigor fáctico en el soporte tecnológico universitario.

***Palabras claves:*** *Chatbot, Arquitectura Transformers, Operaciones de TI, Fine-Tuning LoRA, Retrieval-Augmented Generation, Sipán-STAIR, LLM-as-a-Judge.*

---

# ABSTRACT

Based on the preliminary information technology operations diagnosis reporting an estimated service demand of 1,400 to 1,500 support requests per academic semester with resolution delays of up to 72 hours at a private university in the Lambayeque region (hereinafter, the university under study), this research aimed to develop an artificial intelligence chatbot based on Transformer architectures to optimize institutional technological operations support. The methodological design corresponded to applied research with a mixed approach and quasi-experimental post-test design. The documentary sample comprised thirteen active official user manuals and university regulations, purposively selected for IT support from the institution's public regulatory corpus and organized into five modules. From this institutional corpus, a balanced dataset of 400 conversations was synthesized in ShareGPT format (70% single-turn and 30% multi-turn), applying fine-tuning via Low-Rank Adaptation (LoRA) on the quantized Gemma-4-E2B-it reasoning model in GGUF format, and concurrently implementing the Sipán-STAIR hierarchical retrieval-augmented generation architecture with table-of-contents tree indexing on PostgreSQL. Technical comparative evaluation across an independent 50-case benchmark using the Reference-Guided LLM-as-a-Judge methodology revealed that the Sipán-STAIR architecture achieved 99.00% overall factual accuracy (49 correct answers and one partial) compared to 5.00% attained by the fine-tuned model (which suffered from 92.0% hallucinations), completely eliminating erroneous outputs in the retrieval system (0.0% hallucination rate). Furthermore, the Sipán-STAIR architecture recorded an average query latency of 45.00 seconds due to integrated thinking-process reasoning and multi-stage semantic reranking versus 13.64 seconds for remote inference with the adapted model, ensuring absolute institutional factual correctness and eliminating procedural disinformation risks. Usability and satisfaction assessment conducted with a sample of [Z] end users reported an average score of [X] points on the System Usability Scale (SUS) and a user satisfaction level of [Y]%. It is concluded that structure-aware hierarchical retrieval over Transformers constitutes a technically viable, robust, and superior solution for ensuring factual correctness and operational efficiency in higher education technological support.

***Keywords:*** *Chatbot, Transformer Architecture, IT Operations, LoRA Fine-Tuning, Retrieval-Augmented Generation, Sipán-STAIR, LLM-as-a-Judge.*

---

# Tabla de contenido

| Contenido | Pág. |
| :--- | :---: |
| **RESUMEN** | i |
| **ABSTRACT** | ii |
| **Tabla de contenido** | iii |
| **Índice de figuras** | vi |
| **Índice de tablas** | ix |
| **1. INTRODUCCIÓN** | 1 |
| 1.1. Síntesis de la situación problemática | 1 |
| 1.2. Formulación del problema de investigación | 2 |
| 1.3. Hipótesis de la investigación | 2 |
| 1.3.1. Hipótesis general | 2 |
| 1.3.2. Hipótesis específicas | 2 |
| 1.4. Objetivos | 2 |
| 1.4.1. Objetivo General | 2 |
| 1.4.2. Objetivos específicos | 2 |
| 1.5. Justificación de la investigación | 2 |
| 1.6. Estructura del informe | 3 |
| **2. DISEÑO TEÓRICO** | 4 |
| 2.1. Antecedentes de la investigación | 4 |
| 2.1.1. Antecedentes Nacionales | 4 |
| 2.1.2. Antecedentes Internacionales | 7 |
| 2.2. Bases teóricas | 12 |
| 2.2.1. Bases teóricas de Operaciones de TI en Educación Superior | 12 |
| 2.2.1.1. Gestión de servicios e incidencias de TI (ITSM / Help Desk) | 12 |
| 2.2.1.2. Problemática de atención y demanda asistencial en la institución evaluada | 13 |
| 2.2.1.3. Canales digitales de autoservicio estudiantil | 14 |
| 2.2.1.4. Calidad del servicio de soporte y tiempos de respuesta | 15 |
| 2.2.2. Bases teóricas de Inteligencia Artificial y Procesamiento de Lenguaje Natural | 17 |
| 2.2.2.1. Inteligencia Artificial y Machine Learning | 17 |
| 2.2.2.2. Métricas de Evaluación de Modelos de Lenguaje | 18 |
| a. Matriz de confusión y Exactitud Fáctica (C / P / I) | 18 |
| b. Métricas de Generación y Tasa de Alucinación | 19 |
| c. Métricas de Recuperación de Información (Recall@K y Precisión) | 20 |
| 2.2.2.3. Arquitectura Transformer y Mecanismo de Autoatención | 21 |
| 2.2.2.4. Modelos de Lenguaje de Gran Escala (LLMs) y Modo de Razonamiento | 22 |
| 2.2.2.5. Ajuste Fino Eficiente (PEFT) mediante LoRA y Cuantización GGUF | 24 |
| 2.2.2.6. Generación Aumentada por Recuperación (RAG) | 25 |
| 2.2.2.7. Arquitectura STAIR (Structure-Aware Information Retriever) | 26 |
| 2.2.2.8. Metodología Reference-Guided LLM-as-a-Judge | 27 |
| 2.2.3. Bases teóricas de Hardware y Entorno de Inferencia | 28 |
| 2.2.3.1. Unidad de cómputo local: Apple Silicon M4 y Memoria Unificada | 28 |
| 2.2.3.2. Motor de inferencia local: Ollama y Llama.cpp | 29 |
| 2.2.3.3. Plataforma de Fine-Tuning: Unsloth | 30 |
| 2.2.4. Bases teóricas de desarrollo de software | 31 |
| 2.2.4.1. Arquitectura de Software y Clean Architecture | 31 |
| 2.2.4.2. API REST y Protocolo SSE (Server-Sent Events) | 32 |
| 2.2.4.3. Control de Acceso Basado en Roles (RBAC) | 32 |
| 2.2.4.4. Next.js y React | 33 |
| 2.2.4.5. PostgreSQL y Extensión pgvector | 33 |
| 2.2.4.6. Prisma ORM | 34 |
| 2.2.4.7. Contenerización con Docker, CI/CD (GitHub Actions / GHCR) y Redes de Borde (Cloudflare) | 34 |
| 2.2.4.8. Marcos metodológicos de proceso y gestión ágil (CRISP-DM / CRISP-ML(Q) y Kanban) | 35 |
| 2.3. Operacionalización de variables | 35 |
| 2.3.1. Definición conceptual | 35 |
| 2.3.2. Definición operativa | 35 |
| Tabla 1: Operacionalización de variables del proyecto | 36 |
| **3. DISEÑO METODOLÓGICO** | 37 |
| 3.1. Tipo de investigación | 37 |
| 3.2. Metodología empleada: CRISP-DM adaptada a IA Conversacional | 37 |
| 3.3. Flujo de Trabajo del Sistema | 38 |
| 3.4. Metodología de Trabajo (Kanban) | 41 |
| 3.4.1. Principios de Kanban aplicados al proyecto | 41 |
| 3.4.2. Estructura del tablero Kanban | 42 |
| 3.5. Población y muestra | 42 |
| 3.5.1. Población | 42 |
| 3.5.2. Muestra | 42 |
| a. Muestra documental institucional (Los 13 documentos de operaciones de TI) | 42 |
| b. Muestra del dataset sintético (400 conversaciones ShareGPT) | 42 |
| c. Muestra del banco de pruebas (50 casos Ground Truth independientes) | 42 |
| d. Muestra de usuarios para la validación humana | 43 |
| 3.6. Técnicas, instrumentos, equipos y materiales | 43 |
| 3.6.1. Técnicas | 43 |
| 3.6.2. Instrumentos | 44 |
| 3.6.3. Equipos | 44 |
| 3.6.4. Materiales | 44 |
| 3.6.5. Aspectos éticos de la investigación | 44 |
| **4. RESULTADOS** | 46 |
| 4.1. Construcción del dataset de soporte en operaciones de TI | 46 |
| 4.1.1. Proceso de ingesta y transcripción técnica de los 13 manuales oficiales | 46 |
| 4.1.2. Segmentación semántica atómica y matriz de cuotas (400 diálogos) | 48 |
| 4.1.3. Distribución del dataset por subconjunto (Train 350 / Test 50) | 51 |
| 4.2. Entrenamiento y comparación de modelos Transformers | 54 |
| 4.2.1. Condiciones de entrenamiento en Apple Silicon M4 con Unsloth | 54 |
| 4.2.2. Selección del modelo base: Gemma-4-E2B-it (Reasoning LLM) | 55 |
| 4.2.3. Entrenamiento del modelo con LoRA y evolución de curvas de pérdida | 56 |
| 4.2.4. Estabilidad del gradiente y convergencia asintótica | 65 |
| 4.2.5. Exportación, cuantización GGUF Q4_K_M y despliegue local | 70 |
| 4.3. Diseño, construcción e implementación de la arquitectura Sipán-STAIR | 80 |
| 4.3.1. Extracción y persistencia del árbol ToC canónico (Document.tocTree) | 80 |
| 4.3.2. Poda de árbol en memoria (routeQueryToToCBranches) | 85 |
| 4.3.3. Segmentación estructural por artículos con inyección de breadcrumbs | 90 |
| 4.3.4. Indexación vectorial en PostgreSQL con pgvector y gemini-embedding-2 | 95 |
| 4.4. Desarrollo de la plataforma web conversacional (SipánGPT) | 115 |
| 4.4.1. Selección y justificación del stack tecnológico (Next.js 16 + Vercel AI SDK) | 115 |
| 4.4.2. Arquitectura general del sistema SipánGPT | 116 |
| 4.4.3. Desarrollo del sistema web y API REST con streaming SSE | 119 |
| 4.4.4. Funcionamiento del sistema en tiempo real y capturas de la plataforma | 127 |
| 4.5. Validación y evaluación comparativa del sistema | 130 |
| 4.5.1. Protocolo experimental con Reference-Guided LLM-as-a-Judge | 130 |
| 4.5.2. Resultados comparativos: Gemma-4 Fine-Tuned vs. Sipán-STAIR RAG | 131 |
| 4.5.3. Validación experimental de apoyo mediante decisiones tipadas (Jev) | 134 |
| 4.5.4. Validación de usabilidad y satisfacción con usuarios finales (Escala SUS) | 136 |
| 4.5.5. Contrastación de las hipótesis de investigación | 138 |
| **5. DISCUSIÓN DE RESULTADOS** | 140 |
| **6. CONCLUSIONES** | 143 |
| **7. RECOMENDACIONES** | 145 |
| **8. REFERENCIAS** | 146 |
| **9. ANEXOS** | 153 |
| Anexo A. Repositorios de código fuente del proyecto en GitHub | 153 |
| A.1. Módulo de Ingesta y Transcripción Técnica Multimodal | 153 |
| A.2. Fábrica de Datos Sintéticos ShareGPT para Fine-Tuning | 153 |
| A.3. Plataforma Web SipánGPT (Next.js + RAG Sipán-STAIR) | 153 |
| A.4. Suite de Evaluación Automatizada y Benchmark Científico | 153 |
| Anexo B. Plataforma Web SipánGPT en Producción (Acceso y URLs) | 154 |
| Anexo C. Diccionario de Base de Datos y Esquemas Prisma / PostgreSQL | 155 |
| Anexo D. Manual de Usuario y Guía de Operación de SipánGPT | 156 |
| Anexo E. Dataset Consolidado de 400 Diálogos en Hugging Face Hub | 157 |
| Anexo F. Registro Completo de Inferencia y Calificación del Benchmark (50 Casos) | 158 |
| Anexo G. Instrumento de Evaluación de Usabilidad (Cuestionario SUS) | 159 |
| Anexo H. Guía de entrevista diagnóstica aplicada al personal de operaciones de TI | 160 |

---

# Índice de figuras

---

# Índice de tablas

| Tabla | Pág. |
| :--- | :---: |
| Tabla 1: Operacionalización de variables del proyecto | 51 |

---

# 1. INTRODUCCIÓN

## 1.1. Síntesis de la situación problemática

En el contexto global contemporáneo, la acelerada transformación digital ha redefinido la operatividad y la gestión de servicios en las instituciones de educación superior. De acuerdo con Banu (2023), la integración estratégica de las tecnologías de la información (TI) en la administración educativa resulta un factor determinante para garantizar la continuidad académica, optimizar la comunicación interdepartamental y simplificar procesos operativos complejos. No obstante, a medida que las universidades incorporan un número creciente de plataformas tecnológicas (como campus virtuales, pasarelas de pagos en línea, módulos de matrícula y repositorios de bibliotecas digitales), la demanda asistencial dirigida a los equipos de soporte técnico experimenta un incremento exponencial (Serrano et al., 2021). Diversas investigaciones evidencian que los métodos tradicionales de atención basados exclusivamente en ventanillas presenciales, bandejas de correo electrónico o sistemas estáticos de tickets resultan insuficientes para absorber la volumetría de solicitudes generada por miles de usuarios simultáneos, generando sobrecarga administrativa y demoras sustanciales (Okonkwo & Ade-Ibijola, 2021).

En el ámbito regional, la universidad privada bajo estudio, ubicada en la región Lambayeque, dispone de múltiples plataformas informáticas descentralizadas para la gestión académica y administrativa (entre las que destacan el campus virtual institucional, el sistema de matrícula en línea, el portal de pagos y el catálogo digital de biblioteca). No obstante, la coexistencia de estos diversos aplicativos independientes, sumada a la concurrencia masiva de usuarios en hitos críticos del calendario académico (como los periodos de matrícula, vencimientos de pensiones y evaluaciones finales), genera una concentración sustancial de requerimientos de soporte dirigidos al área técnica.

Esta problemática fue constatada empíricamente a través del diagnóstico situacional preliminar desarrollado mediante una entrevista estructurada aplicada al personal del área de operaciones de TI de la institución (ver Anexo H). A partir de dicho instrumento, se identificó que el equipo de soporte técnico gestiona una carga aproximada de 1400 a 1500 solicitudes por ciclo académico. Estas incidencias provienen de manera concurrente de estudiantes de pregrado, posgrado, personal administrativo y docentes de diversas facultades, evidenciando una saturación de los canales asistenciales vigentes.

Asimismo, los hallazgos de campo revelaron una marcada variabilidad en los tiempos de resolución de las consultas, oscilando desde casos simples que demandan entre 5 y 10 minutos hasta solicitudes complejas que tardan hasta 72 horas en completarse, según se constató en el diagnóstico situacional desarrollado por los autores. Esta dispersión temporal responde a factores como la dispersión de la información institucional en múltiples manuales y reglamentos, la necesidad de coordinación manual entre distintas dependencias (como Registros Académicos y Tesorería) y la recurrencia de solicitudes formuladas con información incompleta por parte de los usuarios. Tal como demuestran empíricamente Promsiri et al. (2025) en el análisis de servicios de atención mediante chatbots, la prontitud de respuesta y la entrega oportuna de información precisa constituyen los determinantes principales de la satisfacción del usuario, principio directamente aplicable a los servicios tecnológicos educativos frente a las demoras prolongadas de los canales tradicionales.

Adicionalmente, el área de operaciones de TI carece de un canal centralizado de autoservicio disponible las 24 horas del día que permita resolver autónomamente las dudas técnicas y reglamentarias recurrentes, conforme a las conclusiones derivadas del diagnóstico situacional preliminar. La atención fragmentada genera que el personal especializado dedique un porcentaje sustancial de sus horas laborales a responder preguntas repetitivas (como pasos para el restablecimiento de contraseñas del aula virtual, medios de pago autorizados o fechas límite de reserva de matrícula), en lugar de priorizar incidencias de infraestructura crítica.

Frente a este escenario, las alternativas convencionales de atención presentan claras limitaciones operativas: incrementar el personal humano de soporte resulta insostenible en términos de costos para una cobertura continua de 24 horas, mientras que los chatbots tradicionales basados en árboles de decisión o palabras clave rígidas carecen de la flexibilidad semántica requerida para interpretar la diversidad y variabilidad del lenguaje natural estudiantil (Adamopoulou & Moussiades, 2020; Okonkwo & Ade-Ibijola, 2021).

Asimismo, el empleo de modelos generativos de inteligencia artificial de forma aislada conlleva el riesgo de alucinación fáctica, emitiendo respuestas verosímiles pero normativamente erróneas, lo cual resulta crítico en trámites y pagos universitarios (Lewis et al., 2020).

Por consiguiente, la naturaleza del problema demanda una arquitectura dual: por un lado, modelos basados en Transformers capaces de comprender dependencias contextuales complejas y resolver diálogos en lenguaje natural; y, por otro, mecanismos de Generación Aumentada por Recuperación (RAG) que restrinjan la generación del modelo a la evidencia textual de los manuales y reglamentos oficiales de la institución. Esta convergencia tecnológica se proyecta como una solución viable para automatizar la atención de primer contacto, reducir sustancialmente los tiempos de resolución y garantizar la fidelidad fáctica requerida en las operaciones de TI de la universidad.

Asimismo, cabe precisar que las denominaciones técnicas «SipánGPT» (asignada a la plataforma conversacional) y «Sipán-STAIR» (asignada a la arquitectura de recuperación jerárquica) corresponden a nombres clave de desarrollo asignados en honor y reconocimiento al patrimonio histórico, arqueológico y cultural de la región Lambayeque (asociado al Señor de Sipán y a la cultura Mochica), desvinculando formalmente dicha designación de cualquier entidad educativa privada o marca institucional en particular.

## 1.2. Formulación del problema de investigación

A partir de la realidad problemática descrita y de las limitaciones operativas identificadas en la gestión de soporte tecnológico institucional, se plantea la siguiente interrogante general de investigación:

> **¿Cómo puede un Chatbot basado en Transformers mejorar la eficiencia y calidad de la atención en las operaciones de TI de una universidad privada, específicamente en la región Lambayeque, al automatizar la respuesta a las consultas más frecuentes de los usuarios?**

## 1.3. Hipótesis de la investigación

A partir de la formulación del problema de investigación y de las necesidades asistenciales diagnosticadas en la mesa de ayuda universitaria, se establecen las siguientes hipótesis de trabajo:

### 1.3.1. Hipótesis general
La implementación de un asistente conversacional basado en la arquitectura Transformer y recuperación jerárquica guiada por estructura documental (Sipán-STAIR) mejora significativamente la eficiencia y la calidad de la atención en las operaciones de soporte de TI de una universidad privada en la región Lambayeque, automatizando la resolución de consultas procedimentales de primer contacto y alcanzando una superioridad sustancial en exactitud fáctica normativa frente a esquemas de ajuste fino aislado sin recuperación.

### 1.3.2. Hipótesis específicas
- **Hipótesis específica 1 ($H_1$):** La integración de un asistente conversacional basado en Transformers y recuperación jerárquica estructurada reduce el tiempo promedio de atención y resolución de consultas frecuentes de soporte de TI a menos de un minuto por requerimiento, frente a los tiempos de espera de hasta 72 horas registrados en los canales asistenciales tradicionales de la universidad.
- **Hipótesis específica 2 ($H_2$):** La arquitectura conversacional de recuperación jerárquica sobre Transformers (Sipán-STAIR) alcanza una exactitud fáctica significativamente superior y una reducción sustancial de la tasa de alucinación frente a un modelo de lenguaje adaptado mediante ajuste fino por adaptación de bajo rango (LoRA) en la resolución de consultas basadas en los manuales de usuario y reglamentos oficiales de la institución.

## 1.4. Objetivos

### 1.4.1. Objetivo General
Desarrollar un Chatbot basado en Transformers como asistente en las operaciones de TI en una universidad privada en la región Lambayeque.

### 1.4.2. Objetivos específicos
1. Identificar fuentes bibliográficas sobre Chatbots basados en Transformers.
2. Generar el Dataset según las preguntas más frecuentes de operaciones de TI.
3. Construir un modelo de Transformers adaptado al dominio institucional.
4. Desarrollar una interfaz gráfica para la interacción con el modelo.
5. Evaluar el modelo con el usuario final y contrastar su desempeño operativo.

---

## 1.5. Justificación de la investigación

La presente investigación se fundamenta en dimensiones teóricas, operativas y de responsabilidad socioambiental, respondiendo a la necesidad de optimizar los servicios tecnológicos en la educación superior mediante soluciones computacionales eficientes.

### Justificación teórica y tecnológica
Desde el punto de vista teórico, el estudio aporta al campo del Procesamiento de Lenguaje Natural (PLN) aplicado a la gestión de servicios de tecnologías de la información (ITSM). Aborda el problema de la pérdida de fidelidad fáctica (*alucinación*) que manifiestan los Modelos de Lenguaje de Gran Escala (LLMs) cuando dependen exclusivamente de su memoria paramétrica (Lewis et al., 2020). La investigación fundamenta la articulación entre técnicas de Ajuste Fino Eficiente en Parámetros (*PEFT / LoRA*) para la adaptación de estilo conversacional (Hu et al., 2021) y la arquitectura de Generación Aumentada por Recuperación (*RAG*) guiada por estructura jerárquica (*Sipán-STAIR*), sustentada en la metodología de Kumar et al. (2026). Esta combinación permite demostrar que la delimitación semántica de documentos oficiales preserva la coherencia normativa y el rigor fáctico en las respuestas del sistema.

### Justificación práctica y operativa
En el plano práctico, la investigación resuelve un cuello de botella asistencial constatado en el área de operaciones de TI de la universidad privada bajo estudio. El diagnóstico situacional desarrollado por los autores evidenció una carga semestral de 1400 a 1500 requerimientos de soporte técnico, con tiempos de atención que se extienden hasta por 72 horas debido a la fragmentación de canales y a la gestión manual de consultas repetitivas (ver Anexo H; Serrano et al., 2021). La implementación del asistente conversacional automatiza la resolución de incidencias de primer contacto con disponibilidad continua (24/7), disminuyendo los tiempos de espera a menos de un minuto y reduciendo la frustración del usuario en periodos críticos como matrículas y evaluaciones (Banu, 2023; Promsiri et al., 2025).

### Justificación social y alineación con los Objetivos de Desarrollo Sostenible (ODS)
El proyecto se alinea de manera explícita con la Agenda 2030 de la Organización de las Naciones Unidas (2015, 2023) a través de dos objetivos estratégicos:

1. **ODS 4: Educación de Calidad (Meta 4.3):** La meta 4.3 establece la necesidad de garantizar el acceso igualitario de todos los estudiantes a una formación superior y técnica de calidad. En los entornos universitarios modernos, las trabas operativas en plataformas virtuales (como bloqueos de cuenta en campus virtual, confusión en pasarelas de pago o desinformación en trámites de matrícula) representan factores de exclusión que perjudican la continuidad del estudiante. El desarrollo del chatbot democratiza el acceso a la información técnica oficial, garantizando un autoservicio asistencial oportuno y transparente que reduce la brecha operativa en la comunidad académica.
2. **ODS 9: Industria, Innovación e Infraestructura (Metas 9.5 y 9.c):** La investigación fomenta la modernización de la infraestructura digital universitaria mediante la adopción de tecnologías de información emergentes (Meta 9.c) y el fortalecimiento de la innovación científica aplicada (Meta 9.5). En lugar de sostener mesas de ayuda tradicionales de baja eficiencia, se despliega una infraestructura de software inteligente y escalable.

### Justificación ambiental y computacional: Principios de Green AI
De manera complementaria, la investigación incorpora el paradigma de **Green AI** (Schwartz et al., 2020), el cual postula que el progreso en inteligencia artificial no debe medirse únicamente por la precisión del modelo, sino también por su eficiencia energética y costo computacional. Frente a la tendencia contemporánea de depender de clústeres masivos de servidores de entrenamiento que generan una alta huella de carbono, este proyecto implementó la cuantización a 4 bits en formato GGUF (Q4_K_M) y el ajuste fino eficiente mediante adaptadores LoRA sobre hardware de arquitectura unificada (*Apple Silicon M4*). Esta decisión de ingeniería se sustenta en los lineamientos internacionales de sostenibilidad tecnológica, tales como el marco del **Artículo 40 del Reglamento de Inteligencia Artificial de la Unión Europea (EU AI Act)** (Unión Europea, 2024), que promueve normas armonizadas para medir y mitigar el consumo de recursos y energía de los modelos de propósito general y las directrices del Comité de Green AI de la **Green Software Foundation (2024)**. La ejecución local del modelo cuantizado con un consumo eléctrico reducido propio de arquitecturas unificadas de borde demuestra la viabilidad de implementar esquemas de inferencia en el borde (*Edge Computing*) de bajo impacto ambiental y alta eficiencia económica, complementando de forma sinérgica la arquitectura de recuperación aumentada en la nube (RAG) para preservar la soberanía y la sostenibilidad de las operaciones de TI.

---

## 1.6. Estructura del informe

El presente informe de tesis se organiza formalmente en siete capítulos estructurados de la siguiente manera: El Capítulo 1 presenta la introducción, que integra la síntesis de la situación problemática en las operaciones de soporte de TI, la formulación del problema, las hipótesis de la investigación, el objetivo general, los objetivos específicos y las justificaciones teórica, práctica, social y ambiental. El Capítulo 2 desarrolla el marco teórico, articulando los antecedentes de investigación (nacionales e internacionales), las bases teóricas de la gestión de operaciones de TI, la arquitectura Transformer, el ajuste fino con LoRA, la generación aumentada por recuperación jerárquica (Sipán-STAIR) y la evaluación automatizada. El Capítulo 3 describe el marco metodológico, especificando el tipo y diseño de investigación, las variables de estudio, la población y muestra documental, el corpus de entrenamiento y los instrumentos de validación. El Capítulo 4 expone los resultados empíricos derivados del desarrollo de la solución, el entrenamiento local del modelo, la implementación de la plataforma web y los hallazgos cuantitativos del benchmark de exactitud y latencia. El Capítulo 5 aborda la discusión de resultados contrastando los hallazgos con la literatura científica. Los Capítulos 6 y 7 presentan las conclusiones y recomendaciones de la investigación, respectivamente, complementándose el documento con las referencias bibliográficas en formato APA 7 y los anexos metodológicos correspondientes.

---

# 2. DISEÑO TEÓRICO

## 2.1. Antecedentes de la investigación

### 2.1.1. Antecedentes Nacionales

Anaya y Rodríguez (2026) desarrollaron e implementaron un chatbot conversacional basado en inteligencia artificial para el Área de Admisión de la Universidad Nacional Pedro Ruiz Gallo, con el propósito de optimizar la eficiencia operativa y la calidad de las respuestas ante las consultas frecuentes de los postulantes. La investigación siguió un diseño cuasiexperimental de enfoque aplicado y alcance exploratorio, integrando el modelo de lenguaje GPT-3.5 Turbo mediante la API de Asistentes de OpenAI bajo un esquema de generación aumentada por recuperación (RAG) con indexación vectorial (*vector store*). El componente del backend se construyó como una API REST en Node.js y Express desplegada en la nube sobre Render, interconectada en tiempo real con la API de WhatsApp Cloud de Meta a través de *webhooks*, empleando como base de conocimiento el prospecto de admisión y el banco de preguntas institucionales debidamente depurados y normalizados. La solución fue evaluada mediante una validación comparativa frente a la documentación oficial bajo criterios de exactitud, relevancia y claridad, alcanzando una precisión del 75% en respuestas correctas (15 de 20 consultas temáticas evaluadas) y reduciendo el tiempo de atención a escasos segundos sin intervención humana; asimismo, se constató que el modelo procesó con mayor fidelidad los datos presentados en texto plano en comparación con los extraídos de tablas o imágenes. Los autores concluyeron que el chatbot constituye una alternativa funcional, escalable y de bajo costo para agilizar la atención preuniversitaria, recomendando estructurar la información institucional en formatos planos para maximizar la efectividad de la recuperación semántica.

Veliz y Velásquez (2024) implementaron un asistente virtual conversacional mediante un chatbot interactivo integrado a WhatsApp con el objetivo de optimizar la atención de consultas sobre los procesos de gestión académica para estudiantes y egresados de la Universidad Nacional Pedro Ruiz Gallo (UNPRG). La investigación se desarrolló bajo un enfoque cuantitativo-descriptivo de tipo aplicado y diseño preexperimental con mediciones diagnósticas previas y posteriores a la intervención tecnológica, gestionando el ciclo de desarrollo de software a través del marco de trabajo ágil Scrum (estructurado en cuatro Sprints, seis historias de usuario y 29 tareas monitoreadas con tableros Kanban y gráficos de *Burndown*). A nivel arquitectónico, la solución se programó en lenguaje Python utilizando librerías como Flask y Pandas, estructurando una base de conocimiento en hojas de cálculo (Microsoft Excel) organizada en árboles temáticos sobre planes de estudio, convalidaciones, matrículas, actas, exámenes y expedición de grados y títulos; asimismo, el entorno operativo integró los servicios en la nube de Twilio para la mensajería de WhatsApp, conectándose al servidor local mediante un túnel de proxy inverso seguro con Ngrok para el procesamiento de peticiones vía *webhooks*. La evaluación se contrastó aplicando una encuesta diagnóstica inicial a 300 alumnos y una encuesta post-implementación a una muestra de 307 estudiantes de la Facultad de Ciencias Físicas y Matemáticas que utilizaron el sistema, evaluando las dimensiones de usabilidad (eficacia, eficiencia y satisfacción) y experiencia de usuario (facilidad de aprendizaje y nivel de aceptación) bajo escala Likert. Como resultados cuantitativos principales, la satisfacción estudiantil con el acceso a la información académica aumentó de un 48,70% inicial en los canales tradicionales a un 89,45% tras la puesta en marcha del asistente virtual; a nivel dimensional, la usabilidad alcanzó un promedio general del 86,80% (con 84,85% en eficacia, 89,40% en eficiencia y 86,15% en satisfacción), destacando que el 90,50% de los encuestados afirmó haber obtenido respuesta de forma inmediata y el 86,00% logró resolver sus dudas con éxito. Paralelamente, la dimensión de experiencia registró un 89,45% favorable (87,00% en facilidad de aprendizaje y 91,80% en aceptación), con un 91,20% de disposición a recomendar el uso de la herramienta. Los autores concluyeron que la automatización de consultas mediante mensajería instantánea descongestiona significativamente los módulos de atención presencial y estandariza la orientación universitaria, recomendando migrar el asistente a servidores dedicados de la universidad y designar personal técnico permanente para actualizar periódicamente el repositorio normativo institucional.

Carrizales y Ramírez (2019) diseñaron e implementaron una arquitectura tecnológica basada en un chatbot cognitivo con la finalidad de optimizar el acceso y la búsqueda de información institucional en el Sistema Integrado de la Calidad (SICA) de la Universidad Peruana de Ciencias Aplicadas. El desarrollo metodológico se estructuró a partir del marco de referencia CCRA V4.0 (*Cloud Computing Reference Architecture*) complementado con buenas prácticas del PMBOK, seleccionando a IBM Cloud como proveedor principal tras un análisis comparativo de plataformas. La solución integró servicios cognitivos de IBM Watson (Watson Assistant para la gestión del diálogo y Watson Discovery para la indización y recuperación de documentos normativos, reglamentos y políticas), incorporando además capacidades de voz con *Speech to Text* y *Text to Speech* sobre una interfaz web con intercambio de mensajes bajo el formato JSON. Tras una fase de diagnóstico donde más del 80% de los usuarios manifestó demoras superiores a los 3 minutos en el portal tradicional, el prototipo se evaluó durante un mes en el que registró 278 conversaciones y 1325 mensajes (con un promedio de 4,77 mensajes por sesión). La validación mediante encuesta aplicada a personal administrativo y auditores internos evidenció que el 89,5% consideró óptimo el tiempo de respuesta, el 89,4% destacó su facilidad de uso, el 63,2% valoró positivamente su interactividad y eficacia, alcanzando un 63,1% de satisfacción general; asimismo, se constató un incremento del 65% en la confianza del sistema y un aumento del 85,4% en la experiencia de usuario. La investigación concluyó que una arquitectura en la nube fundamentada en servicios cognitivos optimiza sustancialmente la gestión documental académica en contraste con los motores de búsqueda tradicionales, recomendando una adecuada gestión de incidentes bajo ITIL y la previsión de costos de licenciamiento para garantizar la disponibilidad continua del servicio.

Choque (2018) implementó un modelo de tecnología cognitiva complementado con patrones de experiencia del cliente (*Customer Experience* - CX) para optimizar los servicios de soporte académico mediante un chatbot en el área de Canales de Contacto de la Universidad Peruana de Ciencias Aplicadas. La propuesta se estructuró a partir de un flujo metodológico de cinco fases (captura, comprensión de lenguaje natural, gestión del diálogo, generación de respuesta y consumo), gestionado bajo los lineamientos del PMBOK e integrado conceptualmente con ITIL v3 para el soporte operativo. A nivel técnico, la solución se desplegó sobre la plataforma en la nube IBM Cloud, utilizando JavaScript para el desarrollo del aplicativo web y conectándose con la API Watson Conversation para el procesamiento de lenguaje natural, en cuyo entorno se modelaron intenciones, entidades y flujos de diálogo gobernados por reglas de negocio y patrones CX (marca, emoción y función). La validación se llevó a cabo mediante una prueba de concepto con una muestra de 50 estudiantes universitarios de diversas carreras y a través del juicio de expertos con analistas y directivos del área de Calidad y Servicios. Como resultados principales, el asistente redujo en más del 99,9% el tiempo de espera por consulta (pasando del estándar institucional de hasta 48 horas a menos de medio segundo de respuesta inmediata) y alcanzó un 80% de aprobación estudiantil para su adopción como canal oficial de atención; asimismo, evaluaciones previas de usabilidad situaron a la herramienta en 81,875 puntos en la escala SUS (*System Usability Scale*). La investigación concluyó que la combinación de computación cognitiva y patrones de interacción centrados en la experiencia del usuario mitiga la frialdad y las demoras de las plataformas universitarias tradicionales, demostrando viabilidad técnica y aceptabilidad institucional para la atención de procesos críticos como la matrícula.

Musayón (2023) determinó el impacto de un agente conversacional basado en inteligencia artificial en el proceso de atención de los estudiantes de la Universidad Nacional Toribio Rodríguez de Mendoza de Amazonas (filial Bagua). La investigación se desarrolló bajo un enfoque cuantitativo, de tipo aplicado y diseño preexperimental con mediciones de pretest y postest en un solo grupo, aplicándose a una muestra probabilística de 132 alumnos matriculados en la Facultad de Ingeniería de Sistemas y Mecánica Eléctrica. A nivel tecnológico, la solución integró un modelo de lenguaje de gran escala (LLM) de OpenAI (ChatGPT) interconectado con el portal web institucional mediante una arquitectura compuesta por módulos de procesamiento y generación de lenguaje natural (NLP/NLG), un gestor de diálogo y una base de conocimientos alimentada con el corpus de preguntas frecuentes y reglamentos normativos de la entidad. Para la recolección de datos se emplearon fichas de observación validadas por juicio de expertos, analizando tres dimensiones operativas: expectativa del usuario, interacción y calidad del servicio. Tras el análisis inferencial mediante la prueba de rangos con signo de Wilcoxon ($p = 0,000$), se demostraron diferencias estadísticamente significativas: el primer tiempo promedio de respuesta descendió de 626,72 minutos a 0,0909 minutos (con una mediana reducida de 15 minutos a escasos 0,09 minutos, equivalentes a ~5,4 segundos), el tiempo de resolución cayó de una media de 850,67 minutos a 2,363 minutos (mediana disminuida de 30 a 2 minutos) y el índice de satisfacción global del estudiante aumentó de 68,13% a 86,65% (mediana incrementada del 75% al 90%). La investigación concluyó que los chatbots basados en IA transforman favorablemente los canales de atención universitaria al suprimir los tiempos de espera y brindar resolución casi inmediata a consultas académicas críticas, recomendando la delimitación y mantenimiento continuo de la base de datos documental para conservar la precisión del agente.

Lopez y Segura (2023) desarrollaron un chatbot con inteligencia artificial orientado a optimizar la calidad en la atención de consultas sobre grados académicos y títulos para estudiantes y egresados del Instituto para la Calidad de la Educación de la Universidad de San Martín de Porres (USMP-ICED). La investigación correspondió a un estudio de tipo aplicado bajo un enfoque cuantitativo, gestionando el ciclo de desarrollo del proyecto mediante el marco de trabajo Kanban. En el aspecto tecnológico, el asistente se construyó con Node.js y JavaScript, incorporando técnicas de Procesamiento de Lenguaje Natural (NLP) a través de la herramienta Google Dialogflow para asegurar la identificación precisa de intenciones, entidades y el contexto de las consultas a partir de un banco estructurado de preguntas frecuentes. La validación del sistema contempló pruebas funcionales y una evaluación de usabilidad fundamentada en la norma ISO/IEC 25010, complementada con el análisis de la calidad de servicio mediante el modelo multidimensional SERVQUAL, el cual examinó las brechas en capacidad de respuesta (tiempo de respuesta), confiabilidad (precisión y eficiencia conversacional) y empatía. Como resultados principales, el aplicativo obtuvo una puntuación de usabilidad de 8,89 sobre 10 bajo el estándar ISO 25010 y mejoró la calidad del servicio de atención en un 83,52% de acuerdo con la escala SERVQUAL; asimismo, la solución optimizó la experiencia del usuario al resolver las dudas académicas en lapsos inmediatos de 1 a 2 minutos. Los autores concluyeron que la integración de servicios cognitivos en plataformas de mensajería automatizada agiliza de forma sustantiva la gestión y el acceso a la información administrativa universitaria, recomendando el monitoreo constante de intenciones para alinear las respuestas a futuras modificaciones en las directivas de graduación.

Quispe (2024) implementó un chatbot conversacional denominado «Upcito» orientado a optimizar la calidad del servicio de atención al egresado en los trámites de obtención de grados académicos y títulos profesionales en la Universidad Peruana de Ciencias e Informática. El estudio se enmarcó en una investigación de tipo aplicada con diseño preexperimental de pretest y postest sobre un único grupo, evaluando a una muestra no probabilística de 54 egresados que realizaron gestiones administrativas durante el año 2024. En el plano tecnológico, el asistente se integró directamente en el portal web institucional mediante la plataforma conversacional Chatling, estructurando árboles de decisión y flujos guiados para la consulta interactiva de requisitos según el nivel académico solicitado (bachiller, título profesional o maestría). La medición de datos se realizó a través de un cuestionario de satisfacción de 26 ítems estructurado bajo las dimensiones de fiabilidad, capacidad de respuesta y seguridad adaptadas del modelo SERVQUAL, validado por juicio de expertos y con una alta confiabilidad mediante el coeficiente Alfa de Cronbach ($\alpha = 0,850$ en el pretest y $\alpha = 0,834$ en el postest). Tras aplicar la prueba no paramétrica de rangos con signo de Wilcoxon, se comprobaron diferencias estadísticamente significativas en todas las variables ($p = 0,000$): la media de la calidad general del servicio aumentó de 2,0370 a 3,7963 puntos sobre 5 ($Z = -6,394$), reduciendo la insatisfacción inicial del 81,5% al 1,9% y logrando un 74,1% de valoraciones positivas; asimismo, la fiabilidad se elevó de 2,0556 a 3,8333 ($Z = -6,219$), la capacidad de respuesta se incrementó de 2,0370 a 3,8148 ($Z = -6,397$) alcanzando un 72,3% de aprobación y la seguridad subió de 2,1667 a 3,7037 ($Z = -6,339$). La investigación concluyó que la automatización de la atención mitiga la saturación en ventanilla y estandariza la orientación institucional en horarios ininterrumpidos (24/7), sugiriendo la incorporación de algoritmos de inteligencia artificial más complejos y protocolos de escalamiento hacia agentes humanos para la atención de casos no previstos.

De La Cruz y Mere (2023) implementaron un chatbot interactivo con inteligencia artificial con el propósito de mejorar el aprendizaje significativo del curso de Algoritmos en los estudiantes del tercer ciclo de la Facultad de Ingeniería de Sistemas de la Universidad Nacional San Luis Gonzaga de Ica. La investigación se desarrolló bajo un enfoque cuantitativo de tipo aplicado y diseño preexperimental con mediciones de pretest y postest en un solo grupo, aplicándose a una muestra no probabilística intencional de 32 alumnos. En el apartado arquitectónico, el asistente conversacional se construyó sobre la plataforma de procesamiento de lenguaje natural Dialogflow de Google, estructurando páginas de diálogo, entidades y entrenamiento de intenciones (*intents*) enlazadas a servicios en la nube de Google Cloud Platform para ofrecer explicaciones teóricas y resolución contextual de dudas de programación. La recolección de datos se llevó a cabo mediante un cuestionario de 35 ítems formulado a partir de la teoría del aprendizaje significativo de Ausubel (evaluando las dimensiones de aprendizaje representacional, de conceptos y proposicional), complementado con una escala de evaluación de percepción de la herramienta. Tras el procesamiento inferencial mediante la prueba no paramétrica de rangos con signo de Wilcoxon, se comprobaron incrementos estadísticamente significativos en todos los niveles evaluados ($p = 0,000$): la media global del aprendizaje significativo se elevó de 1,13 puntos (DE = 0,336) en el pretest a 4,41 puntos (DE = 0,498) en el postest (estadístico de Wilcoxon = 528,00), transformando un 88% de respuestas en fuerte desacuerdo inicial a un 100% de aprobación estudiantil (59% de acuerdo y 41% muy de acuerdo); paralelamente, el aprendizaje representacional incrementó su promedio de 1,34 a 4,44 puntos, el aprendizaje de conceptos ascendió de 1,47 a 4,44 y el proposicional aumentó de 1,25 a 4,47 ($p = 0,000$). Los autores concluyeron que los asistentes conversacionales basados en IA actúan como un canal complementario idóneo para suplir la falta de retroalimentación personalizada en aulas con alta carga estudiantil, facilitando la asimilación autodirigida de estructuras algorítmicas y recomendando la articulación formal del agente dentro de las guías de práctica de la asignatura.

Vallejos (2023) determinó la influencia del uso de un chatbot en el servicio de atención al cliente a través de redes sociales en la empresa deportiva Master GOL en la ciudad de Tarapoto. La investigación adoptó un enfoque cuantitativo de tipo aplicado y diseño cuasiexperimental, evaluando a una muestra no probabilística de 60 clientes divididos en un grupo de control (30 atendidos por el personal) y un grupo experimental (30 atendidos mediante el asistente virtual). El ciclo de desarrollo de software se guio por la metodología ágil Programación Extrema (XP) en sus cuatro fases, construyendo una solución conversacional integrada a la API de WhatsApp Cloud a través de *webhooks*, respaldada por una plataforma web de administración desarrollada con Ruby on Rails (v6) en el backend, Vue.js en el frontend y MariaDB como motor de base de datos relacional para gestionar la disponibilidad de horarios, reservas y enlaces de localización con Google Maps. Para la evaluación se diseñó un cuestionario de 15 ítems en escala Likert basado en el modelo SERVQUAL, analizando las dimensiones de calidad del servicio y satisfacción del cliente. Tras corroborar la distribución normal de los datos mediante la prueba de Shapiro-Wilk, el contraste inferencial mediante la prueba T de Student para muestras independientes ($t = -75,509$; $gl = 58$; $p = 0,000$) demostró mejoras estadísticamente significativas: el nivel general de atención favorable aumentó del 33,87% en el pretest al 94,53% en el postest; a escala dimensional, la calidad de servicio se incrementó del 32,87% al 95,53% y la satisfacción del cliente ascendió del 35,87% al 92,53%, destacando puntuaciones de total acuerdo en resolución de problemas (96,7%), atención personalizada (93,3%) y capacidad de respuesta inmediata (90,0%). El estudio concluyó que la automatización de la atención por canales de mensajería social optimiza sustancialmente la interacción comercial al suprimir los tiempos muertos y la saturación de los canales telefónicos tradicionales, recomendando formalizar los requerimientos de verificación de Meta para evitar interrupciones en la disponibilidad del servicio.

Espinosa-Luna et al. (2023) desarrollaron y evaluaron la usabilidad de un chatbot conversacional basado en el modelo de lenguaje GPT-3.5-Turbo para la atención de preguntas frecuentes de estudiantes de primer ciclo de Ingeniería de Sistemas en la Universidad Nacional de Trujillo. La arquitectura del sistema fue implementada bajo un esquema *serverless* en la nube mediante la plataforma Render, empleando una API REST construida con Node.js y Express, una base de datos en MongoDB Atlas para el repositorio de información académica y la API de WhatsApp Cloud configurada mediante *webhooks*, aplicando técnicas de ingeniería de peticiones (*prompt engineering*) para delimitar el contexto de las respuestas. Mediante un diseño preexperimental con enfoque cuantitativo, la solución se evaluó con una muestra de 41 estudiantes que interactuaron con el asistente durante cinco días y completaron el instrumento CUQ (*Chatbot Usability Questionnaire*). Como resultado, el chatbot obtuvo una usabilidad media de 73,40 puntos (DE = 10,10), situándose en un nivel aceptable (grado B-) y estadísticamente superior al umbral estándar de referencia de 68 puntos mediante la prueba T de Student ($t = 3,396$; $p = 0,002$); asimismo, el 93% de los participantes calificó las respuestas como útiles, destacando puntuaciones altas en facilidad de uso (4,29/5) y navegación (4,22/5). La investigación concluyó que los modelos LLM integrados a servicios de mensajería instantánea optimizan la atención y disponibilidad de soporte al estudiante, recomendando incorporar técnicas de ajuste fino (*fine-tuning*) para reducir patrones de respuesta robóticos e incrementar la naturalidad conversacional.

### 2.1.2. Antecedentes Internacionales

Hartono et al. (2025) diseñaron y evaluaron un asistente virtual de preguntas y respuestas basado en el modelo de lenguaje de código abierto Gemma-2-2b-it con el propósito de optimizar el acceso a la información académica, operativa y de admisión para postulantes y estudiantes en el Institut Sains dan Teknologi Terpadu Surabaya (Indonesia). La metodología combinó y contrastó empíricamente dos enfoques de optimización: Generación Aumentada por Recuperación (RAG) y ajuste fino (*finetuning*) mediante QLoRA (cuantización a 4 bits, tasa de aprendizaje de $1\text{e-}3$ por dos épocas). El corpus documental se conformó a partir de 1078 transcripciones de conversaciones de WhatsApp, el contenido extraído del portal web universitario y cuatro reglamentos institucionales en formato PDF, procesados mediante segmentación recursiva (*chunk size* de 1000 caracteres y *overlap* de 100) y aumentación sintética de datos. La arquitectura RAG integró la base de datos vectorial ChromaDB comparando dos modelos de incrustación: el multilingüe PMM (`paraphrase-multilingual-mpnet-base-v2`) y el modelo nativo en indonesio LZR (`all-indo-e5-small-v4`). A través del marco de evaluación estandarizado RAGAS (*Retrieval Augmented Generation Assessment*), los resultados demostraron que el RAG implementado sobre el modelo base no ajustado (Escenario 2) alcanzó el mejor desempeño global con una puntuación RAGAS de 0,72 (fidelidad de 0,78, precisión de contexto de 0,81, cobertura de contexto de 0,69 y relevancia de respuesta de 0,65); por el contrario, los modelos RAG sometidos a ajuste fino previo sufrieron una pérdida drástica de fidelidad (puntuaciones entre 0,04 y 0,11), originada por el sobreajuste (*overfitting*) a las expresiones informales del chat. Asimismo, en una prueba de 300 consultas de prueba, el modelo con ajuste fino exclusivo (Escenario 1) obtuvo mayores niveles de precisión (0,43), exhaustividad (0,43) y ROUGE-1 (0,36) en preguntas cerradas del dominio entrenado, registrando una similitud de coseno equivalente (0,51 frente a 0,59 del RAG base). Los autores concluyeron que el paradigma RAG sobre modelos base garantiza una mayor capacidad de generalización y anclaje factual ante información académica cambiante, recomendando incorporar mecanismos de reclasificación (*reranking*) y ajuste fino específico sobre el modelo de *embeddings* para perfeccionar la recuperación de contexto.

Sánchez (2023) desarrolló un asistente virtual en Telegram enfocado en optimizar el proceso de integración, orientación y resolución de dudas de los alumnos de nuevo ingreso en el marco del Proyecto Mentor de la Escuela Técnica Superior de Ingenieros Informáticos de la Universidad Politécnica de Madrid (España). La metodología de desarrollo de software comprendió el análisis de necesidades estudiantiles, el diseño de la persistencia de datos y la codificación del sistema en el lenguaje Python utilizando el entorno PyCharm y la librería `pyTelegramBotAPI` (`telebot`), implementando concurrencia mediante hilos de ejecución (*threading*) para gestionar la recepción de mensajes en segundo plano sin bloquear el hilo principal. La arquitectura tecnológica se sustentó en una base de datos relacional MySQL integrada mediante `mysql.connector`, la cual articuló tablas dinámicas para el registro de estudiantes a través de su identificador de chat de Telegram y tablas estáticas con información de las 10 asignaturas obligatorias de primer curso, horarios, aulas, correos de docentes y datos históricos de rendimiento (tasas de rendimiento, éxito y absentismo correspondientes a tres periodos académicos entre 2019 y 2022). A nivel de interfaz, el bot incorporó teclados interactivos con los módulos `ReplyKeyboardMarkup`, `ReplyKeyboardRemove` y `ForceReply`, implementando comandos funcionales (`/alta`, `/mis_asignaturas`, `/tasas_asignatura`, `/tasas_curso`, `/faq`) para la consulta rápida de profesores, comparativas de dificultad académica y redirección a enlaces oficiales de trámites y reservas universitarias. La validación del prototipo evidenció que la restricción de interacciones a menús de botones estructurados previene errores de sintaxis en el ingreso de datos y acorta drásticamente el tiempo de localización de recursos frente a la navegación tradicional en el portal web institucional. La autora concluyó que la integración de chatbots en plataformas de mensajería masiva constituye un soporte complementario de alto valor para mitigar el estrés informativo de los ingresantes, recomendando incorporar en etapas futuras modelos de lenguaje natural con inteligencia artificial para habilitar diálogos más humanos e interfaces de voz accesibles.

Santacruz (2022) implementó un chatbot interactivo basado en inteligencia artificial orientado a automatizar los procesos de difusión de información y comunicación en la Unidad de Titulación de la carrera de Pedagogía de las Ciencias Experimentales Informática de la Universidad Central del Ecuador. La investigación se desarrolló bajo un enfoque cualitativo de alcance exploratorio-descriptivo con diseño no experimental de corte transversal bajo la modalidad de propuesta tecnológica, estructurando el ciclo de desarrollo del asistente mediante la metodología de diseño instruccional ADDIE *Rapid Prototyping* en sus cinco fases cíclicas (análisis, diseño, desarrollo, implementación y evaluación). En la fase diagnóstica inicial, se aplicaron entrevistas semiestructuradas a una muestra de ocho docentes de la carrera, cuyos testimonios fueron analizados mediante codificación y redes semánticas con el software ATLAS.ti para determinar los requerimientos informativos críticos. A nivel arquitectónico, la solución se configuró sobre la plataforma de procesamiento de lenguaje natural Google Dialogflow, diseñando un árbol de intenciones (*intents*) y frases de entrenamiento orientadas a absolver consultas sobre requisitos documentales, instructivos, modalidades de grado (proyectos o examen complexivo) y canales de contacto institucional. La articulación técnica se gestionó a través de la consola de Google Cloud Platform mediante credenciales de cuenta de servicio exportadas en formato JSON, integrándose con el aplicativo móvil Autorespondedor de WhatsApp para gobernar las respuestas automáticas e interactuar con los usuarios desde la plataforma WhatsApp Business, vinculando además enlaces directos a carpetas documentales en Google Drive. La evaluación final de la herramienta se llevó a cabo mediante una matriz técnica de 16 ítems distribuida en cuatro dimensiones (sencillez de uso, visualización, formas de interacción e innovación) calificada por docentes especialistas en tecnologías educativas, alcanzando una puntuación media global de 8,9 sobre 10 puntos (con calificaciones individuales de 8,8 y 9,0). El autor concluyó que la implementación de agentes conversacionales integrados a servicios de mensajería masiva elimina la saturación burocrática y reduce los tiempos de espera del alumnado frente al uso exclusivo del correo electrónico institucional, recomendando mantener la actualización continua de las intenciones de diálogo conforme varíen los reglamentos de titulación y replicar el modelo en otras áreas académicas de la facultad.

Garibay (2020) diseñó e implementó un asistente virtual inteligente denominado «CP-Bot» con el propósito de optimizar los canales de atención y agilizar el registro de socios en el programa de recompensas Club Premier de Grupo Aeroméxico. La propuesta se desarrolló bajo la modalidad de proyecto laboral estructurado en un plan de seis fases operativas (planeación y *kick-off*, entrenamiento, pruebas, lanzamiento, ajustes y autogestión), complementado con un esquema de mantenimiento técnico continuo. En el ámbito arquitectónico, la solución se construyó sobre la plataforma cognitiva Agentbot provista por Aivo, la cual incorporó algoritmos de Procesamiento de Lenguaje Natural y aprendizaje automático (*Machine Learning*) para interpretar intenciones, tolerar errores ortográficos y contextualizar el diálogo; asimismo, la herramienta se integró de forma omnicanal con WhatsApp Business API, Facebook Messenger y Chat Web bajo las normativas de seguridad de datos GDPR y Zendesk Sunshine, contemplando un protocolo de enrutamiento hacia operadores humanos del centro de contacto (Teleperformance) para gestiones de alta complejidad. La evaluación del sistema se realizó mediante encuestas automatizadas de satisfacción y seguimiento métrico sobre un volumen superior a las 10 000 interacciones. Como resultados destacados, WhatsApp se consolidó como el canal preferencial con 1295 interacciones mensuales, donde el 83,33% correspondió a usuarios nuevos que gestionaron principalmente su inscripción (*enrollment*) y consulta de millas; en el plano operativo, el soporte virtual redujo en un 50% el tiempo promedio de atención humana ante consultas complejas de empresas aliadas (disminuyendo de 30 a 15 minutos), alcanzando una valoración media de 4,67 sobre 5 estrellas, un índice de satisfacción del cliente (C-Sat) del 93,33% y una efectividad resolutiva directa del 50,00%. El estudio concluyó que la incorporación de asistentes virtuales en plataformas de mensajería instantánea descongestiona significativamente los conmutadores telefónicos y democratiza el autoservicio 24/7 en empresas de servicios masivos, recomendando simplificar las secuencias de captura de datos para mitigar la tasa de deserción estudiada durante el llenado de formularios extensos.

Winkler et al. (2020) desarrollaron y evaluaron experimentalmente a «Sara», un agente conversacional inteligente dotado de andamiaje pedagógico (*scaffolding*) e interacción multimodal (voz y texto), diseñado para intervenir activamente durante lecciones en video y potenciar el aprendizaje de programación en Python. La investigación se sustentó en los postulados de la teoría sociocultural del andamiaje y la teoría cognitiva del aprendizaje multimedia, implementando un diseño experimental de laboratorio factorial $2 \times 2$ con medidas repetidas sobre una muestra de 182 estudiantes universitarios de pregrado y posgrado distribuidos en cuatro tratamientos y un grupo de control. En el ámbito arquitectónico, el asistente se integró sobre un reproductor web articulando tres principios de diseño: un esquema jerárquico de diálogo principal y subdiálogos correctivos calibrados a la Zona de Desarrollo Próximo (ZPD) del aprendiz; un clasificador de intenciones sustentado en la librería de código abierto NLP.js desplegada en infraestructura propia por motivos de privacidad y entrenada con un corpus de 800 enunciados, conectado a la Web Speech API de HTML5 para la transcripción del habla del estudiante; y un motor de salida multicanal basado en la Speech Synthesis API de HTML5 que emitía explicaciones auditivas acompañadas de texto en pantalla. Mediante análisis de covarianza (ANCOVA) controlando el conocimiento previo, la carga cognitiva y la preferencia perceptual, los resultados confirmaron efectos principales altamente significativos: el grupo que interactuó con Sara obtuvo los mayores promedios normalizados tanto en retención de información con 77,8 puntos ($F(4,359) = 29,9$; $p < 0,0001$; $\eta_p^2 = 0,08$) como en capacidad de transferencia para resolver nuevos problemas de código con 65,4 puntos ($F(4,359) = 22,3$; $p < 0,0001$; $\eta_p^2 = 0,06$), superando ampliamente al grupo de control pasivo (60,9 y 44,0 puntos respectivamente); paralelamente, se comprobó un efecto de interacción positivo entre el andamiaje y la modalidad por voz ($p = 0,0001$ en retención y $p = 0,009$ en transferencia), registrando una precisión en la selección de intervenciones (*ISA*) del 95,48%. Los investigadores concluyeron que incorporar agentes conversacionales con voz y andamiaje dinámico en videos educativos emula con eficacia la tutoría humana presencial y supera las limitaciones del e-learning estático, recomendando desarrollar herramientas de autoría accesibles para facilitar la configuración de estos asistentes a docentes sin experiencia en programación.

Okonkwo y Ade-Ibijola (2021) desarrollaron una revisión sistemática de literatura orientada a examinar el estado del arte, los beneficios operacionales y los principales desafíos técnicos vinculados a la implementación de chatbots en el ámbito educativo. La investigación siguió las directrices metodológicas de revisión sistemática para ingeniería de software establecidas por Kitchenham y Wohlin, estructuradas en tres fases formales (planificación, ejecución y reporte). La exploración documental se llevó a cabo en seis bases de datos científicas de referencia (IEEE Digital Library, ScienceDirect, SpringerLink, Scopus, Taylor & Francis y ERIC) abarcando la producción académica en inglés entre 2015 y mayo de 2021 mediante ecuaciones booleanas combinadas de agentes conversacionales y educación. De un universo inicial de 2048 registros identificados, los autores seleccionaron una muestra final de 53 artículos tras superar un protocolo de inclusión, exclusión y un control de calidad metodológica compuesto por cinco criterios evaluados por pares con un umbral mínimo aprobatorio de 7,5 sobre 15 puntos. Como hallazgos cuantitativos, el mapeo evidenció que la mayor concentración de aplicaciones correspondió a la enseñanza y el aprendizaje con un 66%, seguido por el desarrollo e investigación académica con un 19%, la evaluación del rendimiento estudiantil con un 6%, las tareas de gestión y soporte administrativo con un 5% y la asesoría vocacional con un 4%. Entre los beneficios esenciales se identificaron la capacidad de atención concurrente a múltiples usuarios sin saturación, el acceso inmediato a la información (24/7) y la centralización de contenidos formativos; paralelamente, se catalogaron como desafíos críticos las deficiencias del procesamiento de lenguaje natural (NLP) ante expresiones coloquiales no entrenadas, la escasez de evaluaciones empíricas con muestras representativas y la dificultad logística para supervisar y actualizar continuamente los bancos de conocimiento. Los autores concluyeron que los asistentes conversacionales son piezas clave para la modernización institucional, recomendando formular protocolos rigurosos de pruebas de usabilidad y establecer directrices éticas claras sobre la privacidad y el resguardo de los datos del alumnado.

Parrales-Bravo et al. (2024) desarrollaron y evaluaron «CSM» (*Chatbot Solution to Manage Student Questions*), un sistema conversacional de código abierto basado en aprendizaje automático y procesamiento de lenguaje natural integrado en Telegram, orientado a resolver dudas sobre aranceles, pagos y matrícula de los estudiantes del Curso de Nivelación de Carrera en Ingeniería de Software de la Universidad de Guayaquil (Ecuador). La arquitectura del agente se estructuró a partir de un perceptrón multicapa (MLP) con regularización L2 (0,01) y optimizador Adam, evaluando tres variantes estructurales mediante validación cruzada de 5 pliegues (*k-fold cross-validation*); se seleccionó la segunda versión (tres capas densas de 128, 64 y capa de salida Softmax, con capas intermedias *Dropout* al 50% y activación ReLU, entrenada por 250 épocas con *batch size* de 5), la cual alcanzó una exactitud del 83,20% en validación sin incurrir en el sobreajuste detectado en modelos más complejos. El pipeline de procesamiento lingüístico empleó tokenización, lematización con WordNetLemmatizer (NLTK Python) y un modelo de bolsa de palabras binaria (BoW), alojando el backend en la nube sobre Render conectado a una base de datos relacional PostgreSQL para el control de sesiones y cuotas de uso (30 consultas diarias por estudiante), implementando validación de acceso mediante contraseñas de un solo uso (OTP vía PyOTP) a correos institucionales. La evaluación cuantitativa con seis estudiantes midió los tiempos de realización de tres tareas operativas: registro inicial (media de 3,50 minutos), ejecución de cinco consultas (media de 3,16 minutos; DE = 0,75) y desuscripción (media de 3,33 minutos), confirmando la prueba de Kruskal-Wallis la ausencia de diferencias significativas entre tareas ($p = 0,2623 > 0,05$) y evidenciando una notable reducción temporal frente a la atención presencial en secretaría. Paralelamente, una encuesta de percepción aplicada a 60 estudiantes universitarios bajo escala Likert (1 a 5) en cinco atributos (facilidad de uso, velocidad, comportamiento del sistema, confianza de reutilización y calidad de respuesta) arrojó puntuaciones aprobatorias superiores a 3 en todas las dimensiones, con una alta concentración en calificaciones de 4 y 5. Los investigadores concluyeron que el despliegue de chatbots en plataformas de mensajería social agiliza sustancialmente la gestión de procesos académicos recurrentes, recomendando investigar la integración con modelos de lenguaje masivos para flexibilizar la comprensión semántica.

Wang et al. (2022) examinaron de manera empírica cómo el uso de chatbots basados en inteligencia artificial genera agilidad empresarial (distinguiendo entre agilidad interna y externa) y cómo dicha agilidad optimiza el desempeño en el servicio de atención al cliente, contrastando el impacto del uso rutinario frente al uso innovador de la tecnología. La fundamentación teórica se estructuró a partir de la Teoría de Capacidades Dinámicas (*Dynamic Capabilities View* - DCV), implementando un diseño de investigación cuantitativo transversal evaluado mediante modelos de ecuaciones estructurales por mínimos cuadrados parciales (PLS-SEM) con el software SmartPLS (v3.2.8) y *bootstrapping* de 5000 remuestreos, complementado con análisis de mediación mediante el macro PROCESS de Hayes. La muestra estuvo constituida por 294 profesionales y empleados del área de marketing y soporte al cliente en Estados Unidos, vinculados a organizaciones que operan con plataformas conversacionales como SnatchBot y Bold360 en diversos sectores (banca y finanzas 15,0%, manufactura 13,3%, comercio minorista 11,9% y salud 9,9%). Los resultados demostraron que el uso de chatbots explicó el 49,37% de la varianza en la agilidad interna y el 48,79% en la externa, las cuales a su vez explicaron el 66,68% de la varianza del desempeño en el servicio al cliente ($R^2 = 0,6668$); asimismo, aunque el uso rutinario influyó positivamente en la agilidad interna ($\beta = 0,23$; $p < 0,001$) y externa ($\beta = 0,22$; $p < 0,001$), el uso innovador desplegó un efecto predictivo sustancialmente superior en ambas dimensiones ($\beta = 0,53$; $p < 0,001$). Paralelamente, se comprobó que la agilidad externa ejerció el mayor impacto sobre la calidad del servicio ($\beta = 0,65$; $p < 0,001$) en contraste con la agilidad interna ($\beta = 0,20$; $p < 0,05$), evidenciando el análisis *post-hoc* que el uso innovador es especialmente determinante en organizaciones grandes ($\beta = 0,58$). La investigación concluyó que los agentes conversacionales con IA trascienden la simple automatización de tareas operativas y actúan como inductores estratégicos de adaptación y flexibilidad institucional, recomendando que las organizaciones promuevan la exploración activa y el descubrimiento de nuevos casos de uso del chatbot más allá de la atención rutinaria de preguntas frecuentes.

León-Granizo y León-Granizo (2021) desarrollaron un asistente virtual conversacional integrado a una aplicación móvil con el objetivo de mejorar y agilizar el acceso a la información recurrente sobre los procesos de matrícula y titulación en la Facultad de Ciencias Físicas y Matemáticas de la Universidad de Guayaquil. La investigación se sustentó en una metodología descriptiva para diagnosticar la problemática de atención en periodos de alta concurrencia y adoptó el marco de trabajo ágil Scrum para la gestión iterativa del desarrollo de software. Para la determinación de requisitos se aplicó un muestreo probabilístico aleatorio sobre una población de 1143 estudiantes de la carrera de Ingeniería en Sistemas Computacionales, consolidando una muestra de 278 encuestados (con un margen de error del 5,21% y un nivel de confianza del 95%), complementada con entrevistas semiestructuradas aplicadas a las analistas de Secretaría General y de la Unidad de Integración Curricular. En el apartado tecnológico, los autores seleccionaron el motor de Procesamiento de Lenguaje Natural Google Dialogflow tras una evaluación comparativa frente a IBM Watson Assistant y Amazon Lex, conectándolo mediante *webhooks* con un servidor en Linode que gestionó la base de datos y un panel web de administración de sesiones; a nivel de interfaz de usuario, se construyó una aplicación móvil con estética de mensajería instantánea utilizando el *framework* híbrido Ionic. Los hallazgos del diagnóstico inicial evidenciaron que el 52,88% de los estudiantes dependía de ventanillas físicas secuenciales y que las cualidades más demandadas para un chatbot eran la precisión en las respuestas (34,17%) y la disponibilidad continua 24/7 (31,65%); posteriormente, la validación del asistente a través de encuestas de satisfacción integradas al cierre de cada interacción demostró que el 75% de las conversaciones proporcionó información plenamente útil y resolutiva para los requerimientos académicos del alumnado. La investigación concluyó que la automatización conversacional móvil descongestiona eficazmente la carga laboral de las dependencias académicas durante los picos de inscripción, recomendando ampliar el entrenamiento de las intenciones de diálogo hacia los servicios y dependencias de toda la universidad para unificar la atención estudiantil.

Kuhail et al. (2023) desarrollaron una revisión sistemática de literatura orientada a clasificar, comparar y reflexionar sobre las técnicas de diseño instruccional y los estilos de interacción humano-computadora implementados en chatbots educativos. La investigación siguió los lineamientos metodológicos para revisiones sistemáticas en ingeniería de software propuestos por Keele, estructurando el protocolo de búsqueda, extracción y síntesis documental con el soporte de la herramienta colaborativa Rayyan. La exploración se efectuó en cuatro bases de datos digitales indexadas (ACM Digital Library, Scopus, IEEE Xplore y SpringerLink) para el decenio comprendido entre 2011 y 2021 mediante ecuaciones booleanas especializadas en agentes conversacionales pedagógicos. A partir de un total inicial de 1208 artículos identificados, un proceso de revisión y descarte por pares bajo criterios de inclusión, exclusión y verificación de rigor empírico consolidó una muestra definitiva de 36 investigaciones primarias (63,88% correspondientes a actas de congresos y 36,11% a artículos de revistas Q1/Q2). Como hallazgos cuantitativos en sus siete dimensiones de análisis, los resultados revelaron que la informática y ciencias de la computación constituyó el área temática más abordada con un 33,33% (enseñanza de lenguajes como Python y Java, bases de datos y redes), seguida por educación general con un 27,77% y aprendizaje de idiomas extranjeros con un 16,66%; a nivel de despliegue, el 69,44% de los chatbots se implementó sobre entornos web, frente a un 16,66% en aplicaciones móviles y un 13,88% en sistemas de escritorio. En cuanto a su rol formativo, el 55,55% operó como agentes de enseñanza directa y el 36,11% como agentes pares de apoyo, predominando una interacción gobernada por el asistente (*chatbot-driven*) en el 88,88% de los casos (52,77% guiados por flujos predeterminados y 36,11% basados en intenciones con herramientas como Dialogflow). Asimismo, el 36,11% de los estudios recurrió a diseños experimentales con grupos de control que evidenciaron mejoras estadísticamente significativas en el aprendizaje y la satisfacción del usuario ($p < 0,05$), identificando como principales debilidades la escasez de datos para el entrenamiento de los modelos y la falta de aplicación explícita de heurísticas de usabilidad. Los investigadores concluyeron que los agentes conversacionales en entornos web potencian notablemente el aprendizaje personalizado y la retención conceptual, recomendando adoptar marcos de diseño centrado en el usuario y explorar herramientas de desarrollo orientadas al usuario final (*End-User Development*) para agilizar su adopción institucional.

Neumann et al. (2025) diseñaron, implementaron y evaluaron «MoodleBot», un agente conversacional de código abierto impulsado por modelos de lenguaje de gran escala (LLM) y Generación Aumentada por Recuperación (RAG), integrado de forma nativa en la plataforma Moodle para apoyar el aprendizaje autorregulado (SRL) y la resolución de dudas en el curso de Bases de Datos y Sistemas de Información de la Universidad RWTH Aachen (Alemania). La solución tecnológica se construyó utilizando el framework LangChain (`BaseMultiActionAgent`) y LlamaIndex sobre el modelo GPT-4 (calibrado a temperatura cero), vinculando una base de datos vectorial Weaviate con incrustaciones generadas por `text-embedding-ada-002` a partir de diapositivas, notas de clase y ejercicios, además de emplear una base de datos MongoDB para la auditoría de costos e historiales de conversación; asimismo, el agente incorporó una cadena `create-stuff-documents-chain` restringida a los cinco fragmentos documentales más relevantes para controlar el gasto computacional. La validación del sistema se sustentó en el Modelo de Aceptación Tecnológica (TAM) mediante un cuestionario en escala Likert (1 a 5) aplicado a una muestra de 46 estudiantes (30 completaron el instrumento en su totalidad), analizado con análisis factorial exploratorio (PCA, varianza explicada del 67%, KMO = 0,7041, esfericidad de Bartlett con $p = 0,000$ y coeficientes Alfa de Cronbach entre 0,688 y 0,802) y regresión múltiple; paralelamente, la precisión técnica se examinó mediante contraste manual por asistentes docentes (TA) y una cadena automatizada de verificación de hechos (`LLMSummarization-CheckerChain`). Como resultados primordiales, los estudiantes reportaron puntuaciones favorables en facilidad de operación (PEOU3 = 4,60) y utilidad para el estudio de contenidos (PU7 = 4,46), evidenciando que la actitud hacia el bot predijo significativamente la intención de uso continuado (coeficiente de regresión $\beta = 1,0699$; $p = 0,000$); no obstante, la preferencia por el chatbot sobre un tutor humano obtuvo un promedio moderado (BI1 = 2,70), ratificando su función como complemento pedagógico y no como sustituto docente. En el plano técnico, MoodleBot alcanzó una exactitud del 88% en 100 respuestas validadas por el TA, mientras que el fact-checking automático registró una exactitud del 82% pero una baja especificidad (8%), denotando la insuficiencia de emplear el propio LLM como único filtro verificador; finalmente, el costo promedio de las consultas fue de 1,65 USD por estudiante. La investigación concluyó que los agentes RAG embebidos en entornos virtuales de aprendizaje potencian el estudio autónomo y descongestionan los foros de dudas, recomendando explorar modelos de lenguaje de código abierto autoalojados para mitigar la dependencia económica de APIs propietarias.

Neupane et al. (2024) desarrollaron y evaluaron empíricamente BARKPLUG v.2, un sistema integral de chatbot basado en modelos de lenguaje masivos y pipelines de Generación Aumentada por Recuperación (RAG), concebido para centralizar y democratizar el acceso a la información académica, administrativa y de servicios en la Mississippi State University (Estados Unidos). La arquitectura del asistente se alimentó mediante un rastreador web multihilo desarrollado con la librería Scrapy que recopiló y normalizó contenidos provenientes de 42 dependencias universitarias (incluyendo departamentos de ingeniería, admisiones, becas, ayuda financiera, alojamiento, biblioteca y seguridad del campus); la información depurada se estructuró a través del divisor `RecursiveCharacterTextSplitter` con fragmentos de 8000 caracteres y un solapamiento de 1200 caracteres, vectorizándose con el modelo `text-embedding-3-large` de OpenAI y almacenándose en la base de datos vectorial ChromaDB bajo una búsqueda por umbral de similitud mínima. La generación de respuestas se implementó mediante la API de GPT-3.5-Turbo de OpenAI orquestada con LangChain, desplegando la aplicación sobre el framework web Django (Python) con capacidades de autenticación, gestión de historiales y envío de consultas por correo electrónico. La eficacia del sistema se midió mediante una doble aproximación: cuantitativa, aplicando el framework RAGAS sobre preguntas de prueba con respuestas de referencia y de usabilidad subjetiva mediante el cuestionario System Usability Scale (SUS) suministrado a 50 estudiantes de posgrado y pregrado. Como hallazgos cuantitativos más relevantes, BARKPLUG v.2 alcanzó una media armónica global RAGAS de 0,96 sobre 1,0 punto (con valores consistentes de 0,96 a 0,97 entre categorías temáticas), registrando una precisión de contexto entre 0,95 y 0,98, cobertura contextual de 0,96 a 0,99, fidelidad de respuesta de 0,96 a 0,99 y relevancia entre 0,96 y 0,99; en la evaluación de extremo a extremo, el sistema obtuvo un 0,8923 en exactitud de respuesta (*answer correctness*) para recursos universitarios y un 0,8434 en similitud semántica para programas de ingeniería, mientras que la usabilidad percibida arrojó un puntaje medio SUS de 67,75 puntos, confirmando un nivel de usabilidad práctico y satisfactorio. Los autores concluyeron que la articulación de RAG multidepartamental elimina los fallos de desactualización y alucinación característicos de los modelos LLM estándar aislados, recomendando para etapas posteriores incorporar reconocimiento automático de voz (ASR), soporte multilingüe y técnicas de compresión de contexto *map-reduce*.

Kumar et al. (2026) desarrollaron y evaluaron STAIR (*STructure Aware Information Retriever*), un sistema avanzado de recuperación de información basado en modelos de lenguaje de gran escala (LLM) que indexa y recupera secciones documentales aprovechando la estructura global y jerárquica de la tabla de contenidos (ToC) de textos extensos, abordando las limitaciones de pérdida de contexto (*lost in the middle*) y fragmentación arbitraria de las arquitecturas tradicionales de Generación Aumentada por Recuperación (RAG). Para validar la propuesta, los investigadores construyeron el benchmark multidominio SearchTome a partir de 18 libros extensos pertenecientes a seis áreas del conocimiento (Educación, Finanzas, Derecho, Medicina, Ciencias Naturales y Ciencias Sociales), extrayendo sus índices temáticos mediante PyMuPDF y generando consultas sintéticas pareadas con el modelo Mixtral 8x7B. El flujo de STAIR se implementó adaptando el modelo Mistral Instruct v0.2 mediante ajuste fino supervisado con adaptadores LoRA ($r = 16$, $\alpha = 32$) sobre ventanas de contexto de hasta 14 000 tokens (concatenando el ToC completo con la consulta, $q + ToC_D$), aplicando durante la inferencia una técnica de decodificación restringida que limita la salida exclusivamente a los nodos hoja válidos de la estructura. En la evaluación sobre SearchTome, STAIR alcanzó un Recall@1 de 82,6%, un Recall@3 de 90,8% y un nDCG@3 de 87,5%, superando de forma estadísticamente significativa ($p < 0,05$ en pruebas de aleatorización en los seis dominios evaluados) al modelo base de índice diferenciable DSI (76,9% en Recall@1, logrando una ganancia del +7,4%), así como a DPR con NV-Embed-v2 (68,7%), BM25 en ElasticSearch (59,5%) y Mistral sin entrenar (13,8%). Asimismo, los estudios de ablación revelaron que el anclaje estructural del ToC redujo la tasa de error a 18,67% con una proporción de alucinación de secciones inexistentes inferior al 0,05% (frente a 3,25% en DSI y 23,86% en Mistral base), demostrando un rendimiento robusto incluso en nodos con escasos ejemplos de entrenamiento. Los autores concluyeron que el uso de estructuras de contenido globales como unidades de recuperación supera las deficiencias del particionado ciego por longitud de texto (*chunking* plano), garantizando una recuperación semántica de alta precisión para sistemas de diálogo y agentes de consulta sobre literatura técnica extensa.

Zheng et al. (2023) desarrollaron y validaron empíricamente el paradigma *LLM-as-a-Judge*, una metodología automatizada que emplea modelos de lenguaje de gran escala (LLM) de frontera como evaluadores sustitutos del juicio humano para medir la calidad conversacional y la capacidad de seguimiento de instrucciones en asistentes virtuales, abordando la desconexión de los benchmarks tradicionales de preguntas cerradas (como MMLU y HELM) respecto a las preferencias reales de los usuarios. Para fundamentar el marco de evaluación, los autores crearon dos nuevos entornos de prueba: MT-bench, una batería de 80 preguntas complejas de múltiples turnos articulada en ocho categorías temáticas (redacción, *roleplay*, extracción, razonamiento, matemáticas, código, ciencias STEM y humanidades); y Chatbot Arena, una plataforma comunitaria de evaluación anónima a ciegas (*crowdsourced*) en la cual los usuarios interactúan en paralelo con dos modelos y votan por la mejor respuesta. En el plano metodológico, se formalizaron tres modalidades de arbitraje (comparación por pares, asignación directa de puntuación en escala del 1 al 10 y evaluación guiada por respuestas de referencia), diseñando técnicas de mitigación frente a sesgos recurrentes: permutación de respuestas para corregir el sesgo de posición (*swapping positions*), pruebas contra el sesgo de verbosidad excesiva y el uso de prompting con cadena de pensamiento (*Chain-of-Thought*) que redujo los fallos de calificación en problemas lógicos y matemáticos del 70% al 15%. La validación del sistema se contrastó analizando 3000 votos emitidos por 58 evaluadores humanos de nivel experto en MT-bench y una muestra representativa de 3000 juicios sobre un repositorio superior a los 30 000 enfrentamientos en Chatbot Arena. Como hallazgos cuantitativos primordiales, GPT-4 demostró una concordancia del 85% frente a los evaluadores humanos en decisiones sin empate, superando la concordancia interna registrada entre los propios humanos (81%) y alcanzando un 87% de correlación en las votaciones del Arena; adicionalmente, en las discrepancias entre humanos y el modelo, los evaluadores consideraron razonables las justificaciones explicativas de GPT-4 en el 75% de los casos y modificaron su postura inicial en un 34%. En las pruebas de resistencia a la longitud artificial, GPT-4 exhibió una tasa de error de solo 8,7% (frente a 91,3% en GPT-3.5 y Claude-v1), liderando la clasificación de MT-bench con un promedio de 8,99 sobre 10 puntos en contraste con GPT-3.5 (7,94) y modelos abiertos como Vicuna-13B (6,39). Los autores concluyeron que el uso de LLMs avanzados como jueces proporciona una alternativa rigurosa, explicable y altamente escalable para aproximar la evaluación humana en interacciones abiertas, validando su implementación como un estándar robusto para medir la efectividad y alineación de los chatbots conversacionales.

Sarthi et al. (2024) desarrollaron y evaluaron experimentalmente RAPTOR (*Recursive Abstractive Processing for Tree-Organized Retrieval*), un novedoso sistema de indexación y recuperación jerárquico diseñado para potenciar modelos de lenguaje en arquitecturas de Generación Aumentada por Recuperación (RAG) sobre documentos extensos, resolviendo la pérdida de comprensión holística y la incapacidad de razonamiento multietapa de las técnicas convencionales basadas en fragmentación corta y contigua (*chunking* plano). La propuesta metodológica consistió en construir una estructura de árbol ascendente (*bottom-up*) a partir de fragmentos base de 100 tokens que preservan la coherencia oracional, vectorizados mediante el codificador SBERT (`multi-qa-mpnet-base-cos-v1`); dichos segmentos fueron agrupados mediante un algoritmo de agrupamiento suave (*soft clustering*) basado en Modelos de Mezcla Gaussiana (GMM) con reducción de dimensionalidad por UMAP y selección óptima por el Criterio de Información Bayesiano (BIC), para luego generar resúmenes abstractivos de cada clúster empleando GPT-3.5-Turbo (con una tasa de compresión media del 72%) y repetir recursivamente el proceso de re-incrustación hasta alcanzar la raíz. Para la recuperación en inferencia, los autores implementaron el método de árbol colapsado (*collapsed tree*), el cual aplana la jerarquía y compara la consulta simultáneamente contra todos los nodos y resúmenes mediante similitud de coseno y búsqueda vectorial rápida con FAISS hasta un umbral de 2000 tokens. La solución se evaluó en tres exigentes conjuntos de datos para textos voluminosos (QuALITY, QASPER y NarrativeQA) acoplada a tres modelos lectores (UnifiedQA 3B, GPT-3 y GPT-4). Como resultados sobresalientes, RAPTOR junto a GPT-4 fijó un nuevo récord en el benchmark QuALITY al alcanzar una precisión global del 82,6% (superando en 20,3 puntos porcentuales absolutos al mejor registro previo de 62,3%) y un 76,2% en el subconjunto desafiante *QuALITY-HARD* (superando por 21,5% al estado del arte CoLISA); en QASPER, logró una puntuación F1 líder de 55,7%, batiendo a recuperadores densos (DPR) y léxicos (BM25) por márgenes de hasta 4,5 y 10,2 puntos; asimismo, en NarrativeQA obtuvo un récord METEOR de 19,10%. Los estudios de ablación constataron que entre el 18,5% y el 57,36% de los nodos recuperados correspondieron a resúmenes de capas no hojas, demostrando además un escalado estrictamente lineal en tiempo y consumo de tokens para textos de hasta 78 000 tokens procesados en hardware de consumo. Los investigadores concluyeron que articular representaciones recursivas a distintos niveles de abstracción semántica permite a los asistentes virtuales responder con precisión tanto a dudas temáticas complejas como a detalles puntuales, consolidando a RAPTOR como un referente esencial para optimizar la recuperación contextual en chatbots institucionales y educativos.

La síntesis crítica de los antecedentes examinados pone de manifiesto una brecha metodológica y tecnológica en la literatura disponible. En el ámbito nacional, la mayoría de investigaciones previas se restringen al empleo de chatbots basados en árboles de decisión estáticos o flujos basados en reglas comerciales, los cuales carecen de la flexibilidad semántica requerida para interpretar la diversidad del lenguaje natural estudiantil. Por su parte, los estudios que implementan arquitecturas generativas o sistemas de Generación Aumentada por Recuperación (RAG) convencionales suelen recurrir a esquemas de fragmentación plana (*flat chunking*), los cuales resultan altamente vulnerables a la pérdida de contexto normativo y a la fragmentación de manuales técnicos extensos. De manera concluyente, ninguna de las investigaciones reportadas ha contrastado de forma empírica y controlada el desempeño de modelos adaptados mediante ajuste fino eficiente con LoRA en entornos de borde (*edge computing*) frente a arquitecturas de recuperación jerárquica guiadas por tablas de contenido (Sipán-STAIR) para optimizar la exactitud fáctica en operaciones de soporte de TI universitario. Es precisamente en la resolución rigurosa de este vacío donde radica la contribución científica y práctica del presente estudio.

## 2.2. Bases teóricas

Las bases teóricas que sustentan la presente investigación se articulan en cuatro ejes conceptuales y tecnológicos complementarios que fundamentan la concepción, el entrenamiento, la arquitectura de recuperación y la validación del asistente conversacional para las operaciones de TI de la institución bajo estudio. En primer término, se examinan los fundamentos de la gestión de servicios de tecnologías de la información (ITSM), los canales digitales de autoservicio estudiantil y los modelos de calidad del soporte técnico. En segundo lugar, se desarrollan los principios de la inteligencia artificial, el procesamiento del lenguaje natural, las métricas de evaluación de modelos de lenguaje, la arquitectura Transformer, el ajuste fino eficiente mediante LoRA, la Generación Aumentada por Recuperación jerárquica (Sipán-STAIR) y la evaluación automatizada guiada por referencias. Finalmente, se fundamentan las bases computacionales del entorno de inferencia local en el borde y los estándares de arquitectura, seguridad y despliegue continuo de software web.

### 2.2.1. Bases teóricas de Operaciones de TI en Educación Superior

La Gestión de Servicios de Tecnologías de la Información (ITSM, por sus siglas en inglés *Information Technology Service Management*) constituye el marco estratégico y operativo que alinea la provisión de infraestructura tecnológica con los objetivos institucionales y académicos de las organizaciones de educación superior. En los entornos universitarios contemporáneos, la creciente dependencia de sistemas de información académica, plataformas de matrícula y aulas virtuales exige una gestión formal de las operaciones de TI orientada a garantizar la disponibilidad continua, la integridad operativa y la satisfacción de la comunidad universitaria. Como demuestran Palilingan y Batmetan (2018), la ausencia de procesos sistemáticos de gestión operativa en sistemas de información académica desencadena la acumulación de incidencias no resueltas que degradan la calidad del servicio educativo. Al adoptar las directrices operativas del marco ITIL (*Information Technology Infrastructure Library*), los autores evidenciaron que el 84,5% de las incidencias operativas en sistemas académicos pueden resolverse con rapidez y pertinencia mediante flujos estandarizados, mientras que el 15,5% restante se canaliza hacia niveles especializados de escalamiento para evitar fallos sistémicos mayores. En consecuencia, la fundamentación teórica de las operaciones de TI en la educación superior demanda transitar de esquemas reactivos de soporte hacia modelos gobernados por procesos rigurosos que optimicen la asignación de recursos y aseguren la continuidad del servicio frente a picos de demanda.

#### 2.2.1.1. Gestión de servicios e incidencias de TI (ITSM / Help Desk)

La gestión de incidencias representa uno de los procesos nucleares dentro del ciclo de vida de las operaciones de servicios de TI, cuyo propósito primordial es restaurar la operatividad normal del servicio en el menor tiempo posible y minimizar el impacto adverso en las actividades institucionales. De acuerdo con Ibrahim y Hamarash (2025), el marco ITSM se define formalmente como un conjunto articulado de procesos, documentación técnica y mejores prácticas requeridas para gobernar los servicios de tecnologías de la información de manera eficaz y medible. En los centros de soporte universitario (*Service Desks* o mesas de ayuda), la implementación de este marco se estructura sobre las fases normativas de ITIL: registro inicial del incidente, categorización temática, priorización basada en urgencia e impacto, diagnóstico preliminar, resolución técnica y cierre documentado (Palilingan & Batmetan, 2018). Asimismo, evaluaciones de madurez en la adopción de ITIL v3 en instituciones de educación superior revelan que la falta de estandarización en la recepción de solicitudes genera demoras críticas y sobrecarga en el personal técnico (Rahmana, 2025). La literatura especializada coincide en que la formalización de mesas de ayuda mediante flujos estandarizados de gestión de incidencias no solo reduce la tasa de reincidencia de problemas operativos, sino que incrementa significativamente la transparencia y trazabilidad del soporte brindado a estudiantes y docentes.

#### 2.2.1.2. Problemática de atención y demanda asistencial en la institución evaluada

Las mesas de ayuda y dependencias de soporte técnico en instituciones universitarias enfrentan cuellos de botella operativos agudos originados por la volumetría masiva de consultas durante hitos clave del calendario académico, tales como los periodos de matrícula, el registro de asignaturas, los vencimientos de pensiones y las evaluaciones finales. La experiencia del usuario (UX) se posiciona como el criterio central de evaluación de la eficacia de los servicios de soporte de TI, viéndose severamente menoscabada cuando los canales de atención tradicionales (ventanillas presenciales, teléfonos o correos electrónicos) colapsan ante solicitudes concurrentes (Babar et al., 2025). En su revisión sistemática sobre la colaboración entre humanos e inteligencia artificial en servicios de soporte de TI, Babar et al. (2025) señalan que la saturación de los canales asistenciales genera tiempos excesivos de primera respuesta, fatiga cognitiva en el personal técnico de soporte y demoras prolongadas en la resolución de incidencias. En este contexto, la problemática asistencial constatada en la universidad privada bajo estudio refleja este fenómeno estructural, donde el personal técnico debe destinar un porcentaje sustancial de su jornada laboral a absolver consultas repetitivas de primer nivel (*Tier-1*), restando capacidad operativa para atender incidentes críticos de infraestructura de red o fallos de servidores. Por ende, la literatura fundamenta que la automatización conversacional y la colaboración sinérgica entre modelos inteligentes y operadores humanos representa la solución idónea para descongestionar el flujo de tickets y optimizar la experiencia asistencial universitaria.

#### 2.2.1.3. Canales digitales de autoservicio estudiantil

La incorporación de canales digitales de autoservicio en instituciones de educación superior responde a la necesidad de trasladar consultas operativas rutinarias desde mostradores presenciales hacia interfaces conversacionales disponibles de forma ininterrumpida durante las 24 horas del día (Promsiri et al., 2025). En el contexto universitario, la evidencia empírica demuestra que la satisfacción y la intención de uso continuo hacia asistentes basados en inteligencia artificial dependen directamente de la eficiencia percibida para ahorrar tiempo en tareas cotidianas, la facilidad de uso y la utilidad práctica del canal (Yu et al., 2024). Asimismo, Gelibolu (2026) comprobó mediante un modelo integrado TAM–ISSM en estudiantes universitarios (N = 303) que la calidad e integridad de la información constituye el predictor dominante de la satisfacción estudiantil (β = 0,789; p < 0,001; R² = 0,766), evidenciando que la facilidad técnica para interactuar con un chatbot resulta insuficiente si las respuestas carecen de rigor informativo o incurren en alucinaciones.

En el contexto universitario contemporáneo, los asistentes conversacionales inteligentes representan una evolución cualitativa frente a portales estáticos de preguntas frecuentes o formularios de tickets unidireccionales. Tal como documentan Adamopoulou y Moussiades (2020) así como Okonkwo y Ade-Ibijola (2021), la adopción de chatbots institucionales permite democratizar el acceso a información académica y procedimental mediante lenguaje natural, reduciendo la sobrecarga administrativa de las mesas de ayuda durante hitos críticos de demanda concurrente. En convergencia con los hallazgos de Babar et al. (2025) sobre colaboración entre humanos e inteligencia artificial en soporte de TI, un canal digital de autoservicio bien diseñado absorbe los requerimientos repetitivos de primer nivel (*Tier-1*) y reserva la capacidad cognitiva del equipo técnico para la atención de incidentes de infraestructura de mayor complejidad.

#### 2.2.1.4. Calidad del servicio de soporte y tiempos de respuesta

La calidad del servicio en las operaciones de soporte tecnológico universitario depende de la correspondencia entre las expectativas de los usuarios finales y el desempeño efectivamente percibido en cada interacción. En el dominio específico de los servicios asistidos por chatbots, Promsiri et al. (2025) operacionalizan la calidad del servicio a través de cinco dimensiones fundamentales: tangibilidad (diseño y presentación profesional de la interfaz), fiabilidad (entrega consistente de información correcta y libre de errores), capacidad de respuesta (prontitud, pertinencia y adaptabilidad ante consultas diversas), seguridad (confianza derivada de respuestas precisas y fundamentadas) y empatía (atención personalizada a las necesidades del usuario). Complementariamente, su evaluación empírica sobre usuarios de chatbots para obtención de información y reporte de incidencias demostró que la calidad del servicio (β = 0,546; p < 0,001) y la calidad de la información (β = 0,320; p < 0,001) explican conjuntamente el 61,6% de la varianza en la satisfacción del usuario, resultados convergentes con Gelibolu (2026) respecto al papel crítico de la confiabilidad informativa en entornos universitarios.

Desde la perspectiva operativa de la gestión de servicios, el marco ITIL 4 (AXELOS, 2019) define indicadores temporales críticos para monitorear la eficiencia de la mesa de ayuda, destacando el Tiempo de Primera Respuesta (*First Response Time*, FRT), entendido como el intervalo transcurrido desde el registro de la consulta hasta la recepción de una orientación inicial útil, así como el Tiempo Medio de Resolución (*Mean Time to Resolve*, MTTR), que mide el tiempo total hasta el cierre efectivo del requerimiento. En el ámbito de asistentes conversacionales, Promsiri et al. (2025) identificaron la prontitud de respuesta durante la interacción (media de 4,01) y la entrega oportuna de información cuando se necesita (media de 3,79) como los factores más influyentes en la satisfacción, en convergencia con Yu et al. (2024), quienes confirmaron que la eficiencia temporal impulsa fuertemente la utilidad percibida (β = 0,951; p < 0,001) y esta a su vez la satisfacción estudiantil (β = 0,732; p < 0,001). Por consiguiente, Serrano et al. (2021) destacan que la automatización estandarizada del primer contacto mediante sistemas conversacionales reduce drásticamente el FRT y homogeniza la calidad asistencial en organizaciones educativas.

Para cuantificar de forma estandarizada la usabilidad percibida por el usuario final al interactuar con un sistema digital de soporte, la ingeniería de usabilidad emplea ampliamente la Escala de Usabilidad del Sistema (*System Usability Scale*, SUS), instrumento psicométrico desarrollado por Brooke (1996) bajo una estructura de diez ítems evaluados en una escala tipo Likert de cinco puntos que oscila entre 1 (*totalmente en desacuerdo*) y 5 (*totalmente de acuerdo*). Con el propósito de controlar el sesgo de aquiescencia y fomentar una lectura reflexiva de cada reactivo, la escala alterna cinco afirmaciones redactadas en sentido positivo (ítems impares) con cinco afirmaciones en sentido negativo (ítems pares) (Brooke, 1996; Mol et al., 2020). La puntuación global estandarizada en un rango de 0 a 100 puntos se obtiene convirtiendo cada respuesta según su polaridad: a cada ítem impar se le resta una unidad (*x* − 1) y cada ítem par se resta de cinco (5 − *x*); posteriormente, la suma de las diez contribuciones individuales (rango de 0 a 40) se multiplica por un factor de 2,5 (Brooke, 1996; Khan et al., 2025; Lorincz et al., 2026). Estudios psicométricos recientes confirman una elevada consistencia interna de la escala en sistemas web y aplicaciones digitales de servicio, con coeficientes alfa de Cronbach comprendidos entre 0,86 y 0,91 y valores omega de McDonald entre 0,89 y 0,91 (Khan et al., 2025; Mol et al., 2020).

En cuanto a su baremo normativo de interpretación, un puntaje SUS de 68 puntos representa el promedio referencial correspondiente al percentil 50 de la industria: puntuaciones superiores a 68 evidencian una usabilidad aceptable y por encima del promedio; valores a partir de 70 puntos se asocian con un desempeño calificado como bueno (grado C+ o superior en la escala de aceptabilidad); y puntuaciones inferiores a 50 indican deficiencias severas de usabilidad inaceptables para despliegue productivo (Khan et al., 2025; Lorincz et al., 2026). Aunque la investigación factorial confirmatoria reconoce que el cuestionario puede desglosarse en dos factores correlacionados de usabilidad (ocho ítems) y facilidad de aprendizaje (ítems 4 y 10), la evidencia psicométrica respalda el uso de la puntuación compuesta global unidimensional como indicador robusto de usabilidad general del sistema (Khan et al., 2025; Mol et al., 2020). No obstante, dado que la escala SUS fue concebida para interfaces genéricas y no captura por sí sola dimensiones específicas del diálogo inteligente como la calidad informativa o la pertinencia semántica (Ma et al., 2026), en la evaluación de asistentes conversacionales universitarios resulta pertinente complementarla con mediciones directas de satisfacción del usuario final (Gelibolu, 2026; Yu et al., 2024) y auditorías objetivas de exactitud fáctica.

### 2.2.2. Bases teóricas de Inteligencia Artificial y Procesamiento de Lenguaje Natural

El Procesamiento de Lenguaje Natural (PLN) comprende el conjunto de teorías computacionales, representaciones matemáticas y algoritmos orientados a capacitar a los sistemas informáticos para analizar, interpretar y generar lenguaje humano con coherencia contextual y semántica (Jurafsky & Martin, 2025). Históricamente, la disciplina transitó desde sistemas simbólicos basados en reglas gramaticales y gramáticas formales hacia modelos estadísticos probabilísticos y posteriormente hacia representaciones vectoriales distribuidas entrenadas sobre grandes corpus textuales. Con la irrupción del aprendizaje profundo (*Deep Learning*), descrito formalmente por Goodfellow et al. (2016), las arquitecturas secuenciales basadas en redes neuronales recurrentes (RNN y LSTM) permitieron modelar dependencias temporales, aunque exhibieron severas limitaciones de paralelización y pérdida de contexto en secuencias extensas. La formulación de la arquitectura Transformer basada íntegramente en mecanismos de autoatención (Vaswani et al., 2017) superó estos cuellos de botella computacionales y consolidó el paradigma actual de la inteligencia artificial generativa conversacional (Jurafsky & Martin, 2025).

#### 2.2.2.1. Inteligencia Artificial y Machine Learning

Dentro de la taxonomía de la inteligencia artificial, el aprendizaje automático (*Machine Learning*) agrupa los métodos computacionales capaces de extraer patrones regulares a partir de datos empíricos sin requerir programación explícita para cada regla de decisión (Goodfellow et al., 2016). En el aprendizaje automático clásico, tanto bajo esquemas supervisados como no supervisados, el desempeño del modelo depende estrechamente de la calidad de las representaciones o características diseñadas manualmente por especialistas del dominio. Esta dependencia motivó la consolidación del aprendizaje profundo, el cual resuelve la extracción de atributos mediante jerarquías multicapa de representaciones no lineales en las que conceptos complejos se construyen progresivamente a partir de representaciones más simples (Goodfellow et al., 2016).

En las tareas de lenguaje natural, la transición hacia el modelado generativo autorregresivo permitió entrenar modelos neuronales que estiman la distribución de probabilidad condicional del siguiente token dado todo el contexto precedente (Jurafsky & Martin, 2025). A diferencia de los clasificadores discriminativos convencionales restringidos a categorías discretas predefinidas, los modelos generativos preentrenados a gran escala adquieren capacidad para seguir instrucciones complejas, mantener coherencia en diálogos multiturno y adaptar su estilo discursivo mediante técnicas de ajuste fino supervisado o integración con sistemas de recuperación documental externa.

#### 2.2.2.2. Métricas de Evaluación de Modelos de Lenguaje

La validación científica de asistentes conversacionales basados en modelos de lenguaje de gran escala aplicados a dominios normativos cerrados exige un enfoque de evaluación multidimensional que trascienda las métricas de superposición léxica superficial como BLEU o ROUGE (Zheng et al., 2023). En entornos de soporte técnico universitario, una respuesta puede compartir alta similitud terminológica con la normativa institucional y aun así invertir una condición reglamentaria crítica. En consecuencia, resulta indispensable articular tres familias complementarias de métricas: indicadores categóricos de exactitud fáctica sustentados en matrices de confusión y rúbricas guiadas por referencia (Fawcett, 2006; Zheng et al., 2023), métricas de seguridad generativa orientadas a cuantificar tasas de alucinación y omisión (Dahl et al., 2024; Asgari et al., 2025) y métricas formales de recuperación de información para auditar la pertinencia del contexto recuperado (Manning et al., 2008).

##### a. Matriz de confusión y Exactitud Fáctica (C / P / I)

La matriz de confusión constituye la estructura analítica fundamental para evaluar el desempeño de modelos clasificadores mediante el contraste cruzado entre las etiquetas predichas y las clases reales de referencia, desglosando verdaderos positivos, falsos positivos, verdaderos negativos y falsos negativos para derivar métricas de exactitud, sensibilidad y precisión (Fawcett, 2006). Al trasladar este rigor evaluativo a la auditoría de respuestas abiertas en lenguaje natural mediante el protocolo *Reference-Guided LLM-as-a-Judge* formulado por Zheng et al. (2023), el veredicto respecto a la respuesta canónica certificada (*ground truth*) se discretiza en una rúbrica categórica ordinal de tres niveles mutuamente excluyentes: Correcta (`C`, equivalente a `1,0` punto), cuando la respuesta entrega el dato fáctico exacto y suficiencia operativa completa conforme a la fuente oficial con citas verificadas; Parcial (`P`, equivalente a `0,5` puntos), cuando ofrece orientación coherente pero omite un paso secundario sin incurrir en falsedad grave; e Incorrecta (`I`, equivalente a `0,0` puntos), cuando genera una alucinación fáctica, contradice la normativa vigente o emite una evasiva inoperante.

A partir de esta escala ponderada sobre un banco de pruebas estructurado de $N = 50$ casos representativos, la exactitud fáctica global porcentual del sistema se calcula formalmente como: Exactitud Fáctica Global (%) = (Σ Puntos Obtenidos / (N × 1,0)) × 100. Esta formulación permite discriminar con rigor cuantitativo la suficiencia operativa real de arquitecturas generativas puras frente a sistemas asistidos por recuperación documental jerárquica, registrando en una matriz comparativa paralela tanto el acierto fáctico como la severidad de las desviaciones normativas.

##### b. Métricas de Generación y Tasa de Alucinación

En los sistemas conversacionales y modelos de lenguaje de gran escala aplicados a dominios cerrados, la evaluación de la calidad generativa no puede limitarse a métricas léxicas tradicionales (como BLEU o ROUGE), resultando indispensable cuantificar rigurosamente la fidelidad fáctica y la tasa de alucinación (*hallucination rate*). La alucinación se define formalmente como la generación de información verosímil y gramaticalmente correcta pero fácticamente errónea, desactualizada o carente de sustento en las fuentes documentales de referencia. En un estudio sistemático sobre el comportamiento de modelos generativos avanzados en dominios reglamentarios, Dahl et al. (2024) demostraron que los LLMs sin anclaje documental presentan alucinaciones en al menos el 58% de las interacciones, exhiben dificultades severas para anticipar o predecir sus propios errores y tienden a aceptar de forma acrítica premisas incorrectas formuladas por los usuarios. Para abordar esta vulnerabilidad en entornos normativos y de misión crítica, Asgari et al. (2025) formalizaron un marco integral de auditoría de seguridad para modelos de lenguaje respaldado en la plataforma CREOLA, el cual evaluó una taxonomía de errores sobre 12 999 oraciones anotadas por especialistas para cuantificar paralelamente la tasa de alucinación (*hallucination rate*, logrando restringirla al 1,47%) y la tasa de omisión de información crítica (*omission rate*, 3,45%). La aplicación de estas métricas en sistemas de soporte universitario resulta imperativa, dado que la emisión de respuestas alucinadas respecto a normativas de matrícula, montos de trámites o plazos reglamentarios acarrea perjuicios administrativos directos para el estudiante y compromete la confiabilidad institucional del asistente virtual.

##### c. Métricas de Recuperación de Información (Recall@K y Precisión)

En los sistemas de Generación Aumentada por Recuperación, la calidad final de la respuesta generada está condicionada directamente por la eficacia de la etapa previa de búsqueda documental. Siguiendo las formulaciones matemáticas canónicas de Manning et al. (2008), la métrica *Precision@K* cuantifica la proporción de fragmentos o documentos recuperados dentro de las primeras $K$ posiciones que resultan efectivamente relevantes para la consulta formulada, evaluando la pureza del conjunto contextual entregado al modelo generador. Complementariamente, *Recall@K* mide la fracción del total de documentos relevantes existentes en el corpus que logran ser capturados dentro de los primeros $K$ resultados devueltos, constituyendo un indicador crítico para garantizar que ningún artículo o requisito reglamentario indispensable quede excluido de la ventana de contexto.

Adicionalmente, Manning et al. (2008) formalizan métricas sensibles al ordenamiento jerárquico de los resultados, entre las que destacan el Rango Recíproco Medio (*Mean Reciprocal Rank*, MRR), que promedia el inverso de la posición en que aparece el primer documento pertinente, así como la Ganancia Acumulada Descontada Normalizada (*nDCG@K*), que asigna mayor peso a los pasajes altamente relevantes ubicados en las posiciones iniciales mediante un descuento logarítmico posicional. Como señalan Gao et al. (2023), Sarthi et al. (2024) y Kumar et al. (2026), el seguimiento conjunto de *Recall@K*, *Precision@K* y *nDCG@K* resulta determinante para validar estrategias de poda de árbol de contenidos y reordenamiento semántico (*reranking*) en arquitecturas RAG avanzadas como Sipán-STAIR.

#### 2.2.2.3. Arquitectura Transformer y Mecanismo de Autoatención

La arquitectura Transformer, introducida por Vaswani et al. (2017), revolucionó el campo del Procesamiento de Lenguaje Natural al prescindir totalmente de estructuras recurrentes y convolucionales, fundamentando su capacidad de representación exclusivamente en mecanismos de autoatención (*self-attention*). El componente central de esta formulación es la atención por producto escalar escalado (*Scaled Dot-Product Attention*), la cual calcula la compatibilidad entre una consulta (*Query*, Q), un conjunto de claves (*Key*, K) y valores (*Value*, V) escalados mediante la raíz cuadrada de su dimensión para prevenir la saturación del gradiente. La extensión a autoatención multicabezal (*Multi-Head Attention*) proyecta linealmente las consultas, claves y valores en múltiples subespacios de representación independientes, permitiendo que el modelo atienda conjuntamente a información contextual proveniente de distintas posiciones y relaciones sintáctico-semánticas. En un análisis empírico riguroso sobre el funcionamiento interno de la autoatención multicabezal, Voita et al. (2019) demostraron que los diferentes cabezales de atención se especializan funcionalmente en tareas lingüísticas concretas (tales como dependencias sintácticas directas o seguimiento de palabras adyacentes), mientras que una proporción sustancial de cabezales redundantes puede ser podada sin degradar el rendimiento del modelo (por ejemplo, podando 38 de 48 cabezales en el codificador con una pérdida marginal de solo 0,15 puntos BLEU). Complementariamente, investigaciones arquitectónicas avanzadas como Transformer in Transformer (Han et al., 2021) evidencian que el principio de autoatención anidada y multicabezal puede extenderse a representaciones atómicas jerárquicas con alta eficiencia computacional, validando la solidez matemática y la versatilidad de la autoatención para capturar dependencias de largo alcance en corpus documentales extensos.

#### 2.2.2.4. Modelos de Lenguaje de Gran Escala (LLMs) y Modo de Razonamiento

Los Modelos de Lenguaje de Gran Escala (LLMs) son arquitecturas neuronales basadas en decodificadores Transformer preentrenadas sobre corpus masivos de texto mediante aprendizaje autosupervisado para adquirir amplias capacidades de comprensión semántica, seguimiento de instrucciones y síntesis discursiva (Vaswani et al., 2017; Jurafsky & Martin, 2025). Paralelamente a los modelos propietarios de gran escala alojados en la nube, han emergido familias de modelos abiertos ligeros y compactos derivadas de investigación de frontera, como la familia Gemma (Gemma Team, 2024), cuya eficiencia paramétrica viabiliza la adaptación y el despliegue en hardware de cómputo local o servidores dedicados manteniendo sólidos estándares de coherencia lingüística.

Sin embargo, los modelos autorregresivos estándar tienden a cometer errores lógicos cuando emiten respuestas inmediatas ante consultas procedimentales con múltiples restricciones condicionales. Para superar esta limitación, Wei et al. (2022) demostraron que la elicitación de cadenas de pensamiento (*Chain-of-Thought*) descompone un problema complejo en pasos intermedios explícitos de inferencia antes de formular la conclusión final, elevando sustancialmente la precisión en tareas de razonamiento aritmético, simbólico y lógico. En los LLMs modernos con modo de razonamiento integrado (*thinking process*) y en modelos aumentados con herramientas externas (Mialon et al., 2023), esta capacidad deliberativa permite contrastar los fragmentos normativos recuperados, verificar condiciones de elegibilidad reglamentaria y suprimir contradicciones antes de emitir la respuesta al usuario.

#### 2.2.2.5. Ajuste Fino Eficiente (PEFT) mediante LoRA y Cuantización GGUF

El despliegue práctico de modelos de lenguaje de gran escala en infraestructura computacional local y de consumo enfrenta severas restricciones de memoria de acceso aleatorio (RAM/VRAM) y capacidad de procesamiento. Para viabilizar la adaptación de dominio sin incurrir en los exorbitantes costos computacionales del reentrenamiento completo (*full fine-tuning*), surgieron las técnicas de Ajuste Fino Eficiente en Parámetros (PEFT, por sus siglas en inglés *Parameter-Efficient Fine-Tuning*), entre las cuales destaca la Adaptación de Bajo Rango (LoRA, *Low-Rank Adaptation*) formulada por Hu et al. (2021). LoRA congela los pesos preentrenados originales del modelo e introduce matrices de descomposición de bajo rango en las proyecciones lineales de las capas de atención y capas lineales feed-forward, reduciendo los parámetros entrenables en más del 99% sin menoscabar la calidad representacional del modelo adaptado. En un exhaustivo estado del arte sobre modelos ligeros y eficientes, Chavan et al. (2024) destacan que la combinación de PEFT con cuantización post-entrenamiento a 4 bits (QLoRA) y formatos de compresión binaria como GGUF (*GPT-Generated Unified Format*) optimiza drásticamente la latencia y la huella de memoria durante la inferencia en entornos de computación en el borde (*edge computing*). Asimismo, Wang et al. (2025) fundamentan que el co-diseño coordinado entre algoritmos de bajo rango, entornos de ejecución optimizados y arquitecturas de hardware con memoria unificada permite ejecutar agentes cognitivos inteligentes de forma autosuficiente, confiable y con preservación estricta de la privacidad de los datos, demostrando la viabilidad técnica de alojar asistentes institucionales avanzados directamente en hardware local sin depender de clústeres de servidores externos. Durante el proceso iterativo de ajuste fino supervisado (SFT), la convergencia numérica del modelo se audita mediante la reducción progresiva de la función de pérdida de entropía cruzada (*cross-entropy loss*) sobre los tokens objetivo y la estabilidad de la norma del gradiente (*gradient norm*), verificando el equilibrio entre aprendizaje y generalización para prevenir divergencias de optimización o sobreajuste (*overfitting*) (Goodfellow et al., 2016).

En dominios institucionales especializados donde los historiales reales de tickets de soporte son escasos, presentan información heterogénea o contienen datos personales y credenciales sujetas a restricciones de privacidad, la Generación de Datos Sintéticos (*Synthetic Data Generation*) guiada por documentos oficiales constituye una metodología científicamente respaldada para construir conjuntos de entrenamiento instruccional sin exponer registros sensibles (Barati et al., 2025; Xu et al., 2026; Ziegler et al., 2025). Marcos metodológicos recientes como *CRAFT* (Ziegler et al., 2025), *SearchInstruct* (Barati et al., 2025) y *DS²-Instruct* (Xu et al., 2026) demuestran que la síntesis de pares de instrucción y respuesta fundamentados explícitamente en fragmentos de corpus verificados permite destilar el conocimiento procedimental de modelos docentes hacia modelos compactos, elevando significativamente la adaptación al dominio frente a conjuntos genéricos. Asimismo, la calidad del conjunto sintético puede refinarse mediante ciclos de filtrado y optimización guiada por rúbricas para maximizar la diversidad semántica y la fidelidad normativa (Fan et al., 2026). Este enfoque converge directamente con el principio de conjuntos de datos curados de tamaño compacto (*smaller curated datasets*) propuesto en el marco sostenible CRISP-ML(QS) por Garg y Mittal (2026), según el cual privilegiar la densidad informativa y la calidad verificada de los ejemplos reduce tanto el costo energético del entrenamiento como el riesgo de memorización de ruido.

Desde el punto de vista de la ingeniería de datos, los diálogos sintéticos derivados de los manuales y reglamentos institucionales se serializan habitualmente bajo el esquema conversacional estructurado *ShareGPT* en formato JSONL (*JSON Lines*). Cada registro de este estándar almacena una secuencia ordenada de turnos etiquetados explícitamente según el emisor del mensaje mediante los roles *system* (directivas de comportamiento, tono asistencial y restricciones normativas), *human* (consulta o seguimiento formulado por el usuario) y *gpt* (respuesta esperada fundamentada en la fuente oficial). Esta representación soporta de forma nativa tanto interacciones monoturno como conversaciones multiturno con preservación del historial contextual previo, facilitando la aplicación directa de plantillas de diálogo (*chat templates*) y el enmascaramiento de la pérdida exclusivamente sobre los tokens de respuesta del asistente en plataformas de ajuste fino eficiente como Unsloth (Unsloth AI, 2024).

#### 2.2.2.6. Generación Aumentada por Recuperación (RAG)

La Generación Aumentada por Recuperación (RAG, por sus siglas en inglés *Retrieval-Augmented Generation*) constituye uno de los paradigmas más sólidos y extendidos para mitigar las alucinaciones y resolver el desfase temporal de los modelos de lenguaje de gran escala, combinando la memoria paramétrica del modelo generador con repositorios de conocimiento externo no paramétricos. De acuerdo con las revisiones integrales de Gao et al. (2023) y Zhao et al. (2024), el ecosistema RAG ha evolucionado desde formulaciones iniciales ingenuas (*Naive RAG*) (basadas en indexación plana y búsqueda semántica directa) hacia arquitecturas avanzadas y modulares (*Advanced & Modular RAG*) que incorporan preprocesamiento jerárquico, técnicas de filtrado dinámico, enrutamiento semántico y reordenamiento (*reranking*) de pasajes documentales. A nivel teórico, Mialon et al. (2023) catalogan a los sistemas aumentados como modelos dotados de habilidades de razonamiento y uso de herramientas externas para descomponer tareas complejas en subprocesos verificables. Asimismo, en una revisión sistemática de literatura, Brown et al. (2025) evidencian que los enfoques RAG estructurados y conscientes del contexto superan ampliamente a las arquitecturas generativas aisladas al anclar las respuestas en evidencias documentales explícitas. En este sentido, Farahani y Johansson (2024) descifran la interacción entre la memoria paramétrica del modelo y la memoria no paramétrica recuperada, demostrando experimentalmente que el suministro oportuno de fragmentos relevantes inhibe la generación de información ficticia y prioriza la verdad factual del contexto provisto. En consecuencia, la arquitectura RAG se consolida como el pilar fundamental para asistentes universitarios de soporte de TI, garantizando que cada directiva o respuesta técnica derive exclusivamente de los reglamentos institucionales oficiales.

Operativamente, la recuperación densa en un sistema RAG transforma tanto los fragmentos documentales indexados como la consulta del usuario en incrustaciones vectoriales densas (*dense embeddings*), es decir, vectores numéricos continuos en un espacio semántico de alta dimensionalidad que capturan relaciones de significado más allá de la coincidencia léxica exacta (Gao et al., 2023; Zhao et al., 2024). La relevancia inicial entre la consulta y los pasajes candidatos se estima calculando la similitud de coseno entre sus vectores respectivos; no obstante, debido a que la búsqueda bi-codificadora de primera etapa puede recuperar fragmentos temáticamente afines pero normativamente imprecisos, las arquitecturas modulares incorporan una segunda etapa de reordenamiento semántico (*reranking*) que reevalúa y filtra los candidatos más pertinentes antes de inyectar el contexto final al modelo generador (Gao et al., 2023; Zhao et al., 2024).

#### 2.2.2.7. Arquitectura STAIR (Structure-Aware Information Retriever)

A pesar de las ventajas intrínsecas de RAG, los sistemas convencionales suelen fallar ante textos institucionales extensos debido a dos deficiencias estructurales: el problema de la aguja en el pajar (*needle in a haystack*), donde la fragmentación arbitraria en trozos planos (*flat chunking*) despoja a las oraciones del contexto circundante necesario para su correcta interpretación y la pérdida de la visión global del documento, que impide sintetizar respuestas multietapa (Majri, 2026). Para superar estas limitaciones, surge la recuperación guiada por estructura jerárquica, materializada en arquitecturas que aprovechan la tabla de contenidos (ToC) del documento como un mapa semántico de navegación previa a la recuperación detallada (Majri, 2026; Kumar et al., 2026). En este paradigma se fundamenta STAIR (*STructure-Aware Information Retriever*), desarrollado por Kumar et al. (2026), el cual indexa y recupera secciones documentales completas mediante un esquema de enrutamiento en dos etapas guiado por el árbol ToC. Bajo esta arquitectura, el modelo recibe la consulta articulada con la estructura del índice institucional (q + ToC_D) y ejecuta una poda de ramas irrelevantes en memoria antes de descender hacia los nodos hoja pertinentes. Como demuestran empíricamente Kumar et al. (2026), la navegación estructurada eleva el Recall@1 al 82,6% y reduce la tasa de alucinación a valores inferiores al 0,05%, superando ampliamente a los índices densos convencionales (DPR) y a los motores léxicos basados en BM25. En la presente tesis, la arquitectura adoptada (denominada Sipán-STAIR) adapta este principio al ecosistema documental de soporte de TI de la institución bajo estudio, garantizando que el asistente conversacional localice con precisión milimétrica los reglamentos y guías oficiales sin extraviarse en pasajes inconexos. Al respecto, cabe precisar que mientras el modelo STAIR original de Kumar et al. (2026) opera como un recuperador generativo sustentado en un índice diferenciable sin base de datos vectorial externa, Sipán-STAIR constituye una adaptación híbrida que traslada el principio de poda jerárquica del árbol de contenidos (ToC) hacia un pipeline RAG modular acoplado a indexación vectorial semántica en PostgreSQL mediante la extensión pgvector.

#### 2.2.2.8. Metodología Reference-Guided LLM-as-a-Judge

La evaluación de la calidad de respuesta en asistentes conversacionales orientados a tareas institucionales representa un desafío metodológico complejo, puesto que los benchmarks tradicionales sustentados en preguntas cerradas de opción múltiple (tales como MMLU o HELM) resultan incapaces de medir la coherencia contextual, el tono asistencial y la alineación con las preferencias humanas en diálogos abiertos. Frente a esta limitación, Zheng et al. (2023) introdujeron y validaron el paradigma *LLM-as-a-Judge*, una metodología sistemática que emplea modelos de lenguaje de última generación como árbitros automatizados para evaluar la precisión y exhaustividad de las respuestas generadas por otros modelos. Entre las modalidades formuladas por Zheng et al. (2023), la evaluación guiada por referencias (*Reference-Guided Grading*) destaca como el enfoque de mayor rigor para dominios cerrados, proveyendo al modelo evaluador una respuesta canónica certificada (*ground truth*) elaborada por expertos, acompañada de rúbricas multidimensionales para juzgar corrección fáctica, claridad y ausencia de omisiones. Esta modalidad mitiga de forma contundente los sesgos habituales del arbitraje automático (tales como el sesgo de verbosidad excesiva y el sesgo posicional de orden de presentación), alcanzando una concordancia del 85% frente a juicios emitidos por evaluadores humanos de nivel experto. De este modo, el paradigma *Reference-Guided LLM-as-a-Judge* se fundamenta como un estándar robusto, reproducible y escalable para auditar cuantitativamente la efectividad de asistentes de TI universitarios, permitiendo certificar la fidelidad fáctica del chatbot frente al banco institucional de preguntas y respuestas oficiales.

Como mecanismo de control auxiliar complementario al arbitraje generativo libre, la literatura reciente introduce paradigmas de evaluación estructurada basados en decisiones tipadas (*typed decisions*), materializados en motores de decisión directa como *System One* (Jev) desarrollado por TypeSafe AI (2026) y estudiado empíricamente bajo el enfoque *JEV-as-a-Judge* por Li et al. (2026). A diferencia de un árbitro generativo convencional que produce explicaciones extensas en texto libre, un evaluador de solo decisión restringe la salida a un contrato tipado estricto (primitivas *Choice* para clasificación discreta, *Noul* para juicios binarios y *Score* para escalas ordinales) devolviendo una distribución calibrada de probabilidades sobre las etiquetas permitidas junto con un índice escalar de confianza (*q* = max *p*) (Li et al., 2026; TypeSafe AI, 2026). En una evaluación sistemática sobre 5172 juicios de referencia frente a dieciséis árbitros generativos y modelos de recompensa con adjudicación humana a ciegas, Li et al. (2026) comprobaron que Jev alcanzó un 100% de validez de contrato, una latencia mediana de 0,15 s y un costo equivalente al 0,36% de un juez razonador de frontera, situándose en detección de alucinaciones (*HaluEval*) a 1,1 puntos porcentuales bajo etiquetas originales (87,3% frente a 88,4%) y a 2,5 puntos bajo adjudicación humana (95,8% frente a 98,3%), mientras que el enrutamiento en cascada por umbral de confianza superó al juez razonador en 0,9 puntos porcentuales sobre 1610 pares reservados con el 41% del costo. Asimismo, los autores delimitan su envolvente operativa al advertir que el desempeño de un evaluador de solo decisión disminuye en tareas que exigen derivación simbólica multipaso (como matemática, programación o lógica formal) o prosa abierta sin referencia, lo cual justifica metodológicamente emplear TypeSafe AI Jev en la presente investigación exclusivamente como validación experimental auxiliar sobre veredictos tipados en complemento al arbitraje principal *Reference-Guided LLM-as-a-Judge*.

### 2.2.3. Bases teóricas de Hardware y Entorno de Inferencia

La proliferación de modelos de inteligencia artificial y su creciente demanda de recursos de cómputo han impulsado una transformación de los paradigmas de despliegue, promoviendo arquitecturas híbridas que combinan la potencia de modelos de frontera en la nube con esquemas de Inteligencia en el Borde (*Edge Intelligence*). De acuerdo con la formulación teórica de Zhou et al. (2019), la inteligencia en el borde fusiona las capacidades del aprendizaje automático con la computación cercana al usuario final, resolviendo los desafíos críticos de latencia en la transmisión de datos, congestión de ancho de banda en la red institucional, costos recurrentes de licenciamiento y la vulnerabilidad en la privacidad de la información. En los entornos organizacionales y universitarios contemporáneos, la adopción de esquemas de inferencia y procesamiento local en el borde (*Edge Inference*) asegura que las tareas de adaptación estilística y diálogo básico se ejecuten en hardware local de consumo reducido, salvaguardando credenciales y registros sensibles dentro de la infraestructura institucional sin requerir transferencias externas constantes (Zhou et al., 2019). Por su parte, para la resolución de consultas procedimentales complejas que exigen una fidelidad fáctica casi absoluta, la arquitectura se articula con servicios de recuperación aumentada (RAG) desplegados sobre infraestructura de nube de alto rendimiento, logrando un balance óptimo entre eficiencia energética (*Green AI*), privacidad y rigor normativo absoluto.

#### 2.2.3.1. Unidad de cómputo local: Apple Silicon M4 y Memoria Unificada

La ejecución local de flujos de ajuste fino supervisado e inferencia cuantizada de modelos de lenguaje demanda un ancho de banda de memoria elevado y baja latencia de transferencia entre unidades de procesamiento. La arquitectura de memoria unificada (*Unified Memory Architecture*, UMA) implementada en los procesadores Apple Silicon sobre arquitectura ARM64 integra la unidad central de procesamiento (CPU), la unidad de procesamiento gráfico (GPU) y el motor neuronal en un único espacio físico de direccionamiento de alta velocidad, eliminando la necesidad de duplicar tensores entre memoria principal y memoria de video a través del bus PCIe. A través del marco de trabajo *Metal Performance Shaders* (MPS), Apple Inc. (2024) provee primitivas de cómputo altamente optimizadas para multiplicar matrices densas y cuantizadas directamente sobre los núcleos gráficos unificados.

Desde el enfoque de computación en el borde (*Edge Intelligence*) fundamentado por Zhou et al. (2019) y Wang et al. (2025), esta convergencia entre memoria unificada y aceleración local por hardware habilita un entrenamiento e inferencia autosuficientes con preservación estricta de la privacidad documental institucional. Asimismo, en coherencia con los principios de *Green AI* expuestos por Schwartz et al. (2020), el aprovechamiento de unidades de borde de bajo requerimiento energético reduce sustancialmente el costo computacional y la huella de carbono asociada al entrenamiento de modelos adaptados frente a clústeres convencionales de tarjetas gráficas discretas.

#### 2.2.3.2. Motor de inferencia local: Ollama y Llama.cpp

El despliegue eficiente de modelos de lenguaje en infraestructura local o servidores institucionales dedicados requiere motores de ejecución ligeros libres de dependencias pesadas de entornos de entrenamiento. El proyecto de código abierto `llama.cpp`, desarrollado por Gerganov (2024), proporciona un motor de inferencia escrito en C y C++ optimizado para conjuntos de instrucciones vectoriales de procesador y aceleración por GPU mediante Metal y CUDA. Su contribución arquitectónica central radica en la especificación binaria GGUF (*GPT-Generated Unified Format*), la cual encapsula en un único archivo autocontenido los tensores cuantizados del modelo (como el esquema de 4 bits `Q4_K_M`), los hiperparámetros arquitectónicos y el vocabulario del tokenizador, habilitando carga rápida mediante mapeo directo en memoria (*mmap*) y reducción significativa del consumo de RAM (Chavan et al., 2024).

Sobre esta base de bajo nivel, Ollama (2024) estructura una capa de orquestación, empaquetado declarativo (*Modelfile*) y servicio de interfaz REST y línea de comandos que estandariza la gestión del ciclo de vida de modelos abiertos como la familia Gemma (Gemma Team, 2024). En la arquitectura híbrida *Edge-Cloud* del presente estudio, el equipo Mac Mini Apple Silicon M4 opera como nodo *Edge* de inferencia local ejecutando Ollama con el modelo Gemma-4 adaptado mediante *Fine-Tuning*, expuesto de forma cifrada hacia la red de producción (`ai-desa.sipangpt.com`) mediante túneles seguros de *Cloudflare Tunnels* (*Zero Trust*) sin abrir puertos públicos entrantes en el entorno local (Cloudflare, Inc., 2026), otorgando sustento operativo verificable a la contrastación empírica frente a la arquitectura RAG en la nube.

#### 2.2.3.3. Plataforma de Fine-Tuning: Unsloth

El ajuste fino supervisado de modelos fundacionales mediante Adaptación de Bajo Rango (LoRA, Hu et al., 2021) y su variante cuantizada de 4 bits QLoRA (Dettmers et al., 2023) reduce drásticamente el número de parámetros entrenables al congelar los pesos preentrenados e inyectar matrices adaptadoras compactas. No obstante, las implementaciones estándar de retropropagación en marcos de alto nivel incurren frecuentemente en sobrecargas de asignación de memoria y transferencias intermedias durante el cálculo del gradiente. Para optimizar este proceso, Unsloth AI (2024) reimplementó manualmente las derivadas analíticas de retropropagación y fusionó operaciones matemáticas críticas (como la normalización RMSNorm, las incrustaciones rotatorias RoPE y las proyecciones de atención y capas *feed-forward* MLP) en núcleos (*kernels*) personalizados escritos en Triton y CUDA.

Esta ingeniería de bajo nivel acelera el entrenamiento y minimiza el consumo pico de memoria manteniendo exactitud numérica sin aproximaciones degradantes respecto al estándar QLoRA de Dettmers et al. (2023). Adicionalmente, Unsloth AI (2024) ofrece compatibilidad nativa con formatos conversacionales estructurados como ShareGPT para entrenamiento monoturno y multiturno, así como exportación directa del modelo adaptado y fusionado hacia el formato binario GGUF cuantizado, integrando de manera continua la fase experimental de adaptación con el entorno de inferencia basado en `llama.cpp` y Ollama.

### 2.2.4. Bases teóricas de desarrollo de software

La construcción de una plataforma web conversacional institucional capaz de articular recuperación jerárquica de documentos, transmisión reactiva de respuestas y gestión segura de usuarios exige cimentarse en principios formales de ingeniería de software. De acuerdo con el estándar internacional ISO/IEC 25010:2023 (International Organization for Standardization [ISO], 2023), la calidad de un producto de software se define a través de características medibles entre las que destacan la adecuación funcional, la eficiencia de desempeño, la compatibilidad, la capacidad de interacción, la fiabilidad, la seguridad y la mantenibilidad. Para satisfacer estos atributos sin generar acoplamiento rígido con proveedores específicos de modelos de lenguaje o bases de datos, la ingeniería del sistema adopta arquitecturas modulares limpias con clara separación de responsabilidades (Martin, 2017), garantizando que las reglas del dominio institucional permanezcan aisladas y verificables a lo largo de la evolución tecnológica del proyecto.

#### 2.2.4.1. Arquitectura de Software y Clean Architecture

El patrón arquitectónico *Clean Architecture*, sistematizado por Martin (2017), propone organizar los sistemas de software complejos en capas concéntricas gobernadas por la Regla de Dependencia, según la cual todas las dependencias del código fuente deben apuntar exclusivamente hacia el interior, desde los detalles técnicos periféricos hacia las políticas y reglas de negocio centrales. En el núcleo residen las entidades y los casos de uso aplicacionales, rodeados por una capa de adaptadores de interfaz que traduce los formatos de datos entre el dominio interno y las capas externas de marcos web, motores de inferencia y sistemas de almacenamiento (Martin, 2017).

Apoyado en los principios de diseño SOLID (especialmente el Principio de Responsabilidad Única y el Principio de Inversión de Dependencias), este enfoque desacopla la lógica de enrutamiento jerárquico y auditoría normativa de Sipán-STAIR respecto a las implementaciones concretas de almacenamiento vectorial o consumo de APIs generativas. En plena concordancia con las subcaracterísticas de modularidad, analizabilidad y capacidad de modificación del estándar ISO/IEC 25010:2023 (ISO, 2023), la separación de incumbencias permite sustituir modelos fundacionales, incorporar nuevos instrumentos de evaluación o escalar módulos académicos sin comprometer la integridad operativa del sistema.

#### 2.2.4.2. API REST y Protocolo SSE (Server-Sent Events)

La comunicación desacoplada entre la interfaz de usuario del navegador y la lógica de recuperación y generación en el servidor se fundamenta en el estilo arquitectónico *Representational State Transfer* (REST), formalizado por Fielding (2000). REST restringe la arquitectura distribuida mediante principios como la interfaz uniforme sobre HTTP, la identificación inequívoca de recursos, la interacción sin estado (*stateless*) entre peticiones y la separación estricta cliente-servidor, propiedades que favorecen la escalabilidad, la visibilidad de trazas y la interoperabilidad de servicios web modernos.

No obstante, la naturaleza secuencial de generación de texto de los modelos de lenguaje requiere entregar los tokens progresivamente al usuario a medida que se producen para evitar esperas opacas hasta el término completo de la inferencia. Para resolver este flujo unidireccional en tiempo real, el sistema emplea el protocolo estándar *Server-Sent Events* (SSE), especificado por la recomendación W3C de Hickson (2015), el cual establece un canal persistente sobre HTTP estándar mediante el tipo de contenido `text/event-stream`. A diferencia de *WebSockets*, diseñados para comunicación bidireccional de estado complejo con mayor sobrecarga de infraestructura en arquitecturas web modernas y contenerizadas, SSE opera de forma nativa sobre HTTP/1.1 y HTTP/2, ofrece reconexión automática integrada y reduce la latencia percibida de primera respuesta en aplicaciones conversacionales.

#### 2.2.4.3. Control de Acceso Basado en Roles (RBAC)

Dado que una plataforma institucional de soporte asistencial administra documentación normativa vigente, registros de conversaciones estudiantiles, métricas de auditoría y paneles de ingestión documental, resulta crítico gobernar estrictamente los permisos operativos dentro de la aplicación. El estándar ANSI/INCITS 359-2012 (InterNational Committee for Information Technology Standards [INCITS], 2012) formaliza el modelo de Control de Acceso Basado en Roles (*Role-Based Access Control*, RBAC), mediante el cual las autorizaciones no se asignan individualmente a cada cuenta sino a roles funcionales definidos dentro de la organización, simplificando la administración de seguridad y garantizando el principio de mínimo privilegio.

La aplicación rigurosa de políticas RBAC segregadas en servidor para perfiles diferenciados (usuarios finales consultantes, administradores del repositorio documental y agentes automatizados de evaluación) mitiga de manera directa la vulnerabilidad crítica *A01:2021 – Broken Access Control*, clasificada en la primera posición de riesgo por OWASP Foundation (2021). De este modo, cada ruta de la API REST y cada acción de mutación documental verifica la identidad autenticada y la autorización explícita del rol antes de ejecutar consultas sobre los repositorios institucionales.

#### 2.2.4.4. Next.js y React

La capa de presentación e interfaz web interactiva del asistente conversacional se sustenta en React 19 (Meta Platforms, 2024) integrado sobre el marco de aplicación completo *Next.js App Router* (Vercel, 2024). React 19 consolida un modelo declarativo de componentes reutilizables enriquecido con soporte nativo para acciones asíncronas, estados optimistas y renderizado progresivo mediante límites *Suspense*, optimizando la fluidez visual de hilos conversacionales extensos, citas desplegables y tablas administrativas en el navegador.

Por su parte, la arquitectura híbrida de Next.js App Router (Vercel, 2024) introduce *React Server Components* (RSC) y *Route Handlers* ejecutados íntegramente en el servidor, permitiendo separar el código de interfaz interactiva en el cliente respecto al acceso privilegiado a la base de datos y a las credenciales de modelos generativos. Esta división arquitectónica reduce el volumen de JavaScript enviado al navegador, habilita *Streaming SSR* para carga inicial veloz y centraliza los puntos de enlace `/api/chat` con soporte directo para transmisión de eventos SSE. Complementariamente, la capa de servidor incorpora *Vercel AI SDK* exclusivamente como biblioteca de código abierto en TypeScript para abstraer la interoperabilidad con múltiples proveedores de modelos y la transmisión progresiva de tokens mediante SSE, operando de manera completamente independiente del proveedor de alojamiento e infraestructura desplegado sobre el servidor privado virtual contenerizado (Hickson, 2015; Vercel, 2024).

#### 2.2.4.5. PostgreSQL y Extensión pgvector

La persistencia transaccional y la indexación vectorial del sistema se unifican sobre PostgreSQL 16 (PostgreSQL Global Development Group, 2024), sistema gestor de bases de datos objeto-relacional de código abierto reconocido por su cumplimiento estricto de propiedades ACID (atomicidad, consistencia, aislamiento y durabilidad), integridad referencial y extensibilidad arquitectónica. Al integrar la extensión `pgvector` desarrollada por Kane (2024), PostgreSQL incorpora tipos de datos vectoriales nativos y operadores algebraicos de similitud (producto interno, distancia euclidiana L2 y distancia de coseno) dentro del mismo motor donde residen los metadatos del árbol de contenidos institucional (ToC), historiales conversacionales y usuarios, evitando la complejidad operativa de sincronizar bases vectoriales externas independientes.

Para escalar la recuperación semántica con baja latencia sin degradar la precisión ante miles de fragmentos normativos, `pgvector` (Kane, 2024) implementa búsqueda aproximada de vecinos más cercanos (ANN) mediante dos estrategias de indexación, destacando los grafos jerárquicos navegables de mundo pequeño (*Hierarchical Navigable Small World*, HNSW), formulados por Malkov y Yashunin (2020). El algoritmo HNSW construye una estructura multicapa de grafos de proximidad que permite navegar desde saltos de largo alcance en capas superiores hasta vecindarios locales finos en la capa base con complejidad logarítmica, logrando un compromiso óptimo entre *Recall* de recuperación y tiempo de respuesta en la arquitectura Sipán-STAIR.

En términos de despliegue operativo, la plataforma adopta una separación estricta entre los entornos de desarrollo y producción. Durante las etapas de desarrollo y pruebas aisladas se utiliza Neon (2024), arquitectura PostgreSQL *serverless* con desacople entre cómputo y almacenamiento que facilita la ramificación lógica ágil (*database branching*) y validación de migraciones sin afectar datos operativos. En contraste, el entorno de producción ejecuta un contenedor dedicado de PostgreSQL con `pgvector` (`db-prod`) orquestado mediante Docker Compose (Docker Inc., 2026a) dentro del mismo servidor privado virtual (VPS en OVHcloud con Ubuntu 22.04 LTS, 2 vCores, 4 GB de RAM y 40 GB de almacenamiento SSD en la región US-West) que aloja la aplicación web, minimizando la latencia interna de red y consolidando la administración productiva.

#### 2.2.4.6. Prisma ORM

La comunicación estructurada entre la aplicación backend en TypeScript y el motor relacional PostgreSQL se gestiona mediante Prisma ORM (Prisma Data, 2024), un mapeador objeto-relacional de nueva generación centrado en seguridad de tipos estática (*type-safety*). A partir de un archivo de esquema declarativo único que describe modelos, relaciones e índices institucionales, Prisma genera automáticamente un cliente de consultas fuertemente tipado que valida en tiempo de compilación la estructura de cada lectura y escritura, previniendo errores silenciosos de discrepancia entre tipos de dominio y columnas de base de datos.

Adicionalmente, Prisma ORM (Prisma Data, 2024) incorpora un sistema determinístico de migraciones versionadas que garantiza la reproducibilidad exacta del esquema entre entornos de desarrollo, pruebas y producción, junto con un motor de consultas compilado en Rust y gestión eficiente de agrupamiento de conexiones (*connection pooling*). En entornos contenerizados y *serverless* donde coexisten invocaciones concurrentes de consultas vectoriales y auditorías de diálogos, el manejo tipado de transacciones y la compatibilidad con consultas nativas parametrizadas para operadores de `pgvector` fortalecen la mantenibilidad y seguridad ante inyección SQL.

#### 2.2.4.7. Contenerización con Docker, CI/CD (GitHub Actions / GHCR) y Redes de Borde (Cloudflare)

Para asegurar portabilidad determinística entre desarrollo y producción, la aplicación adopta la contenerización mediante Docker, tecnología fundada sobre mecanismos de aislamiento del núcleo Linux como grupos de control (*cgroups*) y espacios de nombres (*namespaces*) estandarizados mediante `runc` y `containerd` bajo la *Open Container Initiative* (Merkel, 2014; Docker Inc., 2026b). A diferencia de las máquinas virtuales tradicionales que emulan hardware e incluyen un sistema operativo invitado completo por instancia, los contenedores comparten el núcleo del anfitrión ejecutando procesos aislados en espacio de usuario con mínima sobrecarga de memoria y arranque casi instantáneo (Docker Inc., 2026b). En la construcción de la imagen aplicacional se implementa el patrón de compilación multietapa (*multi-stage builds*; Docker Inc., 2026a) sobre la base ligera `node:22-alpine` dividida en tres fases: `deps` para la instalación controlada de dependencias, `builder` para la generación del cliente Prisma y compilación optimizada de Next.js en modo `standalone` y `runner` como imagen final mínima ejecutada bajo un usuario no privilegiado (`nextjs`), reduciendo el peso del artefacto y la superficie de ataque.

La automatización de la entrega se soporta en un flujo de Integración y Despliegue Continuos (CI/CD) sobre GitHub Actions y el registro de contenedores *GitHub Container Registry* (`ghcr.io`; GitHub, Inc., 2026). Ante cada evento *push* hacia las ramas `main` o `feature/V2`, etiquetas de versión semántica (`v*.*.*`) o activación manual, el flujo compila la imagen multietapa, etiqueta el artefacto con metadatos trazables y lo publica en `ghcr.io`. Posteriormente, una etapa de despliegue remoto vía SSH sobre el servidor privado virtual productivo (OVHcloud, Ubuntu 22.04 LTS, 2 vCores, 4 GB de RAM y 40 GB SSD en región US-West) actualiza el clúster mediante `docker compose pull` y `docker compose up -d --remove-orphans`, verifica la disponibilidad del motor PostgreSQL con `pg_isready`, habilita idempotentemente `pgvector` mediante `CREATE EXTENSION IF NOT EXISTS vector`, sincroniza el esquema relacional con `prisma db push` y depura imágenes obsoletas con `docker image prune` (Docker Inc., 2026a; GitHub, Inc., 2026).

En la capa perimetral y de entrega global de tráfico, la plataforma gestiona el dominio público `sipangpt.com` a través de la infraestructura de red de borde de Cloudflare, Inc. (2026), integrando resolución DNS autoritativa, cifrado SSL/TLS de extremo a extremo y almacenamiento en caché de activos estáticos en el borde para optimizar los tiempos de carga hacia la comunidad académica. De forma articulada, la comunicación hacia el nodo local de inferencia alojado en el equipo Apple Silicon M4 se encapsula mediante *Cloudflare Tunnels* bajo el modelo *Zero Trust* (Cloudflare, Inc., 2026), estableciendo un conducto cifrado saliente que expone el subdominio de inferencia (`ai-desa.sipangpt.com`) hacia el flujo productivo sin exponer direcciones IP locales ni abrir puertos públicos en la red del nodo.

#### 2.2.4.8. Marcos metodológicos de proceso y gestión ágil (CRISP-DM / CRISP-ML(Q) y Kanban)

El desarrollo de aplicaciones basadas en aprendizaje automático e inteligencia artificial conversacional supera el alcance de los ciclos de vida tradicionales de ingeniería de software debido a la dependencia central de los datos, la naturaleza experimental del modelado y la degradación potencial del desempeño en entornos dinámicos (Crespí et al., 2025). Aunque el estándar de facto CRISP-DM (*Cross-Industry Standard Process for Data Mining*) consolidó una estructura iterativa no lineal en seis fases (comprensión del negocio, comprensión de los datos, preparación de los datos, modelado, evaluación y despliegue), fue concebido originalmente para proyectos de minería de datos y carece de mecanismos explícitos de aseguramiento continuo de la calidad y mantenimiento en producción (Crespí et al., 2025; Studer et al., 2021). Para subsanar estas limitaciones, Studer et al. (2021) formularon CRISP-ML(Q) (*Cross-Industry Standard Process for Machine Learning with Quality Assurance*), modelo neutral respecto a la industria y la aplicación que introduce dos transformaciones estructurales clave: la integración de la comprensión del negocio y de los datos en una fase inicial unificada dada su estrecha interdependencia sobre la factibilidad del proyecto, así como la incorporación de una sexta fase dedicada al monitoreo y mantenimiento continuo del modelo desplegado.

Un aporte central de CRISP-ML(Q) consiste en integrar de forma transversal una metodología de aseguramiento de calidad (QA) basada en la identificación de riesgos y en criterios de éxito definidos desde la comprensión del negocio para cada tarea del ciclo de vida (Studer et al., 2021). Este rigor metodológico abarca la verificación de la calidad de los datos, la reproducibilidad de métodos y resultados durante el modelado, la evaluación sobre conjuntos de prueba independientes y el monitoreo posterior al despliegue para mitigar la degradación del desempeño (Crespí et al., 2025; Studer et al., 2021). Complementariamente, en coherencia con el enfoque de inteligencia artificial eficiente (*Green AI*; Schwartz et al., 2020), Garg y Mittal (2026) extendieron este marco hacia CRISP-ML(QS) (*Quality and Sustainability assurance*) tras una revisión sistemática de 171 estudios, promoviendo un ciclo de desarrollo consciente del consumo energético mediante conjuntos de datos más pequeños, modelos compactos obtenidos por cuantización y estrategias de contenerización con despliegue cercano a la fuente de datos. Esta base metodológica fundamenta formalmente la adaptación iterativa aplicada al desarrollo y evaluación comparativa del presente asistente conversacional.

Mientras CRISP-ML(Q) gobierna la secuencia macro de fases científicas y sus controles de calidad, la ejecución operativa diaria de las tareas de ingeniería de software, preparación documental e integración web requiere un marco ágil adaptable a la incertidumbre técnica propia de los sistemas de inteligencia artificial (Crespí et al., 2025). En este sentido, el método ágil Kanban proporciona una estrategia de gestión de flujo orientada a optimizar la entrega continua de valor mediante la visualización explícita del trabajo en tableros de estado, la definición formal del flujo de trabajo (*Definition of Workflow*) y el control explícito del trabajo en curso (*Work in Progress*, WIP), que configura un sistema de arrastre (*pull system*) para prevenir sobrecargas y cuellos de botella (Coleman & Vacanti, 2025). Asimismo, la literatura de ingeniería de software respalda que el monitoreo continuo del flujo y la limitación del WIP favorecen el enfoque técnico, la detección temprana de bloqueos y la adaptabilidad iterativa sin la rigidez de iteraciones de duración fija (Alaidaros et al., 2021), práctica ya adoptada en el desarrollo de chatbots universitarios a nivel nacional (Lopez & Segura, 2023; Veliz & Velásquez, 2024).

## 2.3. Operacionalización de variables

La presente investigación se articula en torno a un esquema bivariable de relación causal-explicativa, conformado por una variable independiente ($X$: *Chatbot basado en Transformers*) y una variable dependiente ($Y$: *Eficiencia y calidad de la atención en operaciones de TI*). Tomando como punto de partida la matriz preliminar declarada en el proyecto de investigación aprobado, se actualizaron y precisaron sus dimensiones, indicadores e instrumentos para corresponder fielmente con la arquitectura experimental ejecutada y las mediciones empíricas reales del sistema: evaluación objetiva de Exactitud Fáctica (`C` / `P` / `I`), Tasa de Alucinación y Latencia Media en segundos sobre un banco de pruebas de 50 casos, complementada con evaluación de usabilidad en la escala SUS y satisfacción del usuario final.

### 2.3.1. Definición conceptual

**Variable Independiente ($X$): Chatbot basado en Transformers.** Se define conceptualmente como un sistema de diálogo inteligente sustentado en arquitecturas neuronales de autoatención Transformer (Vaswani et al., 2017; Adamopoulou & Moussiades, 2020), diseñado para interpretar consultas en lenguaje natural y generar respuestas técnicas fundamentadas en conocimiento institucional oficial mediante estrategias de adaptación paramétrica por ajuste fino eficiente o Generación Aumentada por Recuperación documental (Lewis et al., 2020).

**Variable Dependiente ($Y$): Eficiencia y calidad de la atención en operaciones de TI.** Se define conceptualmente como la capacidad organizacional y técnica de los servicios asistenciales de tecnologías de la información para resolver consultas, requerimientos e incidencias estudiantiles o administrativas de manera oportuna, fácticamente exacta, verificable y satisfactoria, en alineación con prácticas estructuradas de gestión de servicios de TI (AXELOS, 2019; Serrano et al., 2021) y dimensiones de calidad del servicio y de la información en asistentes conversacionales (Gelibolu, 2026; Promsiri et al., 2025).

### 2.3.2. Definición operativa

La variable independiente ($X$) se operacionaliza mediante dos dimensiones observables: en primer lugar, la *Funcionalidad y desempeño técnico del chatbot*, evaluada sobre un banco ciego de 50 consultas representativas (70% monoturno y 30% multiturno distribuidas en cinco módulos operativos de TI) mediante el protocolo *Reference-Guided LLM-as-a-Judge* (Zheng et al., 2023) y validación experimental auxiliar *System One* mediante decisiones tipadas con TypeSafe AI Jev (Li et al., 2026; TypeSafe AI, 2026), cuantificando la Exactitud Fáctica Global (`C = 1,0`, `P = 0,5`, `I = 0,0`), la Tasa de Alucinación (% de veredictos `I`) y la Latencia Media de respuesta en segundos; y en segundo lugar, la *Arquitectura e integración tecnológica*, verificada a través de la cobertura documental estructurada en árbol ToC (*Sipán-STAIR*) sobre los 13 manuales y reglamentos vigentes, la operatividad comparada entre el modelo adaptado con LoRA cuantizado a GGUF y el pipeline RAG modular sobre PostgreSQL con `pgvector`, así como la validación automatizada de API REST, flujo SSE y control de acceso RBAC.

La variable dependiente ($Y$) se operacionaliza mediante tres dimensiones alineadas con los instrumentos efectivamente ejecutados en el estudio: (i) *Eficiencia operativa en el soporte*, medida por la reducción del tiempo de atención de primer contacto (FRT y latencia media en segundos frente al rango diagnóstico histórico de 5 minutos a 72 horas registrado en el Anexo H) junto con la disponibilidad continua 24/7 del canal digital; (ii) *Calidad y fidelidad de la atención asistencial*, medida por la tasa de resolución correcta en primer contacto con citación normativa verificable (Anexo F) y control efectivo de desinformación procedimental; y (iii) *Usabilidad y satisfacción del usuario final*, medida directamente en usuarios reales mediante la Escala de Usabilidad del Sistema (SUS, puntaje de 0 a 100; Brooke, 1996; Anexo G) y la encuesta de satisfacción del usuario final adaptada de instrumentos validados en educación superior (Gelibolu, 2026; Yu et al., 2024).

### Tabla 1: Operacionalización de variables del proyecto

| Variable | Dimensiones | Indicadores | Escala / Unidad | Instrumentos |
| :--- | :--- | :--- | :--- | :--- |
| **Variable Independiente ($X$):** Chatbot basado en Transformers | Funcionalidad y desempeño técnico del chatbot | Exactitud Fáctica Global por rúbrica categórica (Correcta C = 1,0; Parcial P = 0,5; Incorrecta I = 0,0); Tasa de Alucinación fáctica (% de veredictos I); Latencia media de respuesta por consulta (s); Capacidad de manejo de diálogos monoturno (70%) y multiturno (30%) en cinco módulos de TI | Porcentaje (0% a 100%); Segundos (s) y milisegundos (ms); Conteo de casos y módulos (Razón) | Suite de evaluación Reference-Guided LLM-as-a-Judge (Zheng et al., 2023) sobre banco de pruebas de 50 casos; Validación auxiliar System One con TypeSafe AI Jev (Li et al., 2026; TypeSafe AI, 2026); Registros cronometrados (logs) de inferencia |
| **Variable Independiente ($X$):** Chatbot basado en Transformers | Arquitectura e integración tecnológica | Cobertura documental estructurada en árbol ToC (Sipán-STAIR); Operatividad comparada entre ajuste fino LoRA cuantizado (GGUF Q4_K_M) y RAG modular (PostgreSQL + pgvector); Integración web vía API REST, flujo SSE y control RBAC | Conteo de documentos (13) y módulos (5); Verificación binaria de pruebas automatizadas (Nominal) | Matriz de cobertura documental institucional; Pruebas unitarias y de integración automatizadas; Ficha técnica de arquitectura |
| **Variable Dependiente ($Y$):** Eficiencia y calidad de la atención en operaciones de TI | Eficiencia operativa en el soporte | Tiempo promedio de respuesta en consultas de primer contacto (FRT / latencia media) frente a canales tradicionales (5 min a 72 h); Disponibilidad continua del canal de autoservicio (24/7) | Segundos (s) y horas (h) (Razón); Porcentaje de disponibilidad (%) | Registros cronometrados del benchmark de 50 casos; Guía de entrevista diagnóstica al personal de operaciones de TI (Anexo H) |
| **Variable Dependiente ($Y$):** Eficiencia y calidad de la atención en operaciones de TI | Calidad y fidelidad de la atención asistencial | Tasa de resolución fáctica correcta en primer contacto (etiqueta C con citación normativa); Reducción de respuestas erróneas o desinformación procedimental | Porcentaje (0% a 100%) (Razón); Escala categórica ordinal (C / P / I) | Matriz comparativa de evaluación Reference-Guided LLM-as-a-Judge (Anexo F); Contraste con manuales y reglamentos institucionales vigentes |
| **Variable Dependiente ($Y$):** Eficiencia y calidad de la atención en operaciones de TI | Usabilidad y satisfacción del usuario final | Puntuación de usabilidad percibida en la Escala de Usabilidad del Sistema (SUS); Nivel global de satisfacción del usuario final con la atención automatizada | Puntaje continuo de 0 a 100 (Intervalo, ítems Likert 1 a 5); Porcentaje de satisfacción (0% a 100%) | Cuestionario estandarizado System Usability Scale (SUS, Brooke, 1996; Anexo G); Encuesta de satisfacción del usuario final adaptada de escalas validadas en educación superior (Gelibolu, 2026; Yu et al., 2024) |

*Fuente:* Elaboración propia, adaptado de Adamopoulou y Moussiades (2020), Brooke (1996), Gelibolu (2026), Li et al. (2026), Serrano et al. (2021), TypeSafe AI (2026), Yu et al. (2024) y Zheng et al. (2023).

---

# 3. DISEÑO METODOLÓGICO

[Redacción correspondiente a 3. DISEÑO METODOLÓGICO]

## 3.1. Tipo de investigación

[Redacción correspondiente a 3.1. Tipo de investigación]

## 3.2. Metodología empleada: CRISP-DM adaptada a IA Conversacional

[Redacción correspondiente a 3.2. Metodología empleada: CRISP-DM adaptada a IA Conversacional]

## 3.3. Flujo de Trabajo del Sistema

[Redacción correspondiente a 3.3. Flujo de Trabajo del Sistema]

## 3.4. Metodología de Trabajo (Kanban)

[Redacción correspondiente a 3.4. Metodología de Trabajo (Kanban)]

### 3.4.1. Principios de Kanban aplicados al proyecto

[Redacción correspondiente a 3.4.1. Principios de Kanban aplicados al proyecto]

### 3.4.2. Estructura del tablero Kanban

[Redacción correspondiente a 3.4.2. Estructura del tablero Kanban]

## 3.5. Población y muestra

[Redacción correspondiente a 3.5. Población y muestra]

### 3.5.1. Población

[Redacción correspondiente a 3.5.1. Población]

### 3.5.2. Muestra

[Redacción correspondiente a 3.5.2. Muestra]

#### a. Muestra documental institucional (Los 13 documentos de operaciones de TI)

[Redacción correspondiente a a. Muestra documental institucional (Los 13 documentos de operaciones de TI)]

#### b. Muestra del dataset sintético (400 conversaciones ShareGPT)

[Redacción correspondiente a b. Muestra del dataset sintético (400 conversaciones ShareGPT)]

#### c. Muestra del banco de pruebas (50 casos Ground Truth independientes)

[Redacción correspondiente a c. Muestra del banco de pruebas (50 casos Ground Truth independientes)]

#### d. Muestra de usuarios para la validación humana

[Redacción correspondiente a d. Muestra de usuarios para la validación humana]

## 3.6. Técnicas, instrumentos, equipos y materiales

[Redacción correspondiente a 3.6. Técnicas, instrumentos, equipos y materiales]

### 3.6.1. Técnicas

[Redacción correspondiente a 3.6.1. Técnicas]

### 3.6.2. Instrumentos

[Redacción correspondiente a 3.6.2. Instrumentos]

### 3.6.3. Equipos

[Redacción correspondiente a 3.6.3. Equipos]

### 3.6.4. Materiales

[Redacción correspondiente a 3.6.4. Materiales]

### 3.6.5. Aspectos éticos de la investigación

[Redacción correspondiente a 3.6.5. Aspectos éticos de la investigación]

---

# 4. RESULTADOS

[Redacción correspondiente a 4. RESULTADOS]

## 4.1. Construcción del dataset de soporte en operaciones de TI

[Redacción correspondiente a 4.1. Construcción del dataset de soporte en operaciones de TI]

### 4.1.1. Proceso de ingesta y transcripción técnica de los 13 manuales oficiales

[Redacción correspondiente a 4.1.1. Proceso de ingesta y transcripción técnica de los 13 manuales oficiales]

### 4.1.2. Segmentación semántica atómica y matriz de cuotas (400 diálogos)

[Redacción correspondiente a 4.1.2. Segmentación semántica atómica y matriz de cuotas (400 diálogos)]

### 4.1.3. Distribución del dataset por subconjunto (Train 350 / Test 50)

[Redacción correspondiente a 4.1.3. Distribución del dataset por subconjunto (Train 350 / Test 50)]

## 4.2. Entrenamiento y comparación de modelos Transformers

[Redacción correspondiente a 4.2. Entrenamiento y comparación de modelos Transformers]

### 4.2.1. Condiciones de entrenamiento en Apple Silicon M4 con Unsloth

[Redacción correspondiente a 4.2.1. Condiciones de entrenamiento en Apple Silicon M4 con Unsloth]

### 4.2.2. Selección del modelo base: Gemma-4-E2B-it (Reasoning LLM)

[Redacción correspondiente a 4.2.2. Selección del modelo base: Gemma-4-E2B-it (Reasoning LLM)]

### 4.2.3. Entrenamiento del modelo con LoRA y evolución de curvas de pérdida

[Redacción correspondiente a 4.2.3. Entrenamiento del modelo con LoRA y evolución de curvas de pérdida]

### 4.2.4. Estabilidad del gradiente y convergencia asintótica

[Redacción correspondiente a 4.2.4. Estabilidad del gradiente y convergencia asintótica]

### 4.2.5. Exportación, cuantización GGUF Q4_K_M y despliegue local

[Redacción correspondiente a 4.2.5. Exportación, cuantización GGUF Q4_K_M y despliegue local]

## 4.3. Diseño, construcción e implementación de la arquitectura Sipán-STAIR

[Redacción correspondiente a 4.3. Diseño, construcción e implementación de la arquitectura Sipán-STAIR]

### 4.3.1. Extracción y persistencia del árbol ToC canónico (Document.tocTree)

[Redacción correspondiente a 4.3.1. Extracción y persistencia del árbol ToC canónico (Document.tocTree)]

### 4.3.2. Poda de árbol en memoria (routeQueryToToCBranches)

[Redacción correspondiente a 4.3.2. Poda de árbol en memoria (routeQueryToToCBranches)]

### 4.3.3. Segmentación estructural por artículos con inyección de breadcrumbs

[Redacción correspondiente a 4.3.3. Segmentación estructural por artículos con inyección de breadcrumbs]

### 4.3.4. Indexación vectorial en PostgreSQL con pgvector y gemini-embedding-2

[Redacción correspondiente a 4.3.4. Indexación vectorial en PostgreSQL con pgvector y gemini-embedding-2]

## 4.4. Desarrollo de la plataforma web conversacional (SipánGPT)

[Redacción correspondiente a 4.4. Desarrollo de la plataforma web conversacional (SipánGPT)]

### 4.4.1. Selección y justificación del stack tecnológico (Next.js 16 + Vercel AI SDK)

[Redacción correspondiente a 4.4.1. Selección y justificación del stack tecnológico (Next.js 16 + Vercel AI SDK)]

### 4.4.2. Arquitectura general del sistema SipánGPT

[Redacción correspondiente a 4.4.2. Arquitectura general del sistema SipánGPT]

### 4.4.3. Desarrollo del sistema web y API REST con streaming SSE

[Redacción correspondiente a 4.4.3. Desarrollo del sistema web y API REST con streaming SSE]

### 4.4.4. Funcionamiento del sistema en tiempo real y capturas de la plataforma

[Redacción correspondiente a 4.4.4. Funcionamiento del sistema en tiempo real y capturas de la plataforma]

## 4.5. Validación y evaluación comparativa del sistema

[Redacción correspondiente a 4.5. Validación y evaluación comparativa del sistema]

### 4.5.1. Protocolo experimental con Reference-Guided LLM-as-a-Judge

[Redacción correspondiente a 4.5.1. Protocolo experimental con Reference-Guided LLM-as-a-Judge]

### 4.5.2. Resultados comparativos: Gemma-4 Fine-Tuned vs. Sipán-STAIR RAG

[Redacción correspondiente a 4.5.2. Resultados comparativos: Gemma-4 Fine-Tuned vs. Sipán-STAIR RAG]

### 4.5.3. Validación experimental de apoyo mediante decisiones tipadas (Jev)

[Redacción correspondiente a 4.5.3. Validación experimental de apoyo mediante decisiones tipadas (Jev)]

### 4.5.4. Validación de usabilidad y satisfacción con usuarios finales (Escala SUS)

[Redacción correspondiente a 4.5.4. Validación de usabilidad y satisfacción con usuarios finales (Escala SUS)]

### 4.5.5. Contrastación de las hipótesis de investigación

[Redacción correspondiente a 4.5.5. Contrastación de las hipótesis de investigación]

---

# 5. DISCUSIÓN DE RESULTADOS

[Redacción correspondiente a 5. DISCUSIÓN DE RESULTADOS]

---

# 6. CONCLUSIONES

[Redacción correspondiente a 6. CONCLUSIONES]

---

# 7. RECOMENDACIONES

[Redacción correspondiente a 7. RECOMENDACIONES]

---

# 8. REFERENCIAS

Adamopoulou, E., & Moussiades, L. (2020). Chatbots: History, technology, and applications. *Machine Learning with Applications*, 2, Artículo 100006. https://doi.org/10.1016/j.mlwa.2020.100006

Alaidaros, H., Omar, M., & Romli, R. (2021). The state of the art of agile Kanban method: Challenges and opportunities. *Independent Journal of Management & Production*, 12(8), 2535–2550. https://doi.org/10.14807/ijmp.v12i8.1482

Anaya Sánchez, J. D., & Rodríguez Mendoza, M. A. (2026). *Chatbot conversacional basado en inteligencia artificial para optimizar la atención de consultas frecuentes en el Área de Admisión de la Universidad Nacional Pedro Ruiz Gallo* [Tesis de pregrado, Universidad Nacional Pedro Ruiz Gallo]. Repositorio Institucional UNPRG.

Apple Inc. (2024). *Metal Performance Shaders framework documentation*. Apple Developer Documentation. https://developer.apple.com/documentation/metalperformanceshaders

Asgari, E., Montaña-Brown, N., Dubois, M., Khalil, S., Balloch, J., Yeung, J. A., & Pimenta, D. (2025). A framework to assess clinical safety and hallucination rates of LLMs for medical text summarisation. *npj Digital Medicine*, 8(1), Artículo 274. https://doi.org/10.1038/s41746-025-01670-7

AXELOS. (2019). *ITIL Foundation: ITIL 4 edition*. The Stationery Office (TSO).

Babar, Z., Paul, R., Rahman, M. A., & Barua, T. (2025). A systematic review of human-AI collaboration in IT support services: Enhancing user experience and workflow automation. *Journal of Sustainable Development and Policy*, *1*(1), 65–89. https://doi.org/10.63125/grqtf978

Banu, A. (2023). The impact of technology integration in educational management and administration. *International Journal for Multidisciplinary Research (IJFMR)*, 5(6), 1–8. https://doi.org/10.36948/ijfmr.2023.v05i06.10858

Barati, I., Amiri, M., & Faili, H. (2025). SearchInstruct: Enhancing domain adaptation via retrieval-based instruction dataset creation. *arXiv preprint arXiv:2509.10708*. https://doi.org/10.48550/arXiv.2509.10708

Brooke, J. (1996). SUS: A quick and dirty usability scale. En P. W. Jordan, B. Thomas, B. A. Weerdmeester, & I. L. McClelland (Eds.), *Usability evaluation in industry* (pp. 189–194). Taylor & Francis.

Brown, A., Roman, M., & Devereux, B. (2025). A systematic literature review of retrieval-augmented generation: Techniques, metrics, and challenges. *Big Data and Cognitive Computing*, 9(12), Artículo 320. https://doi.org/10.3390/bdcc9120320

Carrizales Mamani, J. R., & Ramírez Alamo, Y. J. (2019). *Arquitectura tecnológica de un chatbot para la gestión de la información en una entidad superior* [Tesis de pregrado, Universidad Peruana de Ciencias Aplicadas]. Repositorio Académico UPC. http://hdl.handle.net/10757/635421

Chavan, A., Magazine, R., Kushwaha, S., Debbah, M., & Gupta, D. K. (2024). Faster and lighter LLMs: A survey on current challenges and way forward. *Proceedings of the Thirty-Third International Joint Conference on Artificial Intelligence (IJCAI-24)*, 8345–8354. https://doi.org/10.24963/ijcai.2024/883

Choque Díaz, M. L. (2018). *Chatbot académico utilizando tecnologías cognitivas* [Tesis de pregrado, Universidad Peruana de Ciencias Aplicadas]. Repositorio Académico UPC. https://doi.org/10.19083/tesis/624418

Cloudflare, Inc. (2026). *Cloudflare Tunnel and SSL/TLS edge network documentation*. Cloudflare Developers. https://developers.cloudflare.com/tunnel/

Coleman, J., & Vacanti, D. (2025). *The Kanban guide*. KanbanGuides.org. https://kanbanguides.org/the-kanban-guide/2025.5/

Crespí, A., Mesquida, A.-L., Monserrat, M., & Mas, A. (2025). Lifecycle models in machine learning development. *Expert Systems*, 42(4), Artículo e70029. https://doi.org/10.1111/exsy.70029

Dahl, M., Magesh, V., Suzgun, M., & Ho, D. E. (2024). Large legal fictions: Profiling legal hallucinations in large language models. *Journal of Legal Analysis*, 16(1), 64–93. https://doi.org/10.1093/jla/laae003

De La Cruz De La Cruz, E., & Mere Hernández, F. A. (2023). *Chatbot interactivo con inteligencia artificial para el aprendizaje significativo del curso de Algoritmos en estudiantes de Ingeniería de Sistemas* [Tesis de pregrado, Universidad Nacional San Luis Gonzaga]. Repositorio Institucional UNICA.

Dettmers, T., Pagnoni, A., Holtzman, A., & Zettlemoyer, L. (2023). QLoRA: Efficient finetuning of quantized LLMs. *Advances in Neural Information Processing Systems (NeurIPS 2023)*, 36, 10088–10115. https://doi.org/10.48550/arXiv.2305.14314

Docker Inc. (2026a). *Multi-stage builds and Docker Compose documentation*. Docker Docs. https://docs.docker.com/build/building/multi-stage/

Docker Inc. (2026b). *Use containers to build, share and run your applications*. https://www.docker.com/resources/what-container/

Espinosa-Luna, B. H., Castillo-Oliva, J., Montañez-Díaz, B. A., & Mendoza-De los Santos, A. (2023). Implementación de un chatbot basado en modelo de lenguaje de inteligencia artificial para responder preguntas frecuentes de estudiantes universitarios. *Revista Científica de Sistemas e Informática*, 3(2), Artículo e570. https://doi.org/10.51252/rcsi.v3i2.570

Fan, Z., Chen, R., Hu, T., Peng, R., Huang, Z., Xu, H., Chen, Y., Wu, J., Zhao, J., & Liu, Z. (2026). OptimSyn: Influence-guided rubrics optimization for synthetic data generation. *International Conference on Learning Representations (ICLR 2026)*. https://doi.org/10.48550/arXiv.2604.00536

Farahani, M., & Johansson, R. (2024). Deciphering the interplay of parametric and non-parametric memory in retrieval-augmented language models. *Proceedings of the 2024 Conference on Empirical Methods in Natural Language Processing*, 16966–16977. https://doi.org/10.18653/v1/2024.emnlp-main.943

Fawcett, T. (2006). An introduction to ROC analysis. *Pattern Recognition Letters*, 27(8), 861–874. https://doi.org/10.1016/j.patrec.2005.10.010

Fielding, R. T. (2000). *Architectural styles and the design of network-based software architectures* [Tesis doctoral, University of California, Irvine]. https://roy.gbiv.com/pubs/dissertation/fielding_dissertation.pdf

Gao, Y., Xiong, Y., Gao, X., Jia, K., Pan, J., Bi, Y., Dai, Y. Q., Sun, J., Wang, M., & Wang, H. (2023). Retrieval-augmented generation for large language models: A survey. *arXiv preprint arXiv:2312.10997*. https://doi.org/10.48550/arXiv.2312.10997

Garg, S., & Mittal, G. (2026). CRISP-ML(QS): Embedding sustainability in AI-ML development lifecycle. *International Journal of Mathematical, Engineering and Management Sciences*, 11(5), 2079–2104. https://doi.org/10.33889/IJMEMS.2026.11.5.083

Garibay Ornelas, F. A. (2020). *Diseño e implementación de un asistente virtual (chatbot) para ofrecer atención a los clientes de una aerolínea mexicana por medio de sus canales conversacionales* [Tesis de maestría, INFOTEC Centro de Investigación e Innovación en Tecnologías de la Información y Comunicación]. Repositorio Institucional INFOTEC. http://infotec.repositorioinstitucional.mx/jspui/handle/1027/402

Gelibolu, M. F. (2026). Determinants and impact of AI-based chatbot adoption in higher education: A TAM–ISSM perspective. *SAGE Open*, 16(4), 1–21. https://doi.org/10.1177/21582440261495170

Gemma Team. (2024). Gemma: Open models based on Gemini research and technology. *arXiv preprint arXiv:2403.08295*. https://doi.org/10.48550/arXiv.2403.08295

Gerganov, G. (2024). *llama.cpp: LLM inference in C/C++ and GGUF specification* [Software de computadora]. GitHub. https://github.com/ggml-org/llama.cpp

GitHub, Inc. (2026). *GitHub Actions and Container Registry (GHCR) documentation*. GitHub Docs. https://docs.github.com/en/actions

Goodfellow, I., Bengio, Y., & Courville, A. (2016). *Deep learning*. MIT Press. http://www.deeplearningbook.org

Green Software Foundation. (2024, 17 de octubre). *The EU AI Act: Insights from the Green AI Committee*. https://greensoftware.foundation/articles/the-eu-ai-act-insights-from-the-green-ai-committee/

Han, K., Xiao, A., Wu, E., Guo, J., Xu, C., & Wang, Y. (2021). Transformer in transformer. *Advances in Neural Information Processing Systems (NeurIPS 2021)*, 34, 15908–15919. https://doi.org/10.48550/arXiv.2103.00112

Hartono, C., Pratama, A. R., & Wibirama, S. (2025). Development and usability evaluation of open-source LLM-based question answering virtual assistant for university academic services. *Journal of King Saud University - Computer and Information Sciences*, 37(1), Artículo 102315. https://doi.org/10.1016/j.jksuci.2025.102315

Hickson, I. (2015). *Server-Sent Events* (W3C Recommendation). World Wide Web Consortium (W3C). https://www.w3.org/TR/eventsource/

Hu, E. J., Shen, Y., Wallis, P., Allen-Zhu, Z., Li, Y., Wang, S., Wang, L., & Chen, W. (2021). LoRA: Low-rank adaptation of large language models. *arXiv preprint arXiv:2106.09685*. https://doi.org/10.48550/arXiv.2106.09685

Ibrahim, H., & Hamarash, I. I. (2025). Developing IT service management in higher education institutions: A case study of ITIL implementation in universities in the Kurdistan region of Iraq. *International Conference on Emerging Trends in Industry (ICETI 2024)*. https://doi.org/10.31972/iceti2024.008

InterNational Committee for Information Technology Standards. (2012). *Information technology – Role based access control* (Estándar ANSI/INCITS 359-2012). American National Standards Institute.

International Organization for Standardization. (2023). *Systems and software engineering: Systems and software Quality Requirements and Evaluation (SQuaRE) – Product quality model* (Estándar ISO/IEC 25010:2023). ISO.

Jurafsky, D., & Martin, J. H. (2025). *Speech and language processing: An introduction to natural language processing, computational linguistics, and speech recognition with language models* (3.ª ed.). Stanford University. https://web.stanford.edu/~jurafsky/slp3/

Kane, A. (2024). *pgvector: Open-source vector similarity search for Postgres* [Software de computadora]. GitHub. https://github.com/pgvector/pgvector

Khan, Q., Hickie, I. B., Loblay, V., Ekambareshwar, M., Zahed, I. U. M., Naderbagi, A., Song, Y. J. C., & LaMonica, H. M. (2025). Psychometric evaluation of the System Usability Scale in the context of a childrearing app co-designed for low- and middle-income countries. *Digital Health*, 11, 1–12. https://doi.org/10.1177/20552076251335413

Kuhail, M. A., Alturki, N., Alramlawi, S., & Alhejori, K. (2023). Interacting with educational chatbots: A systematic review. *Education and Information Technologies*, 28(1), 973–1018. https://doi.org/10.1007/s10639-022-11177-3

Kumar, V., Pulivarthi, M., Kumar, V., Sen, J., Bhat, R. A., & Joshi, S. (2026). STAIR (Structure-Aware Information Retriever): A novel dataset and LLM based retriever for document structure augmentation. *arXiv preprint arXiv:2609.03874*. https://doi.org/10.48550/arXiv.2609.03874

León-Granizo, R. E., & León-Granizo, M. A. (2021). *Asistente virtual conversacional integrado a aplicación móvil para la atención al usuario en procesos de matrícula y titulación en la Facultad de Ciencias Físicas y Matemáticas* [Tesis de pregrado, Universidad de Guayaquil]. Repositorio Institucional Universidad de Guayaquil. http://repositorio.ug.edu.ec/handle/redug/55319

Lewis, P., Perez, E., Piktus, A., Petroni, F., Karpukhin, V., Goyal, N., Küttler, H., Lewis, M., Yih, W., Rocktäschel, T., Riedel, S., & Kiela, D. (2020). Retrieval-augmented generation for knowledge-intensive NLP tasks. *Advances in Neural Information Processing Systems (NeurIPS 2020)*, 33, 9459–9474. https://doi.org/10.48550/arXiv.2005.11401

Li, Y., Miao, Y., Krishnan, R., & Padman, R. (2026). JEV-as-a-Judge: Accept when confident, escalate when unsure. *arXiv preprint arXiv:2609.26550*. https://doi.org/10.48550/arXiv.2609.26550

Lopez Huaringa, R. E., & Segura Ramos, E. J. (2023). *Chatbot con inteligencia artificial para la atención de consultas sobre grados académicos y títulos en el Instituto para la Calidad de la Educación de la USMP* [Tesis de pregrado, Universidad de San Martín de Porres]. Repositorio Académico USMP.

Lorincz, J., Barišić, K., & Vlahović, V. (2026). Usability testing and the System Usability Scale effectiveness assessment on different sensing devices of prototype and live web system counterpart. *Sensors*, 26(2), Artículo 679. https://doi.org/10.3390/s26020679

Ma, H., Pei, R., Li, S., Wang, A., Tang, X., & Piao, M. (2026). Chatbot Usability Scale in Chinese users: Cross-cultural adaptation and validation study. *JMIR Human Factors*, 13, Artículo e84971. https://doi.org/10.2196/84971

Majri, M. (2026). Structure-guided retrieval with LLM-directed table-of-contents navigation and precomputed semantic contagion: A hybrid RAG architecture. *SSRN Electronic Journal*. https://doi.org/10.2139/ssrn.7467558

Malkov, Y. A., & Yashunin, D. A. (2020). Efficient and robust approximate nearest neighbor search using hierarchical navigable small world graphs. *IEEE Transactions on Pattern Analysis and Machine Intelligence*, 42(4), 824–836. https://doi.org/10.1109/TPAMI.2018.2889473

Manning, C. D., Raghavan, P., & Schütze, H. (2008). *Introduction to information retrieval*. Cambridge University Press.

Martin, R. C. (2017). *Clean architecture: A craftsman's guide to software structure and design*. Prentice Hall.

Merkel, D. (2014). Docker: Lightweight Linux containers for consistent development and deployment. *Linux Journal*, 2014(239), Artículo 2.

Meta Platforms. (2024, 5 de diciembre). *React v19*. React Documentation. https://react.dev/blog/2024/12/05/react-19

Mialon, G., Dessì, R., Lomelí, M., Nalmpantis, C., Pasunuru, R., Răileanu, R., Rozière, B., Schick, T., Dwivedi-Yu, J., Çelikyılmaz, A., Grave, É., LeCun, Y., & Scialom, T. (2023). Augmented language models: A survey. *arXiv preprint arXiv:2302.07842*. https://doi.org/10.48550/arXiv.2302.07842

Mol, M., van Schaik, A., Dozeman, E., Ruwaard, J., Vis, C., Ebert, D. D., Etzelmueller, A., Mathiasen, K., Moles, B., Mora, T., Pedersen, C. D., Skjøth, M. M., Peleteiro Pensado, L., Piera-Jimenez, J., Gokcay, D., Ünlü Ince, B., Russi, A., Sacco, Y., Zanalda, E., ... Smit, J. H. (2020). Dimensionality of the System Usability Scale among professionals using internet-based interventions for depression: A confirmatory factor analysis. *BMC Psychiatry*, 20, Artículo 218. https://doi.org/10.1186/s12888-020-02627-8

Musayón Huamán, J. (2023). *Agente conversacional basado en inteligencia artificial en el proceso de atención de los estudiantes de la Universidad Nacional Toribio Rodríguez de Mendoza de Amazonas* [Tesis de pregrado, Universidad Nacional Toribio Rodríguez de Mendoza de Amazonas]. Repositorio Institucional UNTRM.

Neon. (2024). *Serverless Postgres architecture documentation*. Neon Inc. https://neon.com/docs/introduction/serverless-postgres

Neumann, A. T., Yin, Y., Sowe, S., Decker, S., & Jarke, M. (2025). An LLM-driven chatbot in higher education for databases and information systems. *IEEE Transactions on Education*, 68(1), 103–116. https://doi.org/10.1109/TE.2024.3467912

Neupane, S., Basyal, S., & Subedi, N. (2024). BARKPLUG v.2: An end-to-end LLM and RAG conversational system for university student guidance and institutional knowledge access. *IEEE Access*, 12, 45120–45136. https://doi.org/10.1109/ACCESS.2024.3381290

Okonkwo, C. W., & Ade-Ibijola, A. (2021). Chatbots applications in education: A systematic review. *Computers and Education: Artificial Intelligence*, 2, Artículo 100033. https://doi.org/10.1016/j.caeai.2021.100033

Ollama. (2024). *Ollama: Get up and running with large language models locally* [Software de computadora]. GitHub. https://github.com/ollama/ollama

Organización de las Naciones Unidas. (2015). *Transformar nuestro mundo: la Agenda 2030 para el Desarrollo Sostenible* (Resolución A/RES/70/1). Naciones Unidas. https://undocs.org/es/A/RES/70/1

Organización de las Naciones Unidas. (2023). *Informe sobre los Objetivos de Desarrollo Sostenible 2023: Edición especial*. Naciones Unidas. https://unstats.un.org/sdgs/report/2023/

OWASP Foundation. (2021). *OWASP Top 10:2021*. Open Worldwide Application Security Project. https://owasp.org/www-project-top-ten/

Palilingan, V. R., & Batmetan, J. R. (2018). Incident management in academic information system using ITIL framework. *IOP Conference Series: Materials Science and Engineering*, 306, Artículo 012110. https://doi.org/10.1088/1757-899x/306/1/012110

Parrales-Bravo, C. E., Chamba-Eras, L., & García-Peñalvo, F. J. (2024). CSM: Chatbot solution to manage student questions using machine learning in university environments. *Applied Sciences*, 14(3), Artículo 1182. https://doi.org/10.3390/app14031182

PostgreSQL Global Development Group. (2024). *PostgreSQL 16 documentation*. https://www.postgresql.org/docs/16/index.html

Prisma Data. (2024). *Prisma ORM documentation: Type-safe database access for TypeScript and Node.js*. https://www.prisma.io/docs

Promsiri, T., Wuittipappinyo, N., & Keerativutisest, V. (2025). Enhancing chatbot service user satisfaction. *TEM Journal*, 14(1), 216–225. https://doi.org/10.18421/TEM141-20

Quispe Castro, J. C. (2024). *Chatbot conversacional «Upcito» para optimizar el servicio de atención al egresado en los trámites de grados académicos y títulos profesionales* [Tesis de pregrado, Universidad Peruana de Ciencias e Informática]. Repositorio Institucional UPCI.

Rahmana, M. Y. (2025). Evaluasi penerapan IT service management (ITSM) dengan framework ITIL v3 di universitas XYZ. *Jurnal Informatika dan Teknik Elektro Terapan*, 13(3). https://doi.org/10.23960/jitet.v13i3.7196

Sánchez Mota, S. (2023). *ChatBot para Proyecto Mentor* [Trabajo de fin de grado, Universidad Politécnica de Madrid]. Archivo Digital UPM. https://oa.upm.es/75450/

Santacruz Sánchez, A. J. (2022). *Implementación de un chatbot basado en IA para automatizar la información y comunicación en la Unidad de Titulación de la carrera de Pedagogía de las Ciencias Experimentales Informática de la UCE* [Tesis de pregrado, Universidad Central del Ecuador]. Repositorio Digital UCE. http://www.dspace.uce.edu.ec/handle/25000/28212

Sarthi, P., Abdullah, S., Tuli, A., Khanna, S., Goldie, A., & Manning, C. D. (2024). RAPTOR: Recursive abstractive processing for tree-organized retrieval. *arXiv preprint arXiv:2401.18059*. https://doi.org/10.48550/arXiv.2401.18059

Schwartz, R., Dodge, J., Smith, N. A., & Etzioni, O. (2020). Green AI. *Communications of the ACM*, 63(12), 54–63. https://doi.org/10.1145/3381831

Serrano, J., Faustino, J., Adriano, D., Pereira, R., & da Silva, M. M. (2021). An IT service management literature review: Challenges, benefits, opportunities and implementation practices. *Information*, 12(3), Artículo 111. https://doi.org/10.3390/info12030111

Studer, S., Bui, T. B., Drescher, C., Hanuschkin, A., Winkler, L., Peters, S., & Müller, K.-R. (2021). Towards CRISP-ML(Q): A machine learning process model with quality assurance methodology. *Machine Learning and Knowledge Extraction*, 3(2), 392–413. https://doi.org/10.3390/make3020020

TypeSafe AI. (2026). *TypeSafe API reference and Jev System One decision engine documentation*. https://docs.typesafe.ai

Unión Europea. (2024). Reglamento (UE) 2024/1689 del Parlamento Europeo y del Consejo, de 13 de junio de 2024, por el que se establecen normas armonizadas en materia de inteligencia artificial (Reglamento de Inteligencia Artificial). *Diario Oficial de la Unión Europea*, L 2024/1689. https://data.europa.eu/eli/reg/2024/1689/oj

Unsloth AI. (2024). *Unsloth: Fast and memory-efficient LLM fine-tuning with 4-bit LoRA and GGUF export* [Software de computadora]. GitHub. https://github.com/unslothai/unsloth

Vallejos Saavedra, T. (2023). *Influencia del uso de un chatbot en el servicio de atención al cliente a través de redes sociales en la empresa deportiva Master GOL* [Tesis de pregrado, Universidad César Vallejo]. Repositorio Institucional UCV.

Vaswani, A., Shazeer, N., Parmar, N., Uszkoreit, J., Jones, L., Gomez, A. N., Kaiser, Ł., & Polosukhin, I. (2017). Attention is all you need. *Advances in Neural Information Processing Systems (NeurIPS 2017)*, 30, 5998–6008.

Veliz Maza, J. E., & Velásquez Fernández, A. A. (2024). *Asistente virtual conversacional mediante un chatbot interactivo integrado a WhatsApp para la atención de consultas sobre procesos de gestión académica en la Universidad Nacional Pedro Ruiz Gallo* [Tesis de pregrado, Universidad Nacional Pedro Ruiz Gallo]. Repositorio Institucional UNPRG.

Vercel. (2024). *Next.js App Router documentation*. Vercel Inc. https://nextjs.org/docs/app

Voita, E., Talbot, D., Moiseev, F., Sennrich, R., & Titov, I. (2019). Analyzing multi-head self-attention: Specialized heads do the heavy lifting, the rest can be pruned. *Proceedings of the 57th Annual Meeting of the Association for Computational Linguistics*, 5797–5808. https://doi.org/10.18653/v1/p19-1580

Wang, X., Li, Q., & Jia, W. (2025). Cognitive edge computing: A comprehensive survey on optimizing large models and AI agents for pervasive deployment. *TechRxiv / Authorea Preprint*. https://doi.org/10.22541/au.176348756.61222219/v1

Wang, X., Lin, X., & Shao, B. (2022). How does artificial intelligence chatbot drive business agility? Evidence from the retail industry. *Technological Forecasting and Social Change*, 185, Artículo 122044. https://doi.org/10.1016/j.techfore.2022.122044

Wei, J., Wang, X., Schuurmans, D., Bosma, M., Ichter, B., Xia, F., Chi, E., Le, Q. V., & Zhou, D. (2022). Chain-of-thought prompting elicits reasoning in large language models. *Advances in Neural Information Processing Systems (NeurIPS 2022)*, 35, 24824–24837. https://doi.org/10.48550/arXiv.2201.11903

Winkler, R., Hobert, S., Salovaara, A., Söllner, M., & Leimeister, J. M. (2020). Sara, the lecturer: Improving learning in online education with a scaffolding-based conversational agent. *Proceedings of the 2020 CHI Conference on Human Factors in Computing Systems*, 1–14. https://doi.org/10.1145/3313831.3376781

Xu, R., Samia, N. I., & Liu, H. (2026). DS²-Instruct: Domain-specific data synthesis for large language models instruction tuning. *Findings of the Association for Computational Linguistics: EACL 2026*, 3368–3384. https://doi.org/10.18653/v1/2026.findings-eacl.176

Yu, C., Yan, J., & Cai, N. (2024). ChatGPT in higher education: Factors influencing ChatGPT user satisfaction and continued use intention. *Frontiers in Education*, 9, Artículo 1354929. https://doi.org/10.3389/feduc.2024.1354929

Zhao, P., Zhang, H., Yu, Q., Wang, Z., Geng, Y., Fu, F., Yang, L. Q., Zhang, W., Jiang, J., & Cui, B. (2024). Retrieval-augmented generation for AI-generated content: A survey. *arXiv preprint arXiv:2402.19473*. https://doi.org/10.48550/arXiv.2402.19473

Zheng, L., Chiang, W.-L., Sheng, Y., Zhuang, S., Wu, Z., Zhuang, Y., Lin, Z., Li, Z., Li, D., Xing, E. P., Zhang, H., Gonzalez, J. E., & Stoica, I. (2023). Judging LLM-as-a-judge with MT-Bench and Chatbot Arena. *Advances in Neural Information Processing Systems (NeurIPS 2023)*, 36, 46595–46623. https://doi.org/10.48550/arXiv.2306.05685

Zhou, Z., Chen, X., Li, E., Zeng, L., Luo, K., & Zhang, J. (2019). Edge intelligence: Paving the last mile of artificial intelligence with edge computing. *Proceedings of the IEEE*, 107(8), 1738–1762. https://doi.org/10.1109/jproc.2019.2918951

Ziegler, I., Köksal, A., Elliott, D., & Schütze, H. (2025). CRAFT your dataset: Task-specific synthetic dataset generation through corpus retrieval and augmentation. *Transactions of the Association for Computational Linguistics*, 13, 1693–1721. https://doi.org/10.1162/tacl.a.56

---

# 9. ANEXOS

[Redacción correspondiente a 9. ANEXOS]

## Anexo A. Repositorios de código fuente del proyecto en GitHub

[Redacción correspondiente a Anexo A. Repositorios de código fuente del proyecto en GitHub]

### A.1. Módulo de Ingesta y Transcripción Técnica Multimodal

[Redacción correspondiente a A.1. Módulo de Ingesta y Transcripción Técnica Multimodal]

### A.2. Fábrica de Datos Sintéticos ShareGPT para Fine-Tuning

[Redacción correspondiente a A.2. Fábrica de Datos Sintéticos ShareGPT para Fine-Tuning]

### A.3. Plataforma Web SipánGPT (Next.js + RAG Sipán-STAIR)

[Redacción correspondiente a A.3. Plataforma Web SipánGPT (Next.js + RAG Sipán-STAIR)]

### A.4. Suite de Evaluación Automatizada y Benchmark Científico

[Redacción correspondiente a A.4. Suite de Evaluación Automatizada y Benchmark Científico]

## Anexo B. Plataforma Web SipánGPT en Producción (Acceso y URLs)

[Redacción correspondiente a Anexo B. Plataforma Web SipánGPT en Producción (Acceso y URLs)]

## Anexo C. Diccionario de Base de Datos y Esquemas Prisma / PostgreSQL

[Redacción correspondiente a Anexo C. Diccionario de Base de Datos y Esquemas Prisma / PostgreSQL]

## Anexo D. Manual de Usuario y Guía de Operación de SipánGPT

[Redacción correspondiente a Anexo D. Manual de Usuario y Guía de Operación de SipánGPT]

## Anexo E. Dataset Consolidado de 400 Diálogos en Hugging Face Hub

[Redacción correspondiente a Anexo E. Dataset Consolidado de 400 Diálogos en Hugging Face Hub]

## Anexo F. Registro Completo de Inferencia y Calificación del Benchmark (50 Casos)

[Redacción correspondiente a Anexo F. Registro Completo de Inferencia y Calificación del Benchmark (50 Casos)]

## Anexo G. Instrumento de Evaluación de Usabilidad (Cuestionario SUS)

[Redacción correspondiente a Anexo G. Instrumento de Evaluación de Usabilidad (Cuestionario SUS)]


## Anexo H. Guía de entrevista diagnóstica aplicada al personal de operaciones de TI

**Objetivo del instrumento:** Diagnosticar la situación operativa preliminar, la volumetría de solicitudes, los tiempos de respuesta y las limitaciones tecnológicas del área de soporte técnico de tecnologías de la información de la universidad bajo estudio.

**Informante:** Personal técnico del área de operaciones de TI de la universidad privada en la región Lambayeque.

---

**Pregunta 1:** ¿Podrías proporcionarme información sobre el tiempo promedio (o un estimado) de respuesta actual para las consultas de los usuarios en el sistema de TI?  
**Respuesta:** En relación a los tiempos de respuesta, depende mucho del nivel de requerimiento o incidencia que nos envían los diferentes tipos de usuario. Hay casos que se pueden resolver en un promedio de 5 a 10 minutos, otros que se resuelven en el transcurrir del día y otros que se resuelven hasta en 72 horas promedio.

**Pregunta 2:** ¿Existen tiempos de espera particularmente largos en ciertos periodos del ciclo universitario? Si es así, ¿cuáles son las causas más comunes?  
**Respuesta:** Sí, hay casos que se toman más de 24 horas para ser resueltos. Las causas principales identificadas son:
- Se tiene que dar una revisión a profundidad por parte del área de desarrollo.
- Se tiene que coordinar con otras áreas administrativas para la revisión (como Registros Académicos y Tesorería).
- No se brinda toda la información necesaria al momento de formular la consulta por parte del usuario.
- No se da respuesta inmediata a nuestras consultas remitidas entre áreas.

**Pregunta 3:** ¿Cómo afecta el tiempo de respuesta a la satisfacción de los usuarios?  
**Respuesta:** El tiempo de respuesta es muy importante, ya que este implica que el usuario nos otorgue una conformidad en relación a la respuesta brindada. Asimismo, influye la urgencia con la que el usuario necesita la solución o respuesta a su requerimiento.

**Pregunta 4:** ¿Cuáles son las principales quejas o comentarios negativos que reciben de los usuarios sobre la atención que brindan actualmente?  
**Respuesta:** No podemos considerar quejas severas por parte del usuario; sin embargo, lo que solicitan reiteradamente es que se debería contar con un medio donde se les pueda dar respuestas más rápidas o se pueda dar solución inmediata a los inconvenientes que presentan.

**Pregunta 5:** ¿Hay algún aspecto en el que el equipo de soporte de TI considere que podría mejorar la calidad del servicio?  
**Respuesta:** Sí, se podría mejorar sustancialmente implementando herramientas automatizadas que ayuden a los usuarios a encontrar respuestas más rápidas y oportunas durante las 24 horas del día.

**Pregunta 6:** ¿Cómo se mide actualmente la calidad de la atención en términos de satisfacción de los usuarios?  
**Respuesta:** Actualmente, a todos los usuarios que se atiende se les envía una encuesta para que nos brinden sus comentarios y retroalimentación.

**Pregunta 7:** ¿Cómo describirías la carga de trabajo del personal de TI en relación con las solicitudes de soporte que reciben durante un ciclo universitario?  
**Respuesta:** La carga sí es alta para el área, debido a que somos un área donde nos llegan requerimientos e incidencias de todas las dependencias, incluyendo docentes, administrativos y estudiantes de las diferentes facultades.

**Pregunta 8:** ¿Cuántas solicitudes, en promedio, recibe el equipo de soporte de TI por ciclo universitario?  
**Respuesta:** Existe un promedio de entre 1400 y 1500 solicitudes que se reciben en el área por ciclo académico.

**Pregunta 9:** ¿Qué limitaciones has notado en las tecnologías actuales que puedan estar afectando la eficiencia o la calidad de la atención?  
**Respuesta:** Actualmente no existe un solo medio unificado para recibir y canalizar los requerimientos institucionales, lo cual fragmenta los canales asistenciales.
