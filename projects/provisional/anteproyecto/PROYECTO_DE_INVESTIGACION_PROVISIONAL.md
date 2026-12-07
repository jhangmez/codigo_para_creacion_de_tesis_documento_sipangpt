# UNIVERSIDAD NACIONAL PEDRO RUIZ GALLO

## FACULTAD DE INGENIERÍA CIVIL, DE SISTEMAS Y DE ARQUITECTURA

### UNIDAD DE INVESTIGACIÓN

# PROYECTO DE INVESTIGACIÓN

## I. INFORMACIÓN GENERAL

### 1.1. Título

Asistente conversacional basado en recuperación jerárquica híbrida contrastado con ajuste fino local para soporte de TI en una universidad privada de Lambayeque

### 1.2. Autores

Gomez Padilla Jhan Carlos (jgomezpad@unprg.edu.pe)

Pantaleón Sirlopú Anthony Guillermo (apantaleons@unprg.edu.pe)

### 1.3. Asesor

[Por asignar]

### 1.4. Proyecto presentado para lograr el:

Título profesional de Ingeniero de Sistemas

### 1.5. Línea de investigación

Ingenierías y Tecnologías

### 1.6. Lugar

Universidad privada de la región Lambayeque (área de operaciones de TI)

### 1.7. Duración estimada del proyecto

6 meses

### 1.8. Fecha de inicio

06 de diciembre de 2026

### 1.9. Fecha de término

06 de junio de 2027

## II. PLANTEAMIENTO DE LA INVESTIGACIÓN

### 2.1. Síntesis de la situación problemática

En el contexto global contemporáneo, la acelerada transformación digital ha redefinido la operatividad y la gestión de servicios en las instituciones de educación superior. De acuerdo con Banu (2023), la integración estratégica de las tecnologías de la información (TI) en la administración educativa resulta determinante para garantizar la continuidad académica, optimizar la comunicación interdepartamental y simplificar procesos operativos complejos. No obstante, a medida que las universidades incorporan múltiples plataformas tecnológicas como campus virtuales, pasarelas de pago en línea, módulos de matrícula y bibliotecas digitales, la demanda asistencial dirigida a los equipos de soporte técnico experimenta un incremento sostenido (Serrano et al., 2021). Diversas investigaciones evidencian que los métodos tradicionales basados en ventanillas presenciales, correos electrónicos o sistemas estáticos de tickets resultan insuficientes para absorber volúmenes simultáneos de consultas, generando sobrecarga operativa y demoras significativas (Okonkwo & Ade-Ibijola, 2021).

En el ámbito regional, una universidad privada ubicada en la región Lambayeque opera múltiples aplicativos informáticos descentralizados para su gestión académica y administrativa. La coexistencia de estas plataformas independientes, sumada a la concurrencia masiva de usuarios durante hitos del calendario académico como matrículas, vencimientos de pensiones y evaluaciones, concentra una alta demanda de requerimientos sobre el equipo de operaciones de TI. Según el diagnóstico preliminar recabado en la unidad (ver Anexo 3), se gestionan entre 1400 y 1500 solicitudes por ciclo académico provenientes de estudiantes, docentes y personal administrativo.

Asimismo, los tiempos de resolución presentan una amplia variabilidad que oscila entre 5 y 10 minutos para consultas simples y hasta 72 horas para casos que exigen coordinación interdepartamental o revisión técnica especializada. Esta dispersión temporal responde a la fragmentación de la normativa en decenas de manuales y reglamentos, así como a la ausencia de un canal centralizado de autoservicio disponible las 24 horas del día. Tal como demuestran Promsiri et al. (2025), la prontitud de respuesta y la entrega oportuna de información precisa constituyen determinantes centrales de la satisfacción en servicios conversacionales.

Frente a este escenario, ampliar indefinidamente el personal de soporte para cubrir jornadas continuas resulta económicamente inviable, mientras que los asistentes convencionales basados en árboles de decisión o palabras clave rígidas carecen de flexibilidad semántica para comprender el lenguaje natural de los usuarios (Adamopoulou & Moussiades, 2020; Okonkwo & Ade-Ibijola, 2021). Por otra parte, utilizar modelos generativos de lenguaje de manera aislada conlleva el riesgo de alucinación fáctica, emitiendo respuestas verosímiles pero normativamente incorrectas en trámites y pagos (Lewis et al., 2020).

Por consiguiente, se plantea investigar una arquitectura conversacional basada en recuperación jerárquica híbrida guiada por estructura documental sobre modelos Transformer en nube vía API, contrastada experimentalmente con un modelo Transformer compacto entrenado localmente mediante ajuste fino eficiente de bajo rango (LoRA) y con un control sin recuperación (Zero-Shot). Cabe precisar que las denominaciones técnicas «SipánGPT» (plataforma web) y «Sipán-STAIR» (motor de recuperación jerárquica) se adoptarán como nombres clave en homenaje al patrimonio histórico y cultural de la región Lambayeque, desvinculándose de cualquier marca comercial o entidad educativa particular.

### 2.2. Formulación del problema de investigación

¿En qué medida un asistente conversacional basado en recuperación jerárquica híbrida, contrastado con un modelo Transformer compacto con ajuste fino local y una línea base sin recuperación (Zero-Shot), optimiza el tiempo de primera respuesta, la exactitud fáctica normativa y la usabilidad percibida en el soporte de operaciones de TI de una universidad privada de Lambayeque?

### 2.3. Hipótesis o solución del problema

Hipótesis general: La implementación de un asistente conversacional basado en recuperación jerárquica híbrida sobre modelos Transformer optimizará significativamente la eficiencia operativa y la calidad fáctica de la atención de consultas frecuentes de soporte en operaciones de TI en una universidad privada de Lambayeque, superando de manera sustancial a la adaptación paramétrica local aislada y a la generación directa sin recuperación documental.

Hipótesis específica 1 (H1): El asistente conversacional basado en recuperación jerárquica híbrida reducirá el tiempo promedio de primera respuesta (FRT) en consultas informativas y procedimentales de primer contacto (Tier-0 y Tier-1) a menos de un minuto por requerimiento, frente al piso diagnóstico de 5 a 10 minutos registrado en los canales tradicionales.

Hipótesis específica 2 (H2): La arquitectura de recuperación jerárquica híbrida alcanzará una exactitud fáctica normativa significativamente superior y una menor tasa de alucinaciones en comparación tanto con el control sin recuperación (Zero-Shot) sobre el mismo modelo vía API como con el modelo Transformer compacto local ajustado mediante LoRA.

### 2.4. Objetivo general

Desarrollar y validar un asistente conversacional basado en recuperación jerárquica híbrida sobre modelos Transformer, contrastado experimentalmente con ajuste fino local (LoRA), para optimizar la atención de consultas de soporte en operaciones de TI en una universidad privada de Lambayeque.

### 2.5. Objetivos específicos

1. Construir y estructurar un corpus documental multimodal y un conjunto de datos conversacional sintético en formato ShareGPT/ChatML a partir de los manuales de usuario y reglamentos vigentes de soporte en operaciones de TI.

2. Implementar y entrenar un modelo Transformer compacto mediante ajuste fino eficiente de bajo rango (LoRA) con cuantización a 4 bits en formato GGUF sobre infraestructura local de borde como línea base de adaptación paramétrica.

3. Diseñar e implementar una arquitectura de recuperación jerárquica híbrida guiada por tabla de contenidos sobre un modelo de lenguaje Transformer en nube vía API, integrando poda estructural en memoria, búsqueda denso-léxica (KNN + BM25 + RRF) y expansión contextual de fragmentos.

4. Desarrollar y desplegar una plataforma web conversacional contenerizada con transmisión reactiva en tiempo real (SSE), panel de citación normativa verificable, soporte multimodelo y control de acceso basado en roles (RBAC).

5. Contrastar experimentalmente mediante un diseño de ablación de tres vías (ajuste fino local LoRA, control Zero-Shot vía API sin recuperación y recuperación jerárquica híbrida) la exactitud fáctica, tasa de alucinación, recuperación documental y latencia en validación y prueba fuera de muestra (held-out) bajo arbitraje ciego Reference-Guided LLM-as-a-Judge, así como evaluar la usabilidad percibida (escala SUS) y satisfacción con usuarios finales.

## III. DISEÑO TEÓRICO

### 3.1. Antecedentes

#### 3.1.1. Antecedentes nacionales

Anaya y Rodríguez (2026) desarrollaron un chatbot conversacional basado en inteligencia artificial para el Área de Admisión de la Universidad Nacional Pedro Ruiz Gallo con el objetivo de optimizar la atención de consultas frecuentes de los postulantes. Implementaron el modelo GPT-3.5 Turbo mediante la API de Asistentes de OpenAI bajo un esquema RAG con almacén vectorial, articulado con Node.js, Express y la API de WhatsApp Cloud. En la validación comparativa frente a documentos oficiales alcanzaron una precisión del 75% en respuestas correctas (15 de 20 consultas evaluadas) y tiempos de respuesta de pocos segundos, recomendando estructurar la base documental en texto plano normalizado para elevar la fidelidad semántica.

Veliz y Velásquez (2024) implementaron un asistente virtual integrado a WhatsApp para la atención de consultas sobre gestión académica en la Universidad Nacional Pedro Ruiz Gallo bajo Scrum y tableros Kanban. Construido con Python, Flask, Pandas y Twilio, organizó la información en árboles temáticos sobre matrículas, convalidaciones y grados. En una muestra de 307 estudiantes post-implementación, la satisfacción estudiantil se elevó de 48,70% a 89,45% y la usabilidad alcanzó un promedio del 86,80%, demostrando el impacto positivo de automatizar dudas recurrentes universitarias.

Quispe (2024) implementó el chatbot web «Upcito» para orientar a egresados sobre trámites de grados y títulos en la Universidad Peruana de Ciencias e Informática. Con un diseño preexperimental sobre 54 egresados y cuestionario SERVQUAL (Alfa de Cronbach entre 0,834 y 0,850), la prueba de Wilcoxon confirmó mejoras significativas (p = 0,000), elevando la calidad percibida de 2,0370 a 3,7963 sobre 5 puntos y reduciendo la insatisfacción inicial de 81,5% a 1,9%.

Musayón (2023) evaluó el impacto de un agente conversacional basado en modelos de lenguaje de OpenAI en una muestra probabilística de 132 estudiantes de la Universidad Nacional Toribio Rodríguez de Mendoza de Amazonas. Mediante la prueba de rangos con signo de Wilcoxon (p = 0,000), el primer tiempo promedio de respuesta descendió de 626,72 minutos a 0,0909 minutos (mediana de 5,4 segundos) y la satisfacción estudiantil aumentó de 68,13% a 86,65%, subrayando la necesidad de mantener actualizada la base documental.

Lopez y Segura (2023) desarrollaron un asistente con Node.js, JavaScript y Google Dialogflow gestionado bajo Kanban para atender consultas sobre grados académicos y títulos en la Universidad de San Martín de Porres. Bajo la norma ISO/IEC 25010 y el modelo SERVQUAL alcanzaron una usabilidad de 8,89 sobre 10 puntos y una mejora del 83,52% en calidad de atención, resolviendo dudas en lapsos de 1 a 2 minutos.

#### 3.1.2. Antecedentes internacionales

Kumar et al. (2026) propusieron STAIR (STructure Aware Information Retriever), un sistema que indexa y recupera secciones aprovechando la tabla de contenidos global de documentos extensos mediante ajuste fino de Mistral Instruct v0.2 con adaptadores LoRA y decodificación restringida. En el benchmark SearchTome, STAIR obtuvo 82,6% en Recall@1 y 90,8% en Recall@3, reduciendo la alucinación estructural por debajo del 0,05% frente a recuperadores planos como BM25 (59,5%) o DPR (68,7%).

Hartono et al. (2025) contrastaron RAG con ChromaDB frente a ajuste fino con cuantización a 4 bits sobre Gemma-2-2b-it para servicios académicos universitarios en Indonesia a partir de reglamentos y consultas estudiantiles. Utilizando el marco RAGAS, el esquema RAG sobre el modelo base obtuvo el mejor desempeño global (0,72 RAGAS y 0,78 de fidelidad), mientras que el ajuste fino previo sufrió pérdida severa de fidelidad ante información cambiante, recomendando combinar recuperación robusta y mecanismos de ordenamiento.

Neumann et al. (2025) diseñaron y evaluaron «MoodleBot», un agente RAG de código abierto integrado a Moodle con LangChain, LlamaIndex, GPT-4 y base vectorial Weaviate en la Universidad RWTH Aachen. En una muestra de 46 estudiantes evaluados bajo TAM, reportaron alta facilidad de uso (PEOU3 = 4,60) y una exactitud técnica del 88% validada por asistentes docentes sobre 100 respuestas, recomendando estudiar alternativas de menor costo operativo.

Neupane et al. (2024) desarrollaron BARKPLUG v.2 en la Mississippi State University integrando contenido de 42 dependencias universitarias en ChromaDB con LangChain, GPT-3.5-Turbo y Django. El sistema alcanzó una media armónica RAGAS de 0,96, una exactitud de respuesta de 0,8923 y una usabilidad media de 67,75 puntos en la escala SUS aplicada a 50 estudiantes.

Parrales-Bravo et al. (2024) construyeron «CSM» en la Universidad de Guayaquil empleando un perceptrón multicapa con NLTK y PostgreSQL integrado a Telegram para consultas sobre pagos y matrícula, logrando 83,20% de exactitud en validación cruzada y tiempos de atención entre 3,16 y 3,50 minutos frente a la atención presencial.

Sarthi et al. (2024) presentaron RAPTOR, un sistema de indexación jerárquica ascendente basado en agrupamiento suave y resúmenes recursivos sobre FAISS, alcanzando 82,6% de precisión en QuALITY y F1 de 55,7% en QASPER, demostrando la superioridad de la recuperación jerárquica sobre el particionado plano tradicional en documentos largos.

Zheng et al. (2023) formalizaron el paradigma LLM-as-a-Judge mediante MT-Bench y Chatbot Arena, demostrando que un juez LLM de frontera con arbitraje guiado por referencia y cadena de pensamiento alcanza un 85% de concordancia con evaluadores humanos expertos (superando el acuerdo interhumano de 81%) y mitiga sesgos de posición y verbosidad.

Criterios de selección de antecedentes y brecha científica: Los 12 antecedentes presentados (2023–2026) fueron seleccionados por su pertinencia directa con asistentes conversacionales en educación superior, recuperación aumentada jerárquica, contraste empírico entre RAG y ajuste fino eficiente y evaluación automatizada mediante árbitros LLM. La revisión revela que los estudios nacionales suelen emplear flujos estáticos o RAG plano sin jerarquía documental, mientras que la literatura internacional carece de estudios que contrasten en ablación de tres vías (ajuste fino local LoRA en hardware de borde, control Zero-Shot sin recuperación y RAG jerárquico híbrido guiado por tabla de contenidos) sobre operaciones de TI universitarias reales. El cuadro comparativo detallado se incluye en el Anexo 2.

### 3.2. Bases teóricas

3.2.1. Operaciones de TI e ITSM en educación superior: La gestión de servicios de tecnologías de la información (ITSM) bajo el marco ITIL 4 estructura el ciclo de vida de incidentes y solicitudes de primer contacto (Tier-0 y Tier-1) para maximizar la resolución temprana y liberar capacidad especializada hacia escalamientos complejos de segundo y tercer nivel (AXELOS, 2019; Babar et al., 2025; Serrano et al., 2021). En entornos universitarios, los canales digitales de autoservicio reducen los tiempos de espera y elevan la calidad percibida cuando entregan información normativa precisa (Banu, 2023; Promsiri et al., 2025).

3.2.2. Modelos Transformer, ajuste fino local LoRA y RAG jerárquico híbrido: La arquitectura Transformer sustentada en autoatención multi-cabeza constituye la base de los modelos de lenguaje actuales (Vaswani et al., 2017). Para adaptar modelos compactos en hardware limitado, el método LoRA congela los pesos preentrenados e introduce matrices entrenables de bajo rango (Hu et al., 2021), permitiendo exportar artefactos cuantizados a 4 bits en formato GGUF (Gerganov, 2024; Unsloth AI, 2024). En contraste, la Generación Aumentada por Recuperación (RAG) acopla una memoria no paramétrica externa para mitigar alucinaciones y desactualización (Brown et al., 2025; Gao et al., 2023; Lewis et al., 2020). Al incorporar navegación estructural por tabla de contenidos (Kumar et al., 2026) junto con búsqueda híbrida exacta vectorial y léxica BM25 fusionada mediante Reciprocal Rank Fusion (RRF; Cormack et al., 2009; Robertson & Zaragoza, 2009), se preserva la jerarquía de artículos y procedimientos. La evaluación se fundamentará en exactitud fáctica categórica, tasa de alucinaciones explícitas (Asgari et al., 2025; Fawcett, 2006), métricas de recuperación y arbitraje ciego entre proveedores (Gu et al., 2026; Zheng et al., 2023).

3.2.3. Infraestructura de borde y ejecución local: Los principios de computación en el borde (Zhou et al., 2019) y Green AI (Schwartz et al., 2020) promueven el entrenamiento e inferencia de modelos compactos sobre estaciones locales de memoria unificada con aceleración por GPU integrada mediante Apple MLX y Metal Performance Shaders (Apple Inc., 2024; Gemma Team, 2024; Hannun et al., 2023), ejecutados localmente con Ollama y llama.cpp (Gerganov, 2024; Ollama, 2024).

3.2.4. Arquitectura de software, persistencia y metodologías de proceso: La plataforma web seguirá el patrón Clean Architecture y los atributos de calidad ISO/IEC 25010:2023 (ISO, 2023; Martin, 2017), combinando Next.js App Router, React 19 y Vercel AI SDK sobre API REST, transmisión Server-Sent Events (SSE), autenticación segura con Auth.js y control de acceso basado en roles RBAC (Auth.js, 2026; Fielding, 2000; Hickson, 2015; INCITS, 2012; Meta Platforms, 2024; Vercel, 2024). La persistencia se alojará en PostgreSQL 16 con Prisma ORM y la extensión pgvector provisionada para escalabilidad futura hacia índices HNSW (Kane, 2024; Malkov & Yashunin, 2020; PostgreSQL Global Development Group, 2024; Prisma Data, 2024), desplegada mediante contenedores Docker multietapa, GitHub Actions/GHCR y túneles cifrados Cloudflare (Cloudflare, Inc., 2026; Docker Inc., 2026a, 2026b; GitHub, Inc., 2026). El ciclo de desarrollo e investigación se regirá por CRISP-ML(Q), CRISP-ML(QS) y tableros ágiles Kanban (Coleman & Vacanti, 2025; Garg & Mittal, 2026; Studer et al., 2021).

## IV. DISEÑO METODOLÓGICO

### 4.1. Tipificación de la investigación

A. Enfoque (cuantitativa o cualitativa): La investigación adoptará un enfoque mixto (cuantitativo y cualitativo) (Dawadi et al., 2021). El componente cuantitativo medirá la exactitud fáctica, la tasa de alucinaciones explícitas, las métricas de recuperación documental, la latencia en segundos y los puntajes de usabilidad SUS y satisfacción. El componente cualitativo comprenderá el análisis diagnóstico previo al personal de TI y la inspección explicativa de fallos y omisiones emitida por el árbitro evaluador (Gu et al., 2026).

B. Diseño (experimental o no experimental): Corresponderá a un diseño cuasi-experimental con post-prueba en entorno real (Følstad et al., 2021), articulado mediante una ablación controlada de tres vías: ajuste fino local (LoRA en GGUF de 4 bits), control sin recuperación (Zero-Shot) sobre el modelo Transformer en nube vía API y arquitectura de recuperación jerárquica híbrida sobre el mismo modelo en nube.

C. Alcance de la investigación: Tendrá un alcance explicativo-correlacional, orientado a explicar causalmente cómo la recuperación jerárquica híbrida incide en la mejora de la exactitud normativa, la mitigación de alucinaciones y la reducción de los tiempos de primera respuesta frente a las líneas base.

D. Finalidad (básica o aplicada): Será una investigación aplicada, enfocada en diseñar, construir y desplegar una plataforma web conversacional verificable para resolver una necesidad operativa real del soporte de TI universitario (ver síntesis en la matriz de consistencia del Anexo 4).

### 4.2. Tabla de operacionalización de variable

Las variables independiente (X) y dependiente (Y) del estudio se operacionalizan en la Tabla 1.

**Tabla 1**  
*Operacionalización de las variables de investigación*

| Variable | Conceptualización | Dimensiones | Indicadores | Instrumentos |
| :--- | :--- | :--- | :--- | :--- |
| Variable Independiente (X): Asistente conversacional basado en recuperación jerárquica híbrida contrastado con ajuste fino local | Sistema conversacional sobre modelos Transformer que articula un motor RAG jerárquico híbrido en nube vía API (poda ToC, KNN + BM25 + RRF y expansión contextual) contrastado experimentalmente con un modelo compacto local adaptado con LoRA y un control Zero-Shot (Kumar et al., 2026; Lewis et al., 2020). | Desempeño técnico y fidelidad algorítmica | Exactitud fáctica global (C = 1,0; P = 0,5; I = 0,0); tasa de fallos (% I); tasa de alucinaciones explícitas (%); latencia media (s); recuperación documental (DocRecall@K, MRR). | Suite automatizada de ablación de tres vías en dos etapas (validación N = 50 y prueba ciega held-out N = 25) con arbitraje Reference-Guided LLM-as-a-Judge y registros cronometrados. |
| Variable Independiente (X): Asistente conversacional basado en recuperación jerárquica híbrida contrastado con ajuste fino local | Integración operativa de la rama paramétrica en borde (GGUF 4 bits) y la rama no paramétrica en plataforma web contenerizada. | Arquitectura e integración tecnológica | Cobertura de corpus estructurado en árbol ToC (13 documentos); operatividad comparada Rama A vs. Rama B; disponibilidad API REST, streaming SSE y control RBAC. | Matriz de cobertura documental; pruebas de integración y seguridad RBAC; ficha técnica de arquitectura. |
| Variable Dependiente (Y): Eficiencia y calidad de la atención en operaciones de TI | Capacidad del soporte tecnológico institucional para resolver consultas frecuentes de primer contacto de manera oportuna, fácticamente exacta y satisfactoria (AXELOS, 2019; Serrano et al., 2021). | Eficiencia operativa en el soporte | Tiempo promedio de primera respuesta (FRT en segundos) frente al piso diagnóstico tradicional (5 a 10 min dentro de una dispersión de hasta 72 h); disponibilidad continua (24/7). | Registros de latencia de la suite experimental; guía de entrevista diagnóstica al personal de TI (Anexo 3). |
| Variable Dependiente (Y): Eficiencia y calidad de la atención en operaciones de TI | Conformidad normativa y ausencia de desinformación procedimental en las respuestas emitidas. | Calidad y fidelidad asistencial | Tasa de resolución correcta con citación normativa verificable; reducción de respuestas erróneas frente a líneas base. | Matriz comparativa de evaluación ciega Reference-Guided LLM-as-a-Judge contrastada contra manuales vigentes. |
| Variable Dependiente (Y): Eficiencia y calidad de la atención en operaciones de TI | Percepción de facilidad de uso, aprendizaje y satisfacción global del usuario universitario final (Brooke, 1996; Gelibolu, 2026). | Usabilidad y satisfacción del usuario final | Puntaje global en la Escala de Usabilidad del Sistema (SUS, 0 a 100); nivel de satisfacción global (%). | Cuestionario estandarizado SUS (10 ítems Likert 1 a 5) y encuesta de satisfacción en usuarios finales (n = 15 a 30). |

*Fuente:* Elaboración propia, adaptado de AXELOS (2019), Brooke (1996), Gelibolu (2026), Kumar et al. (2026), Lewis et al. (2020) y Serrano et al. (2021).

### 4.3. Población y muestra

Población y muestra documental: Del acervo público de transparencia de la institución (98 documentos institucionales), se seleccionará mediante muestreo intencional por criterios operativos (Campbell et al., 2020) una muestra de 13 manuales de usuario y reglamentos oficiales vigentes agrupados en cinco módulos temáticos de soporte de TI (ver Anexo 1), excluyendo documentos administrativos ajenos al soporte estudiantil y docente.

Muestra de entrenamiento y evaluación experimental: A partir de la segmentación estructural del corpus se sintetizarán 400 diálogos en formato dual ShareGPT/ChatML (70% monoturno y 30% multiturno) bajo esquemas validados con Pydantic v2 (Barati et al., 2025; Kim, 2025; Pydantic Services Inc., 2025; Xu et al., 2026; Ziegler et al., 2025), estratificados en 350 casos para ajuste fino local y 50 casos para validación iterativa (Dev). Adicionalmente, se conformará un conjunto de prueba ciego fuera de muestra (Held-Out) de 25 consultas inéditas verificadas contra fuga semántica para la evaluación final congelada.

Muestra de usuarios finales: Para la validación de usabilidad y satisfacción en producción se trabajará con una muestra intencional de entre 15 y 30 usuarios universitarios voluntarios mediante tareas guiadas en la plataforma web desplegada.

### 4.4. Técnicas, instrumentos, equipos y materiales

Técnicas e instrumentos: Se emplearán el análisis documentario sobre los 13 documentos oficiales vigentes, la entrevista diagnóstica estructurada al personal de TI (ver Anexo 3), pruebas automatizadas de ablación de tres vías arbitradas a ciegas mediante Reference-Guided LLM-as-a-Judge entre proveedores distintos (Microsoft, 2026; OpenAI, 2026; Zheng et al., 2023) y una encuesta estructurada basada en la Escala de Usabilidad del Sistema (SUS; Brooke, 1996) junto con reactivos de satisfacción asistencial (Gelibolu, 2026; Yu et al., 2024).

Equipos e infraestructura: El entrenamiento local LoRA y la cuantización GGUF a 4 bits se ejecutarán en una estación de borde Apple Silicon M4 con 16 GB de memoria unificada mediante Unsloth, Apple MLX y Ollama. La plataforma web contenerizada y el motor RAG jerárquico híbrido se desplegarán en un Servidor Privado Virtual (VPS) Linux mediante Docker Compose, GitHub Actions/GHCR, PostgreSQL 16 (con pgvector provisionado para escalabilidad futura) y Cloudflare.

Materiales y aspectos éticos: Se utilizarán APIs de modelos de lenguaje y embeddings vía Google Gemini API (Google, 2026), frameworks Next.js 16, React 19, Vercel AI SDK, Prisma ORM y Pydantic v2. Toda la información se restringirá a manuales públicos, aplicando anonimización estricta y consentimiento informado conforme al Decreto Supremo N.° 016-2024-JUS sobre protección de datos personales (Ministerio de Justicia y Derechos Humanos del Perú, 2024) y los lineamientos de inteligencia artificial responsable (Unión Europea, 2024).

## V. ACTIVIDADES Y RECURSOS

### 5.1. Cronograma

El desarrollo del proyecto se ejecutará en un horizonte de seis meses (24 semanas), distribuido en ocho etapas alineadas con los cinco objetivos específicos y el marco CRISP-ML(Q) / CRISP-ML(QS) (ver Tabla 2 y el desglose operativo en el Anexo 5).

**Tabla 2**  
*Cronograma de ejecución del proyecto de tesis (6 meses)*

| Id | Etapas | M1S1 | M1S2 | M1S3 | M1S4 | M2S1 | M2S2 | M2S3 | M2S4 | M3S1 | M3S2 | M3S3 | M3S4 | M4S1 | M4S2 | M4S3 | M4S4 | M5S1 | M5S2 | M5S3 | M5S4 | M6S1 | M6S2 | M6S3 | M6S4 |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| 1 | Análisis teórico y diseño metodológico | X | X | X | X |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| 2 | Ingesta multimodal y corpus ShareGPT (OE1) |  |  |  |  | X | X | X | X |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| 3 | Entrenamiento LoRA y GGUF local (OE2) |  |  |  |  |  |  |  |  | X | X | X |  |  |  |  |  |  |  |  |  |  |  |  |  |
| 4 | Arquitectura RAG jerárquica híbrida (OE3) |  |  |  |  |  |  |  |  |  |  | X | X | X | X |  |  |  |  |  |  |  |  |  |  |
| 5 | Plataforma web SSE y despliegue (OE4) |  |  |  |  |  |  |  |  |  |  |  |  | X | X | X | X |  |  |  |  |  |  |  |  |
| 6 | Ablación 3 vías, Held-Out y SUS (OE5) |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | X | X | X | X |  |  |  |  |
| 7 | Análisis estadístico e informe final |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | X | X | X | X |  |  |
| 8 | Revisión, artículo y sustentación |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | X | X |

*Fuente:* Elaboración propia. Nota: el Mes 1 inicia el 06 de diciembre de 2026 y el Mes 6 concluye el 06 de junio de 2027 (ver desglose semanal en el Anexo 5).

### 5.2. Presupuesto

**Tabla 3**  
*Presupuesto proyectado del proyecto de investigación*

| Descripción | Cantidad | Precio unitario (S/) | Precio total (S/) |
| :--- | :--- | :--- | :--- |
| Personal investigador (dedicación parcial 6 meses) | 2 | 1800,00 | 3600,00 |
| Infraestructura local de cómputo y almacenamiento | 1 | 4200,00 | 4200,00 |
| Servidor privado virtual (VPS) y dominio por 6 meses | 6 | 45,00 | 270,00 |
| Consumo de APIs de modelos de lenguaje y evaluación | 1 | 220,00 | 220,00 |
| Servicio de internet y energía eléctrica (6 meses) | 6 | 120,00 | 720,00 |
| Movilización, impresiones y trámites administrativos | 1 | 350,00 | 350,00 |
| Total proyectado del proyecto (S/) |  |  | 9360,00 |

*Fuente:* Elaboración propia.

Total del proyecto: S/ 9360,00 (nueve mil trescientos sesenta con 00/100 soles).

### 5.3. Financiamiento

El presupuesto integral del proyecto será asumido en su totalidad con recursos propios de los autores de la investigación.

### 5.4. Productos y difusión de resultados

Al concluir la investigación se entregará el informe final de tesis y un artículo científico para su difusión académica en la UNPRG, junto con los artefactos reproducibles del corpus estructurado, el modelo compacto cuantizado, el código fuente de la plataforma web contenerizada y los conjuntos de evaluación debidamente anonimizados.

## BIBLIOGRAFÍA

Adamopoulou, E., & Moussiades, L. (2020). Chatbots: History, technology, and applications. *Machine Learning with Applications*, 2, Artículo 100006. https://doi.org/10.1016/j.mlwa.2020.100006

Anaya Sánchez, J. D., & Rodríguez Mendoza, M. A. (2026). *Chatbot conversacional basado en inteligencia artificial para optimizar la atención de consultas frecuentes en el Área de Admisión de la Universidad Nacional Pedro Ruiz Gallo* [Tesis de pregrado, Universidad Nacional Pedro Ruiz Gallo]. Repositorio Institucional UNPRG.

Apple Inc. (2024). *Metal Performance Shaders framework documentation*. Apple Developer Documentation. https://developer.apple.com/documentation/metalperformanceshaders

Asgari, E., Montaña-Brown, N., Dubois, M., Khalil, S., Balloch, J., Yeung, J. A., & Pimenta, D. (2025). A framework to assess clinical safety and hallucination rates of LLMs for medical text summarisation. *npj Digital Medicine*, 8(1), Artículo 274. https://doi.org/10.1038/s41746-025-01670-7

Auth.js. (2026, 11 de junio). *Upgrade guide (NextAuth.js v5)*. Auth.js Documentation. https://authjs.dev/getting-started/migrating-to-v5

AXELOS. (2019). *ITIL Foundation: ITIL 4 edition*. The Stationery Office (TSO).

Babar, Z., Paul, R., Rahman, M. A., & Barua, T. (2025). A systematic review of human-AI collaboration in IT support services: Enhancing user experience and workflow automation. *Journal of Sustainable Development and Policy*, *1*(1), 65–89. https://doi.org/10.63125/grqtf978

Banu, A. (2023). The impact of technology integration in educational management and administration. *International Journal for Multidisciplinary Research (IJFMR)*, 5(6), 1–8. https://doi.org/10.36948/ijfmr.2023.v05i06.10858

Barati, I., Amiri, M., & Faili, H. (2025). SearchInstruct: Enhancing domain adaptation via retrieval-based instruction dataset creation. *arXiv preprint arXiv:2509.10708*. https://doi.org/10.48550/arXiv.2509.10708

Brooke, J. (1996). SUS: A quick and dirty usability scale. En P. W. Jordan, B. Thomas, B. A. Weerdmeester, & I. L. McClelland (Eds.), *Usability evaluation in industry* (pp. 189–194). Taylor & Francis.

Brown, A., Roman, M., & Devereux, B. (2025). A systematic literature review of retrieval-augmented generation: Techniques, metrics, and challenges. *Big Data and Cognitive Computing*, 9(12), Artículo 320. https://doi.org/10.3390/bdcc9120320

Campbell, S., Greenwood, M., Prior, S., Shearer, T., Walkem, K., Young, S., Bywaters, D., & Walker, K. (2020). Purposive sampling: Complex or simple? Research case examples. *Journal of Research in Nursing*, 25(8), 652–661. https://doi.org/10.1177/1744987120927206

Cloudflare, Inc. (2026). *Cloudflare Tunnel and SSL/TLS edge network documentation*. Cloudflare Developers. https://developers.cloudflare.com/tunnel/

Coleman, J., & Vacanti, D. (2025). *The Kanban guide*. KanbanGuides.org. https://kanbanguides.org/the-kanban-guide/2025.5/

Cormack, G. V., Clarke, C. L. A., & Büttcher, S. (2009). Reciprocal rank fusion outperforms Condorcet and individual rank learning methods. *Proceedings of the 32nd International ACM SIGIR Conference on Research and Development in Information Retrieval (SIGIR '09)*, 758–759. https://doi.org/10.1145/1571941.1572114

Dawadi, S., Shrestha, S., & Giri, R. A. (2021). Mixed-methods research: A discussion on its types, challenges, and criticisms. *Journal of Practical Studies in Education*, 2(2), 25–36. https://doi.org/10.46809/jpse.v2i2.20

Docker Inc. (2026a). *Multi-stage builds and Docker Compose documentation*. Docker Docs. https://docs.docker.com/build/building/multi-stage/

Docker Inc. (2026b). *Use containers to build, share and run your applications*. https://www.docker.com/resources/what-container/

Fawcett, T. (2006). An introduction to ROC analysis. *Pattern Recognition Letters*, 27(8), 861–874. https://doi.org/10.1016/j.patrec.2005.10.010

Fielding, R. T. (2000). *Architectural styles and the design of network-based software architectures* [Tesis doctoral, University of California, Irvine]. https://roy.gbiv.com/pubs/dissertation/fielding_dissertation.pdf

Følstad, A., Araujo, T., Law, E. L.-C., Brandtzaeg, P. B., Papadopoulos, S., Reis, L., Baez, M., Laban, G., McAllister, P., Ischen, C., Wald, R., Catania, F., Meyer von Wolff, R., Hobert, S., & Luger, E. (2021). Future directions for chatbot research: An interdisciplinary research agenda. *Computing*, 103(12), 2915–2942. https://doi.org/10.1007/s00607-021-01016-7

Gao, Y., Xiong, Y., Gao, X., Jia, K., Pan, J., Bi, Y., Dai, Y. Q., Sun, J., Wang, M., & Wang, H. (2023). Retrieval-augmented generation for large language models: A survey. *arXiv preprint arXiv:2312.10997*. https://doi.org/10.48550/arXiv.2312.10997

Garg, S., & Mittal, G. (2026). CRISP-ML(QS): Embedding sustainability in AI-ML development lifecycle. *International Journal of Mathematical, Engineering and Management Sciences*, 11(5), 2079–2104. https://doi.org/10.33889/IJMEMS.2026.11.5.083

Gelibolu, M. F. (2026). Determinants and impact of AI-based chatbot adoption in higher education: A TAM–ISSM perspective. *SAGE Open*, 16(4), 1–21. https://doi.org/10.1177/21582440261495170

Gemma Team. (2024). Gemma: Open models based on Gemini research and technology. *arXiv preprint arXiv:2403.08295*. https://doi.org/10.48550/arXiv.2403.08295

Gerganov, G. (2024). *llama.cpp: LLM inference in C/C++ and GGUF specification* [Software de computadora]. GitHub. https://github.com/ggml-org/llama.cpp

GitHub, Inc. (2026). *GitHub Actions and Container Registry (GHCR) documentation*. GitHub Docs. https://docs.github.com/en/actions

Google. (2026). *Gemini API documentation*. Google AI for Developers. https://ai.google.dev/gemini-api/docs

Gu, J., Jiang, X., Shi, Z., Tan, H., Zhai, X., Xu, C., Li, W., Shen, Y., Ma, S., Liu, H., Wang, S., Zhang, K., Lin, Z., Zhang, B., Ni, L., Gao, W., Wang, Y., & Guo, J. (2026). A survey on LLM-as-a-judge. *The Innovation*, 7(6), Artículo 101253. https://doi.org/10.1016/j.xinn.2025.101253

Hannun, A., Digani, J., Katharopoulos, A., & Collobert, R. (2023). *MLX: Efficient and flexible machine learning on Apple silicon* [Software de computadora]. GitHub. https://github.com/ml-explore/mlx

Hartono, C., Pratama, A. R., & Wibirama, S. (2025). Development and usability evaluation of open-source LLM-based question answering virtual assistant for university academic services. *Journal of King Saud University - Computer and Information Sciences*, 37(1), Artículo 102315. https://doi.org/10.1016/j.jksuci.2025.102315

Hickson, I. (2015). *Server-Sent Events* (W3C Recommendation). World Wide Web Consortium (W3C). https://www.w3.org/TR/eventsource/

Hu, E. J., Shen, Y., Wallis, P., Allen-Zhu, Z., Li, Y., Wang, S., Wang, L., & Chen, W. (2021). LoRA: Low-rank adaptation of large language models. *arXiv preprint arXiv:2106.09685*. https://doi.org/10.48550/arXiv.2106.09685

InterNational Committee for Information Technology Standards. (2012). *Information technology – Role based access control* (Estándar ANSI/INCITS 359-2012). American National Standards Institute.

International Organization for Standardization. (2023). *Systems and software engineering: Systems and software Quality Requirements and Evaluation (SQuaRE) – Product quality model* (Estándar ISO/IEC 25010:2023). ISO.

Kane, A. (2024). *pgvector: Open-source vector similarity search for Postgres* [Software de computadora]. GitHub. https://github.com/pgvector/pgvector

Kim, J. (2025, 9 de agosto). *ChatML vs Harmony: Understanding the new format from OpenAI*. Hugging Face. https://huggingface.co/blog/kuotient/chatml-vs-harmony

Kumar, V., Pulivarthi, M., Kumar, V., Sen, J., Bhat, R. A., & Joshi, S. (2026). STAIR (Structure-Aware Information Retriever): A novel dataset and LLM based retriever for document structure augmentation. *arXiv preprint arXiv:2609.03874*. https://doi.org/10.48550/arXiv.2609.03874

Lewis, P., Perez, E., Piktus, A., Petroni, F., Karpukhin, V., Goyal, N., Küttler, H., Lewis, M., Yih, W., Rocktäschel, T., Riedel, S., & Kiela, D. (2020). Retrieval-augmented generation for knowledge-intensive NLP tasks. *Advances in Neural Information Processing Systems (NeurIPS 2020)*, 33, 9459–9474. https://doi.org/10.48550/arXiv.2005.11401

Lopez Huaringa, R. E., & Segura Ramos, E. J. (2023). *Chatbot con inteligencia artificial para la atención de consultas sobre grados académicos y títulos en el Instituto para la Calidad de la Educación de la USMP* [Tesis de pregrado, Universidad de San Martín de Porres]. Repositorio Académico USMP.

Malkov, Y. A., & Yashunin, D. A. (2020). Efficient and robust approximate nearest neighbor search using hierarchical navigable small world graphs. *IEEE Transactions on Pattern Analysis and Machine Intelligence*, 42(4), 824–836. https://doi.org/10.1109/TPAMI.2018.2889473

Martin, R. C. (2017). *Clean architecture: A craftsman's guide to software structure and design*. Prentice Hall.

Meta Platforms. (2024, 5 de diciembre). *React v19*. React Documentation. https://react.dev/blog/2024/12/05/react-19

Microsoft. (2026). *Use the Azure OpenAI Responses API*. Microsoft Learn. https://learn.microsoft.com/en-us/azure/foundry/openai/how-to/responses

Ministerio de Justicia y Derechos Humanos del Perú. (2024, 30 de noviembre). *Decreto Supremo N.° 016-2024-JUS, que aprueba el Reglamento de la Ley N.° 29733, Ley de Protección de Datos Personales*. Diario Oficial El Peruano.

Musayón Huamán, J. (2023). *Agente conversacional basado en inteligencia artificial en el proceso de atención de los estudiantes de la Universidad Nacional Toribio Rodríguez de Mendoza de Amazonas* [Tesis de pregrado, Universidad Nacional Toribio Rodríguez de Mendoza de Amazonas]. Repositorio Institucional UNTRM.

Neumann, A. T., Yin, Y., Sowe, S., Decker, S., & Jarke, M. (2025). An LLM-driven chatbot in higher education for databases and information systems. *IEEE Transactions on Education*, 68(1), 103–116. https://doi.org/10.1109/TE.2024.3467912

Neupane, S., Basyal, S., & Subedi, N. (2024). BARKPLUG v.2: An end-to-end LLM and RAG conversational system for university student guidance and institutional knowledge access. *IEEE Access*, 12, 45120–45136. https://doi.org/10.1109/ACCESS.2024.3381290

Okonkwo, C. W., & Ade-Ibijola, A. (2021). Chatbots applications in education: A systematic review. *Computers and Education: Artificial Intelligence*, 2, Artículo 100033. https://doi.org/10.1016/j.caeai.2021.100033

Ollama. (2024). *Ollama: Get up and running with large language models locally* [Software de computadora]. GitHub. https://github.com/ollama/ollama

OpenAI. (2026). *Responses API reference*. OpenAI Platform. https://platform.openai.com/docs/api-reference/responses

Parrales-Bravo, C. E., Chamba-Eras, L., & García-Peñalvo, F. J. (2024). CSM: Chatbot solution to manage student questions using machine learning in university environments. *Applied Sciences*, 14(3), Artículo 1182. https://doi.org/10.3390/app14031182

PostgreSQL Global Development Group. (2024). *PostgreSQL 16 documentation*. https://www.postgresql.org/docs/16/index.html

Prisma Data. (2024). *Prisma ORM documentation: Type-safe database access for TypeScript and Node.js*. https://www.prisma.io/docs

Promsiri, T., Wuittipappinyo, N., & Keerativutisest, V. (2025). Enhancing chatbot service user satisfaction. *TEM Journal*, 14(1), 216–225. https://doi.org/10.18421/TEM141-20

Pydantic Services Inc. (2025). *Pydantic Validation documentation (Version 2)*. https://pydantic.dev/docs/validation/latest/get-started/

Quispe Castro, J. C. (2024). *Chatbot conversacional «Upcito» para optimizar el servicio de atención al egresado en los trámites de grados académicos y títulos profesionales* [Tesis de pregrado, Universidad Peruana de Ciencias e Informática]. Repositorio Institucional UPCI.

Robertson, S., & Zaragoza, H. (2009). The probabilistic relevance framework: BM25 and beyond. *Foundations and Trends in Information Retrieval*, *3*(4), 333–389. https://doi.org/10.1561/1500000019

Sarthi, P., Abdullah, S., Tuli, A., Khanna, S., Goldie, A., & Manning, C. D. (2024). RAPTOR: Recursive abstractive processing for tree-organized retrieval. *arXiv preprint arXiv:2401.18059*. https://doi.org/10.48550/arXiv.2401.18059

Schwartz, R., Dodge, J., Smith, N. A., & Etzioni, O. (2020). Green AI. *Communications of the ACM*, 63(12), 54–63. https://doi.org/10.1145/3381831

Serrano, J., Faustino, J., Adriano, D., Pereira, R., & da Silva, M. M. (2021). An IT service management literature review: Challenges, benefits, opportunities and implementation practices. *Information*, 12(3), Artículo 111. https://doi.org/10.3390/info12030111

Studer, S., Bui, T. B., Drescher, C., Hanuschkin, A., Winkler, L., Peters, S., & Müller, K.-R. (2021). Towards CRISP-ML(Q): A machine learning process model with quality assurance methodology. *Machine Learning and Knowledge Extraction*, 3(2), 392–413. https://doi.org/10.3390/make3020020

Unión Europea. (2024). Reglamento (UE) 2024/1689 del Parlamento Europeo y del Consejo, de 13 de junio de 2024, por el que se establecen normas armonizadas en materia de inteligencia artificial (Reglamento de Inteligencia Artificial). *Diario Oficial de la Unión Europea*, L 2024/1689. https://data.europa.eu/eli/reg/2024/1689/oj

Unsloth AI. (2024). *Unsloth: Fast and memory-efficient LLM fine-tuning with 4-bit LoRA and GGUF export* [Software de computadora]. GitHub. https://github.com/unslothai/unsloth

Vaswani, A., Shazeer, N., Parmar, N., Uszkoreit, J., Jones, L., Gomez, A. N., Kaiser, Ł., & Polosukhin, I. (2017). Attention is all you need. *Advances in Neural Information Processing Systems (NeurIPS 2017)*, 30, 5998–6008.

Veliz Maza, J. E., & Velásquez Fernández, A. A. (2024). *Asistente virtual conversacional mediante un chatbot interactivo integrado a WhatsApp para la atención de consultas sobre procesos de gestión académica en la Universidad Nacional Pedro Ruiz Gallo* [Tesis de pregrado, Universidad Nacional Pedro Ruiz Gallo]. Repositorio Institucional UNPRG.

Vercel. (2024). *Next.js App Router documentation*. Vercel Inc. https://nextjs.org/docs/app

Xu, R., Samia, N. I., & Liu, H. (2026). DS²-Instruct: Domain-specific data synthesis for large language models instruction tuning. *Findings of the Association for Computational Linguistics: EACL 2026*, 3368–3384. https://doi.org/10.18653/v1/2026.findings-eacl.176

Yu, C., Yan, J., & Cai, N. (2024). ChatGPT in higher education: Factors influencing ChatGPT user satisfaction and continued use intention. *Frontiers in Education*, 9, Artículo 1354929. https://doi.org/10.3389/feduc.2024.1354929

Zheng, L., Chiang, W.-L., Sheng, Y., Zhuang, S., Wu, Z., Zhuang, Y., Lin, Z., Li, Z., Li, D., Xing, E. P., Zhang, H., Gonzalez, J. E., & Stoica, I. (2023). Judging LLM-as-a-judge with MT-Bench and Chatbot Arena. *Advances in Neural Information Processing Systems (NeurIPS 2023)*, 36, 46595–46623. https://doi.org/10.48550/arXiv.2306.05685

Zhou, Z., Chen, X., Li, E., Zeng, L., Luo, K., & Zhang, J. (2019). Edge intelligence: Paving the last mile of artificial intelligence with edge computing. *Proceedings of the IEEE*, 107(8), 1738–1762. https://doi.org/10.1109/jproc.2019.2918951

Ziegler, I., Köksal, A., Elliott, D., & Schütze, H. (2025). CRAFT your dataset: Task-specific synthetic dataset generation through corpus retrieval and augmentation. *Transactions of the Association for Computational Linguistics*, 13, 1693–1721. https://doi.org/10.1162/tacl.a.56




Fecha: Lambayeque, 06 de diciembre de 2026

## ANEXOS

### Anexo 1. Relación de los 13 manuales y reglamentos oficiales vigentes seleccionados

**Tabla A1**  
*Catálogo individual de los 13 documentos oficiales vigentes seleccionados como muestra documental*

| N.° | Documento institucional oficial | Módulo temático | Año | Págs. |
| :--- | :--- | :--- | :--- | :--- |
| 1 | Manual de usuario del aula virtual docente | Campus Virtual y Aprendizaje | 2026 | 57 |
| 2 | Manual de usuario del sistema de gestión docente del campus virtual | Campus Virtual y Aprendizaje | 2025 | 53 |
| 3 | Manual de usuario del sistema de aprendizaje virtual para estudiantes | Campus Virtual y Aprendizaje | 2024 | 27 |
| 4 | Manual de usuario del sistema de videoconferencia Zoom para docentes | Campus Virtual y Aprendizaje | 2020 | 24 |
| 5 | Manual de usuario del sistema de videoconferencia Zoom para estudiantes | Campus Virtual y Aprendizaje | 2020 | 14 |
| 6 | Manual de usuario de matrícula en línea | Matrícula y Registros | 2026 | 34 |
| 7 | Manual de usuario del sistema de registros académicos orientado al estudiante y egresado | Matrícula y Registros | 2025 | 34 |
| 8 | Reglamento de matrícula | Matrícula y Registros | 2025 | 15 |
| 9 | Reglamento de cobranza | Pagos y Cobranzas | 2026 | 30 |
| 10 | Manual de usuario de pagos virtuales | Pagos y Cobranzas | 2026 | 12 |
| 11 | Reglamento de grados y títulos | Normativa y Trámites | 2025 | 22 |
| 12 | Reglamento del estudiante | Normativa y Trámites | 2025 | 23 |
| 13 | Manual de usuario del sistema de gestión de biblioteca y catálogo en línea | Biblioteca Virtual | 2025 | 15 |
|  | Total de muestra documental seleccionada (13 documentos) | Cinco módulos operativos | 2020–2026 | 360 |

*Fuente:* Elaboración propia a partir del portal de transparencia pública de la institución.

### Anexo 2. Cuadro comparativo de los 12 antecedentes científicos seleccionados

**Tabla A2**  
*Cuadro comparativo de los 12 antecedentes científicos seleccionados (2023–2026)*

| Estudio | Ámbito | Arquitectura / Tecnologías | Evaluación y hallazgos clave |
| :--- | :--- | :--- | :--- |
| Anaya y Rodríguez (2026) | Nacional | RAG con GPT-3.5 Turbo, OpenAI Assistants API, Node.js/Express y WhatsApp Cloud API | 75% de precisión (15/20 consultas) en atención de admisión y reducción a segundos |
| Veliz y Velásquez (2024) | Nacional | Flask, Pandas, base tabular en árbol temático y Twilio/WhatsApp (Scrum + Kanban) | Satisfacción estudiantil subió de 48,70% a 89,45% (n = 307); 86,80% en usabilidad |
| Quispe (2024) | Nacional | Asistente web sobre Chatling para trámites de grados y títulos (SERVQUAL) | Insatisfacción cayó de 81,5% a 1,9% (Wilcoxon p = 0,000; n = 54 egresados) |
| Musayón (2023) | Nacional | LLM OpenAI integrado en portal web institucional con corpus de preguntas frecuentes | FRT cayó de 626,72 min a 0,0909 min; satisfacción subió de 68,13% a 86,65% |
| Lopez y Segura (2023) | Nacional | Node.js, JavaScript y Google Dialogflow gestionados con Kanban (ISO 25010 / SERVQUAL) | Usabilidad de 8,89/10 y mejora de 83,52% en calidad de servicio |
| Kumar et al. (2026) | Internacional | STAIR: recuperación guiada por tabla de contenidos con Mistral LoRA y decodificación restringida | 82,6% Recall@1, 90,8% Recall@3 y < 0,05% alucinación estructural en SearchTome |
| Hartono et al. (2025) | Internacional | Contraste RAG (ChromaDB) vs. ajuste fino cuantizado a 4 bits sobre Gemma-2-2b-it | RAG base alcanzó 0,72 RAGAS (fidelidad 0,78), superando al ajuste fino sobreajustado |
| Neumann et al. (2025) | Internacional | MoodleBot con LangChain, LlamaIndex, GPT-4, Weaviate y MongoDB | 88% exactitud validada por asistentes y alta facilidad de uso (PEOU3 = 4,60) |
| Neupane et al. (2024) | Internacional | BARKPLUG v.2: RAG multidepartamental con ChromaDB, GPT-3.5-Turbo y Django | 0,96 RAGAS global, 0,8923 exactitud y puntaje medio SUS de 67,75 (n = 50) |
| Parrales-Bravo et al. (2024) | Internacional | CSM en Telegram con MLP, NLTK BoW, PostgreSQL y autenticación OTP en Render | 83,20% exactitud de clasificación y reducción significativa de tiempos frente a ventanilla |
| Sarthi et al. (2024) | Internacional | RAPTOR: árbol recursivo con resúmenes abstractivos, GMM/UMAP y FAISS | 82,6% en QuALITY y F1 de 55,7% en QASPER superando recuperación plana |
| Zheng et al. (2023) | Internacional | Paradigma LLM-as-a-Judge con MT-Bench y Chatbot Arena (arbitraje con referencia) | 85% de concordancia con evaluadores expertos, superior al acuerdo interhumano (81%) |

*Fuente:* Elaboración propia a partir de los estudios empíricos revisados.

### Anexo 3. Guía de entrevista diagnóstica aplicada al personal de operaciones de TI

*Objetivo del instrumento:* Diagnosticar la situación operativa preliminar, el volumen de solicitudes, los tiempos de respuesta y las limitaciones tecnológicas del área de soporte de TI de la universidad bajo estudio.

*Informante:* Personal técnico del área de operaciones de TI de la universidad privada de la región Lambayeque.

*Pregunta 1: ¿Podrías proporcionarme información sobre el tiempo promedio (o un estimado) de respuesta actual para las consultas de los usuarios en el sistema de TI?*

*Respuesta:* En relación con los tiempos de respuesta, depende mucho del nivel de requerimiento o incidencia que nos envían los diferentes tipos de usuario. Hay casos que se pueden resolver en un promedio de 5 a 10 minutos, otros que se resuelven en el transcurrir del día y otros que se resuelven hasta en 72 horas promedio.

*Pregunta 2: ¿Existen tiempos de espera particularmente largos en ciertos periodos del ciclo universitario? Si es así, ¿cuáles son las causas más comunes?*

*Respuesta:* Sí, hay casos que toman más de 24 horas para ser resueltos. Las causas principales identificadas son las siguientes:

- Se requiere una revisión técnica a profundidad por parte del área de desarrollo.

- Se requiere coordinar con otras áreas administrativas como Registros Académicos y Tesorería.

- El usuario no proporciona toda la información necesaria al momento de formular la consulta.

- No se obtiene respuesta inmediata a las consultas remitidas entre áreas internas.

*Pregunta 3: ¿Cómo afecta el tiempo de respuesta a la satisfacción de los usuarios?*

*Respuesta:* El tiempo de respuesta es muy importante, ya que implica que el usuario nos otorgue su conformidad en relación con la respuesta brindada. Asimismo, influye directamente la urgencia con la que el usuario necesita la solución a su requerimiento.

*Pregunta 4: ¿Cuáles son las principales quejas o comentarios negativos que reciben de los usuarios sobre la atención que brindan actualmente?*

*Respuesta:* No podemos considerar quejas severas por parte del usuario; sin embargo, lo que solicitan reiteradamente es contar con un medio donde se les pueda brindar respuestas más rápidas o dar solución inmediata a los inconvenientes presentados.

*Pregunta 5: ¿Hay algún aspecto en el que el equipo de soporte de TI considere que podría mejorar la calidad del servicio?*

*Respuesta:* Sí, se podría mejorar sustancialmente implementando herramientas automatizadas que ayuden a los usuarios a encontrar respuestas más rápidas y oportunas durante las 24 horas del día.

*Pregunta 6: ¿Cómo se mide actualmente la calidad de la atención en términos de satisfacción de los usuarios?*

*Respuesta:* Actualmente, a todos los usuarios atendidos se les envía una encuesta para que brinden sus comentarios y retroalimentación sobre la atención recibida.

*Pregunta 7: ¿Cómo describirías la carga de trabajo del personal de TI en relación con las solicitudes de soporte que reciben durante un ciclo universitario?*

*Respuesta:* La carga es alta para el área, debido a que recibimos requerimientos e incidencias de todas las dependencias institucionales, incluyendo docentes, personal administrativo y estudiantes de diversas facultades.

*Pregunta 8: ¿Cuántas solicitudes, en promedio, recibe el equipo de soporte de TI por ciclo universitario?*

*Respuesta:* Existe un promedio de entre 1400 y 1500 solicitudes recibidas en el área por cada ciclo académico.

*Pregunta 9: ¿Qué limitaciones has notado en las tecnologías actuales que puedan estar afectando la eficiencia o la calidad de la atención?*

*Respuesta:* Actualmente no existe un solo medio unificado para recibir y canalizar los requerimientos institucionales, lo cual fragmenta los canales asistenciales.

### Anexo 4. Matriz de consistencia del proyecto de investigación

**Tabla A3**  
*Matriz de consistencia del proyecto de investigación*

| Problema | Objetivos | Hipótesis | Metodología |
| :--- | :--- | :--- | :--- |
| ¿En qué medida un asistente conversacional basado en recuperación jerárquica híbrida, contrastado con ajuste fino local y línea base Zero-Shot, optimiza el tiempo de primera respuesta, la exactitud fáctica normativa y la usabilidad percibida en el soporte de TI de una universidad privada de Lambayeque? | General: Desarrollar y validar un asistente conversacional basado en recuperación jerárquica híbrida sobre modelos Transformer, contrastado con ajuste fino local (LoRA), para optimizar el soporte de TI.
OE1: Construir corpus multimodal y dataset ShareGPT/ChatML.
OE2: Entrenar modelo compacto local con LoRA y GGUF 4 bits.
OE3: Implementar RAG jerárquico híbrido (ToC + KNN + BM25 + RRF).
OE4: Desplegar plataforma web contenerizada con SSE, citas y RBAC.
OE5: Contrastar ablación 3 vías, Held-Out y evaluar SUS. | General: La arquitectura híbrida optimiza la eficiencia y calidad frente a esquemas sin recuperación.
H1: Reduce el FRT en consultas Tier-0/Tier-1 a < 1 min frente al piso de 5 a 10 min.
H2: Supera en exactitud fáctica y menor alucinación tanto al control Zero-Shot como al ajuste fino local LoRA. | Enfoque: Mixto.
Tipo: Aplicada.
Alcance: Explicativo-correlacional.
Diseño: Cuasi-experimental con ablación de 3 vías en 2 etapas (N = 50 Dev, N = 25 Held-Out) bajo CRISP-ML(Q)/(QS) y validación humana SUS (n = 15 a 30). |

*Fuente:* Elaboración propia.

### Anexo 5. Calendario operativo detallado de actividades (24 semanas)

**Tabla A4**  
*Calendario operativo detallado de actividades por semanas (24 semanas, diciembre 2026 a junio 2027)*

| Id | Actividad específica (OE) | Periodo est. | M1S1 | M1S2 | M1S3 | M1S4 | M2S1 | M2S2 | M2S3 | M2S4 | M3S1 | M3S2 | M3S3 | M3S4 | M4S1 | M4S2 | M4S3 | M4S4 | M5S1 | M5S2 | M5S3 | M5S4 | M6S1 | M6S2 | M6S3 | M6S4 |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| 1.1 | Revisión de literatura ITSM, RAG jerárquico y ajuste fino LoRA | M1 S1–S2 | X | X |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| 1.2 | Operacionalización, matriz de consistencia e instrumentos | M1 S3–S4 |  |  | X | X |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| 2.1 | Ingesta multimodal y normalización de los 13 manuales (OE1) | M2 S1–S2 |  |  |  |  | X | X |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| 2.2 | Segmentación atómica y síntesis ShareGPT/ChatML (400 diálogos, OE1) | M2 S3–S4 |  |  |  |  |  |  | X | X |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| 3.1 | Ajuste fino LoRA sobre estación local Apple Silicon (OE2) | M3 S1–S2 |  |  |  |  |  |  |  |  | X | X |  |  |  |  |  |  |  |  |  |  |  |  |  |  |
| 3.2 | Fusión de pesos y cuantización GGUF a 4 bits en Ollama (OE2) | M3 S2–S3 |  |  |  |  |  |  |  |  |  | X | X |  |  |  |  |  |  |  |  |  |  |  |  |  |
| 4.1 | Indexación ToC y búsqueda híbrida KNN + BM25 + RRF (OE3) | M3 S3–M4 S1 |  |  |  |  |  |  |  |  |  |  | X | X | X |  |  |  |  |  |  |  |  |  |  |  |
| 4.2 | Expansión contextual y trazabilidad normativa (OE3) | M4 S1–S2 |  |  |  |  |  |  |  |  |  |  |  |  | X | X |  |  |  |  |  |  |  |  |  |  |
| 5.1 | Desarrollo Next.js, API REST, SSE, Auth.js RBAC y PostgreSQL (OE4) | M4 S1–S3 |  |  |  |  |  |  |  |  |  |  |  |  | X | X | X |  |  |  |  |  |  |  |  |  |
| 5.2 | Contenerización Docker multietapa, GHCR y despliegue seguro (OE4) | M4 S3–S4 |  |  |  |  |  |  |  |  |  |  |  |  |  |  | X | X |  |  |  |  |  |  |  |  |
| 6.1 | Ablación de 3 vías en validación (N = 50) y Held-Out (N = 25) (OE5) | M5 S1–S2 |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | X | X |  |  |  |  |  |  |
| 6.2 | Evaluación humana de usabilidad (SUS) y satisfacción (OE5) | M5 S3–S4 |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | X | X |  |  |  |  |
| 7.1 | Análisis estadístico comparativo y contrastación de hipótesis | M5 S3–M6 S1 |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | X | X | X |  |  |  |
| 7.2 | Redacción y auditoría APA 7 del informe final completo | M6 S1–S2 |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | X | X |  |  |
| 8.1 | Levantamiento de observaciones, similitud y artículo científico | M6 S3 |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | X |  |
| 8.2 | Trámite administrativo final y sustentación ante jurado | M6 S4 |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  |  | X |

*Fuente:* Elaboración propia. Nota: calendario de detalle semanal alineado con las ocho etapas de la Tabla 2 (inicio: 06/12/2026; término: 06/06/2027).
