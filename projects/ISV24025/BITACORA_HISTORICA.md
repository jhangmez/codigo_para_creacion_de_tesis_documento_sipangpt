# Bitácora Histórica de Construcción — Proyecto Legacy (`IS_V_2024_025`)

> Registro histórico completo (Hitos 1 al 43) correspondiente al proyecto original **SipánGPT (`IS_V_2024_025`)**,
> archivado en `projects/ISV24025/` tras la solicitud de baja administrativa para iniciar la versión V2 (`projects/provisional/`).

## 8. Cronología Exhaustiva de Actividades y Pasos Ejecutados (Bitácora de Construcción)

Esta sección consolida la bitácora técnica de todas las fases, intervenciones y decisiones de diseño implementadas para llevar el documento de tesis y su repositorio al estado actual de madurez académica y técnica:

### 8.1. Hito 1: Diagnóstico de accesibilidad a OneDrive y descarte de scraping web
* **Problema inicial:** El usuario suministró un enlace de edición compartida en Word Online (`1drv.ms`). Las herramientas automatizadas de scraping (cURL, fetch, navegación simulada) fallaron sistemáticamente con errores HTTP 401/403 debido a la barrera de autenticación multifactorial de Microsoft 365 y a la arquitectura interna de Word Online basada en WebSockets y renderizado propietario sobre Canvas/iFrames.
* **Solución adoptada:** Se descartó el scraping web directo y se localizó la réplica física local en el disco duro sincronizada por el cliente de OneDrive para macOS.

### 8.2. Hito 2: Integración local vía File Provider y protocolo espejo dual
* **Diagnóstico de rutas:** Se identificó la ruta del documento en `~/Library/CloudStorage/OneDrive-Personal/Documentos/TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx`.
* **Manejo del Sandbox:** Al residir fuera del workspace del proyecto, se determinó el requerimiento imperativo de ejecutar los comandos de acceso al archivo con `BypassSandbox: true`.
* **Protocolo de Respaldo y Espejo Dual:** Se estableció la regla de crear una copia de seguridad (`.backup.docx`) antes de cualquier modificación y de guardar simultáneamente los cambios tanto en el repositorio local (`./TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx`) como en la ruta de CloudStorage, verificando el estado de sincronización con `fileproviderctl evaluate`.

### 8.3. Hito 3: Estructuración canónica del documento Word (A4, márgenes USS, TOC nativo, preliminares)
* **Generación limpia:** Debido a que los documentos iniciales de Word Online carecen de estilos predeterminados (lanzando `KeyError: 'no style with name Heading 1'`), se generó una base limpia en OpenXML con todas las definiciones tipográficas requeridas.
* **Geometría y Márgenes:** Se fijaron los estándares oficiales de la Universidad Señor de Sipán / UNPRG: papel A4 (21,0 × 29,7 cm), margen izquierdo de 3,5 cm (encuadernación) y márgenes superior, inferior y derecho de 2,5 cm, dejando un ancho útil imprimible de 15,0 cm.
* **Páginas Preliminares:** Se construyeron Portada institucional, Hoja de Aprobación, Dedicatoria, Agradecimientos, Resumen, Abstract e Índices nativos.
* **Índice General Automatizado:** Se implementó un Structured Document Tag (`<w:sdt>`) con código de campo `TOC \o "1-3" \h \z \u`, directiva `<w:updateFields w:val="true"/>` y tabulación derecha con relleno de puntos fija en 15,0 cm (`pos="8504"` en dxa) para erradicar cualquier desborde de línea.

### 8.4. Hito 4: Redacción e inyección del Capítulo 1 (Introducción completa)
* **1.1 Síntesis problemática:** Se erradicó el lenguaje subjetivo inicial y las afirmaciones de "salto de fe", articulando un puente deductivo que fundamenta el tránsito desde la demanda asistencial de TI (1,400 a 1,500 tickets por semestre y demoras de hasta 72 horas) hacia la necesidad técnica de modelos Transformers y RAG jerárquico.
* **1.2 Formulación del problema:** Problema general y problemas específicos orientados a las fases de desarrollo e impacto operativo.
* **1.3 Objetivos:** Objetivo general (desarrollar un chatbot basado en Transformers como asistente en operaciones de TI) y cinco objetivos específicos (búsqueda bibliográfica, síntesis de dataset, adaptación del modelo Transformer, interfaz gráfica y evaluación con usuarios).
* **1.4 Justificación tridimensional:** Justificación teórica-tecnológica (fidelidad fáctica y mitigación de alucinaciones en LLMs), justificación práctica-operativa (descongestión de tickets de primer nivel y trazabilidad) y justificación de responsabilidad socioambiental (alineación con Green AI y ODS 9 y 12 de la ONU).
* **1.5 Estructura del informe:** Descripción detallada de los cuatro capítulos constitutivos de la tesis.

### 8.5. Hito 5: Foliación nativa automática reiniciando en página 1 desde la Introducción
* **Desvinculación de Preliminares:** Se particionó el documento en dos secciones OpenXML (`<w:sectPr>`). La Sección 0 (preliminares) se mantuvo con pie de página vacío para garantizar que la carátula no muestre numeración visible.
* **Campo Dinámico PAGE:** En la Sección 1 (`1. INTRODUCCIÓN`), se desacopló el pie de página (`s1.footer.is_linked_to_previous = False`), se inyectó el campo nativo de Word `PAGE` alineado a la derecha en Times New Roman 12 pt, y se fijó `<w:pgNumType w:fmt="decimal" w:start="1"/>`, logrando que Word cuente automáticamente desde 1 a partir de la Introducción.

### 8.6. Hito 6: Protocolo de auditoría y erradicación sistemática de vicios ortográficos
* Se implementaron validaciones regex rigurosas para erradicar:
  1. **Comas de Oxford anglosajonas:** Reemplazo de toda coma antes de la conjunción copulativa (`", y"` / `", e"`) por `" y "` o `", así como "`.
  2. **Guiones largos o em-dashes (`—`):** Sustitución por paréntesis `(...)` o comas explicativas para evitar inconsistencias de renderizado en Word Online.
  3. **Citas numéricas entre corchetes (`[1]`, `[2]`):** Sustitución por el sistema autor-año oficial APA 7ma edición.

### 8.7. Hito 7: Redacción de 2.1 Antecedentes con 25 estudios empíricos cuantitativos
* Se redactó la sección completa de Antecedentes incorporando **25 investigaciones empíricas rigurosamente documentadas** (10 internacionales y 15 nacionales de los últimos 5 años), detallando en cada caso: autor(es), año, objetivo, universidad/contexto, arquitectura técnica, metodología, muestra, resultados estadísticos cuantitativos ($t$, $p$, $R^2$, Exactitud, SUS) y aporte directo a la tesis.

### 8.8. Hito 8: Ingesta de evidencia científica y redacción de 2.2 Bases Teóricas (Strict Boundary)
* Se integraron los outputs del agente de búsqueda bibliográfica sobre 29 temas temáticos de operaciones de TI e Inteligencia Artificial.
* **Principio de Límite Estricto (*Strict Boundary*):** Se redactaron con síntesis académica formal exclusivamente las **10 subsecciones temáticas que superaron el umbral de relevancia científica**:
  - `2.2.1`: Rol de ITSM en educación superior (Palilingan & Batmetan, 2018).
  - `2.2.1.1`: Gestión de incidentes y mesas de ayuda ITIL (Palilingan & Batmetan, 2018; Rahmana, 2025; Ibrahim & Hamarash, 2025).
  - `2.2.1.2`: Problemática asistencial en picos académicos (Babar et al., 2025).
  - `b`: Métricas de fidelidad fáctica y tasa de alucinación (Asgari et al., 2025; Dahl et al., 2024).
  - `2.2.2.3`: Arquitectura Transformer y mecanismo de autoatención (Voita et al., 2019; Han et al., 2021; Vaswani et al., 2017).
  - `2.2.2.5`: Ajuste fino eficiente LoRA y cuantización GGUF (Hu et al., 2021; Chavan et al., 2024; Wang et al., 2025).
  - `2.2.2.6`: Arquitectura RAG modular (Gao et al., 2023; Mialon et al., 2023; Zhao et al., 2024; Brown et al., 2025; Farahani & Johansson, 2024).
  - `2.2.2.7`: Arquitectura STAIR con árbol ToC (Majri, 2026; Kumar et al., 2026).
  - `2.2.2.8`: Metodología Reference-Guided LLM-as-a-Judge (Zheng et al., 2023).
  - `2.2.3`: Paradigma de Inteligencia en el Borde (Zhou et al., 2019).
* Las restantes 19 subsecciones sin artículos aprobados se preservaron como borradores intactos (`[Redacción correspondiente a ...]`).

### 8.9. Hito 9: Consolidación dinámica del Capítulo 8 (Referencias) con 33 fuentes APA 7ma edición
* Se integraron las 17 nuevas referencias derivadas de las bases teóricas junto a las 16 preexistentes, alcanzando **33 referencias completas**.
* Todas las entradas se ordenaron alfabéticamente considerando la normalización de caracteres con tildes (ej. Gómez antes de Green) y se formatearon en Word con sangría francesa estricta de 1,27 cm (0,5 pulg.), interlineado 1.5 y cursivas según el estándar APA 7.

### 8.10. Hito 10: Actualización del RESUMEN y ABSTRACT con métricas de la Segunda Tanda
* A partir de los resultados oficiales del benchmark científico en el repositorio de evaluación, se actualizaron el **RESUMEN** y el **ABSTRACT** con los valores oficiales de la Segunda Tanda de pruebas (ejecutada con memoria caliente y red de alta velocidad):
  - **Exactitud global fáctica:** 45,00% en Sipán-STAIR vs. 6,00% en Gemma-4 Fine-Tuned (+39,00% de ventaja fáctica).
  - **Tasa de alucinaciones:** Reducción del 90,0% al 48,0%.
  - **Latencia media por consulta:** 7,47 segundos en Sipán-STAIR vs. 12,15 segundos en inferencia local con Gemma-4, demostrando la superioridad temporal del flujo de recuperación con streaming SSE.
### 8.11. Hito 11: Anonimización institucional, neutralización de marcas y definición cultural formal
* **Anonimización rigurosa de la entidad educativa:** Para salvaguardar la confidencialidad institucional conforme a los protocolos éticos de investigación, se sustituyeron sistemáticamente todas las menciones directas a la entidad privada evaluada y sus siglas en `.docx` y `TESIS.md`:
  - **RESUMEN y ABSTRACT:** Identificación como *"en una universidad privada en la región Lambayeque (en adelante, la institución bajo estudio)"* y *"at a private university in the Lambayeque region (hereinafter, the university under study)"*.
  - **Sección 1.1:** Contextualización regional neutral como *"la universidad privada bajo estudio, ubicada en la región Lambayeque"*.
  - **Sección 1.4:** Justificación referida al *"área de operaciones de TI de la universidad privada bajo estudio"*.
  - **Sección 2.2.1.2:** Título y cuerpo ajustados a *"Problemática de atención y demanda asistencial en la institución evaluada"* (actualizando tanto el encabezado OpenXML como la entrada en caché del campo TOC dentro de `<w:sdt>`).
  - **Sección 2.2.2.7:** Ecosistema documental de soporte de TI de *"la institución bajo estudio"*.
  - **Capítulo 8 (Referencias):** Título de la entrevista diagnóstica anonimizado a *"Entrevista diagnóstica aplicada al personal de operaciones de tecnologías de la información de la universidad privada bajo estudio"*.
* **Neutralización de marcas y aplicativos internos:** En la Sección 1.1 se reemplazaron los nombres de plataformas propietarias por denominaciones operativas funcionales (*"campus virtual institucional"*, *"sistema de matrícula en línea"*, *"portal de pagos"* y *"catálogo digital de biblioteca"*).
* **Definición cultural formal de SipánGPT y Sipán-STAIR:** Al cierre de la Sección 1.1 se insertó un párrafo formal que desvincula taxativamente la nomenclatura del proyecto de cualquier marca corporativa:
  > *«Asimismo, cabe precisar que las denominaciones técnicas «SipánGPT» (asignada a la plataforma conversacional) y «Sipán-STAIR» (asignada a la arquitectura de recuperación jerárquica) corresponden a nombres clave de desarrollo asignados en honor y reconocimiento al patrimonio histórico, arqueológico y cultural de la región Lambayeque (asociado al Señor de Sipán y a la cultura Mochica), desvinculando formalmente dicha designación de cualquier entidad educativa privada o marca institucional en particular.»*
* **Automatización y validación:** Implementación del script multiplataforma `scripts/anonymize_institution.py` y verificación mediante `scripts/audit_style_grammar.py` (confirmando 0 menciones residuales, 0 comas Oxford, 0 em-dashes y 0 citas numéricas).
* **Flujo Git exclusivo en `feature/V1`:** Todos los cambios y el desarrollo integral del proyecto se concentran y versionan exclusivamente en la rama `feature/V1`.

### 8.12. Hito 12: Validación integral de auditoría de jurado, Cuarta Tanda de benchmark y calibración de arquitectura híbrida
* **Validación de la Cuarta Tanda Oficial del Benchmark:** Se verificó la suite científica en `codigo_para_evaluar_sipangpt_benchmark`, constatando el desempeño oficial vigente con `gemini-3.8-flash`:
  - **Sipán-STAIR (RAG):** 99,00% de exactitud fáctica (49 C, 1 P, 0 I) con récord de 0,0% de alucinaciones y latencia media de 45,00 s (justificada por el razonamiento profundo y reranking semántico).
  - **Gemma-4 Fine-Tuned:** 5,00% de exactitud fáctica (1 C, 3 P, 46 I) en clúster remoto (`ai-desa.sipangpt.com`) con 92,0% de alucinaciones y latencia media de 13,64 s.
  - **Ventaja Fáctica:** +94,00% a favor de Sipán-STAIR RAG.
* **Calibración conceptual de Green AI y Edge vs. Cloud:** Se identificó la necesidad de delimitar con precisión la dualidad arquitectónica: el Fine-Tuning cuantizado a 4 bits (`Q4_K_M`) opera en el borde (*Edge Computing*) sobre hardware local (*Apple Silicon M4*) bajo bajo consumo (14,6 W) y privacidad total; mientras que Sipán-STAIR (RAG) es una solución aumentada en la nube que consulta modelos de frontera (`gemini-3.8-flash`) y bases vectoriales para garantizar el 99,00% de fidelidad normativa institucional.
* **Diagnóstico de observaciones de jurado (Checklist):** Validación de la incorporación obligatoria de las 22 fuentes de antecedentes en el Capítulo 8, remoción de la autocitación de tesistas como fuente externa formal, unificación de la nomenclatura de anexos a formato literal y partición canónica de los 25 antecedentes en 2.1.1 (Nacionales) y 2.1.2 (Internacionales).

### 8.13. Hito 13: Subsanación rigurosa de referencias reales desde outputs, eliminación de duplicado Green AI, reclasificación de antecedentes y creación de Anexo H
* **Fuente de Verdad Científica (`outputs/`):** Se confirmó que la carpeta `codigo_para_buscar_papers_sobre_tema_en_especifico/outputs/` constituye la fuente de verdad inmutable de la investigación. A partir de los archivos `evidencia.json` y `referencias.bib`, se restauraron íntegramente las 32 referencias teóricas y metodológicas originales, erradicando cualquier intento de alucinación o alteración de metadatos (restituyendo autores, títulos, revistas y DOIs auténticos como Kumar et al. arXiv:2609.03874, Asgari et al. en npj Digital Medicine, Majri en SSRN, Dahl et al., Babar et al., Chavan et al., Farahani & Johansson, Ibrahim & Hamarash, Rahmana).
* **Consolidación de las 54 Referencias APA 7:** Se fusionaron las 32 fuentes teóricas certificadas con las 22 fuentes correspondientes a los antecedentes nacionales e internacionales (tras eliminar la autocitación no válida de los tesistas como fuente externa), alcanzando exactamente 54 referencias completas, ordenadas alfabéticamente y con sangría francesa de 1.27 cm tanto en Word (`.docx`) como en Markdown (`TESIS.md`).
* **Saneamiento de Justificación Green AI:** Se eliminó el párrafo duplicado redundante en la sección 1.4 (Justificación ambiental y computacional) en el documento Word, consolidando una redacción única y depurada, retirando las comillas invertidas de formato Markdown en `Q4_K_M`.
* **Reclasificación de Antecedente Nacional (Espinosa-Luna et al., 2023):** Se reubicó el estudio de Espinosa-Luna et al. (2023), ejecutado en la Universidad Nacional de Trujillo (UNT, Perú), dentro del acápite `2.1.1. Antecedentes Nacionales`, estableciendo una distribución balanceada de 10 antecedentes nacionales y 15 antecedentes internacionales.
* **Resolución de Colisión de Anexos (Creación de Anexo H):** Se detectó que la entrevista diagnóstica aplicada al personal de TI estaba referenciada erróneamente como Anexo G (el cual corresponde formalmente al Cuestionario de Usabilidad SUS). Se creó formalmente el `Anexo H. Guía de entrevista diagnóstica aplicada al personal de operaciones de TI`, actualizando el índice general y las citas en las secciones 1.1 y 1.4 a `(ver Anexo H)`.
* **Auditoría de Estilo y Gramática Exitosa:** El script `scripts/audit_style_grammar.py` ratificó 0 comas Oxford, 0 em-dashes (`—`) y 0 citas entre corchetes (`[1]`) en ambos documentos.
* **Calibración Fina de Auditoría Cruzada (PDF vs. COMPILACION_RESULTADOS_MARCO_TEORICO.md):**
  - **Asgari et al. (2025):** Se ajustó la redacción en la sección `2.2.2.2.b` para reflejar con exactitud literal la evidencia científica: plataforma CREOLA, taxonomía de errores sobre 12 999 oraciones anotadas por especialistas, cuantificación conjunta de la tasa de alucinación (*hallucination rate*, 1,47%) y tasa de omisión (*omission rate*, 3,45%).
  - **Babar et al. (2025):** Se alineó el nombre de la revista en las referencias al encabezado literal del PDF descargado bajo DOI `10.63125/grqtf978`: *Journal of Sustainable Development and Policy*, 1(1), 65–89.

### 8.14. Hito 14: Corrección de imprecisiones conceptuales, armonización a 7 capítulos, brecha de antecedentes y transcripción depurada de Anexo H
* **Ajuste de Extrapolación en Noguchi et al. (2016):** En la sección 1.1 se reformuló la referencia aclarando que el estudio analizó operaciones de servicio generales, siendo un principio directamente extrapolable y aplicable a los servicios tecnológicos educativos.
* **Diferenciación Conceptual STAIR original vs. Sipán-STAIR:** En la sección 2.2.2.7 se explicitó que el STAIR original de Kumar et al. (2026) es un recuperador generativo sin base vectorial externa, mientras que Sipán-STAIR es una arquitectura híbrida que integra la poda jerárquica del árbol ToC con un pipeline RAG modular acoplado a indexación vectorial en PostgreSQL mediante `pgvector`.
* **Precisión de Capas LoRA (Unsloth):** En la sección 2.2.2.5 se precisó que la inyección de adaptadores de bajo rango abarca tanto las proyecciones de atención como las capas lineales *feed-forward* (MLP), en total coherencia con el pipeline de entrenamiento ejecutado.
* **Consumo Cualitativo en Justificación:** En la sección 1.4 se sustituyó el dato empírico prematuro de 14,6 W por una formulación cualitativa ("consumo eléctrico reducido propio de arquitecturas unificadas de borde"), reservando la cifra experimental para el Capítulo 4.
* **Párrafo de Cierre y Brecha Metodológica en Antecedentes:** Se incorporó un párrafo de síntesis al término de la sección 2.1.2 destacando que los antecedentes previos se limitan a flujos estáticos o RAG plano vulnerable a fragmentación, y que ninguno contrastó empíricamente Fine-Tuning LoRA local frente a RAG jerárquico ToC en TI universitaria.
* **Armonización de Estructura a 7 Capítulos:** En la sección 1.5 se alineó la descripción formal con los siete capítulos del índice de la tesis (1. Introducción, 2. Marco Teórico, 3. Marco Metodológico, 4. Resultados, 5. Discusión, 6. Conclusiones y 7. Recomendaciones).
* **Estandarización Numérica y Conectores APA 7:** Se unificó a `1400 a 1500` (sin coma en cuatro dígitos en español) y se estandarizó el conector parentético uniforme `(Palilingan & Batmetan, 2018)`.
* **Transcripción Integral y Depurada de Anexo H:** Se transcribieron las nueve preguntas y respuestas empíricas reales de la entrevista diagnóstica al personal de TI, suprimiendo de plano las dos preguntas con respuestas incompletas de la versión preliminar (`Especificar tipos de recursos.` y `Especificar.`).
* **Saneamiento Estadístico y Prematuro (Items 1 y 2):**
  - En la sección 2.2.3 se sustituyó la mención prematura de *"fidelidad fáctica del 99,00%"* por *"fidelidad fáctica casi absoluta"*, evitando adelantar resultados del Capítulo 4 en el marco teórico.
  - En el antecedente de Neumann et al. (2025) se corrigió la imposibilidad matemática de `$R^2 = 1,0699$` (donde $R^2$ no puede exceder 1), formalizándolo rigurosamente como coeficiente de regresión `$\beta = 1,0699$` ($p = 0,000$).
* **Validación Documental (Items 3 y 4):** Se ratificó al 100% contra el texto de la tesis la existencia de las erratas en Antecedentes (falta de tilde en Ramírez y pleonasmo en "muestras muestrales") y de las siglas en minúsculas en Referencias (`llms` y `human-ai`), confirmando su corrección según APA 7.

### 8.15. Hito 15: Subsanación de erratas en Antecedentes (tilde en Ramírez, pleonasmo) y estandarización de siglas APA 7 en Referencias (LLMs, human-AI)
* **Tilde ortográfica en Ramírez (Sección 2.1.1):** En la página 20 (numerada 8) se corrigió `Carrizales y Ramirez (2019)` a `Carrizales y Ramírez (2019)` alineándose rigurosamente con la lista de referencias del Capítulo 8 y el registro formal del repositorio institucional de la UPC.
* **Erradicación de pleonasmo en Okonkwo y Ade-Ibijola (Sección 2.1.2):** En la página 31 (numerada 19) se sustituyó la redundancia léxica `muestras muestrales representativas` por la forma canónica `muestras representativas`.
* **Estandarización de siglas en mayúsculas en Referencias (APA 7):** En los títulos de artículos en inglés (página 59 / numerada 47), se corrigieron las siglas que aparecían en minúsculas para cumplir estrictamente la norma APA 7:
  - Asgari et al. (2025): `...rates of llms for...` -> `...rates of LLMs for...`.
  - Babar et al. (2025): `...review of human-ai collaboration...` -> `...review of human-AI collaboration...`.
  - Chavan et al. (2024): `Faster and lighter llms:` -> `Faster and lighter LLMs:`.
* **Protocolo de Sincronía Espejo Dual:** Ambas versiones (`TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx` y `TESIS.md`) fueron sincronizadas al 100% mediante scripts quirúrgicos sin alterar estilos ni metadatos, superando la auditoría automática de estilo y gramática (`scripts/audit_style_grammar.py`) con 0 comas Oxford, 0 em-dashes y 0 citas numéricas entre corchetes.

### 8.16. Hito 16: Reincorporación de la Hipótesis en Capítulo 1 y Aclaración de Muestra Documental en Resumen/Abstract frente al Proyecto Aprobado
* **Reincorporación de la Hipótesis en Capítulo 1 (Sección 1.3):**
  - En contraste con el anteproyecto aprobado donde la hipótesis figuraba de forma genérica con reducción de "X%" en el tiempo promedio de respuesta, se reincorporó formalmente en el Capítulo 1 tras la formulación del problema (Sección 1.3) con hipótesis general y específicas contrastables alineadas a la evaluación real del sistema: reducción del tiempo de atención de primer contacto a segundos/minuto y superioridad estadística y fáctica de Sipán-STAIR (RAG jerárquico) frente al ajuste fino aislado (LoRA sin recuperación).
  - Renumeración armónica en Capítulo 1: `1.3. Hipótesis de la investigación` (1.3.1 General, 1.3.2 Específicas), `1.4. Objetivos` (1.4.1 General, 1.4.2 Específicos), `1.5. Justificación de la investigación` y `1.6. Estructura del informe`.
* **Aclaración Metodológica de Muestra Documental en Resumen y Abstract:**
  - Frente al acervo global de 98 documentos públicos declarados en el portal de transparencia del anteproyecto, se precisó en el RESUMEN y en el ABSTRACT que los 13 manuales y reglamentos vigentes corresponden a la muestra intencional operativa de soporte de TI seleccionada a partir del acervo normativo público de la institución, blindando la delimitación muestral ante el jurado calificador.
* **Actualización Sincronizada de Tabla de Contenidos (TOC):**
  - Tanto la tabla de contenidos en Markdown (`TESIS.md`) como el bloque nativo SDT de Word (`TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx`) fueron actualizados con las nuevas entradas y numeraciones.
* **Control de Calidad y Auditoría Exitosa:**
  - Ejecución de `scripts/audit_style_grammar.py` ratificando 0 comas Oxford, 0 em-dashes y 0 citas numéricas entre corchetes en ambos formatos.

### 8.17. Hito 17: Concisión de Resumen y Abstract, Supresión de Página en Blanco en Preliminares y Subsanación Oficial de Referencia de Neumann et al. (IEEE Trans. Educ.)
* **Concisión de Resumen y Abstract (Observación B):**
  - Se sustituyó la formulación redundante de la muestra documental por una redacción directa y concisa de 2 líneas ("La muestra documental comprendió trece manuales de usuario y reglamentos oficiales vigentes, seleccionados intencionalmente para el soporte de TI a partir del acervo normativo público institucional y organizados en cinco módulos.") en español y su correspondiente traducción en inglés en el Abstract.
  - Esto redujo la extensión del Resumen a ~330 palabras (en el rango óptimo de la pauta universitaria de 300 palabras), permitiendo que la línea de *Palabras claves* retorne a la página 5 sin desbordarse.
* **Supresión Definitiva de Página en Blanco entre Abstract y Tabla de Contenido:**
  - Se identificó la causa de la página 8 en blanco: un párrafo vacío residual (`<w:p><w:r><w:br w:type="page"/></w:r></w:p>`) que, al recibir un salto de página forzado previo por desborde del Abstract, se posicionaba en la página siguiente y ejecutaba un segundo salto inmediato hacia la página 9.
  - Se eliminó dicho párrafo vacío y se asignó la directiva de salto de página `pageBreakBefore = True` directamente sobre el estilo y propiedades del encabezado de la `Tabla de contenido`, garantizando que inicie en la página 7 sin posibilidad alguna de páginas intermedias en blanco.
  - Se actualizaron las páginas cacheadas en el bloque SDT de la Tabla de Contenidos (ABSTRACT en pág. 6, Tabla de contenido en pág. 7, Índice de figuras en pág. 11 e Índice de tablas en pág. 12).
* **Subsanación Oficial de Referencia de Neumann et al. (2025) (Observación C):**
  - Se subsanó la referencia bibliográfica del Capítulo 8 en `TESIS.md`, `TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx` y en el script maestro `scripts/apply_audit_revisions.py`.
  - Se reemplazaron los datos erróneos precedentes por los metadatos científicos oficiales indexados en IEEE Xplore:
    `Neumann, A. T., Yin, Y., Sowe, S., Decker, S., & Jarke, M. (2025). An LLM-driven chatbot in higher education for databases and information systems. *IEEE Transactions on Education*, 68(1), 103–116. https://doi.org/10.1109/TE.2024.3467912`
  - Se validó la cita textual en la Sección 2.1.2 de Antecedentes Internacionales (`Neumann et al., 2025` sobre MoodleBot en RWTH Aachen), manteniendo coherencia al 100% con las normas APA 7ma edición.
* **Auditoría de Estilo y Gramática Exitosa:**
  - Ejecución de `scripts/audit_style_grammar.py` ratificando 0 comas Oxford, 0 em-dashes y 0 citas numéricas entre corchetes en ambos soportes documentales.

### 8.18. Hito 18: Cierre Completo del Capítulo 2 (19 Bases Teóricas, 2.3 Operacionalización, Tabla 2) y Adición de 28 Referencias Canónicas en Solo-Inserción
* **Completitud Integral de Bases Teóricas (Sección 2.2):**
  - Se redactaron la introducción de `2.2` y las 19 subsecciones tecnológicas, evaluativas y de ingeniería de software que permanecían con marcadores de borrador, mediante el script maestro `scripts/apply_cap2_completo.py`.
  - Se articularon estrictamente las fuentes canónicas recomendadas en la Sección 4 de `COMPILACION_RESULTADOS_MARCO_TEORICO.md` junto con los tres artículos fundacionales clave solicitados (*Wei et al., 2022* para Chain-of-Thought en `2.2.2.4`; *Malkov & Yashunin, 2020* para HNSW en `2.2.4.5`; y *Fawcett, 2006* / *Manning et al., 2008* en `2.2.2.2`), manteniendo anonimización institucional y cero cifras empíricas prematuras del Capítulo 4.
* **Construcción de 2.3. Operacionalización de Variables y Tabla 2:**
  - Se redactaron `2.3`, `2.3.1. Definición conceptual` y `2.3.2. Definición operativa` vinculando la estructura bivariable del anteproyecto aprobado con los indicadores e instrumentos realmente ejecutados (Exactitud Fáctica `C/P/I` en 50 casos mediante *Reference-Guided LLM-as-a-Judge*, validación auxiliar *System One* TypeSafe AI Jev, Tasa de Alucinación, Latencia Media en segundos, Escala SUS de Brooke y Encuesta de Satisfacción).
  - Se insertó la **Tabla 2** en formato APA 7 (OpenXML `6×5`, ancho fijo `15,0 cm`, `<w:tblHeader/>`, `<w:cantSplit/>`, celdas fusionadas en columna 0 sin saltos vacíos) y equivalente Markdown, junto con su nota de fuente y salto limpio `page_break_before = True` hacia `3. DISEÑO METODOLÓGICO`.
* **Regla de Solo-Inserción en Capítulo 8 (82 Referencias Totales):**
  - Se preservaron intactas al 100% las 54 referencias ya validadas (verificadas byte a byte en DOCX y `TESIS.md`), insertando alfabéticamente mediante `addprevious` / `addnext` las 28 nuevas referencias canónicas APA 7 con sangría francesa (`1,27 cm`).
* **Verificación Integral y Auditoría de Estilo:**
  - Validación directa de 0 marcadores `[Redacción correspondiente a ...]` en todo el Capítulo 2, preservación íntegra de todos los marcadores `_Toc246085141` a `_Toc246085175`, ausencia de sintaxis cruda (`$`, `` ` ``) en Word y resultado `[AUDITORIA EXITOSA]` en `scripts/audit_style_grammar.py` (0 comas Oxford, 0 em-dashes, 0 citas numéricas).

### 8.19. Hito 19: Actualización de Infraestructura Real (Docker, GitHub Actions/GHCR, Cloudflare, VPS OVHcloud y Nodo Edge M4) con 5 Referencias APA 7
* **Actualización Estructural y de Contenidos en Capítulo 2 (`scripts/apply_infra_cap2.py`):**
  - Se renombró la sección `2.2.4.7` en la tabla de contenidos (`TESIS.md` y `SDT P57` en `.docx`) y en el encabezado `P172` preservando `_Toc246085170`: *"2.2.4.7. Contenerización con Docker, CI/CD (GitHub Actions / GHCR) y Redes de Borde (Cloudflare)"*.
  - En `2.2.3.2` se precisó el rol del **Mac Mini Apple Silicon M4** como nodo *Edge* local ejecutando Ollama (Gemma-4 Fine-Tuned), conectado cifradamente mediante **Cloudflare Tunnels** (*Zero Trust*, `ai-desa.sipangpt.com`).
  - En `2.2.4.5` se incorporó el párrafo de separación operativa de entornos: **Neon** (*serverless* con branching) para desarrollo frente a contenedor **PostgreSQL + `pgvector`** (`db-prod`) orquestado con Docker Compose en VPS productivo (**OVHcloud, Ubuntu 22.04 LTS, 2 vCores, 4 GB RAM, 40 GB SSD, US-West**).
  - En `2.2.4.7` se redactaron tres párrafos sobre Docker (`cgroups`, `namespaces`, OCI, compilación multietapa `node:22-alpine` con `deps`/`builder`/`runner standalone` bajo usuario `nextjs`), pipeline CI/CD (GitHub Actions, `ghcr.io`, SSH, `docker compose pull`, `pg_isready`, `CREATE EXTENSION IF NOT EXISTS vector`, `prisma db push`, `docker image prune`) y red de borde Cloudflare (`sipangpt.com`, DNS, SSL/TLS, caché y túneles *Zero Trust*).
* **Regla de Solo-Inserción (82 → 87 Referencias) y Seguridad:**
  - Inserción alfabética de 5 referencias reales verificadas (`Cloudflare, Inc., 2026`; `Docker Inc., 2026a`, `2026b`; `GitHub, Inc., 2026`; `Merkel, 2014`) manteniendo las 82 previas idénticas byte a byte.
  - Auditoría de seguridad estricta confirmando 0 exposición de direcciones IP, hostnames de proveedor, IDs de zona/cuenta ni correos personales.

### 8.20. Hito 20: Pulido del Capítulo 2, Ajuste de Anchos y Renumeración de Tabla 1, Subsanación de Encuesta de Satisfacción y Reemplazo por Artículos Open Access (2024–2026)
* **Armonización de Redacción Contenerizada, Anchos de Columna y Renumeración a Tabla 1 (`scripts/apply_pulido_cap2.py`, `scripts/fix_semver_docx.py`):**
  - Se eliminaron residuos léxicos de *"entornos serverless"* que colisionaban con la arquitectura Docker/VPS productiva en `2.2.4.2` (*"en arquitecturas web modernas y contenerizadas"*) y `2.2.4.6` (*"En entornos contenerizados y serverless"*), y se ajustó el título de `Vercel (2024)` en Referencias a `*Next.js App Router documentation*`.
  - Se corrigió el renderizado de asteriscos en `2.2.4.7` del `.docx` para mostrar literalmente el comodín de etiquetas semánticas `(v*.*.*)`.
  - Se recalibraron los anchos de columna de la matriz de operacionalización (`doc.tables[0]`) a `[2.6, 2.4, 3.8, 2.8, 3.4]` cm (`[1474, 1361, 2154, 1587, 1928]` dxa = `8504 dxa`, ensanchando `Escala / Unidad` en `+0,60 cm` y ajustando `tblCellMar` izquierdo/derecho de `100` a `80 dxa`) para erradicar los cortes de palabras sin guion (*milisegundos (ms)*, *automatizadas*, *disponibilidad (%)*).
  - Se renumeró `Tabla 2: Operacionalización de variables del proyecto` a **`Tabla 1: Operacionalización de variables del proyecto`** (preservando el marcador `_Toc246085174`), actualizando la caché del SDT del Índice General y poblando el **`Índice de tablas`** tanto en `TESIS.md` como en `.docx` (preservando el salto de sección `<w:sectPr>` previo a `1. INTRODUCCIÓN`).
* **Subsanación del Instrumento de Satisfacción y Reemplazo por Literatura Open Access 2024–2026 (`scripts/apply_reemplazo_refs_oa.py`):**
  - Se reemplazó la cita `(Winkler et al., 2020)` en la encuesta de satisfacción del usuario final (`2.3.2` y fila 5 / nota `*Fuente:*` de la `Tabla 1`) por `(Gelibolu, 2026; Yu et al., 2024)`, preservando intacto a `Winkler et al. (2020)` en los Antecedentes Internacionales (`2.1.2`) y en el Capítulo 8.
  - Se reemplazaron las tres referencias antiguas o de acceso cerrado (`Meuter et al., 2000` en `2.2.1.3`; `Parasuraman et al., 1988` en `2.2.1.4` y `2.3.1`; y `Noguchi et al., 2016` en `1.1`, `1.5` y `2.2.1.4`) por tres artículos **Open Access (2024–2026)** verificados desde sus PDFs completos:
    - `Gelibolu, L. (2026)` (*SAGE Open*, modelo híbrido TAM–ISSM en educación superior).
    - `Promsiri, T., Suksa-ngiam, W., & Korcharoen, M. (2025)` (*TEM Journal*, cinco dimensiones de calidad de servicio + calidad de información en chatbots de IA).
    - `Yu, C., Yan, J., & Cai, N. (2024)` (*Frontiers in Education*, satisfacción e intención de uso continuo de chatbots en educación superior).
  - Las 84 referencias restantes permanecieron intactas byte a byte (`87 - 3 + 3 = 87` referencias).

### 8.21. Hito 21: Fundamentación Teórica de CRISP-DM / CRISP-ML(Q) / CRISP-ML(QS) y Kanban en 2.2.4.8 con 5 Referencias Open Access (92 Referencias Totales)
* **Incorporación de la Subsección `2.2.4.8. Marcos metodológicos de proceso y gestión ágil (CRISP-DM / CRISP-ML(Q) y Kanban)` (`scripts/apply_2248_metodologia.py`):**
  - Se insertó la subsección `2.2.4.8` al final de `2.2.4` (inmediatamente antes de `2.3. Operacionalización de variables`), con encabezado `Heading 4`, marcador OpenXML `_Toc246085170_8` y entrada correspondiente en el Índice General (`TESIS.md` y caché SDT del `.docx` con tabulación derecha de puntos guía a `8504 dxa`).
  - Se redactaron tres párrafos de fundamentación teórica rigurosa basados en literatura arbitrada de acceso abierto (2021–2026):
    1. Evolución desde el estándar clásico CRISP-DM hacia **CRISP-ML(Q)** (*Cross-Industry Standard Process for Machine Learning with Quality Assurance*, `Studer et al., 2021`) y revisiones comparativas de ciclos de vida de ML (`Crespí et al., 2025`), justificando la fusión de la comprensión del negocio y de los datos en la primera fase, el aseguramiento continuo de calidad en las seis fases y el monitoreo contra la degradación o deriva de datos (*data drift*).
    2. Extensión contemporánea hacia **CRISP-ML(QS)** (`Garg & Mittal, 2026`, síntesis sistemática de 171 estudios), integrando pilares de sostenibilidad computacional (*Green AI*), eficiencia energética y gobernanza ética en arquitecturas híbridas *Edge-Cloud*.
    3. Gestión ágil del flujo de trabajo mediante el método **Kanban** (`Alaidaros et al., 2021`; `Coleman & Vacanti, 2025`), fundamentando la visualización del trabajo en tableros por estados, la restricción explícita del trabajo en curso (*Work In Progress*, WIP) y la optimización continua del tiempo de ciclo (*cycle time*) en su articulación con las seis fases de CRISP-ML(Q).
* **Regla de Solo-Inserción en Capítulo 8 (87 → 92 Referencias) y Verificación Integral:**
  - Se insertaron alfabéticamente las 5 nuevas referencias Open Access (`Alaidaros et al., 2021`; `Coleman & Vacanti, 2025`; `Crespí et al., 2025`; `Garg & Mittal, 2026`; y `Studer et al., 2021`) verificando que las 87 referencias previas permanecieran intactas byte a byte (`set_before.issubset(set_after)`).
  - Ejecución exitosa de `scripts/audit_style_grammar.py` con 0 comas Oxford, 0 guiones largos (`—`) y 0 citas numéricas entre corchetes.

### 8.22. Hito 22: Cierre de Huecos Teóricos en Capítulo 2 (SUS, Jev, ShareGPT), Renombre de 4.5.5 y 10 Referencias (102 Totales)
* **Script ejecutor:** `scripts/apply_cap2_huecos_y_455.py` (commit `1e96081`).
* **Cierre de brechas y micro-refuerzos teóricos en Cap. 2:**
  - Incorporación de la **Escala de Usabilidad del Sistema (SUS)** (`Brooke, 1996`) al cierre de `2.2.1.4`, el marco de **Decisiones Tipadas** (*TypeSafe AI Jev / System One*, `Li et al., 2026; TypeSafe AI, 2026`) al cierre de `2.2.2.8` (vinculado en `2.3.2` y `Tabla 1`) y la fundamentación de **datos sintéticos en formato ShareGPT** en `2.2.2.5`.
  - Adición de tres micro-refuerzos técnicos sobre *cross-entropy loss* / norma de gradiente (`2.2.2.5`), *embeddings* densos / similitud coseno / *reranking* (`2.2.2.6`) y desacoplamiento de proveedor en Vercel AI SDK (`2.2.4.4`).
  - Renombre de la subsección `4.5.5` en índice y cuerpo e inserción alfabética de **10 referencias** verificadas (`92 → 102`).

### 8.23. Hito 23: Redacción Completa del Capítulo 3, Figura 1 (300 DPI), Tablas 2–5 APA 7 y 5 Referencias (107 Totales)
* **Scripts ejecutores:** `scripts/generate_figura1_flujo.py` y `scripts/apply_cap3_metodologia.py` (commit `afbdd6d`).
* **Alcance metodológico (`3.1`–`3.6.5`):** Redacción integral de tipo y diseño de investigación (enfoque cuantitativo con diseño cuasi-experimental post-prueba), ciclo de ingeniería **CRISP-ML(Q) / CRISP-ML(QS)** (`Tabla 2`), flujo del sistema (`figures/figura_1_flujo_sistema.png` a 300 DPI), metodología ágil **Kanban** con límites WIP (`Tabla 3`), población y muestra (`13` manuales y `400` diálogos ShareGPT, `Tabla 4`), técnicas/instrumentos/equipos/materiales (`Tabla 5`) y aspectos éticos, incorporando **5 nuevas referencias** Open Access/oficiales (`102 → 107`).

### 8.24. Hito 24: Subsanación de Observaciones de Fase 2 (Erratas LaTeX, Página en Blanco, Campos PAGEREF y Tablas 1–3)
* **Script ejecutor:** `scripts/apply_obs_fase2.py` (commit `9fe419b`).
* **Ajustes estructurales y de maquetación:**
  - Eliminación de delimitadores `$` visibles en `3.1` (`variable independiente X`, `variable dependiente Y`).
  - Supresión del salto de página sobrante que generaba una página en blanco (pág. 11) entre el Índice General y el Índice de Figuras.
  - Conversión del `Índice de figuras` e `Índice de tablas` a campos dinámicos nativos `PAGEREF _RefFig1..N` / `_RefTab1..N`, unificación de `Tabla 1` al formato APA 7 de dos líneas (sin `outlineLvl` para excluirla de la Tabla de Contenido) y ajuste de `keep_with_next` / ancho de columna en `Tabla 2` y `Tabla 3`.

### 8.25. Hito 25: Redacción del Bloque Técnico del Capítulo 4 (4.1–4.5.3), Tablas 6–14 APA 7 y Figuras 2–11 a 300 DPI
* **Scripts ejecutores:** `scripts/generate_cap4_figures.py` y `scripts/apply_cap4_bloque_tecnico.py` (commit `90ec993`).
* **Bloque técnico completo (`4.1`–`4.5.3`):** Documentación íntegra de ingesta multimodal de los 13 manuales (`360` páginas, `Tablas 6–8`), entrenamiento LoRA de `Gemma-4-E2B-it` en Apple Silicon M4 (`13,99 GB` pico, `14,6 W`, cuantización GGUF `Q4_K_M`, `Tablas 9–10` y `Figuras 2–3`), arquitectura híbrida **Sipán-STAIR** (poda `routeQueryToToCBranches`, *breadcrumbs* y `PostgreSQL + pgvector`), plataforma web Next.js 16 + Docker/VPS OVHcloud + Cloudflare Tunnel (`Tabla 11` y `Figuras 4–7` con capturas anonimizadas) y evaluación técnica bajo *Reference-Guided LLM-as-a-Judge* y TypeSafe AI Jev (`Tablas 12–14` y `Figuras 8–11`). Se dejó el modo `--dry-run` en `scripts/apply_cap4_bloque_tecnico.py` como validador *preflight* continuo de textos, tablas, figuras y citas.

### 8.26. Hito 26: Auditoría Integral de Fase 3, Integración de Gu et al. (2026) (108 Referencias), Trazabilidad de 4 Tandas y Retiro de Negritas Cap. 3–4
* **Scripts ejecutores:** `scripts/apply_obs_fase3.py`, `scripts/apply_obs_fase3_b.py` y `scripts/apply_obs_fase3_c.py` (commits `3ab8ea5`, `f25cb0f` y `543ef91`).
* **Hallazgos y blindaje técnico:**
  - Corrección del título de `Figura 9`, cita APA de Anaya y maquetación de `Tablas 7, 11 y 12` (`3ab8ea5`).
  - Integración bibliográfica formal de la encuesta `Gu et al. (2026)` sobre *LLM-as-a-Judge* (`107 → 108` referencias), aclaración en `4.4.3` sobre `maxDuration = 60` en ejecución *standalone* sobre Docker y blindaje metodológico en `4.5.3` explicando la corrida exploratoria de `Jev` sobre la Tanda 1 conforme a `Li et al. (2026)` (`f25cb0f`).
  - Documentación verificada contra commits (`feature/V2`) y JSONs de evaluación (`4.5.2` y `Tabla 12`) sobre la evolución en 4 tandas (*quality gates* CRISP-ML(Q)): elevación de `maxOutputTokens` (`600 → 2048`), ampliación `top_k` (`3 → 4`), activación de filtro `INDEXED`/`DEINDEXED` restringido a los 13 manuales (eliminando truncamientos de `38/50` a `0/50` casos y saltando de `20,00%` en Tanda 3 a `99,00%` en Tanda 4), y retiro integral de negritas inline en toda la prosa corrida de Cap. 3 y Cap. 4 (`543ef91`).

### 8.27. Hito 27: Pulido Editorial Final de Fase 3 (Comas Decimales en Figuras 8–11, Citas STAIR/Fawcett, Pareada y Artículo 101253)
* **Scripts ejecutores:** `scripts/generate_cap4_figures.py --only-benchmark` y `scripts/apply_obs_fase3_d.py` (commit `1644424`).
* **Subsanación de las observaciones finales (Obs. 5–8 y 10–11):**
  - **Gráficos 300 DPI con coma decimal española (Obs. 10):** Regeneración directa de `Figuras 8–11` desde `tanda_4` y `tanda_1` con etiquetas a dos decimales, escala `0,0`–`3,0` (`FixedLocator`/`FixedFormatter`) y leyenda centrada sobre las barras, reincrustadas en `.docx` con validación visual y estructural (`Drawings=11`, `Tablas=14`, `PAGEREF Fig:11/Tab:14`, `BoldProseCap34=0`).
  - **Citas, rigor terminológico y APA 7 (Obs. 5, 6, 7, 8 y 11):** Atribución de la rúbrica C/P/I en `4.5.1` a `Fawcett (2006)` y `Zheng et al. (2023)` (con `Anaya y Rodríguez, 2026` únicamente como referente regional de contraste); eliminación de `(Google, 2026)` en `4.1.1` P1; adición de `Kumar et al. (2026)` y `Majri (2026)` junto con la precisión *"readaptación terminológica propia derivada del marco STAIR de Kumar et al., 2026"* en `4.3`–`4.3.2`; reemplazo a *"contrastación experimental pareada"* en `3.1`; formato `(«Vista Previa», «Confirmar Matrícula»)` en `4.5.2`; y adición de `Artículo 101253` en la entrada `Gu et al. (2026)` del Capítulo 8 (`108` referencias).

### 8.28. Hito 28: Reemplazo de Figuras 5, 6 y 7 con Capturas Limpias Anonimizadas de Origen (Sin Parches)
* **Scripts ejecutores:** `scripts/generate_cap4_figures.py --only-ui` y `scripts/update_ui_screenshots.py` (commit `f7bcbf4`).
* **Eliminación de parches gráficos y validación visual:**
  - Se reemplazaron `_sample_bg` y `redact_screenshot` en `scripts/generate_cap4_figures.py` por `export_clean_screenshot()` y `export_ui_screenshots()`, exportando las capturas limpias proporcionadas por el usuario directamente a PNG sin modificar ningún píxel.
  - Se re-incrustaron en el `.docx` mediante `scripts/update_ui_screenshots.py` las nuevas `Figura 5` (chat `Gemini 3.8 Flash` sobre Reglamento de Cobranza Arts. 18° y 17° con rutas verdes *breadcrumb* y `correo@universidad.edu.pe`), `Figura 6` (consola administrativa con `37` documentos totales / `13` indexados en RAG) y `Figura 7` (políticas de búsqueda con `base de datos vectorial PostgreSQL` y umbral en `50% Similitud Mínima`), verificando integridad (`Drawings=11`, `Tablas=14`, `PAGEREF Fig:11/Tab:14`).

### 8.29. Hito 29: Alineación Técnica pgvector/JSONB, Declaración Formal de Apple MLX, Perplejidad, ChatML/Pydantic/NextAuth/Gateway y 113 Referencias
* **Scripts ejecutores:** `scripts/generate_figura1_flujo.py`, `scripts/apply_obs_criticas_v2.py` y sincronización en `scripts/apply_cap4_bloque_tecnico.py` (commit `77006d6`).
* **Alineación arquitectónica y rigor conceptual en Cap. 2, 3 y 4:**
  - **Coherencia `pgvector`/JSONB (`Tabla 2`, `3.3`, `Figura 1` y `3.6.4`):** Alineado con la etapa *Leaf Retrieval* de `4.3.4`: el contenedor productivo `db-prod` persiste los vectores en `JSONB` manteniendo habilitada la extensión `pgvector` para escalabilidad futura HNSW; sobre los 13 manuales (`267` secciones), la poda ToC acota a `≤ 60` candidatos y calcula similitud de coseno exacta con `0%` de pérdida ANN y `0,21 s` de mediana. Re-incrustada `Figura 1` (`15,0 cm`) en el `.docx`.
  - **Declaración formal de `Apple MLX`:** Incorporado `Apple MLX` (`Hannun et al., 2023`) en `2.2.3.1`, `3.3`, `Tabla 2`, `Figura 1`, `4.2.1` y `Tabla 9` (conservando `"bajo carga MLX sostenida"` en `4.2.1` P2).
  - **Definición previa de métricas y formatos:** Añadida definición de perplejidad `PPL = exp(L)` en `2.2.2.5` (`Jurafsky & Martin, 2025`), optimizador `AdamW` de 8 bits y algoritmo *Cut Cross-Entropy* en `2.2.3.3` (`Dettmers et al., 2023; Unsloth AI, 2024`), esquema *ChatML* en `2.2.2.5` y `4.1.2` (`Kim, 2025`), validación `Pydantic v2` en `3.6.4`, `4.1.2` y `4.5.1` (`Pydantic Services Inc., 2025`), `NextAuth v5` + `Vercel AI Gateway` en `2.2.4.3`, `3.6.4`, `4.4.3` y `4.5.3` (`Auth.js, 2026; Vercel, 2026`) y aclaración en `4.4.4` sobre selección dinámica entre `gemini-3.1-flash-lite` y `gemini-3.8-flash`.
  - **Solo-inserción en Capítulo 8 (`108 → 113` referencias):** Añadidas alfabéticamente `Auth.js (2026)`, `Hannun et al. (2023)`, `Kim (2025)`, `Pydantic Services Inc. (2025)` y `Vercel (2026)` conservando intactas las 108 fuentes previas, validando orden alfabético estricto, `0` comas Oxford, `0` guiones largos, `0` signos `$` y `0` negritas inline en prosa corrida de Cap. 3–4.

### 8.30. Hito 30: Actualización de Resumen y Abstract con Resultados Oficiales de Décima Tanda (tanda_10 y Juez Cross-Provider gpt-6.2-astra)
* **Script ejecutor:** `scripts/update_resumen_benchmark.py` (commit `3eadf48`).
* **Actualización exclusiva de Páginas Preliminares (`RESUMEN` y `ABSTRACT`) en `.docx` y `TESIS.md`:**
  - **Metodología de arbitraje y motor optimizado:** Se precisó el protocolo *Reference-Guided LLM-as-a-Judge* ciego entre proveedores distintos (*cross-provider*) con `gpt-6.2-astra` (Azure OpenAI) para eliminar el sesgo de auto-preferencia, evaluando el motor **Sipán-STAIR** optimizado (`gemini-4-hydrogen`, búsqueda híbrida exacta en RAM `Float32Array KNN + BM25 + RRF` y expansión de vecinos).
  - **Reemplazo completo de métricas previas (`tanda_4` → `tanda_10`):** Exactitud global `77,00%` (`32 C / 13 P / 5 I`; `100,00%` en *Normativa y Trámites* y `90,62%` en multiturno sin fallos `0 I`) frente a `2,00%` en Gemma-4 Fine-Tuned (`0 C / 2 P / 48 I`), brecha de `+75,00` puntos porcentuales (`38,5×` superior); reducción de alucinaciones explícitas desde `96,0%` (`48/50`) hasta `8,0%` (`4/50`, `-88,0` pp) con `90,0%` de orientación útil verificable (`45/50`); y latencia media de `12,46 s` en Sipán-STAIR frente a `11,28 s` en Gemma-4 Fine-Tuned.
  - **Suavización estilística y verificación:** Se retiraron expresiones absolutas (`"eliminando en su totalidad..."`, `"total fiabilidad..."`) conservando `[Z]`, `[X]` y `[Y]%`, con validación dual `RESUMEN` (`371` palabras) / `ABSTRACT` (`340` palabras), `0` comas Oxford, `0` em-dashes, `Drawings=11`, `Tablas=14` y `Refs=113`.

### 8.31. Hito 31: Migración de Capítulo 2 (Diseño Teórico) hacia tanda_10 y Adición de Cormack et al. (2009) y Robertson y Zaragoza (2009) (115 Referencias)
* **Script ejecutor:** `scripts/apply_cap2_tanda10.py` y sincronización en `scripts/apply_cap4_bloque_tecnico.py` (commit `5947f6f`).
* **Fundamentación teórica y limpieza de Jev en Cap. 2:**
  - En `2.2.2.6` se agregó un tercer párrafo fundamentando recuperación híbrida denso-léxica (`KNN + BM25`; `Robertson & Zaragoza, 2009`), Fusión Recíproca de Rangos (`RRF`; `Cormack et al., 2009`), expansión contextual de vecinos (`chunkIndex ± 1`) y diversidad documental (`Brown et al., 2025; Gao et al., 2023`).
  - En `2.2.2.8` se eliminó el segundo párrafo dedicado a `TypeSafe AI Jev` y se sustituyó por la fundamentación estricta en `Gu et al. (2026)` sobre arbitraje ciego entre proveedores distintos (*cross-provider blind evaluation*), mitigación de *self-enhancement bias* (p. 14) y *compassion-fade bias* (p. 14), junto con meta-evaluación inter-evaluador mediante porcentaje de acuerdo y `kappa de Cohen (κ)` (p. 13).
  - En `2.2.3` se matizaron las expresiones absolutas a *"alta fidelidad fáctica y trazabilidad normativa verificable"* y *"rigor normativo verificable"*; en `2.2.4.3` se retiró la cláusula sobre `Vercel AI Gateway`; en `2.2.4.5` se precisó la hidratación RAM en índice exacto (`Float32Array` KNN) en servidores VPS persistentes manteniendo `pgvector` habilitado para HNSW; y en `2.3.2`, `Tabla 1` y su nota `Fuente:` se retiró toda mención a Jev sustituyéndola por arbitraje ciego *cross-provider* y motor híbrido.
  - Inserción alfabética de `Cormack et al. (2009)` y `Robertson & Zaragoza (2009)` (`113 → 115` refs) sin alterar las previas.

### 8.32. Hito 32: Migración de Capítulo 3 (Diseño Metodológico), Figura 1 (300 DPI) hacia Rama B tanda_10 y Juez gpt-6.2-astra (117 Referencias)
* **Scripts ejecutores:** `scripts/generate_figura1_flujo.py`, `scripts/apply_cap3_tanda10.py` y sincronización en `scripts/apply_cap4_bloque_tecnico.py` (commit `b41fc3f`).
* **Actualización metodológica y diagrama de flujo:**
  - Retiro total de menciones a `TypeSafe AI Jev`, `System One`, `Li et al. (2026)` y `Vercel AI Gateway` en `3.1`, `Tabla 2` (Fase 4), `3.3`, `Figura 1` (+ `Nota.`), `Tabla 3`, `3.5.2.c`, `3.6.1`, `3.6.2` y `3.6.4`.
  - Actualización de la Rama B en `Tabla 2`, `3.3`, `Figura 1` y `3.6.4` hacia `tanda_10`: índice híbrido exacto en RAM (`Float32Array KNN + BM25 + RRF`) hidratado desde `db-prod` (PostgreSQL 16 con `pgvector` habilitado para HNSW), poda ToC, expansión `chunkIndex ± 1`, filtro penalizador de resoluciones, diversidad documental (`topK = 8`) y generación con `gemini-4-hydrogen` (`thinking_level='low'`).
  - Documentación del juez independiente ciego *cross-provider* `gpt-6.2-astra` vía Azure OpenAI / OpenAI Responses API en una sola pasada con salida estructurada `Pydantic v2`, normalización del protocolo multiturno (`role="system"` preservado, historial `messages` y evaluación contra `gpt_turns[-1]`) y concordancia inter-evaluador (`κ`), regeneración e inspección visual de `figures/figura_1_flujo_sistema.png` (300 DPI) e inserción alfabética de `Microsoft (2026)` y `OpenAI (2026)` (`115 → 117` refs).

### 8.33. Hito 33: Migración Integral de Capítulo 4 (Resultados 4.1–4.5.3), Figuras 4 y 8–10, Tablas 11–14, Meta-Evaluación e Hito Ético OCR
* **Scripts ejecutores:** `scripts/generate_cap4_figures.py --only-tanda10` y `scripts/apply_cap4_tanda10.py` (commit `679f8c1`).
* **Migración completa del bloque de resultados hacia `tanda_10`:**
  - **Intro Cap. 4 y `4.3` (`4.3.1`–`4.3.4`):** Incorporación del *guardrail* `detectTranscriptionLaziness` y bloques `[Captura de pantalla - Interfaz]` (`4.3.1`), *query rewriter* multiturno con `recentHistory`/`expandedQuery`, `RAG_APPROVAL_RESOLUTION_PENALTY = 0,22` y `RAG_COST_TABLE_BOOST = 0,11` (`4.3.2`), e índice híbrido exacto en RAM (`Float32Array KNN + BM25 + RRF`), `RAG_MAX_CHUNKS_PER_DOC = 3`, expansión `chunkIndex ± 1`, `topK = 8` y directriz anti-contaminación en `prompts.ts` (`4.3.4`).
  - **`4.4.1`, `Tabla 11`, `4.4.2` (`Figura 4`) y `4.4.4`:** Actualización de latencia media a `12,46 s` (`12,74 s` mediana, `17,85 s` máx.) y argumento del servidor Node.js persistente en VPS Docker indispensable para mantener residente en RAM el índice vectorial exacto evitando reconstrucción en arranques en frío y cortes de `10 s` en planes *serverless*; regeneración y reincrustación de `Figura 4` (300 DPI) con Capa 2 (`ToC + Float32Array KNN + BM25 + RRF`) y Capa 3 (`gemini-4-hydrogen (thinking: low)` + `gemini-3.1-flash-lite`); alineación de `4.4.4` a `gemini-4-hydrogen`.
  - **`4.5.1` y `4.5.2` (`Tablas 12–13`, `Figuras 8–9`):** Documentación del juez `gpt-6.2-astra` vía Azure OpenAI Responses API (sin parámetro `temperature` expuesto; reproducibilidad mediante evaluación ciega en una pasada, `Pydantic v2` y caché por caso frente a `0,0` en Gemini históricos) y normalización multiturno (`get_inference_messages()`/`format_for_judge()`). Reescritura de `4.5.2` con `Tabla 12` en dos etapas (exploratoria `tanda_1`–`tanda_4` declarando el hallazgo crítico de `45/50` *fallbacks* silenciosos por HTTP 503 en `tanda_4` que invalidó el `99,00%` aparente; y oficial bajo `gpt-6.2-astra` `38,00% → 45,00% → 57,00% → 67,00% → 72,00% → 77,00%`), `Tabla 13` con resultados oficiales vigentes de `tanda_10` (`77,00%` RAG vs `2,00%` FT, `90,0%` útiles, `8,0%` aluc., `12,46 s` vs `11,28 s`, 5 módulos con `Normativa 100,00%` y `Monoturno 70,59%` vs `Multiturno 90,62%` con `0 fallos I`, justificando reutilización de FT `tanda_6` ante `HTTP 530`) y gráficos 300 DPI `Figura 8` y `Figura 9` de `tanda_10`.
  - **Nueva `4.5.3` y actualización de Índices:** Retiro completo de `TypeSafe AI Jev` / `System One`, antigua `Tabla 14` y `Figura 11`, reemplazado por `4.5.3. Meta-evaluación del árbitro, dificultades técnicas resueltas y auditoría ética documental` con: (1) concordancia inter-juez (`94,00%` = `47/50`, `κ = 0,3878` y explicación de la paradoja de prevalencia de Cohen), (2) nueva `Tabla 14` con las `8` dificultades resueltas (`tanda_4`–`tanda_10`, sin menciones a `"USS"`), (3) `Figura 10` (evolución Tandas 5–10 a 300 DPI con coma decimal) y (4) auditoría ética píxel a píxel contra PDFs nativos (corrección `#23` y `7` divergencias GT vs PDF que explican `4/5` fallos `I`). Actualización sincronizada del TOC (`4.5.3`), Índice de figuras (`10` campos `PAGEREF`) e Índice de tablas (`14` campos `PAGEREF`), validando `Drawings=10`, `Tablas=14`, `Refs=117`, `Dollars=0`, `BoldProsaCap34=0` y `audit_style_grammar.py` con `0` hallazgos.

### 8.34. Hito 34: Depuración de Referencias (117 → 114 → 115), Feinstein y Cicchetti (1990), Asgari et al. y Pulido APA 7
* **Scripts ejecutores:** `scripts/clean_refs_tanda10.py`, `scripts/apply_obs_alucinacion_auditoria.py`, `scripts/apply_obs_3_a_6.py`, `scripts/apply_obs_7_a_9.py` y `scripts/apply_pulido_apa7_final.py` (commits `27d17c7`..`614f693`).
* **Consolidación editorial:**
  - Retiro de las 3 referencias históricas no citadas (`Li et al., 2026`, `TypeSafe AI, 2026` y `Vercel, 2026`) llevando el Capítulo 8 a `114` fuentes e inserción de `Feinstein & Cicchetti (1990)` (`115` fuentes) para sustentar formalmente las paradojas de κ.
  - Desdoble entre tasa de fallos (`% de I`) y tasa de alucinación (`alucinacion_detectada = True`, `Asgari et al., 2025`), precisión de muestra dirigida `11/23` casos en auditoría OCR, compactación de `RESUMEN`/`ABSTRACT` a 1 página exacta cada uno, alineación izquierda de `8. REFERENCIAS` (APA 7) y redacción natural de pesos RAG en `4.3.2` y `4.3.4`.

### 8.35. Hito 35: Blindaje de Sustentación, Justificación de Paradigmas (2.2.2.7), Alcance SFT Compacto e Integridad data.jsonl/Parquet
* **Scripts ejecutores:** `scripts/apply_obs_sustentacion.py`, `scripts/apply_justificacion_paradigmas_2227.py`, `scripts/apply_micro_detalles_finales.py`, `scripts/apply_matiz_sft_452_453.py` y `scripts/apply_integridad_dataset_hf.py` (commits `f6162b3`..`3a0ac7b`).
* **Defensa metodológica e integridad:**
  - Incorporación en `2.2.2.7` del descarte justificado de preentrenamiento continuo, *prompt engineering* puro, *Long-Context Prompt Stuffing* y GraphRAG frente al contraste LoRA vs. RAG; matiz en `4.5.2`/`4.5.3` sobre la incapacidad de un SFT compacto (`350` diálogos) para generalizar *unseen domain facts*; y acreditación de integridad `0/400` errores en `data.jsonl`/Parquet aislando el defecto histórico en `hf_loader.py`.

### 8.36. Hito 36: Ablación de Tres Vías, Held-Out (N = 25), Métricas IR, Meta-Evaluación Humana (Landis y Koch, 1977 → 116 Refs) y TCO Producción
* **Scripts ejecutores:** `scripts/apply_ablacion_heldout_abc.py`, `scripts/apply_puntos_41_32_43.py` y `scripts/apply_puntos_31_42_51.py` (commits `9951719`..`767b063`).
* **Ampliación experimental integral:**
  - Actualización de `RESUMEN`/`ABSTRACT`, `2.3.2`/`Tabla 1` y Capítulo 3 (`Tabla 2`, `3.3`, `Figura 1`, `3.5.2.c`, `3.6.1`, `3.6.2`) al diseño de ablación *ceteris paribus* de tres vías en dos etapas (`Dev` `N = 50` + *Held-Out* `N = 25`).
  - Integración de métricas IR (`DocRecall@8`, `MRR@8`, `nDCG@8`, `Article Hit@8`), meta-evaluación humana ciega (`κ_lin = 0,3210`, `κ_quad = 0,4248` con `Landis & Koch, 1977` → `116` referencias), estructura real de costos productivos TCO en Paid Tier (`48,64`–`55,05 USD/ciclo`, `130,98`–`145,94 USD/año`) y precisión de `pgvector` provisionado con índice exacto RAM (`< 10 MB`).

### 8.37. Hito 37: Cierre Integral de Capítulo 4 (4.5.2 Ablación 3 Vías, Nueva 4.5.3 Held-Out N = 25, Tablas 14–20 y Figuras 8–12) + Grupos A/B/C
* **Scripts ejecutores:** `scripts/apply_cierre_cap4_ablacion_heldout.py` (commit `3767441`).
* **Sincronización integral:**
  - Ampliación de `Tabla 14` a tres vías (`Dev` `N = 50`: `2,00%` FT vs. `11,00%` *Zero-Shot* vs. `77,00%` RAG, aporte causal neto `+66,00 pp`, `Figuras 8–9` a 300 DPI); creación de **`4.5.3`** *Held-Out* `N = 25` (`Tabla 15`: `68,00%` vs. `8,00%` vs. `2,00%`, `+60,00 pp` netos; `Tabla 16` contraste *Dev* vs. *Held-Out* `-9,00 pp`; `Figuras 10–11` a 300 DPI; reubicación del bloque IR como **`Tabla 17`**); desplazamiento limpio a **`4.5.4`** (`Tablas 18–20` y `Figura 12`), **`4.5.5`** (SUS) y **`4.5.6`** (Hipótesis), más ampliación de `Tabla 4` a 6 columnas (`Held-Out (25)`), actualizaciones SDT TOC e Índices (`Fig:12`, `Tab:20`).

### 8.38. Hito 38: Pulido Factual (#1/#4/#7), Tipografía Matemática (× y Subíndices κ), Doc-Chunk P@K, Full Recall@8 y Alineación H1/Tabla 1
* **Scripts ejecutores:** `scripts/apply_pulido_final_cap4.py` y `scripts/apply_pulido_ir_h1.py` (commits `8c934e0`, `3f2b74f`).
* **Aportes de precisión:**
  - Corrección factual de los casos `#1`, `#4` y `#7` en `4.5.2`, eliminación de rastros residuales de *banco ciego* / *conjunto Test* en `4.1.3` y `4.5.4`, depuración APA 7 en fuente de `Tabla 16`, ajuste de encabezados en `Tabla 4` (`N.º` y `Dev (50)`), signo multiplicador (`7×`, `8,5×`) y subíndices reales OpenXML (`vertAlign="subscript"`) en `κ_lin`/`κ_quad`, renombre a `Document-Level Chunk Precision@K (Doc-Chunk P@K)` en `Tabla 17`, distinción explícita entre `Article-Level Hit@8 = 92,86%` y `Article-Level Full Recall@8 = 35,71%` en `4.5.3` y alineación de `H1`/`Tabla 1` al alcance `Tier-0/Tier-1`.

### 8.39. Hito 39: Auditoría de Fuga Semántica (gemini-embedding-2), Sensibilidad sin Inflación, Blindaje 4.5.4 y Micro-Ajustes Pre-Fase 4
* **Scripts ejecutores:** `scripts/apply_fuga_semantica_y_blindaje_454.py` y `scripts/apply_microajustes_pre_fase4.py` (commits `fdb41e4`, `5af642f`).
* **Aportes metodológicos:**
  - Incorporación en `3.5.2.c` y `Tabla 2` de la auditoría densa con `gemini-embedding-2` (`3072` dims): coseno máx. `0,8259` vs. *Dev* (`0` casos `≥ 0,85`), `0,8975` vs. `400` históricos (`0` casos `≥ 0,90`) y `80,00%` (`20/25`) de capítulos/secciones padre disjuntos; prueba de sensibilidad en `4.5.3` mostrando incremento a `75,00%`–`76,32%` (`80,00%` en documentos inéditos) sin inflación optimista; reencuadre de `4.5.4` como auditoría interna anti-inflación de `gpt-6.2-astra` dejando anotadores externos como trabajo futuro; precisión de arquitecturas candidatas en `2.2.2.7`, pipeline híbrido integral en `4.3.2`, caracterización aceptable/baja de `κ = 0,2308` junto a `κ_quad = 0,4248` moderado (`Landis & Koch, 1977`) y restablecimiento Ollama/M4 en `Tabla 20` fila `#8`.

### 8.40. Hito 40: Redacción Completa de Anexos A–F (Tablas A1–F2, Esquema Prisma, Hugging Face Anonimizado jhangmez y Registros 50 + 25)
* **Script ejecutor:** `scripts/apply_anexos_a_f.py` (commit `5d65f32`).
* **Cierre documental de Anexos A–F:**
  - Inyección sincronizada en `.docx` y `TESIS.md` de los **Anexos A (`A.1`–`A.4`) a F** con **`8` tablas APA 7 (`Tabla A1` a `Tabla F2`)**: inventario verificado de 4 repositorios GitHub (`A`), rutas productivas web/REST/SSE con RBAC (`B`), diccionario íntegro de las `23` tablas y `9` enumeraciones de `prisma/schema.prisma` (`C`), manual operativo para usuario final y rol `ADMIN` (`D`), repositorios anonimizados bajo namespace personal en Hugging Face (`https://huggingface.co/datasets/jhangmez/sipangpt-V2` y `https://huggingface.co/jhangmez/sipangpt-gemma-4-e2b-it-gguf`) con ficha auditada de `reporte_validacion.json` y cláusula expresa de autoría independiente, no oficialidad y transferibilidad (`E`), más el registro completo caso por caso de los `50` casos *Dev* (`Tabla F1`) y `25` casos *Held-Out* (`Tabla F2`) verificando `Refs=116`, `TablasTotales=28` (`20` cuerpo + `8` anexos), `Drawings=12`, `0` filtraciones institucionales y `0` hallazgos en `audit_style_grammar.py`.

### 8.41. Hito 41: Hipervínculos Nativos OpenXML (111 URLs) y Actualización de Figura 5 a gemini-4-hydrogen Default
* **Scripts ejecutores:** `scripts/apply_native_hyperlinks.py` (commit `296d455`) y `scripts/update_figura5_gemini4.py` (commit `c7c9de3`).
* **Resolución de redirección URI en PDF y alineación visual de producción:**
  - **Hipervínculos nativos (`111/111`):** Al exportar el `.docx` a PDF, las URLs partidas en múltiples líneas dentro de celdas (especialmente en `Tabla A1` y `Tabla E1`) se truncaban al primer renglón (`github.com/jhangmez/co`). Se convirtieron todas las URLs en texto plano del cuerpo, tablas de anexos y `8. REFERENCIAS` en nodos OpenXML nativos `<w:hyperlink r:id="..." w:history="1">` con relaciones externas `RT.HYPERLINK`, verificando `HyperlinksExternos=111` y `PlainURLs=0`.
  - **Figura 5 (`gemini-4-hydrogen Default`):** Se reemplazó `figures/figura_5_ui_chat_citas.png` (`1024×545`, `300 DPI`) mostrando al modelo `gemini-4-hydrogen` con etiquetas `Default` y `Estable`, selector de razonamiento `Bajo` (`thinking_level='low'`), citas RAG desplegadas y barra de entrada anonimizada mediante muestreo limpio de píxeles (`"sobre la universidad..."`), sincronizando `4.4.4` y la `Nota.` de Figura 5 en `.docx` y `TESIS.md` para acreditar paridad exacta entre el entorno productivo de la encuesta SUS y `tanda_10` / `heldout_ciego`.

### 8.42. Hito 42: Pulido de Tabla E1 (SHA-256 Completo), Anchos de Tablas B1–F2, Picos de Latencia Held-Out en 4.4.1/Tabla 11 y 4.3.2
* **Script ejecutor:** `scripts/apply_pulido_anexos_y_latencia.py`.
* **Subsanación editorial y técnica sincronizada (`.docx` + `TESIS.md`):**
  - **`Tabla E1` (`doc.tables[25]`):** Se simplificó `R1C0` de `"Repositorio del dataset (Opción anonimizada)"` a `"Repositorio del dataset"` y se sustituyó el resumen abreviado en `R2C1` por el hash **SHA-256 íntegro de 64 caracteres** (`e3145c4fae39337463ea499a76ff5523` + `f6ec7bcb8cc547e0ae24c78e569ef30d`, en dos líneas de `32` caracteres dentro de la celda preservando estilo e intactos los `<w:hyperlink>` de `R1C1`/`R7C1`).
  - **Trazabilidad de latencia *held-out* en `4.4.1` y `Tabla 11`:** Se precisó que los `17,85 s` corresponden al máximo de validación iterativa, añadiendo la **mediana de `9,78 s`** y **picos puntuales de hasta `43,07 s` en *held-out*** (casos `#1` y `#23` verificados en `heldout_ciego/run_sipan_stair_rag.json`), reforzando la justificación del VPS Docker frente a cortes *serverless* básicos.
  - **Recalibración de anchos en 5 tablas de Anexos (`.docx`, `15,0 cm` exactos):** Se actualizaron `w:tblW`, `w:tblLayout="fixed"`, `w:tblGrid` y `w:tcW` en `Tabla B1` (`[4.5, 2.2, 2.7, 5.6]` cm), `Tabla C2` (`[3.9, 6.4, 4.7]` cm), `Tabla D1` (`[2.8, 3.5, 4.5, 4.2]` cm), `Tabla F1` (`[1.4, 3.0, 1.6, 3.0, 3.0, 3.0]` cm) y `Tabla F2` (`[1.4, 2.3, 1.3, 2.2, 2.5, 2.5, 2.8]` cm) eliminando quiebres de palabra (`/api/admin/documents/export`, `TokenUsageConcept`, `Administrador`, `/admin/documents` y `Total`).
  - **Cacofonía en `4.3.2` y verificación integral:** Corrección de `"latencia operativa operando"` a `"latencia operativa al operar"`, verificando `Refs=116`, `Tablas=28`, `Drawings=12`, `HyperlinksExternos=111`, `PlainURLs=0`, `PAGEREF=(Fig:12, Tab:20)`, `Dollars=0`, `BoldProsaCap34=0` y `[AUDITORIA EXITOSA]`. Se mantuvo intacto el `Índice de tablas` (`Tabla 1–Tabla 20`, válido bajo APA 7) sujeto a confirmación de plantilla UNPRG con el asesor respecto a `Tabla A1–F2`.

### 8.43. Hito 43: Enriquecimiento de 9 Guías en Borrador para Fases 4 y 5 (Preliminares P2–P4, 4.5.5, 4.5.6, Cap. 5–7 y Anexo G)
* **Script ejecutor:** `scripts/update_draft_placeholders.py` (`--dry-run`, `--verify-only` y respaldo previo).
* **Destilación estructurada dentro de marcadores `[Redacción correspondiente a ...]` (`.docx` + `TESIS.md`):**
  - **Páginas Preliminares (`APROBACIÓN DEL JURADO`, `DEDICATORIA` y `AGRADECIMIENTOS`):** Inserción de guía oficial con los nombres y cargos completos de la Resolución Decanal N.° 749-2024 y dedicatoria/agradecimientos pendientes antes del `<w:r>` con `<w:br w:type="page"/>` en `P[7]`, `P[9]` y `P[11]`, conservando intacta la foliación y los marcadores `[Z]`, `[X]` y `[Y]%` en `RESUMEN`/`ABSTRACT`.
  - **Cierre empírico e inferencial (`4.5.5`, `4.5.6` y `Anexo G`):** Incorporación de checklist completo dentro de corchetes para recolección en `sipangpt.com` (`n = 15–30`, meta `20–25`), consentimiento `D.S. N.° 016-2024-JUS`, 3 tareas guiadas (`3.5.2.d`), cálculo reproducible de `SUS_i`, inversión previa (`6 - x`) para alfa de Cronbach (`α`), Shapiro-Wilk + prueba *t* / Wilcoxon contra `SUS = 68`, prueba unilateral de Wilcoxon (`60 s` y `300 s`) para H1, Wilcoxon pareado (`r`) + McNemar + IC 95% (Wilson/bootstrap) para H2 y limpieza obligatoria al cierre de Fase 4.
  - **Cierre científico (`Cap. 5`, `Cap. 6` y `Cap. 7`):** Guía en 4 bloques para Discusión (contraste técnico/IR/TCO, contraste humano SUS, desplome de *Pagos* frente a *cross-encoder* y *trade-off Green AI*), listado explícito de las **8 limitaciones metodológicas** (incluyendo la limitación de índice `Float32Array` en RAM para instancia única y requerimiento de `pgvector HNSW` para escalar a múltiples réplicas concurrentes), 1 conclusión general + 5 específicas (`OE1–OE5`) y 6 recomendaciones técnicas/metodológicas.
  - **Verificación integral:** `Refs=116`, `Tablas=28`, `Drawings=12`, `HyperlinksExternos=111`, `PlainURLs=0`, `PAGEREF=(Fig:12, Tab:20)`, `Dollars=0`, `BoldProsaCap34=0`, `BorradoresEnriquecidos=9` y `[AUDITORIA EXITOSA]` en `scripts/audit_style_grammar.py`.

