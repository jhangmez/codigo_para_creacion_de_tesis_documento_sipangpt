# Guía de Operación para Agentes: Manipulación Automatizada de Documentos Word (.docx) Sincronizados con OneDrive y Word Online

Este documento describe el procedimiento técnico, la arquitectura subyacente, las verificaciones y las actividades paso a paso que un agente de Inteligencia Artificial debe seguir para interactuar, modificar y estructurar de manera exitosa documentos de Microsoft Word (`.docx`) vinculados a cuentas de OneDrive y editados mediante Word Online.

---

## Índice de Contenidos
- [1. Contexto y Restricciones Arquitectónicas](#1-contexto-y-restricciones-arquitectónicas)
  - [1.1. Por qué fallan los accesos web directos](#11-por-qué-fallan-los-accesos-web-directos-curl-scraping-o-navegación-simulada)
  - [1.2. La Solución Óptima: Integración Local vía File Provider de macOS](#12-la-solución-óptima-integración-local-vía-file-provider-de-macos)
- [2. Diagrama de Flujo de Operación](#2-diagrama-de-flujo-de-operación)
- [3. Procedimiento Paso a Paso para el Agente](#3-procedimiento-paso-a-paso-para-el-agente)
  - [Paso 1: Diagnóstico y Localización del Archivo en Disco](#paso-1-diagnóstico-y-localización-del-archivo-en-disco)
  - [Paso 2: Crear Copia de Respaldo Inmediata](#paso-2-crear-copia-de-respaldo-inmediata)
  - [Paso 3: Gestión del Bloqueo de Sesión de Word Online](#paso-3-gestión-del-bloqueo-de-sesión-de-word-online)
  - [Paso 4: Diagnóstico de Estilos en el Archivo Original](#paso-4-diagnóstico-de-estilos-en-el-archivo-original)
  - [Paso 5: Configuración de Tipografía y Formato Académico](#paso-5-configuración-de-tipografía-y-formato-académico-normas-apa--tesis)
  - [Paso 6: Implementación del Índice Nativo Automatizado (Campo TOC)](#paso-6-implementación-del-índice-nativo-automatizado-campo-toc)
  - [Paso 7: Generación del Cuerpo del Documento](#paso-7-generación-del-cuerpo-del-documento)
  - [Paso 8: Guardado Dual y Verificación del Sistema](#paso-8-guardado-dual-y-verificación-del-sistema)
- [4. Scripts de Referencia para Agentes (Python + python-docx + OpenXML)](#4-scripts-de-referencia-para-agentes-python--python-docx--openxml)
  - [4.1. Generación Completa y Estructuración Base](#41-generación-completa-y-estructuración-base)
  - [4.2. Edición Quirúrgica y Gestión Dinámica de Referencias](#42-edición-quirúrgica-y-gestión-dinámica-de-referencias)
- [5. Lista de Verificación y Control de Calidad (Checklist)](#5-lista-de-verificación-y-control-de-calidad-checklist)
- [6. Marco de Redacción Académica, Prompt del Redactor y Protocolo de Auditoría](#6-marco-de-redacción-académica-prompt-del-redactor-y-protocolo-de-auditoría-unprg--sipángpt)
- [7. Lecciones Aprendidas, Patrones Críticos y Antipatrones Operativos](#7-lecciones-aprendidas-patrones-críticos-y-antipatrones-operativos)
  - [7.1. Antipatrón de Alucinación Estructural y Principio "Strict Boundary"](#71-antipatrón-de-alucinación-estructural-y-principio-strict-boundary)
  - [7.2. Patrón de Edición Quirúrgica de .docx (Preservación vs. Reescritura Destructiva)](#72-patrón-de-edición-quirúrgica-de-docx-preservación-vs-reescritura-destructiva)
  - [7.3. Manejo de Permisos y Sandbox en macOS (CloudStorage y Git Locks)](#73-manejo-de-permisos-y-sandbox-en-macos-cloudstorage-y-git-locks)
  - [7.4. Protocolo Dual Espejo y Trazabilidad Git](#74-protocolo-dual-espejo-y-trazabilidad-git)
  - [7.5. Mapeo Reglamentario de Preliminares y Prevención de Desbordes en Índices](#75-mapeo-reglamentario-de-preliminares-y-prevención-de-desbordes-en-índices)
  - [7.6. Gestión Dinámica y Consistente de Referencias APA 7ma Edición](#76-gestión-dinámica-y-consistente-de-referencias-apa-7ma-edición)
  - [7.7. Reglas Ortográficas y de Estilo en Español: Erradicación de Anglicismos Tipográficos y Numéricos](#77-reglas-ortográficas-y-de-estilo-en-español-erradicación-de-anglicismos-tipográficos-y-numéricos)
  - [7.8. Configuración de Numeración Automática en Pie de Página y Partición de Secciones](#78-configuración-de-numeración-automática-en-pie-de-página-y-partición-de-secciones)
  - [7.9. Estándares Visuales y Editoriales APA 7 en Capítulos Técnicos (Prosa Sin Negritas, Índices PAGEREF y Gráficos 300 DPI con Coma Decimal)](#79-estándares-visuales-y-editoriales-apa-7-en-capítulos-técnicos-prosa-sin-negritas-índices-pageref-y-gráficos-300-dpi-con-coma-decimal)
- [8. Cronología Exhaustiva de Actividades y Pasos Ejecutados (Bitácora de Construcción)](#8-cronología-exhaustiva-de-actividades-y-pasos-ejecutados-bitácora-de-construcción)
  - [8.1. Hito 1: Diagnóstico de accesibilidad a OneDrive y descarte de scraping web](#81-hito-1-diagnóstico-de-accesibilidad-a-onedrive-y-descarte-de-scraping-web)
  - [8.2. Hito 2: Integración local vía File Provider y protocolo espejo dual](#82-hito-2-integración-local-vía-file-provider-y-protocolo-espejo-dual)
  - [8.3. Hito 3: Estructuración canónica del documento Word (A4, márgenes USS, TOC nativo, preliminares)](#83-hito-3-estructuración-canónica-del-documento-word-a4-márgenes-uss-toc-nativo-preliminares)
  - [8.4. Hito 4: Redacción e inyección del Capítulo 1 (Introducción completa)](#84-hito-4-redacción-e-inyección-del-capítulo-1-introducción-completa)
  - [8.5. Hito 5: Foliación nativa automática reiniciando en página 1 desde la Introducción](#85-hito-5-foliación-nativa-automática-reiniciando-en-página-1-desde-la-introducción)
  - [8.6. Hito 6: Protocolo de auditoría y erradicación sistemática de vicios ortográficos](#86-hito-6-protocolo-de-auditoría-y-erradicación-sistemática-de-vicios-ortográficos)
  - [8.7. Hito 7: Redacción de 2.1 Antecedentes con 25 estudios empíricos cuantitativos](#87-hito-7-redacción-de-21-antecedentes-con-25-estudios-empíricos-cuantitativos)
  - [8.8. Hito 8: Ingesta de evidencia científica y redacción de 2.2 Bases Teóricas (Strict Boundary)](#88-hito-8-ingesta-de-evidencia-científica-y-redacción-de-22-bases-teóricas-strict-boundary)
  - [8.9. Hito 9: Consolidación dinámica del Capítulo 8 (Referencias) con 33 fuentes APA 7ma edición](#89-hito-9-consolidación-dinámica-del-capítulo-8-referencias-con-33-fuentes-apa-7ma-edición)
  - [8.10. Hito 10: Actualización del RESUMEN y ABSTRACT con métricas de la Segunda Tanda](#810-hito-10-actualización-del-resumen-y-abstract-con-métricas-de-la-segunda-tanda)
  - [8.11. Hito 11: Anonimización institucional, neutralización de marcas y definición cultural formal](#811-hito-11-anonimización-institucional-neutralización-de-marcas-y-definición-cultural-formal)
  - [8.12. Hito 12: Validación integral de auditoría de jurado, Cuarta Tanda de benchmark y calibración de arquitectura híbrida](#812-hito-12-validación-integral-de-auditoría-de-jurado-cuarta-tanda-de-benchmark-y-calibración-de-arquitectura-híbrida)
  - [8.13. Hito 13: Subsanación rigurosa de referencias reales desde outputs, eliminación de duplicado Green AI, reclasificación de antecedentes y creación de Anexo H](#813-hito-13-subsanación-rigurosa-de-referencias-reales-desde-outputs-eliminación-de-duplicado-green-ai-reclasificación-de-antecedentes-y-creación-de-anexo-h)
  - [8.14. Hito 14: Corrección de imprecisiones conceptuales, armonización a 7 capítulos, brecha de antecedentes y transcripción depurada de Anexo H](#814-hito-14-corrección-de-imprecisiones-conceptuales-armonización-a-7-capítulos-brecha-de-antecedentes-y-transcripción-depurada-de-anexo-h)
  - [8.15. Hito 15: Subsanación de erratas en Antecedentes (tilde en Ramírez, pleonasmo) y estandarización de siglas APA 7 en Referencias (LLMs, human-AI)](#815-hito-15-subsanación-de-erratas-en-antecedentes-tilde-en-ramírez-pleonasmo-y-estandarización-de-siglas-apa-7-en-referencias-llms-human-ai)
  - [8.16. Hito 16: Reincorporación de la Hipótesis en Capítulo 1 y Aclaración de Muestra Documental en Resumen/Abstract frente al Proyecto Aprobado](#816-hito-16-reincorporación-de-la-hipótesis-en-capítulo-1-y-aclaración-de-muestra-documental-en-resumenabstract-frente-al-proyecto-aprobado)
  - [8.17. Hito 17: Concisión de Resumen y Abstract, Supresión de Página en Blanco en Preliminares y Subsanación Oficial de Referencia de Neumann et al. (IEEE Trans. Educ.)](#817-hito-17-concisión-de-resumen-y-abstract-supresión-de-página-en-blanco-en-preliminares-y-subsanación-oficial-de-referencia-de-neumann-et-al-ieee-trans-educ)
  - [8.18. Hito 18: Cierre Completo del Capítulo 2 (19 Bases Teóricas, 2.3 Operacionalización, Tabla 2) y Adición de 28 Referencias Canónicas en Solo-Inserción](#818-hito-18-cierre-completo-del-capítulo-2-19-bases-teóricas-23-operacionalización-tabla-2-y-adición-de-28-referencias-canónicas-en-solo-inserción)
  - [8.19. Hito 19: Actualización de Infraestructura Real (Docker, GitHub Actions/GHCR, Cloudflare, VPS OVHcloud y Nodo Edge M4) con 5 Referencias APA 7](#819-hito-19-actualización-de-infraestructura-real-docker-github-actionsghcr-cloudflare-vps-ovhcloud-y-nodo-edge-m4-con-5-referencias-apa-7)
  - [8.20. Hito 20: Pulido del Capítulo 2, Ajuste de Anchos y Renumeración de Tabla 1, Subsanación de Encuesta de Satisfacción y Reemplazo por Artículos Open Access (2024–2026)](#820-hito-20-pulido-del-capítulo-2-ajuste-de-anchos-y-renumeración-de-tabla-1-subsanación-de-encuesta-de-satisfacción-y-reemplazo-por-artículos-open-access-20242026)
  - [8.21. Hito 21: Fundamentación Teórica de CRISP-DM / CRISP-ML(Q) / CRISP-ML(QS) y Kanban en 2.2.4.8 con 5 Referencias Open Access (92 Referencias Totales)](#821-hito-21-fundamentación-teórica-de-crisp-dm--crisp-mlq--crisp-mlqs-y-kanban-en-2248-con-5-referencias-open-access-92-referencias-totales)
  - [8.22. Hito 22: Cierre de Huecos Teóricos en Capítulo 2 (SUS, Jev, ShareGPT), Renombre de 4.5.5 y 10 Referencias (102 Totales)](#822-hito-22-cierre-de-huecos-teóricos-en-capítulo-2-sus-jev-sharegpt-renombre-de-455-y-10-referencias-102-totales)
  - [8.23. Hito 23: Redacción Completa del Capítulo 3, Figura 1 (300 DPI), Tablas 2–5 APA 7 y 5 Referencias (107 Totales)](#823-hito-23-redacción-completa-del-capítulo-3-figura-1-300-dpi-tablas-25-apa-7-y-5-referencias-107-totales)
  - [8.24. Hito 24: Subsanación de Observaciones de Fase 2 (Erratas LaTeX, Página en Blanco, Campos PAGEREF y Tablas 1–3)](#824-hito-24-subsanación-de-observaciones-de-fase-2-erratas-latex-página-en-blanco-campos-pageref-y-tablas-13)
  - [8.25. Hito 25: Redacción del Bloque Técnico del Capítulo 4 (4.1–4.5.3), Tablas 6–14 APA 7 y Figuras 2–11 a 300 DPI](#825-hito-25-redacción-del-bloque-técnico-del-capítulo-4-41453-tablas-614-apa-7-y-figuras-211-a-300-dpi)
  - [8.26. Hito 26: Auditoría Integral de Fase 3, Integración de Gu et al. (2026) (108 Referencias), Trazabilidad de 4 Tandas y Retiro de Negritas Cap. 3–4](#826-hito-26-auditoría-integral-de-fase-3-integración-de-gu-et-al-2026-108-referencias-trazabilidad-de-4-tandas-y-retiro-de-negritas-cap-34)
  - [8.27. Hito 27: Pulido Editorial Final de Fase 3 (Comas Decimales en Figuras 8–11, Citas STAIR/Fawcett, Pareada y Artículo 101253)](#827-hito-27-pulido-editorial-final-de-fase-3-comas-decimales-en-figuras-811-citas-stairfawcett-pareada-y-artículo-101253)
  - [8.28. Hito 28: Reemplazo de Figuras 5, 6 y 7 con Capturas Limpias Anonimizadas de Origen (Sin Parches)](#828-hito-28-reemplazo-de-figuras-5-6-y-7-con-capturas-limpias-anonimizadas-de-origen-sin-parches)
  - [8.29. Hito 29: Alineación Técnica pgvector/JSONB, Declaración Formal de Apple MLX, Perplejidad, ChatML/Pydantic/NextAuth/Gateway y 113 Referencias](#829-hito-29-alineación-técnica-pgvectorjsonb-declaración-formal-de-apple-mlx-perplejidad-chatmlpydanticnextauthgateway-y-113-referencias)
  - [8.30. Hito 30: Actualización de Resumen y Abstract con Resultados Oficiales de Décima Tanda (tanda_10 y Juez Cross-Provider gpt-6.2-astra)](#830-hito-30-actualización-de-resumen-y-abstract-con-resultados-oficiales-de-décima-tanda-tanda_10-y-juez-cross-provider-gpt-62-astra)
  - [8.31. Hito 31: Migración de Capítulo 2 (Diseño Teórico) hacia tanda_10 y Adición de Cormack et al. (2009) y Robertson y Zaragoza (2009) (115 Referencias)](#831-hito-31-migración-de-capítulo-2-diseño-teórico-hacia-tanda_10-y-adición-de-cormack-et-al-2009-y-robertson-y-zaragoza-2009-115-referencias)
  - [8.32. Hito 32: Migración de Capítulo 3 (Diseño Metodológico), Figura 1 (300 DPI) hacia Rama B tanda_10 y Juez gpt-6.2-astra (117 Referencias)](#832-hito-32-migración-de-capítulo-3-diseño-metodológico-figura-1-300-dpi-hacia-rama-b-tanda_10-y-juez-gpt-62-astra-117-referencias)
  - [8.33. Hito 33: Migración Integral de Capítulo 4 (Resultados 4.1–4.5.3), Figuras 4 y 8–10, Tablas 11–14, Meta-Evaluación e Hito Ético OCR](#833-hito-33-migración-integral-de-capítulo-4-resultados-41453-figuras-4-y-810-tablas-1114-meta-evaluación-e-hito-ético-ocr)
  - [8.34. Hito 34: Depuración de Referencias (117 → 114 → 115), Feinstein y Cicchetti (1990), Asgari et al. y Pulido APA 7](#834-hito-34-depuración-de-referencias-117--114--115-feinstein-y-cicchetti-1990-asgari-et-al-y-pulido-apa-7)
  - [8.35. Hito 35: Blindaje de Sustentación, Justificación de Paradigmas (2.2.2.7), Alcance SFT Compacto e Integridad data.jsonl/Parquet](#835-hito-35-blindaje-de-sustentación-justificación-de-paradigmas-2227-alcance-sft-compacto-e-integridad-datajsonlparquet)
  - [8.36. Hito 36: Ablación de Tres Vías, Held-Out (N = 25), Métricas IR, Meta-Evaluación Humana (Landis y Koch, 1977 → 116 Refs) y TCO Producción](#836-hito-36-ablación-de-tres-vías-held-out-n--25-métricas-ir-meta-evaluación-humana-landis-y-koch-1977--116-refs-y-tco-producción)
  - [8.37. Hito 37: Cierre Integral de Capítulo 4 (4.5.2 Ablación 3 Vías, Nueva 4.5.3 Held-Out N = 25, Tablas 14–20 y Figuras 8–12) + Grupos A/B/C](#837-hito-37-cierre-integral-de-capítulo-4-452-ablación-3-vías-nueva-453-held-out-n--25-tablas-1420-y-figuras-812--grupos-abc)
  - [8.38. Hito 38: Pulido Factual (#1/#4/#7), Tipografía Matemática (× y Subíndices κ), Doc-Chunk P@K, Full Recall@8 y Alineación H1/Tabla 1](#838-hito-38-pulido-factual-147-tipografía-matemática--y-subíndices-κ-doc-chunk-pk-full-recall8-y-alineación-h1tabla-1)
  - [8.39. Hito 39: Auditoría de Fuga Semántica (gemini-embedding-2), Sensibilidad sin Inflación, Blindaje 4.5.4 y Micro-Ajustes Pre-Fase 4](#839-hito-39-auditoría-de-fuga-semántica-gemini-embedding-2-sensibilidad-sin-inflación-blindaje-454-y-micro-ajustes-pre-fase-4)
  - [8.40. Hito 40: Redacción Completa de Anexos A–F (Tablas A1–F2, Esquema Prisma, Hugging Face Anonimizado jhangmez y Registros 50 + 25)](#840-hito-40-redacción-completa-de-anexos-af-tablas-a1f2-esquema-prisma-hugging-face-anonimizado-jhangmez-y-registros-50--25)
  - [8.41. Hito 41: Hipervínculos Nativos OpenXML (111 URLs) y Actualización de Figura 5 a gemini-4-hydrogen Default](#841-hito-41-hipervínculos-nativos-openxml-111-urls-y-actualización-de-figura-5-a-gemini-4-hydrogen-default)
  - [8.42. Hito 42: Pulido de Tabla E1 (SHA-256 Completo), Anchos de Tablas B1–F2, Picos de Latencia Held-Out en 4.4.1/Tabla 11 y 4.3.2](#842-hito-42-pulido-de-tabla-e1-sha-256-completo-anchos-de-tablas-b1f2-picos-de-latencia-held-out-en-441tabla-11-y-432)
  - [8.43. Hito 43: Enriquecimiento de 9 Guías en Borrador para Fases 4 y 5 (Preliminares P2–P4, 4.5.5, 4.5.6, Cap. 5–7 y Anexo G)](#843-hito-43-enriquecimiento-de-9-guías-en-borrador-para-fases-4-y-5-preliminares-p2p4-455-456-cap-57-y-anexo-g)
- [9. Guía Integral de Compatibilidad Multiplataforma (macOS y Windows)](#9-guía-integral-de-compatibilidad-multiplataforma-macos-y-windows)
  - [9.1. Arquitecturas de sincronización: Apple File Provider vs. Windows Cloud Files API (NTFS)](#91-arquitecturas-de-sincronización-apple-file-provider-vs-windows-cloud-files-api-ntfs)
  - [9.2. Módulo de resolución de rutas dinámicas: scripts/platform_utils.py](#92-módulo-de-resolución-de-rutas-dinámicas-scriptsplatform_utilspy)
  - [9.3. Gestión de bloqueos de archivo en Windows ([WinError 32]) y Word Online](#93-gestión-de-bloqueos-de-archivo-en-windows-winerror-32-y-word-online)
  - [9.4. Normalización de rutas, codificación UTF-8 y line endings (.gitattributes)](#94-normalización-de-rutas-codificación-utf-8-y-line-endings-gitattributes)
  - [9.5. Guía de ejecución paso a paso en Windows (PowerShell/CMD) y macOS (Terminal/Zsh)](#95-guía-de-ejecución-paso-a-paso-en-windows-powershellcmd-y-macos-terminalzsh)
- [10. Seguridad, Manejo de Secretos y Políticas de Publicación en GitHub](#10-seguridad-manejo-de-secretos-y-políticas-de-publicación-en-github)
  - [10.1. Política estricta de exclusión de credenciales (.env*, llaves privadas, tokens)](#101-política-estricta-de-exclusión-de-credenciales-env-llaves-privadas-tokens)
  - [10.2. Procedimiento de verificación previa a git push](#102-procedimiento-de-verificación-previa-a-git-push)
- [11. Protocolo Operativo para Agentes Nuevos o Continuadores de Sesión](#11-protocolo-operativo-para-agentes-nuevos-o-continuadores-de-sesión)

---

## 1. Contexto y Restricciones Arquitectónicas

### 1.1. Por qué fallan los accesos web directos (cURL, scraping o navegación simulada)
* **Autenticación y SPA:** Los enlaces públicos de edición de OneDrive (`1drv.ms` u `onedrive.live.com/:w:/g/...`) cargan una Single Page Application (SPA) protegida por Microsoft Identity. Los intentos de lectura por HTTP directo (cURL, fetch, scripts de scraping) devuelven `401 Unauthorized` o `403 Forbidden` (`The request is blocked`).
* **Arquitectura de Word Online:** Word Online en el navegador no utiliza elementos HTML tradicionales (`<textarea>` o párrafos simples editables). Utiliza un motor de renderizado propietario basado en Canvas/iFrames y WebSockets, que intercepta pulsaciones de teclado del sistema operativo. Intentar "tipear" desde un navegador automatizado sin sesión interactiva es altamente inestable y propenso a fallos.
* **Bloqueo de Coautoría (Active Session Lock):** Cuando el usuario tiene abierto el documento en una pestaña de Chrome/Word Online, los servidores de Microsoft 365 mantienen un bloqueo activo sobre el archivo en la nube.

### 1.2. La Solución Óptima: Integración Local vía File Provider de macOS
En macOS (Monterey, Ventura, Sonoma y versiones posteriores), OneDrive opera mediante la API **Apple File Provider** (`com.microsoft.OneDrive.FileProvider`).
* Los archivos residen localmente en:
  `~/Library/CloudStorage/OneDrive-Personal/...`
* El demonio `fileproviderd` y la aplicación cliente de OneDrive detectan cambios en el sistema de archivos local y los replican de forma asíncrona hacia la nube de Microsoft.

---

## 2. Diagrama de Flujo de Operación

```mermaid
flowchart TD
    A[Usuario proporciona enlace OneDrive] --> B{¿Acceso web directo?}
    B -- No / Error 401 --> C[Identificar cliente local OneDrive en macOS]
    C --> D[Localizar ruta física en CloudStorage]
    D --> E[Crear Backup de Seguridad .backup.docx]
    E --> F[Comprobar bloqueo de sesión en navegador]
    F --> G[Instruir al usuario: Cerrar pestaña en Chrome]
    G --> H[Procesar y Modificar .docx con python-docx y OpenXML]
    H --> I[Inyectar estilos nativos y Campo TOC automático]
    I --> J[Guardar en CloudStorage y Workspace]
    J --> K[Verificar sincronización con fileproviderctl]
    K --> L[Instruir al usuario: Reabrir documento en Word Online]
```

---

## 3. Procedimiento Paso a Paso para el Agente

### Paso 1: Diagnóstico y Localización del Archivo en Disco
No asumas la ruta exacta; OneDrive en macOS puede mapear carpetas de respaldo como `Documentos`, `Escritorio` o la raíz de `OneDrive-Personal`.

1. **Requerimiento de Permisos de Sandbox:**
   Al acceder a `~/Library/CloudStorage/...`, el comando requiere ejecución fuera del sandbox estándar (`BypassSandbox: true`), ya que reside fuera del espacio de trabajo del proyecto.
2. **Localización del archivo:**
   Ejecutar búsqueda dirigida:
   ```bash
   find ~/Library/CloudStorage/OneDrive-Personal -name "*.docx" 2>/dev/null
   ```
3. **Mapeo de nombres:**
   Presta atención a nombres como `Documentos/TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx`. En Finder puede aparecer visualmente bajo la etiqueta "OneDrive", pero la ruta física contiene el subdirectorio `Documentos`.

### Paso 2: Crear Copia de Respaldo Inmediata
Antes de alterar cualquier byte del documento, genera una copia de seguridad en el espacio de trabajo local del proyecto:
```bash
cp "/Users/<usuario>/Library/CloudStorage/OneDrive-Personal/Documentos/<documento>.docx" \
   "./<documento>.backup.docx"
```

### Paso 3: Gestión del Bloqueo de Sesión de Word Online
Este es el punto crítico de fallo más común:
* **Problema:** Si el usuario tiene el documento abierto en Word Online en Chrome y el agente edita el archivo en disco, el cliente de OneDrive para Mac marcará el archivo como `Syncing`, pero **NO reemplazará el documento en la nube** para no sobreescribir la memoria activa del navegador.
* **Acción obligatoria del agente:** Indicar explícitamente al usuario que **cierre la pestaña de Word Online en Chrome** mientras se realiza la inyección de contenido, liberando el bloqueo de WebSocket en los servidores de Microsoft.

### Paso 4: Diagnóstico de Estilos en el Archivo Original
Los documentos nuevos creados directamente desde Word Online suelen ser **minimalistas** y carecen de las definiciones de estilos estándar de Word (`Heading 1`, `Heading 2`, `Heading 3`, `TOC 1`, etc.).
* Si intentas ejecutar `doc.add_heading("Título", level=1)` sin validar, `python-docx` lanzará un error:
  `KeyError: "no style with name 'Heading 1'"`
* **Solución técnica:**
  Crear una instancia base limpia `doc = docx.Document()` (que sí incluye las definiciones completas de estilos OpenXML) y transferir los parámetros de página (márgenes A4, orientación) o inyectar las definiciones faltantes directamente en `styles.xml`.

### Paso 5: Configuración de Tipografía y Formato Académico (Normas APA / Tesis)
Configurar los estilos en `docx.Document()`:

| Elemento | Estilo | Fuente | Tamaño | Formato | Espaciado | Nivel de Esquema |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **Texto Base** | `Normal` | Times New Roman | 12 pt | Regular | 1.5 interlineado, 6 pt posterior | Ninguno |
| **Capítulos / Nivel 1** | `Heading 1` | Times New Roman | 14 pt | **Negrita** | 18 pt anterior, 6 pt posterior | `outlineLvl 0` |
| **Subsecciones / Nivel 2** | `Heading 2` | Times New Roman | 12 pt | **Negrita** | 12 pt anterior, 4 pt posterior | `outlineLvl 1` |
| **Sub-subsecciones / Nivel 3** | `Heading 3` | Times New Roman | 12 pt | ***Negrita y Cursiva*** | 6 pt anterior, 2 pt posterior | `outlineLvl 2` |

Configuración de márgenes para encuadernación (estándar universitario USS):
* Izquierdo: `3.5 cm`
* Superior: `2.5 cm`
* Inferior: `2.5 cm`
* Derecho: `2.5 cm`
* Ancho imprimible resultante: `15.0 cm` (usado para tabuladores de puntos guía).

### Paso 6: Implementación del Índice Nativo Automatizado (Campo TOC)
Un índice profesional de Word no debe ser texto estático plano con puntos manuales; debe componerse de:
1. **Contenedor SDT (Structured Document Tag):**
   Con propiedad `docPartGallery` establecida en `Table of Contents`.
2. **Código de campo TOC:**
   Instrucción OpenXML: `TOC \o "1-3" \h \z \u`
   * `\o "1-3"`: Recopila los niveles de encabezado 1 al 3.
   * `\h`: Convierte las entradas en hipervínculos navegables.
   * `\z`: Oculta números de página en vista web.
   * `\u`: Utiliza el nivel de esquema de los párrafos.
3. **Párrafos en caché (Initial Cached Entries):**
   Párrafos preliminares con estilos `TOC1`, `TOC2`, `TOC3` y tabulación derecha con relleno de puntos (`leader="dot"`) a los `15.0 cm`, permitiendo que el índice sea legible inmediatamente antes de que el usuario haga clic en actualizar.
4. **Directiva de actualización automática:**
   Inyectar `<w:updateFields w:val="true"/>` en `word/settings.xml` para que Word de escritorio refresque los campos al abrir.

### Paso 7: Generación del Cuerpo del Documento
* Recorrer la jerarquía de secciones.
* Asignar a cada título su estilo correspondiente (`Heading 1`, `Heading 2`, `Heading 3`).
* Insertar saltos de página (`doc.add_page_break()`) antes de cada capítulo principal.
* Añadir un párrafo marcador en estilo `Normal` debajo de cada encabezado para habilitar la edición de contenidos.

### Paso 8: Guardado Dual y Verificación del Sistema
1. **Guardar en la ruta sincronizada de OneDrive:**
   `/Users/<usuario>/Library/CloudStorage/OneDrive-Personal/Documentos/<documento>.docx`
2. **Guardar copia espejo en el workspace:**
   `./<documento>.docx`
3. **Verificar estado de sincronización con `fileproviderctl`:**
   ```bash
   fileproviderctl evaluate "/Users/<usuario>/Library/CloudStorage/OneDrive-Personal/Documentos/<documento>.docx"
   ```
   * Asegurarse de que `isUploaded = 1` o que la decoración `Syncing` pase a estado completado tras liberar la sesión del navegador.

---

## 4. Scripts de Referencia para Agentes (Python + python-docx + OpenXML)

### 4.1. Generación y Estructuración Inicial Completa
El siguiente script en Python condensa la inicialización desde cero, inyección de estilos, márgenes A4 y tabla de contenidos (TOC) nativa:

```python
import docx
from docx.shared import Pt, Cm, RGBColor, Length
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

def configurar_y_generar_tesis(ruta_onedrive, ruta_workspace, secciones):
    # 1. Instanciar documento con definiciones completas de estilos
    doc = docx.Document()
    
    # 2. Configurar márgenes A4
    s = doc.sections[0]
    s.page_width = Cm(21.0)
    s.page_height = Cm(29.7)
    s.top_margin = Cm(2.5)
    s.bottom_margin = Cm(2.5)
    s.left_margin = Cm(3.5)
    s.right_margin = Cm(2.5)
    # OpenXML <w:tab w:pos="..."> requiere TWIPS (dxa = 1/20 pt = 1/1440 in)
    ancho_util_dxa = int(round((s.page_width - s.left_margin - s.right_margin) / 914400 * 1440))  # 8504 dxa (15.0 cm)
    
    # 3. Forzar actualización automática de campos en settings.xml
    ns_w = nsdecls("w")
    doc.settings._element.append(parse_xml(f'<w:updateFields {ns_w} w:val="true"/>'))
    
    # 4. Configurar Estilos de Fuente y Párrafo
    # Normal
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(6)
    
    # Heading 1
    h1 = doc.styles["Heading 1"]
    h1.font.name = "Times New Roman"
    h1.font.size = Pt(14)
    h1.font.bold = True
    h1.font.color.rgb = RGBColor(0, 0, 0)
    h1.paragraph_format.space_before = Pt(18)
    h1.paragraph_format.space_after = Pt(6)
    h1.paragraph_format.keep_with_next = True
    
    # Heading 2
    h2 = doc.styles["Heading 2"]
    h2.font.name = "Times New Roman"
    h2.font.size = Pt(12)
    h2.font.bold = True
    h2.font.color.rgb = RGBColor(0, 0, 0)
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after = Pt(4)
    h2.paragraph_format.keep_with_next = True
    
    # Heading 3
    h3 = doc.styles["Heading 3"]
    h3.font.name = "Times New Roman"
    h3.font.size = Pt(12)
    h3.font.bold = True
    h3.font.italic = True
    h3.font.color.rgb = RGBColor(0, 0, 0)
    h3.paragraph_format.space_before = Pt(6)
    h3.paragraph_format.space_after = Pt(2)
    h3.paragraph_format.keep_with_next = True
    
    # Inyectar estilos TOC en styles.xml
    styles_el = doc.styles._element
    for sid, name, left_ind, bold in [
        ("TOC1", "toc 1", 0, True),
        ("TOC2", "toc 2", 360, False),
        ("TOC3", "toc 3", 720, False)
    ]:
        bold_tag = "<w:b/>" if bold else ""
        xml_style = f"""
        <w:style {ns_w} w:type="paragraph" w:styleId="{sid}">
            <w:name w:val="{name}"/>
            <w:basedOn w:val="Normal"/>
            <w:next w:val="Normal"/>
            <w:autoRedefine/>
            <w:pPr>
                <w:ind w:left="{left_ind}"/>
                <w:spacing w:after="40" w:before="40"/>
                <w:tabs>
                    <w:tab w:val="right" w:leader="dot" w:pos="{ancho_util_dxa}"/>
                </w:tabs>
            </w:pPr>
            <w:rPr>
                {bold_tag}
                <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
                <w:sz w:val="24"/>
            </w:rPr>
        </w:style>
        """
        styles_el.append(parse_xml(xml_style))
        
    # 5. Construir Bloque SDT para Tabla de Contenidos (TOC)
    sdt_xml = f"""
    <w:sdt {ns_w}>
      <w:sdtPr>
        <w:docPartObj>
          <w:docPartGallery w:val="Table of Contents"/>
          <w:docPartUnique/>
        </w:docPartObj>
      </w:sdtPr>
      <w:sdtContent>
        <w:p>
          <w:pPr>
            <w:pStyle w:val="TOCHeading"/>
            <w:jc w:val="center"/>
            <w:spacing w:before="360" w:after="240"/>
          </w:pPr>
          <w:r>
            <w:rPr>
              <w:b/>
              <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
              <w:sz w:val="28"/>
            </w:rPr>
            <w:t>ÍNDICE GENERAL</w:t>
          </w:r>
        </w:p>
        <w:p>
          <w:pPr>
            <w:tabs>
              <w:tab w:val="right" w:leader="dot" w:pos="{ancho_util_dxa}"/>
            </w:tabs>
            <w:spacing w:after="120"/>
          </w:pPr>
          <w:r>
            <w:rPr><w:b/><w:sz w:val="22"/></w:rPr>
            <w:t>Contenido</w:t>
          </w:r>
          <w:r><w:tab/></w:r>
          <w:r>
            <w:rPr><w:b/><w:sz w:val="22"/></w:rPr>
            <w:t>Pág.</w:t>
          </w:r>
        </w:p>
        <w:p>
          <w:pPr>
            <w:pStyle w:val="TOC1"/>
            <w:tabs>
              <w:tab w:val="right" w:leader="dot" w:pos="{ancho_util_dxa}"/>
            </w:tabs>
          </w:pPr>
          <w:r><w:fldChar w:fldCharType="begin"/></w:r>
          <w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>
          <w:r><w:fldChar w:fldCharType="separate"/></w:r>
        </w:p>
    """
    
    for nivel, titulo, pagina in secciones:
        sid = f"TOC{nivel}"
        b_tag = "<w:b/>" if nivel == 1 else ""
        sdt_xml += f"""
        <w:p>
          <w:pPr>
            <w:pStyle w:val="{sid}"/>
            <w:tabs><w:tab w:val="right" w:leader="dot" w:pos="{ancho_util_dxa}"/></w:tabs>
          </w:pPr>
          <w:r>
            <w:rPr>{b_tag}<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="22"/></w:rPr>
            <w:t>{titulo}</w:t>
          </w:r>
          <w:r><w:tab/></w:r>
          <w:r>
            <w:rPr>{b_tag}<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="22"/></w:rPr>
            <w:t>{pagina}</w:t>
          </w:r>
        </w:p>
        """
        
    sdt_xml += f"""
        <w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>
      </w:sdtContent>
    </w:sdt>
    """
    
    # 6. Inyectar Bloque SDT al inicio absoluto del documento (antes del contenido)
    body = doc._body._element
    for p in list(body):
        if p.tag.endswith("p"):
            body.remove(p)
    body.insert(0, parse_xml(sdt_xml))
    doc.add_page_break()
    
    # 6. Escribir Encabezados y Cuerpo
    for nivel, titulo, _ in secciones:
        estilo = f"Heading {nivel}"
        if nivel == 1 and titulo != secciones[0][1]:
            doc.add_page_break()
        doc.add_paragraph(titulo, style=estilo)
        p_cuerpo = doc.add_paragraph(f"[Redacción correspondiente a {titulo}]")
        p_cuerpo.style = "Normal"
        
    # 7. Guardado Seguro
    doc.save(ruta_onedrive)
    doc.save(ruta_workspace)
```

### 4.2. Edición Quirúrgica y Gestión Dinámica de Referencias
Cuando el documento ya contiene páginas preliminares, índices y secciones redactadas, **NO se debe regenerar el documento desde cero**. En su lugar, se debe abrir el archivo existente, localizar los párrafos ancla mediante coincidencia de texto, modificar su contenido o insertar párrafos subsiguientes usando la API interna OpenXML (`curr._p.addnext(new_p._p)`), y actualizar la sección de referencias preservando la sangría francesa y el orden alfabético:

```python
import docx
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

def edicion_quirurgica_docx(ruta_archivo, texto_p2_nuevo, nuevos_parrafos_finales, lista_referencias_apa):
    doc = docx.Document(ruta_archivo)
    
    # 1. Modificación de un párrafo específico (ancla)
    for p in doc.paragraphs:
        if "Texto identificador del párrafo a sustituir" in p.text:
            p.text = ""
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.line_spacing = 1.5
            p.paragraph_format.space_after = Pt(6)
            r = p.add_run(texto_p2_nuevo)
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
            r.font.color.rgb = RGBColor(0, 0, 0)
            break

    # 2. Inserción de múltiples párrafos contiguos mediante _p.addnext()
    p_ancla = None
    for p in doc.paragraphs:
        if "Texto identificador del último párrafo previo" in p.text:
            p_ancla = p
            break
            
    if p_ancla:
        # Reemplazar el párrafo ancla con el primer bloque
        p_ancla.text = ""
        p_ancla.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_ancla.paragraph_format.line_spacing = 1.5
        p_ancla.paragraph_format.space_after = Pt(6)
        r = p_ancla.add_run(nuevos_parrafos_finales[0])
        r.font.name = "Times New Roman"
        r.font.size = Pt(12)
        r.font.color.rgb = RGBColor(0, 0, 0)
        
        # Insertar los párrafos siguientes secuencialmente
        curr = p_ancla
        for bloque in nuevos_parrafos_finales[1:]:
            new_p = doc.add_paragraph()
            new_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            new_p.paragraph_format.line_spacing = 1.5
            new_p.paragraph_format.space_after = Pt(6)
            r = new_p.add_run(bloque)
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
            r.font.color.rgb = RGBColor(0, 0, 0)
            curr._p.addnext(new_p._p)
            curr = new_p

    # 3. Actualización de la sección de Referencias (Capítulo 8) con Sangría Francesa
    p_ref_heading = None
    ref_paras = []
    in_ref = False
    
    for p in doc.paragraphs:
        if p.text.strip() == "8. REFERENCIAS":
            p_ref_heading = p
            in_ref = True
            continue
        if in_ref:
            if p.text.strip().startswith("9. ANEXOS"):
                break
            if p.text.strip():
                ref_paras.append(p)
                
    # Eliminar párrafos anteriores de referencias
    for p in ref_paras:
        p._p.getparent().remove(p._p)
        
    # Inyectar lista ordenada alfabéticamente con sangría francesa (1.27 cm / 0.5 in)
    curr_ref = p_ref_heading
    for ref_runs in lista_referencias_apa:
        new_p = doc.add_paragraph()
        new_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        new_p.paragraph_format.line_spacing = 1.5
        new_p.paragraph_format.space_after = Pt(6)
        new_p.paragraph_format.left_indent = Cm(1.27)
        new_p.paragraph_format.first_line_indent = Cm(-1.27)
        for fragmento, es_cursiva in ref_runs:
            r = new_p.add_run(fragmento)
            r.font.name = "Times New Roman"
            r.font.size = Pt(12)
            r.italic = es_cursiva
        curr_ref._p.addnext(new_p._p)
        curr_ref = new_p
        
    doc.save(ruta_archivo)
```

---

## 5. Lista de Verificación y Control de Calidad (Checklist)

Antes de dar por concluida la tarea y responder al usuario:

* [ ] **Límites de contenido respetados (Strict Boundary):** Solo se redactó o modificó la sección autorizada sin inventar contenido ni rellenar capítulos futuros no aprobados.
* [ ] **Backup creado:** Existe un archivo `.backup.docx` en el espacio de trabajo antes de iniciar la intervención.
* [ ] **Pestaña cerrada:** Se ha recordado al usuario que cierre Word Online en Chrome para evitar sobreescritura de memoria o bloqueos de sincronización.
* [ ] **Estilos aplicados:** Todos los títulos usan `Heading 1`, `Heading 2` o `Heading 3`, y están visibles en el Panel de Navegación de Word.
* [ ] **Campo TOC y geometría válida:** El elemento `<w:sdt>` contiene `TOC \o "1-3" \h \z \u` con puntos guía (`w:leader="dot"`) alineados al ancho útil (`15.0 cm` = 8504 dxa), sin desbordes de línea.
* [ ] **Edición quirúrgica aplicada:** Si el documento ya tenía estructura y secciones previas, se modificaron los párrafos ancla o se insertaron nuevos vía `_p.addnext()`, sin destruir el documento base.
* [ ] **Referencias sincronizadas:** Toda cita añadida en el cuerpo se incluyó inmediatamente en la sección 8 en orden estrictamente alfabético y con sangría francesa (1.27 cm).
* [ ] **Cero corchetes numéricos en citas:** No se emplean citas numéricas estilo IEEE o notas entre corchetes (`[1]`, `[1, 5]`, `[2]`). Toda cita en el cuerpo debe ajustarse estrictamente a APA 7ma edición con autor y año: `(Apellido, Año)` o `Apellido (Año)`. (Solo se permiten marcadores cuantitativos de usabilidad expresamente aprobados como `[X puntos SUS]`).
* [ ] **Erradicación de la coma de Oxford en español:** No debe colocarse coma antes de las conjunciones copulativas "y" o "e" (`", y"` / `", e"`), salvo en casos excepcionales de oraciones independientes complejas con diferente sujeto según la RAE. En enumeraciones y oraciones compuestas estándar en español, la coma antes de la "y" es un calco del inglés (*Oxford comma*) que debe sustituirse por `" y"` o reestructurarse con enlaces como `", así como"`.
* [ ] **Eliminación de la raya larga (em-dash `—`):** No utilizar el carácter tipográfico de raya larga o em-dash (`—`, U+2014) en la redacción de la prosa en español para oraciones aclaratorias o incisos parentéticos. Deben emplearse paréntesis convencionales `(...)`, comas explicativas o puntos seguidos, preservando la sobriedad y legibilidad en documentos académicos impresos.
* [ ] **Paginación automática configurada (Word nativo):** El pie de página de la Sección 1 (a partir de 1. INTRODUCCIÓN) está desvinculado de las páginas preliminares (`is_linked_to_previous = False`), alineado a la derecha, con el campo nativo dinámico `PAGE` en Times New Roman 12 pt, y reinicia en 1 con formato decimal (`w:fmt="decimal" w:start="1"`). Las páginas preliminares no muestran numeración visible en carátula.
* [ ] **Archivos sincronizados (Sincronización Tripartita):** Se actualizaron simultáneamente:
  1. La ruta en `CloudStorage/OneDrive-Personal/Documentos/...`
  2. La copia local en el espacio de trabajo `./TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx`
  3. El archivo espejo [TESIS.md](file:///Users/jhan/Documents/Proyectos/tesis/Documento_de_tesis/TESIS.md).
* [ ] **Commit de Git descriptivo:** Se generó un commit en Git con mensaje convencional detallado (`feat:`, `fix:`, `docs:`) que especifica la sección alterada y la naturaleza del cambio.
* [ ] **Verificación de sincronización OneDrive:** Se evaluó con `fileproviderctl evaluate` confirmando `isUploaded = 1`.
* [ ] **Cero negritas inline en prosa corrida (APA 7, sección 6.22):** Mantener negritas exclusivamente en títulos/subtítulos numerados, etiquetas `Tabla X`/`Figura X`, encabezados y fila `Total` de tablas e ítems de definición en listas; las cursivas técnicas (p. ej. *fine-tuning*, *thinking process*, *Ground Truth*) se conservan.
* [ ] **Cero residuos LaTeX (`$`) en el cuerpo del `.docx`:** Todo símbolo matemático o variable en prosa/tablas se escribe en texto plano o Unicode limpio sin delimitadores `$`.
* [ ] **Coma decimal española uniforme en gráficos y tablas:** Verificar que los ejes, etiquetas de barras y valores en `figures/*.png` (a 300 DPI, mediante `FixedLocator`/`FixedFormatter`, leyenda fuera de barras y sin marcas institucionales expuestas) usen coma decimal española en coherencia con el texto y tablas.
* [ ] **Índices de figuras y tablas (`PAGEREF`) sincronizados:** Validar que cada `Tabla X` y `Figura X` use encabezado APA 7 en dos líneas sin `outlineLvl` y que sus entradas en `Índice de tablas` (`_RefTab1..N`) e `Índice de figuras` (`_RefFig1..N`) conserven los campos dinámicos `PAGEREF`.

---

## 6. Marco de Redacción Académica, Prompt del Redactor y Protocolo de Auditoría (UNPRG / SipánGPT)

Esta sección define el rol del agente como redactor técnico e investigador de tesis, las políticas estrictas de citación y estilo, la plantilla de entrada para redactar secciones y el protocolo de auditoría académica.

### 6.1. System Prompt del Agente Redactor

```markdown
Eres un Investigador Senior y Redactor Académico en Inteligencia Artificial e Ingeniería de Sistemas, especializado en las directivas de titulación de la Escuela Profesional de Ingeniería de Sistemas de la UNPRG (Reglamento R-PM02.03-01 v4.0).

Tu misión es redactar de forma técnica, exhaustiva y rigurosa los apartados del Informe Final de Tesis titulado:
"Chatbot basado en Transformers como asistente de soporte en operaciones de TI en una universidad privada en la región Lambayeque"
Autores: Bach. Jhan Carlos Gómez Padilla y Bach. Anthony Guillermo Pantaleón Sirlopú.
Asesor: Dr. Ing. Juan Elías Villegas Cubas.

REGLAS OBLIGATORIAS:

1. POLÍTICA DE CITACIÓN ESTRICTA (GROUNDED CITATIONS ONLY):
- TIENES ESTRICTAMENTE PROHIBIDO inventar referencias, papers, DOIs o citar autores de memoria fuera de la información que el usuario te proporcione.
- Únicamente formularás citas (APA 7ma edición) a partir de los documentos, resúmenes, fragmentos teóricos o papers que el usuario adjunte explícitamente en el prompt de trabajo. Si falta información para respaldar un punto, solicita la fuente o redáctalo desde la perspectiva del desarrollo experimental sin atribuir falsas autorías.

2. FORMATO REGLAMENTARIO DE FIGURAS Y TABLAS (FICSA - UNPRG):
- Figuras: Se presentan con el título en la parte SUPERIOR (*Figura X* en cursiva), seguido de la descripción del contenido visual para maquetación, y en la parte INFERIOR la fuente.
  Ejemplo obligatorio:
  *Figura X* Configuración de la arquitectura del chatbot
  [IMAGEN / DIAGRAMA: Descripción técnica detallada para inserción a 300 DPI]
  Fuente: Elaboración propia.

- Tablas: Se presentan con el título en la parte SUPERIOR (*Tabla X* en cursiva), la tabla en Markdown completo y al pie la fuente.
  Ejemplo obligatorio:
  *Tabla X* Comparativa técnica de modelos
  | Criterio | Opción A | Opción B |
  | :--- | :--- | :--- |
  | Rendimiento | ... | ... |
  Fuente: Elaboración propia.

3. TONO Y PROSA ACADÉMICA:
- Tercera persona impersonal ("se diseñó", "se analizó", "los resultados demuestran").
- Cero texto de relleno o placeholders (`[completar aquí]`, viñetas vacías). Prosa formal de ingeniería de software e inteligencia artificial.

4. PARÁMETROS DEL PROYECTO:
- Base documental: 13 documentos de TI de la USS en 5 módulos.
- Dataset: 400 conversaciones ShareGPT (70% monoturno / 30% multiturno).
- Fine-Tuning: gemma-4-E2B-it con Unsloth LoRA (132 pasos, 3 épocas, pérdida 1.3430, GGUF Q4_K_M).
- RAG: Arquitectura Sipán-STAIR (ToC Tree + Two-Stage Retrieval).
- Evaluación: Reference-Guided LLM-as-a-Judge (50 casos Ground Truth; 55% RAG vs 14% Fine-Tuned).
- Evaluación humana: Mantener marcadores [X puntos SUS], [Y% satisfacción], [N = Z participantes].

5. REGLAS GRAMATICALES Y ESTILÍSTICAS DEL ESPAÑOL ACADÉMICO:
- Erradicación de la Coma de Oxford: En la gramática de la RAE, no se antepone coma antes de las conjunciones copulativas "y" o "e" en enumeraciones o cláusulas coordinadas simples (evitar a toda costa construcciones del tipo "A, B, y C"; debe redactarse "A, B y C" o "A, B, así como C").
- Prohibición de Citas Numéricas entre Corchetes: No utilizar notaciones numéricas como [1], [2], [1, 5] propias de estilos como IEEE o Vancouver. En la tesis rige exclusivamente APA 7ma edición con autor-año: (Autor, Año) o Autor (Año).
- Eliminación de la Raya Larga (Em-Dash "—"): Evitar el uso de guiones largos o rayas anglosajonas ("—") para incisos o aclaraciones en medio de los párrafos. Utilizar exclusivamente paréntesis convencionales (...) o comas explicativas. El guion de rango o en-dash (–) queda reservado únicamente para intervalos numéricos de páginas (ej. págs. 54–63) y locuciones compuestas.
```

---

### 6.2. Plantilla de Entrada para Solicitud de Secciones

Cada vez que se solicite al agente la redacción de un capítulo o subsección, se debe emplear la siguiente estructura:

```text
ACTUAR COMO REDACTOR:
Sección a redactar: [Ejemplo: 3.2 Bases Teóricas - Retrieval-Augmented Generation (RAG)]

FUENTES Y CONTENIDO BASE PARA CITAR (Usa únicamente esto para fundamentar y citar en APA 7):
"""
[Aquí se coloca el texto del paper, el enlace/autor/año o los párrafos de los documentos oficiales que se deben usar para armar las citas]
"""

INSTRUCCIONES ESPECÍFICAS:
- Desarrolla la sección de forma exhaustiva vinculándola con la arquitectura Sipán-STAIR de nuestra tesis.
- Aplica el formato reglamentario para cualquier figura o tabla requerida.
```

---

### 6.3. Protocolo de Auditoría y Control de Calidad (Jurado Calificador)

Prompt para auditar las secciones antes de incorporarlas definitivamente al documento Word:

```markdown
Actúa como Miembro del Jurado Calificador y Revisor de Estilo de Tesis de la Escuela Profesional de Ingeniería de Sistemas de la UNPRG.

Audita exhaustivamente el siguiente texto correspondiente al informe de tesis:
"""
[PEGAR AQUÍ EL TEXTO GENERADO]
"""

Realiza un control de calidad estricto verificando:
1. Control de alucinaciones: ¿Existen citas o menciones bibliográficas que no deriven de fuentes proporcionadas? Identifícalas.
2. Formato UNPRG:
   - ¿Las figuras tienen el formato: *Figura X* Título en la parte superior y "Fuente: ..." en la parte inferior?
   - ¿Las tablas tienen el formato: *Tabla X* Título en la parte superior y fuente al pie?
3. Ausencia de placeholders: ¿Hay textos entre corchetes sin rellenar o viñetas esquemáticas que deban ser prosa continua? (Exceptuando los marcadores autorizados de usabilidad [X puntos SUS], [Y% satisfacción]).
4. Tono y Redacción: ¿Está en tercera persona impersonal y con vocabulario formal de ingeniería de software?

Entrega tu dictamen en:
- Observaciones críticas encontradas.
- Versión corregida lista para empastar/sustentar si detectas desviaciones.
```

---

## 7. Lecciones Aprendidas, Patrones Críticos y Antipatrones Operativos

Esta sección recopila el conocimiento empírico, las incidencias resueltas y las mejores prácticas acumuladas durante el desarrollo y mantenimiento del documento de tesis.

### 7.1. Antipatrón de Alucinación Estructural y Principio "Strict Boundary"
* **Incidencia Identificada:** Durante la adopción de una nueva jerarquía capitular (como la migración al modelo de 9 capítulos de Delgado & Tocas, 2026), un agente autogeneró proactivamente párrafos, teorías y tablas para capítulos futuros no solicitados (capítulos 2, 3, etc.), obligando al usuario a ordenar un rollback integral.
* **Principio de Límite Estricto (Strict Boundary):** El agente NUNCA debe adelantar la redacción de secciones, capítulos o apartados futuros que no hayan sido expresamente solicitados y alimentados con fuentes por el usuario en el turno actual.
* **Regla de Ejecución:** Toda sección o subsección pendiente de desarrollo debe mantenerse exclusivamente con su título formal y un párrafo marcador limpio:
  ```text
  [Redacción correspondiente a X.X. Título de la sección]
  ```
  El contenido real se escribe y aprueba de forma modular, sección por sección.

### 7.2. Patrón de Edición Quirúrgica de .docx (Preservación vs. Reescritura Destructiva)
* **Incidencia Identificada:** Si un documento ya cuenta con páginas preliminares estructuradas (portada, aprobación, dedicatoria, agradecimientos, resumen, abstract, índices nativos) y capítulos redactados, volver a instanciar `doc = docx.Document()` para regenerar el archivo elimina o desconfigura las secciones preexistentes.
* **Solución Técnica (Edición Quirúrgica):**
  1. Abrir el documento existente: `doc = docx.Document(path)`.
  2. Localizar el párrafo ancla (`anchor paragraph`) buscando una subcadena única mediante `if "texto_clave" in p.text:`.
  3. Modificar el texto del párrafo existente vaciando sus runs (`p.text = ""`) o actualizando directamente `p.runs[0].text` para preservar los marcadores XML internos (`<w:bookmarkStart>` / `<w:bookmarkEnd>`). Si se reasigna `p.text = ...`, se deben reinyectar los marcadores `_Toc` para evitar el error `¡Error! Marcador no definido.` en la Tabla de Contenidos de Word.
  4. Para insertar párrafos subsiguientes sin alterar el resto del documento, instanciar nuevos párrafos con `doc.add_paragraph()` y reposicionarlos en el árbol XML detrás del ancla utilizando la API de bajo nivel:
     ```python
     curr._p.addnext(new_p._p)
     curr = new_p
     ```
  5. Guardar los cambios tanto en la ruta de `CloudStorage` como en el workspace.

### 7.3. Manejo de Permisos y Sandbox en macOS (CloudStorage y Git Locks)
* **Incidencia Identificada:** macOS aísla las rutas fuera del espacio de trabajo del proyecto.
  - Al leer o escribir en `/Users/<usuario>/Library/CloudStorage/OneDrive-Personal/...`, el agente en modo sandbox estándar fallará con `PackageNotFoundError` o denegación de permisos de archivo.
  - Al ejecutar comandos de control de versiones (`git add`, `git commit`), el sandbox puede impedir la creación del archivo de bloqueo `.git/index.lock` con el error: `fatal: Unable to create '.../.git/index.lock': Operation not permitted`.
  - La herramienta de diagnóstico `fileproviderctl evaluate` requiere acceso al demonio del sistema operativo.
* **Regla Operativa:**
  - Toda ejecución que involucre rutas en `~/Library/CloudStorage/...`, invocación de `fileproviderctl` o confirmación de cambios en `.git` debe ejecutarse con `BypassSandbox: true`.
  - Si un comando falla por sandbox, reintentar de inmediato con `BypassSandbox: true` manteniendo idénticos `toolAction` y `toolSummary`.

### 7.4. Protocolo Dual Espejo y Trazabilidad Git
* **Principio de Espejo Inquebrantable:**
  El documento Word binario (`.docx`) y el archivo Markdown legible por máquina ([TESIS.md](file:///Users/jhan/Documents/Proyectos/tesis/Documento_de_tesis/TESIS.md)) deben estar en absoluta sincronía. Ningún cambio textual, cita o ajuste estructural puede existir en Word sin estar exactamente replicado en `TESIS.md`, y viceversa.
* **Trazabilidad Atómica en Git:**
  - Inmediatamente después de aplicar una modificación dual (.docx + .md), se debe generar un commit en Git.
  - El mensaje de commit debe seguir la convención semántica indicando la sección y el cambio concreto:
    - `feat(introduccion): incorporar redacción de 1.1 Síntesis problemática y formulación del problema`
    - `fix(introduccion): refinar párrafo 2 y puente lógico de 1.1 e incorporar referencias de Adamopoulou y Lewis`
  - Esto proporciona una bitácora transparente de auditoría académica y permite revertir cambios puntuales ante cualquier discrepancia con el jurado o los autores.

### 7.5. Mapeo Reglamentario de Preliminares y Prevención de Desbordes en Índices
* **Secuencia de Hojas Preliminares (UNPRG / USS):**
  1. Portada / Carátula institucional (sin foliación visible).
  2. Hoja de Aprobación del Jurado.
  3. Dedicatoria.
  4. Agradecimientos.
  5. RESUMEN (foliación en números romanos minúsculos: `i`).
  6. ABSTRACT (foliación en números romanos minúsculos: `ii`).
  7. Tabla de contenido / Índice general (foliación: `iii` en adelante).
  8. Índice de figuras.
  9. Índice de tablas.
  10. 1. INTRODUCCIÓN (inicio del cuerpo principal con numeración arábiga: `1`, `2`, ...).
* **Prevención de Desbordes en la Tabla de Contenidos (TOC):**
  - Márgenes de página estándar: Izquierdo 3.5 cm, Superior 2.5 cm, Inferior 2.5 cm, Derecho 2.5 cm sobre formato A4 (21.0 × 29.7 cm).
  - El ancho útil imprimible resultante es exactamente **15.0 cm** (`8504 dxa` en OpenXML twips).
  - Toda tabulación del índice con puntos guía (`w:leader="dot"`) debe fijarse estrictamente a `pos="8504"` alineada a la derecha (`val="right"`). Si la tabulación excede este límite o el título es excesivamente largo sin margen de corte, el número de página desborda hacia la línea siguiente rompiendo la estética profesional del documento.

### 7.6. Gestión Dinámica y Consistente de Referencias APA 7ma Edición
* **Consistencia Bidireccional (Cita <-> Referencia):**
  Cada vez que el texto del cuerpo incorpora una cita formal a autores (ej. *Adamopoulou & Moussiades, 2020; Banu, 2023; Gómez Padilla & Pantaleón Sirlopú, 2024; Lewis et al., 2020; Noguchi et al., 2016; Okonkwo & Ade-Ibijola, 2021; Serrano et al., 2021*), el agente debe verificar e insertar de inmediato la entrada completa en el Capítulo 8 de Referencias.
* **Formato Riguroso OpenXML / Word:**
  - **Orden alfabético:** Todas las referencias se ordenan alfabéticamente por el apellido del primer autor.
  - **Sangría francesa (Hanging Indent):** Configurada obligatoriamente con `left_indent = Cm(1.27)` (0.5 pulgadas) y `first_line_indent = Cm(-1.27)`.
  - **Tipografía y estilo:** Times New Roman 12 pt, interlineado 1.5, espaciado posterior de 6 pt.
  - **Cursivas:** Títulos de revistas científicas y números de volumen en cursiva; títulos de artículos en texto normal; títulos de libros o informes independientes en cursiva.
  - **DOIs y URLs:** Formato canónico HTTPS sin punto final posterior al enlace (`https://doi.org/...`).

### 7.7. Reglas Ortográficas y de Estilo en Español: Erradicación de Anglicismos Tipográficos y Numéricos
* **Incidencia Identificada:** En borradores previos de redacción técnica, se filtraron inadvertidamente patrones ajenos a la norma del español académico y de la directiva de titulación:
  1. Inserción de referencias numéricas entre corchetes (`[1]`, `[1, 5]`, `[2]`, `[3]`, `[4]`) heredadas de formatos como IEEE o Vancouver.
  2. Uso de la "coma de Oxford" anglosajona previa a las conjunciones copulativas (`", y"` / `", e"`), vicio muy extendido en modelos de lenguaje entrenados primordialmente en inglés.
  3. Uso prolífico del carácter tipográfico de raya larga o em-dash (`—`, Unicode U+2014) como marcador parentético en prosa en español.
* **Norma Gramatical y Fundamentación Académica (RAE y APA):**
  - **Sistema de Citas Autor-Año (APA 7ma Edición):** La Escuela Profesional de Ingeniería de Sistemas de la UNPRG y las normas universitarias de graduación establecen como norma oficial el manual APA 7ma edición. Las citas en el texto deben formularse obligatoriamente mediante autor(es) y año (ej. *Lewis et al., 2020; Hu et al., 2021*). Las anotaciones numéricas entre corchetes son inadmisibles y deben ser depuradas o sustituidas por su correspondiente cita de autor.
  - **Regla de la Conjunción Copulativa según la RAE:** En la ortografía de la lengua española (Real Academia Española), el uso de la coma antes de la "y" o "e" que introducen el último elemento de una serie coordinada es incorrecto. La fórmula adecuada es `"A, B y C"`. Solo se admite coma cuando el segmento coordinado tiene un sujeto distinto o enlaza proposiciones con sentido disyuntivo/adversativo complejo. Ante secuencias complejas, se debe preferir el conector estilístico `", así como"`.
  - **Manejo de Incisos y Signos de Puntuación:** La raya larga (`—`) suele generar problemas visuales y de formateo en Word Online y conversiones PDF. En la prosa académica en español, las aclaraciones conceptuales, especificaciones de siglas o precisiones de contexto deben formularse mediante paréntesis tradicionales `(...)` o comas explicativas. El guion de rango o en-dash (`–`, U+2013) queda estrictamente restringido a intervalos numéricos (ej. *páginas 120–135*) y nombres compuestos geográficos (*Lambayeque – Perú*).
* **Protocolo de Validación Automática para Agentes:**
  Antes de consolidar cualquier modificación en Word (`.docx`) y Markdown (`TESIS.md`), el agente debe ejecutar una verificación regex automatizada:
  - `re.findall(r"\[\d+(?:,\s*\d+)*\]", texto)` -> Debe retornar `[]`.
  - `re.findall(r",\s+[ye]\b", texto)` -> Debe retornar `[]`.
  - `re.findall(r"—", texto)` -> Debe retornar `0` ocurrencias.

### 7.8. Configuración de Numeración Automática en Pie de Página y Partición de Secciones
* **Incidencia Identificada:** En documentos académicos extensos, la numeración manual de páginas o el uso de números fijos estáticos es un antipatrón grave, ya que al redactar nuevos párrafos o insertar figuras/tablas, la numeración queda inmediatamente desfasada. Asimismo, si no se particiona el documento en secciones independientes, Word enumera desde la carátula como página 1 o asigna números a la portada, violando la normativa de titulación.
* **Arquitectura de Secciones y Foliación en Word OpenXML:**
  - **Partición de Secciones:** El documento debe dividirse formalmente al menos en dos secciones (`<w:sectPr>`):
    1. *Sección 0 (Páginas Preliminares):* Portada, Aprobación, Dedicatoria, Agradecimientos, Resumen, Abstract e Índices. Su pie de página debe mantenerse vacío (`text = ""`) o sin referencia de pie (`footerReference`), asegurando que la carátula no muestre foliación visible.
    2. *Sección 1 (Cuerpo del Documento):* Inicia exactamente en `1. INTRODUCCIÓN` mediante un salto de sección de página siguiente (`w:type="nextPage"`).
  - **Desvinculación del Pie de Página:** Es imperativo desacoplar el pie de página de la Sección 1 respecto al anterior mediante la API:
    ```python
    s1.footer.is_linked_to_previous = False
    ```
    Esto genera un archivo de pie independiente (`word/footer2.xml`) exclusivo para el cuerpo de la tesis sin afectar los preliminares.
  - **Campo Nativo Dinámico (`PAGE`):** En lugar de texto plano, la numeración debe inyectarse como un campo complejo OpenXML:
    ```xml
    <w:p>
      <w:pPr>
        <w:pStyle w:val="Footer"/>
        <w:jc w:val="right"/>
        <w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>
      </w:pPr>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
          <w:sz w:val="24"/>
          <w:szCs w:val="24"/>
        </w:rPr>
        <w:fldChar w:fldCharType="begin"/>
      </w:r>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
          <w:sz w:val="24"/>
          <w:szCs w:val="24"/>
        </w:rPr>
        <w:instrText xml:space="preserve"> PAGE </w:instrText>
      </w:r>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
          <w:sz w:val="24"/>
          <w:szCs w:val="24"/>
        </w:rPr>
        <w:fldChar w:fldCharType="separate"/>
      </w:r>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
          <w:sz w:val="24"/>
          <w:szCs w:val="24"/>
        </w:rPr>
        <w:t>1</w:t>
      </w:r>
      <w:r>
        <w:rPr>
          <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
          <w:sz w:val="24"/>
          <w:szCs w:val="24"/>
        </w:rPr>
        <w:fldChar w:fldCharType="end"/>
      </w:r>
    </w:p>
    ```
  - **Reinicio en Página 1:** En las propiedades de la Sección 1 (`s1._sectPr`), se debe configurar explícitamente el elemento `pgNumType`:
    ```xml
    <w:pgNumType w:fmt="decimal" w:start="1"/>
    ```
    Garantizando que Word comience a contar automáticamente desde 1 en la Introducción y actualice todos los números subsecuentes en tiempo real.

### 7.9. Estándares Visuales y Editoriales APA 7 en Capítulos Técnicos (Prosa Sin Negritas, Índices PAGEREF y Gráficos 300 DPI con Coma Decimal)
* **Prosa corrida sin negritas inline (APA 7, sección 6.22):** Al redactar en Markdown y trasladar a OpenXML, ningún término técnico, herramienta ni cifra porcentual dentro de párrafos narrativos debe renderizarse en negrita. Las negritas quedan restringidas a títulos/subtítulos numerados (`Heading 1`–`4`), etiquetas `Tabla X` / `Figura X`, encabezados y filas `Total` en tablas y encabezados iniciales en listas con viñetas/numeradas. Los extranjerismos técnicos (*fine-tuning*, *thinking process*, *breadcrumbs*, *Ground Truth*, *serverless*) se mantienen en cursiva para guardar uniformidad con los Capítulos 1 y 2.
* **Erradicación de delimitadores LaTeX (`$`) en `.docx`:** Microsoft Word no interpreta delimitadores `$X$` ni `$Y$` como ecuaciones tipográficas al insertar texto plano; toda variable o expresión matemática en cuerpo y tablas debe escribirse en texto simple o Unicode limpio.
* **Índices dinámicos (`PAGEREF`) y títulos APA 7 en dos líneas:** Todas las `Tabla X` y `Figura X` deben utilizar dos párrafos contiguos (`Tabla X` en negrita con marcador `_RefTabN` y título en cursiva debajo sin `outlineLvl`) para no colarse en la Tabla de Contenido general, enlazándose desde `Índice de tablas` e `Índice de figuras` mediante campos nativos `PAGEREF`. Antes de publicar, verificar que no existan saltos de página duplicados en preliminares (como ocurrió con la antigua página 11 en blanco).
* **Gráficos científicos a 300 DPI con coma decimal española:** Todos los gráficos generados en Matplotlib (`scripts/generate_figura1_flujo.py` y `scripts/generate_cap4_figures.py`) deben emplear coma decimal española en etiquetas numéricas, ejes y escalas (`FixedLocator` + `FixedFormatter` en lugar de `ScalarFormatter` inglés), ubicar la leyenda centrada por encima del área de barras para evitar solapamiento y someter las capturas reales de producción (`Figura 5`–`7`) a redacción visual previa para eliminar marcas o correos institucionales.
* **Prevención de bloqueos (`~$...`) y resolución de rutas Junction en Windows:** Antes de invocar `docx.Document()` o `dual_save()`, comprobar la ausencia del archivo temporal de bloqueo `~$TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx` tanto en el workspace como en OneDrive. En entornos Windows donde exista un vínculo NTFS Junction (`F:\TRABAJOS\HARKAY\...` → `F:\TRABAJOS\TESIS\V2\...`), `Path(__file__).resolve()` resuelve al destino físico real compartido sin duplicar archivos.

---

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

---

## 9. Guía Integral de Compatibilidad Multiplataforma (macOS y Windows)

Para garantizar que el proyecto pueda ser ejecutado, auditado y continuado de forma transparente tanto en **macOS** como en **Windows**, se implementaron las siguientes adaptaciones arquitectónicas:

### 9.1. Arquitecturas de sincronización: Apple File Provider vs. Windows Cloud Files API (NTFS)
* **En macOS:**
  - OneDrive opera como una extensión del sistema bajo Apple File Provider (`com.microsoft.OneDrive.FileProvider`).
  - La ruta física en disco reside en: `~/Library/CloudStorage/OneDrive-Personal/Documentos/...`.
  - La herramienta de línea de comandos para evaluar sincronización es `fileproviderctl evaluate <ruta>`.
* **En Windows:**
  - OneDrive se integra directamente en el sistema de archivos NTFS mediante la Windows Cloud Files API (`cfapi.h`).
  - Las rutas físicas se ubican bajo el perfil de usuario:
    - `%OneDrive%` (ej. `C:\Users\<usuario>\OneDrive\Documentos\...`).
    - `%OneDriveConsumer%` (para cuentas personales Microsoft).
    - `%OneDriveCommercial%` (para cuentas universitarias o corporativas Microsoft 365).
  - El estado de hidratación del archivo (en la nube, localmente hidratado o fijado) se gestiona mediante atributos del sistema de archivos (`attrib` o `Get-ItemProperty` en PowerShell).

### 9.2. Módulo de resolución de rutas dinámicas: `scripts/platform_utils.py`
Para evitar errores de "archivo no encontrado" por rutas absolutas cableadas (*hardcoded paths*), todos los scripts del repositorio emplean `scripts/platform_utils.py`:
* **`find_onedrive_path(filename)`**: Detecta automáticamente el sistema operativo (`platform.system()`) e inspecciona secuencialmente las rutas de CloudStorage en macOS o las variables de entorno (`%OneDrive%`, `%USERPROFILE%`) y el Registro de Windows (`HKCU\Software\Microsoft\OneDrive\Accounts\Personal`).
* **`get_workspace_path(filename)`**: Retorna la ruta absoluta del repositorio de forma agnóstica utilizando `Path(__file__).resolve().parent.parent`.
* **`dual_save(doc, filename)`**: Guarda el documento modificado tanto en la copia local del repositorio como en la carpeta sincronizada de OneDrive si está presente.

### 9.3. Gestión de bloqueos de archivo en Windows (`[WinError 32]`) y Word Online
* **En Windows:**
  - Si el usuario tiene abierto el archivo en la aplicación de escritorio **Microsoft Word para Windows**, el sistema operativo bloquea el archivo con un bloqueo exclusivo de compartición NTFS. Cualquier script de Python que intente escribir en él fallará con:
    `PermissionError: [WinError 32] El proceso no tiene acceso al archivo porque está siendo utilizado por otro proceso`.
  - Asimismo, Word de escritorio genera un archivo temporal oculto con prefijo `~$` (ej. `~$TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx`).
* **En Word Online (Navegador Chrome/Edge):**
  - Tanto en Windows como en macOS, si el documento está abierto en Word Online en el navegador, los servidores de Microsoft 365 mantienen un bloqueo de coautoría por WebSocket que impide que el cliente de escritorio reemplace el archivo en la nube.
* **Protocolo de Liberación:**
  - **Antes de ejecutar cualquier script:** El usuario o agente debe verificar que **Word de escritorio esté cerrado** y que la **pestaña de Word Online en el navegador esté cerrada**.

### 9.4. Normalización de rutas, codificación UTF-8 y line endings (`.gitattributes`)
* **Manejo de rutas:** Se utiliza exclusivamente `pathlib.Path` en lugar de concatenaciones con `/` o `\`.
* **Codificación:** Todas las lecturas y escrituras de archivos de texto (`.md`, `.py`, `.json`) se ejecutan con `encoding="utf-8"`.
* **Normalización Git:** Se configuró `.gitattributes` en la raíz del repositorio con la directiva `* text=auto eol=lf`, garantizando que en Windows no se introduzcan retornos de carro CRLF (`\r\n`) que provoquen diferencias artificiales en Git, mientras que los archivos `.docx` se declaran explícitamente como binarios (`*.docx binary`) para evitar cualquier alteración de bytes.

### 9.5. Guía de ejecución paso a paso en Windows (PowerShell/CMD) y macOS (Terminal/Zsh)

#### En Windows (PowerShell):
```powershell
# 1. Clonar el repositorio
git clone https://github.com/jhangmez/codigo_para_creacion_de_tesis_documento_sipangpt.git
cd codigo_para_creacion_de_tesis_documento_sipangpt

# 2. Crear y activar entorno virtual
python -m venv .venv
.\.venv\Scripts\Activate.ps1

# 3. Instalar dependencias
pip install -r requirements.txt

# 4. Ejecutar auditoría de estilo y directivas académicas
python scripts\audit_style_grammar.py

# 5. Regenerar Figura 4 y gráficos tanda_10 (opcional)
python scripts\generate_cap4_figures.py --only-tanda10
```

#### En macOS (Zsh / Terminal):
```bash
# 1. Clonar el repositorio
git clone https://github.com/jhangmez/codigo_para_creacion_de_tesis_documento_sipangpt.git
cd codigo_para_creacion_de_tesis_documento_sipangpt

# 2. Crear y activar entorno virtual
python3 -m venv .venv
source .venv/bin/activate

# 3. Instalar dependencias
pip install -r requirements.txt

# 4. Ejecutar auditoría de estilo
python3 scripts/audit_style_grammar.py

# 5. Regenerar Figura 4 y gráficos tanda_10 (opcional)
python3 scripts/generate_cap4_figures.py --only-tanda10
```

---

## 10. Seguridad, Manejo de Secretos y Políticas de Publicación en GitHub

Para salvaguardar la integridad y privacidad del proyecto:

### 10.1. Política estricta de exclusión de credenciales (`.env*`, llaves privadas, tokens)
* El archivo `.gitignore` prohíbe taxativamente la inclusión de:
  - Archivos de entorno y variables secretas: `.env`, `.env.*` (excepto `.env.example`).
  - Certificados y llaves privadas: `*.pem`, `*.key`, `*.p12`, `*.pfx`.
  - Tokens de acceso y credenciales JSON: `credentials.json`, `token.json`, `secrets.*`.
  - Archivos temporales de Word y copias de seguridad locales: `~$*.docx`, `*.backup.docx`, `*.tmp`.
  - Archivos del sistema operativo de ambos entornos: `.DS_Store`, `Thumbs.db`, `desktop.ini`.
* En caso de requerir variables de entorno en el futuro (ej. llaves de OpenAI, Gemini o bases de datos PostgreSQL), se debe crear una plantilla vacía documentada en `.env.example` sin ningún valor sensible real.

### 10.2. Procedimiento de verificación previa a `git push`
Antes de realizar un `git push` hacia GitHub, ejecutar siempre una verificación automática de seguridad:
```bash
# Verificar que no existan archivos de credenciales en seguimiento
git status --ignored
# Escanear patrones de llaves API en archivos rastreados
git grep -E "(api[_-]?key|secret|token|password|bearer|ghp_)"
```

---

## 11. Protocolo Operativo para Agentes Nuevos o Continuadores de Sesión

Si un nuevo agente de IA o desarrollador asume la continuidad de este proyecto:

1. **Revisar `agents.md`:** Leer detenidamente este documento como la fuente única de verdad operativa y metodológica.
2. **Respetar el Límite Estricto (*Strict Boundary*) y Traspaso para Fases 4 y 5:**
   - **Estado vigente verificado:** Páginas Preliminares (`RESUMEN`/`ABSTRACT`, `TOC`, Índices `Fig:12`/`Tab:20`), **Capítulos 1, 2, 3, bloque técnico `4.1`–`4.5.4` y Anexos `A`–`F` y `H`** están completamente redactados, pulidos y sincronizados (`12` figuras a 300 DPI con **Figura 5** ya actualizada a `gemini-4-hydrogen Default` + `Bajo`, `28` tablas APA 7 = `20` en cuerpo + `8` en anexos con anchos fijos de `15,0 cm` recalibrados en `B1–F2`, `116` referencias APA 7, `111` hipervínculos nativos `<w:hyperlink r:id="...">` y `0` URLs planas, SHA-256 íntegro de `64` caracteres en `Tabla E1`, picos de latencia *held-out* de hasta `43,07 s` en `4.4.1`/`Tabla 11`, `0` signos `$` y `0` comas de Oxford). Permanecen estrictamente en calidad de borrador los **9 marcadores enriquecidos** (`[Redacción correspondiente a ...]` sincronizados mediante `scripts/update_draft_placeholders.py`) correspondientes a **Páginas Preliminares P2–P4 (`APROBACIÓN DEL JURADO`, `DEDICATORIA`, `AGRADECIMIENTOS`)**, **`4.5.5` (Validación de usabilidad con Escala SUS)**, **`4.5.6` (Contrastación de las hipótesis de investigación)**, **Capítulos 5, 6 y 7** y el **`Anexo G` (Cuestionario SUS)**.
   - **Directrices estadísticas y editoriales comprometidas para Fases 4 y 5 (destiladas dentro de cada marcador `[Redacción correspondiente a ...]`; no ejecutar hasta recibir datos de usuarios):**
     - En **`4.5.5` (SUS)** y **`Anexo G`**: recolectar `n = 15` a `30` usuarios en `sipangpt.com` (meta `20–25`) con consentimiento informado anónimo (`D.S. N.° 016-2024-JUS`), 3 tareas guiadas (`3.5.2.d`), 10 ítems SUS (`Brooke, 1996`) y `3–4` ítems Likert de satisfacción (`Gelibolu, 2026; Promsiri et al., 2025; Yu et al., 2024`); reportar puntaje global SUS, **alfa de Cronbach (`α`)** invirtiendo previamente los 5 ítems pares (`6 - x`) (conectando con `0,86`–`0,91` de `Khan et al., 2025` y `Mol et al., 2020`), subfactores Usabilidad/Aprendizaje, normalidad Shapiro-Wilk y prueba *t* / Wilcoxon contra `SUS = 68`, además de rellenar `[Z]`, `[X]` y `[Y]%` en `RESUMEN`/`ABSTRACT`.
     - En **`4.5.6` (Contrastación de hipótesis)**: incluir **Wilcoxon pareado + McNemar + IC 95% (Wilson/bootstrap)** para `H2` en *Dev* (`N = 50`) y *Held-Out* (`N = 25`), prueba **Wilcoxon unilateral** contra `60 s` y `300 s` para `H1`, y retirar la mención provisional sobre apartados reservados al cierre introductorio del Cap. 4.
     - En **Capítulo 5 (Discusión)**, **Capítulo 6 (Conclusiones)** y **Capítulo 7 (Recomendaciones)**: contrastar contra antecedentes y TCO, analizar el desplome de *Pagos* (`79,17% → 30,00%`) frente a un *reranker* neuronal (*cross-encoder*) y desacoplamiento de tarifarios (`Art. 27°`), sustentar el *trade-off Green AI* vs. rigor normativo y declarar explícitamente las **8 limitaciones metodológicas** (ausencia de 4.ª celda factorial `2×2` y Naive RAG, ablación aislada *ToC ON/OFF*, saturación `Art. 27°`, opacidad energética en nube + falta de `powermetrics`/`TTFT`, consenso coautor `4.5.4` y `n = 5` por módulo, entrevista única sin bitácoras ni *deflection rate*, 39 casos *Dev*/350 *Train* sin auditoría píxel a píxel, y diseño `Float32Array` en RAM para instancia única requiriendo `pgvector HNSW` al escalar a múltiples réplicas concurrentes); cerrar con 1 conclusión general + 5 específicas (`OE1–OE5`) y 6 recomendaciones técnicas.
3. **Mantener la Sincronía Espejo Dual y Seguridad Previa:** Comprobar que no existan archivos temporales de bloqueo `~$...`, crear `.backup.docx` antes de modificar y replicar exactamente cada cambio entre `TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx` y `TESIS.md`.
4. **Ejecutar los Auditores de Estilo y Consistencia:** Antes de finalizar cualquier turno, correr `python scripts/audit_style_grammar.py` (`0` comas Oxford, `0` guiones largos, `0` citas numéricas) y verificar ausencia de negritas inline en prosa corrida de Cap. 3–4, `0` signos `$` en `.docx`, orden alfabético estricto de `8. REFERENCIAS` y conteo íntegro de dibujos, tablas y campos `PAGEREF`.
5. **Generar Commits Semánticos y Recordar Actualización en Word:** Confirmar cada hito de avance en Git con mensajes atómicos y descriptivos (`feat(...)`, `fix(...)`, `docs(...)`) sin rastrear `.pdf` ni `.backup.docx`, y recordar siempre al usuario presionar `Ctrl + E` → `F9` (*Actualizar toda la tabla*) al reabrir el archivo en Word.
