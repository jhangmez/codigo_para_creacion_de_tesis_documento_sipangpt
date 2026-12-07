# Plataforma Multi-Proyecto de Ingeniería Documental Académica (UNPRG — FICSA)

<p align="center">
  <img src="https://img.shields.io/badge/Python-3.10%2B-blue.svg" alt="Python 3.10+">
  <img src="https://img.shields.io/badge/Formato-OpenXML%20%2F%20Word%20(.docx)-2b579a.svg" alt="Word docx">
  <img src="https://img.shields.io/badge/Compatibilidad-macOS%20%7C%20Windows-brightgreen.svg" alt="macOS & Windows">
  <img src="https://img.shields.io/badge/Norma-APA%207ma%20Edici%C3%B3n-orange.svg" alt="APA 7">
  <img src="https://img.shields.io/badge/Instituci%C3%B3n-UNPRG-darkred.svg" alt="UNPRG">
</p>

Repositorio modular para la creación, formateo APA 7, auditoría académica y sincronización dual (`.docx` ↔ `.md` ↔ OneDrive) de **N proyectos de investigación, anteproyectos e informes finales de tesis** de la **Facultad de Ingeniería Civil, de Sistemas y Arquitectura (FICSA)** de la **Universidad Nacional Pedro Ruiz Gallo (UNPRG)**.

El repositorio separa estrictamente la **capa de lógica documental reutilizable** (`core/` + `manage.py`) de cada **proyecto independiente** (`projects/<slug>/`), permitiendo mantener aislado el expediente histórico del proyecto legacy (`ISV24025` / `IS_V_2024_025`) mientras se desarrolla desde cero la nueva versión en la carpeta provisional (`provisional`) y eventuales proyectos futuros.

---

## 🗂️ Proyectos Registrados

| ID (`slug`) | Estado | Tipo | Código | Descripción | Documentación |
| :--- | :---: | :---: | :---: | :--- | :--- |
| `ISV24025` | 🗄️ `legacy` | `informe_final` | `IS_V_2024_025` | Proyecto original SipánGPT (2024), archivado como respaldo histórico tras su baja administrativa | [Ver README](projects/ISV24025/README.md) · [Bitácora](projects/ISV24025/BITACORA_HISTORICA.md) |
| `provisional` | 🚧 `in_progress` | `informe_final` | `PROVISIONAL` | Nuevo proyecto V2 (anteproyecto + informe final principal alineado 1-a-1 con OE1–OE5, en carpeta/código provisionales) | [Ver README](projects/provisional/README.md) · [Formato 01](projects/provisional/docs/FORMATO_01_SELGESTIUN.md) · [Pendientes](projects/provisional/docs/PENDIENTES_ACTUALIZACION.md) |

---

## 🏛️ Capacidades de la Capa Compartida (`core/` + `manage.py`)

1. **Gestión Multi-Proyecto (`core/project_config.py`):**
   - Descubrimiento automático de proyectos mediante `projects/<slug>/project.json` y creación estandarizada de nuevos proyectos con `manage.py init-project`.
2. **Protocolo Espejo Dual y Sincronización OneDrive (`core/platform_utils.py`):**
   - Guardado local por proyecto y réplica opcional en OneDrive para **macOS** (Apple File Provider + `fileproviderctl`) y **Windows** (`%OneDrive%`, `%OneDriveConsumer%`, Registro y atributos NTFS).
3. **Constructores OpenXML y APA 7 (`core/docx_builder.py`):**
   - Creación de documentos A4 con márgenes UNPRG (`3,5 cm` izq. / `2,5 cm` resto), estilos `Times New Roman` 12 pt, contenedor nativo `<w:sdt>` para Tabla de Contenidos (`TOC`), tablas APA 7 calibradas a `15,0 cm` (`8504 dxa`), figuras con marcadores `_Ref*` y foliación automática reiniciable por sección (`PAGE`).
4. **Hipervínculos Nativos OpenXML (`core/hyperlinks.py`):**
   - Conversión automática y verificación de URLs planas a `<w:hyperlink r:id="...">` para evitar truncamientos al exportar a PDF.
5. **Auditoría Académica en Español (`core/audit.py`):**
   - Verifica `0` comas de Oxford (`", y"` / `", e"`), `0` guiones largos (`—`), `0` citas numéricas `[1]`, ausencia de marcadores residuales de borrador (salvo `--allow-drafts`) y `0` signos `$` en archivos `.docx`.
6. **Escaneo de Evidencia Científica (`core/evidence_scanner.py`):**
   - Utilidad parametrizada (`--outputs-dir`) para inventariar salidas `evidencia.json` de búsqueda bibliográfica.

---

## 📂 Estructura del Repositorio

```text
codigo_para_creacion_de_tesis_documento_sipangpt/
├── .gitattributes                         # Normalización LF/CRLF y declaración binaria (.docx, .pdf, .png)
├── .gitignore                             # Exclusión estricta de secretos, temporales de Word, backups y PDFs
├── README.md                              # Documentación principal multi-proyecto
├── agents.md                              # Guía operativa, patrones OpenXML y directivas académicas para agentes IA
├── requirements.txt                       # Dependencias Python (python-docx, lxml)
├── manage.py                              # CLI unificada multi-proyecto
├── core/                                  # Capa de lógica documental agnóstica de proyecto
│   ├── __init__.py
│   ├── project_config.py                  # Carga, listado y scaffolding de projects/<slug>/project.json
│   ├── platform_utils.py                  # Backup, Dual Save y detección OneDrive (macOS / Windows)
│   ├── docx_builder.py                    # Plantilla A4 UNPRG, TOC SDT, tablas/figuras APA 7 y foliación PAGE
│   ├── hyperlinks.py                      # Conversión y verificación de hipervínculos OpenXML nativos
│   ├── audit.py                           # Auditoría de estilo APA 7 y gramática española por proyecto
│   ├── evidence_scanner.py                # Escáner parametrizado de carpetas evidencia.json
│   └── cli.py                             # Implementación de subcomandos de manage.py
└── projects/                              # Proyectos aislados (escalable a N proyectos)
    ├── ISV24025/                          # Proyecto archivado IS_V_2024_025 (con shim retrocompatible)
    │   ├── project.json
    │   ├── README.md
    │   ├── BITACORA_HISTORICA.md          # Hitos 1–43 preservados íntegramente
    │   ├── TESIS.md
    │   ├── TESIS_FINAL_IS_V_2024_025_GOMEZ_PANTALEON.docx
    │   ├── figures/                       # 12 figuras oficiales a 300 DPI del proyecto legacy
    │   └── scripts/                       # Scripts históricos (platform_utils.py delega a core/)
    └── provisional/                       # Nuevo proyecto V2 (código provisional: anteproyecto + informe final)
        ├── project.json
        ├── README.md
        ├── ESTRUCTURA_ANTEPROYECTO_UNPRG.md
        ├── TESIS.md                       # Informe final V2 alineado a OE1–OE5 (17 ediciones)
        ├── TESIS_FINAL_PROVISIONAL_GOMEZ_PANTALEON.docx
        ├── datos_personales.example.json
        ├── plantillas/                    # Plantillas oficiales UNPRG (.docx)
        ├── anteproyecto/                  # PROYECTO_DE_INVESTIGACION_PROVISIONAL.docx / .md
        ├── archivos_a_enviar/             # Carpeta local gitignored con DOCX y PDFs de trámite
        ├── docs/                          # FORMATO_01_SELGESTIUN.md y PENDIENTES_ACTUALIZACION.md
        ├── figures/                       # 12 figuras oficiales a 300 DPI del informe final V2
        └── scripts/                       # build_tramites_y_anteproyecto.py y build_informe_final_v2.py
```

---

## 🚀 Guía de Instalación y Uso

### Prerrequisitos
- **Python 3.10** o superior.
- Dependencias base en `requirements.txt` (`python-docx`, `lxml`).

### En Windows (PowerShell)

```powershell
# 1. Crear y activar entorno virtual
python -m venv .venv
.\.venv\Scripts\Activate.ps1

# 2. Instalar dependencias base
pip install -r requirements.txt

# 3. Listar proyectos registrados
python manage.py list

# 4. Auditar un proyecto específico (o todos)
python manage.py audit --project ISV24025
python manage.py audit --project provisional

# 5. Verificar o convertir hipervínculos nativos
python manage.py hyperlinks --project ISV24025 --verify-only
python manage.py hyperlinks --project provisional --verify-only

# 6. Regenerar trámites, anteproyecto e informe final V2
python projects/provisional/scripts/build_tramites_y_anteproyecto.py
python projects/provisional/scripts/build_informe_final_v2.py

# 6. Crear un nuevo proyecto adicional (opcional)
python manage.py init-project ISV26001 --title "Título del nuevo proyecto" --type anteproyecto --code ISV26001
```

> ⚠️ **Importante en Windows:** Antes de modificar cualquier `.docx`, cierre **Microsoft Word** y la pestaña de **Word Online** para evitar errores de bloqueo (`[WinError 32] Sharing violation`).

### En macOS (Zsh / Terminal)

```bash
# 1. Crear y activar entorno virtual
python3 -m venv .venv
source .venv/bin/activate

# 2. Instalar dependencias base
pip install -r requirements.txt

# 3. Listar proyectos registrados
python3 manage.py list

# 4. Auditar proyectos
python3 manage.py audit --project ISV24025
python3 manage.py audit --project provisional

# 5. Verificar hipervínculos nativos OpenXML
python3 manage.py hyperlinks --project ISV24025 --verify-only
python3 manage.py hyperlinks --project provisional --verify-only

# 6. Regenerar trámites, anteproyecto e informe final V2
python3 projects/provisional/scripts/build_tramites_y_anteproyecto.py
python3 projects/provisional/scripts/build_informe_final_v2.py
```

> 📌 **Actualización de campos en Word:** Tras cualquier edición automatizada al `.docx`, abre el archivo en Microsoft Word de escritorio, presiona `Ctrl + E` (`Cmd + E` en macOS) seguido de `F9` y elige **Actualizar toda la tabla** para recalcular los campos `TOC` y `PAGEREF`.

---

## 🔒 Seguridad y Manejo de Secretos

- El archivo [.gitignore](.gitignore) excluye credenciales (`.env`, `.env.*`, `*.pem`, `*.key`, `credentials.json`, `token.json`), temporales de Word (`~$*.docx`), respaldos (`*.backup.docx`) y exportaciones/documentos PDF (`*.pdf`).
- Ningún documento con datos personales sensibles (DNI, teléfonos, comprobantes de pago o firmas) debe versionarse en el repositorio.

---

## 📖 Guía para Agentes de Inteligencia Artificial

Consulte [agents.md](agents.md) para revisar las convenciones OpenXML, el protocolo de edición quirúrgica, las reglas APA 7 en español y las reglas de aislamiento entre proyectos.
