"""
Genera la Figura 1 (300 DPI) del Capítulo 3: flujo operativo extremo a extremo del sistema SipánGPT
(ingesta multimodal, Rama A Fine-Tuning LoRA en Nodo Edge M4, Rama B Sipán-STAIR RAG en VPS OVHcloud
y convergencia en evaluación comparativa dual).
"""

from __future__ import annotations

from pathlib import Path

import matplotlib.pyplot as plt
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch

OUTPUT_PATH = Path(__file__).resolve().parent.parent / "figures" / "figura_1_flujo_sistema.png"

NAVY = "#1B365D"
STEEL = "#2C5E8A"
AMBER = "#9A5B13"
AMBER_BG = "#FDF7EF"
AMBER_BORDER = "#C88A3B"
GREEN = "#1E6B52"
GREEN_BG = "#F2F8F5"
GREEN_BORDER = "#2F7D61"
BLUE_BOX = "#EDF3FA"
BLUE_BOX_DARK = "#DDE8F6"
BORDER_GRAY = "#5C6F84"
TEXT_DARK = "#16202A"
TEXT_MUTED = "#384654"


def draw_box(
    ax,
    x: float,
    y: float,
    w: float,
    h: float,
    title: str,
    subtitle: str = "",
    facecolor: str = "#FFFFFF",
    edgecolor: str = STEEL,
    title_color: str = NAVY,
    lw: float = 1.4,
    pad: float = 0.35,
    title_size: float = 9.0,
    sub_size: float = 7.9,
) -> None:
    """Dibuja una caja con bordes redondeados y texto centrado jerárquico."""
    box = FancyBboxPatch(
        (x, y),
        w,
        h,
        boxstyle=f"round,pad={pad},rounding_size=0.9",
        facecolor=facecolor,
        edgecolor=edgecolor,
        linewidth=lw,
        zorder=3,
    )
    ax.add_patch(box)
    cx = x + w / 2.0
    if subtitle:
        lines_sub = subtitle.count("\n") + 1
        title_y = y + h * (0.72 if lines_sub >= 4 else 0.68)
        sub_y = y + h * (0.35 if lines_sub >= 4 else 0.38)
        ax.text(
            cx,
            title_y,
            title,
            ha="center",
            va="center",
            fontsize=title_size,
            fontweight="bold",
            color=title_color,
            zorder=4,
        )
        ax.text(
            cx,
            sub_y,
            subtitle,
            ha="center",
            va="center",
            fontsize=sub_size,
            color=TEXT_DARK,
            linespacing=1.28,
            zorder=4,
        )
    else:
        ax.text(
            cx,
            y + h / 2.0,
            title,
            ha="center",
            va="center",
            fontsize=title_size,
            fontweight="bold",
            color=title_color,
            linespacing=1.25,
            zorder=4,
        )


def draw_banner(ax, x: float, y: float, w: float, h: float, text: str, color: str) -> None:
    """Dibuja un encabezado de etapa en la parte superior del diagrama."""
    banner = FancyBboxPatch(
        (x, y),
        w,
        h,
        boxstyle="round,pad=0.2,rounding_size=0.7",
        facecolor=color,
        edgecolor=color,
        linewidth=1.0,
        zorder=3,
    )
    ax.add_patch(banner)
    ax.text(
        x + w / 2.0,
        y + h / 2.0,
        text,
        ha="center",
        va="center",
        fontsize=9.4,
        fontweight="bold",
        color="#FFFFFF",
        zorder=4,
    )


def draw_arrow(
    ax,
    start: tuple[float, float],
    end: tuple[float, float],
    color: str = BORDER_GRAY,
    lw: float = 1.4,
    rad: float = 0.0,
    zorder: int = 2,
) -> None:
    """Dibuja una flecha direccional nítida entre dos coordenadas."""
    arr = FancyArrowPatch(
        start,
        end,
        arrowstyle="-|>,head_length=5.5,head_width=3.2",
        color=color,
        linewidth=lw,
        connectionstyle=f"arc3,rad={rad}",
        shrinkA=0,
        shrinkB=0,
        zorder=zorder,
    )
    ax.add_patch(arr)


def draw_orthogonal_arrow(
    ax,
    points: list[tuple[float, float]],
    color: str = BORDER_GRAY,
    lw: float = 1.4,
    zorder: int = 2,
) -> None:
    """Dibuja una polilínea ortogonal rematada con punta de flecha en el último segmento."""
    if len(points) >= 3:
        xs = [p[0] for p in points[:-1]]
        ys = [p[1] for p in points[:-1]]
        ax.plot(xs, ys, color=color, linewidth=lw, solid_capstyle="round", solid_joinstyle="round", zorder=zorder)
    draw_arrow(ax, points[-2], points[-1], color=color, lw=lw, zorder=zorder)


def build_diagram(output_path: Path) -> None:
    """Construye y exporta el diagrama de flujo de trabajo del sistema en PNG de 300 DPI."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    plt.rcParams["font.sans-serif"] = ["DejaVu Sans", "Arial", "Helvetica"]

    fig, ax = plt.subplots(figsize=(13.6, 7.2), dpi=300)
    fig.patch.set_facecolor("#FFFFFF")
    ax.set_facecolor("#FFFFFF")
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 56)
    ax.axis("off")

    # Banners superiores de las 3 grandes etapas
    draw_banner(ax, 1.8, 50.5, 19.6, 3.8, "1. Ingesta y Normalización", NAVY)
    draw_banner(ax, 24.8, 50.5, 48.2, 3.8, "2. Flujo Experimental de 3 Vías (LoRA, Control Zero-Shot y RAG)", STEEL)
    draw_banner(ax, 76.4, 50.5, 21.8, 3.8, "3. Evaluación (2 Etapas + SUS)", GREEN)

    # --- ETAPA 1: INGESTA DOCUMENTAL ---
    stage1_bg = FancyBboxPatch(
        (1.8, 4.0),
        19.6,
        44.8,
        boxstyle="round,pad=0.3,rounding_size=1.0",
        facecolor="#F7F9FC",
        edgecolor="#C8D4E3",
        linewidth=1.1,
        zorder=1,
    )
    ax.add_patch(stage1_bg)

    draw_box(
        ax,
        3.0,
        36.2,
        17.2,
        10.2,
        "13 Documentos Oficiales",
        "Manuales y reglamentos\n(5 módulos de TI)\nPortal de transparencia",
        facecolor=BLUE_BOX,
        edgecolor=STEEL,
    )
    draw_arrow(ax, (11.6, 35.8), (11.6, 32.0), color=STEEL)

    draw_box(
        ax,
        3.0,
        21.0,
        17.2,
        10.4,
        "Transcripción Multimodal",
        "PDF a Markdown técnico\nGoogle Gemini API\n(Tablas e interfaces)",
        facecolor=BLUE_BOX,
        edgecolor=STEEL,
    )
    draw_arrow(ax, (11.6, 20.6), (11.6, 16.8), color=STEEL)

    draw_box(
        ax,
        3.0,
        5.8,
        17.2,
        10.4,
        "Corpus Normalizado",
        "267 secciones temáticas\nBase común verificada\npara Rama A y Rama B",
        facecolor=BLUE_BOX_DARK,
        edgecolor=NAVY,
    )

    # --- ETAPA 2 - RAMA A (EDGE FINE-TUNING) ---
    lane_a = FancyBboxPatch(
        (24.8, 31.5),
        48.2,
        17.3,
        boxstyle="round,pad=0.3,rounding_size=1.0",
        facecolor=AMBER_BG,
        edgecolor=AMBER_BORDER,
        linewidth=1.3,
        zorder=1,
    )
    ax.add_patch(lane_a)
    ax.text(
        48.9,
        47.1,
        "Rama A: Ajuste Fino LoRA Local (Nodo Edge Apple Silicon M4)",
        ha="center",
        va="center",
        fontsize=8.8,
        fontweight="bold",
        color=AMBER,
        zorder=4,
    )

    draw_box(
        ax,
        26.1,
        32.5,
        13.8,
        12.6,
        "Fábrica ShareGPT",
        "400 diálogos JSONL\nCuotas 70% / 30%\n(350 Train / 50 Dev)",
        facecolor="#FFFFFF",
        edgecolor=AMBER_BORDER,
        title_color=AMBER,
    )
    draw_arrow(ax, (40.3, 38.8), (41.7, 38.8), color=AMBER)

    draw_box(
        ax,
        42.1,
        32.5,
        13.8,
        12.6,
        "Fine-Tuning LoRA",
        "Unsloth / Apple MLX\nLoRA Gemma-4-E2B-it\nMemoria Unificada M4",
        facecolor="#FFFFFF",
        edgecolor=AMBER_BORDER,
        title_color=AMBER,
    )
    draw_arrow(ax, (56.3, 38.8), (57.7, 38.8), color=AMBER)

    draw_box(
        ax,
        58.1,
        32.5,
        13.6,
        12.6,
        "GGUF Q4_K_M + Ollama",
        "Inferencia local Nodo M4\nExposición Zero Trust\n(Cloudflare Tunnels)",
        facecolor="#FFF3E0",
        edgecolor=AMBER,
        title_color=AMBER,
    )

    # --- ETAPA 2 - CONTROL ZERO-SHOT (ABLACIÓN CETERIS PARIBUS) ---
    control_band = FancyBboxPatch(
        (24.8, 23.5),
        48.2,
        6.1,
        boxstyle="round,pad=0.3,rounding_size=1.0",
        facecolor="#EEF3F8",
        edgecolor=BORDER_GRAY,
        linewidth=1.3,
        zorder=1,
    )
    ax.add_patch(control_band)
    ax.text(
        48.9,
        27.7,
        "Control Zero-Shot (Ablación Ceteris Paribus)",
        ha="center",
        va="center",
        fontsize=8.7,
        fontweight="bold",
        color=NAVY,
        zorder=4,
    )
    ax.text(
        48.9,
        25.2,
        "gemini-4-hydrogen (thinking_level='low') sin RAG ni manuales · Aísla el aporte causal de Sipán-STAIR",
        ha="center",
        va="center",
        fontsize=7.6,
        color=TEXT_DARK,
        zorder=4,
    )

    # --- ETAPA 2 - RAMA B (SIPÁN-STAIR RAG VPS) ---
    lane_b = FancyBboxPatch(
        (24.8, 4.0),
        48.2,
        17.9,
        boxstyle="round,pad=0.3,rounding_size=1.0",
        facecolor=GREEN_BG,
        edgecolor=GREEN_BORDER,
        linewidth=1.3,
        zorder=1,
    )
    ax.add_patch(lane_b)
    ax.text(
        48.9,
        20.4,
        "Rama B: Arquitectura Sipán-STAIR RAG (Producción VPS OVHcloud)",
        ha="center",
        va="center",
        fontsize=8.8,
        fontweight="bold",
        color=GREEN,
        zorder=4,
    )

    draw_box(
        ax,
        26.1,
        5.1,
        13.8,
        13.6,
        "Árbol ToC Canónico",
        "Document.tocTree\nChunking con breadcrumbs\nEmbeddings densos\n(Gemini Embedding)",
        facecolor="#FFFFFF",
        edgecolor=GREEN_BORDER,
        title_color=GREEN,
        sub_size=7.4,
    )
    draw_arrow(ax, (40.3, 11.9), (41.7, 11.9), color=GREEN)

    draw_box(
        ax,
        42.1,
        5.1,
        13.8,
        13.6,
        "db-prod + Índice RAM",
        "PostgreSQL 16 (JSONB; pgvector prov.)\nRAM (< 10 MB): Float32Array KNN\n+ BM25 + RRF (100% exacto)\nDocker Compose + CI/CD",
        facecolor="#FFFFFF",
        edgecolor=GREEN_BORDER,
        title_color=GREEN,
        sub_size=6.8,
    )
    draw_arrow(ax, (56.3, 11.9), (57.7, 11.9), color=GREEN)

    draw_box(
        ax,
        58.1,
        5.1,
        13.6,
        13.6,
        "Sipán-STAIR + Web",
        "Poda ToC + Vecinos (chunkIndex ± 1)\nFiltro resoluciones + Div. (topK = 8)\ngemini-4-hydrogen (thinking='low')\nNext.js / Vercel AI SDK / SSE / RBAC",
        facecolor="#E6F4EE",
        edgecolor=GREEN,
        title_color=GREEN,
        sub_size=6.9,
    )

    # --- BIFURCACIÓN DESDE ETAPA 1 HACIA RAMA A Y RAMA B ---
    draw_orthogonal_arrow(
        ax,
        [(20.6, 11.8), (22.8, 11.8), (22.8, 38.8), (25.7, 38.8)],
        color=NAVY,
        lw=1.5,
    )
    draw_arrow(ax, (20.6, 11.8), (25.7, 11.8), color=NAVY, lw=1.5)

    # --- ETAPA 3: EVALUACIÓN DE 3 VÍAS EN 2 ETAPAS + SUS ---
    stage3_bg = FancyBboxPatch(
        (76.4, 4.0),
        21.8,
        44.8,
        boxstyle="round,pad=0.3,rounding_size=1.0",
        facecolor="#F6F9F8",
        edgecolor="#BBD5C9",
        linewidth=1.1,
        zorder=1,
    )
    ax.add_patch(stage3_bg)

    draw_box(
        ax,
        77.6,
        36.0,
        19.4,
        10.5,
        "Baterías (50 Dev + 25 Held-Out)",
        "Dev: 50 casos (34 mono / 16 multi)\nHeld-Out: 25 vírgenes (Jaccard ≤ 0,238)\nNormalizado (messages + gpt_turns[-1])",
        facecolor="#FFF9EF",
        edgecolor=AMBER,
        title_color=AMBER,
        title_size=8.2,
        sub_size=6.9,
    )
    draw_arrow(ax, (87.3, 35.6), (87.3, 32.1), color=STEEL)

    draw_box(
        ax,
        77.6,
        20.2,
        19.4,
        11.5,
        "Arbitraje Ciego (3 Vías)",
        "Juez Cross-Provider gpt-6.2-astra\nAzure Responses API + Pydantic v2\nC / P / I + Alucinaciones + Latencia",
        facecolor=BLUE_BOX,
        edgecolor=STEEL,
        title_color=NAVY,
        title_size=8.8,
        sub_size=7.2,
    )

    draw_box(
        ax,
        77.6,
        5.8,
        19.4,
        11.5,
        "Validación con Usuarios",
        "Muestra intencional (15–30)\nTareas guiadas en web\nEscala SUS + Satisfacción",
        facecolor="#E9F6F0",
        edgecolor=GREEN,
        title_color=GREEN,
    )

    # Conexiones Rama A, Control Zero-Shot y Rama B hacia Evaluación
    # Rama A -> Baterías (recto superior)
    draw_arrow(ax, (72.1, 41.5), (77.2, 41.5), color=AMBER, lw=1.5)
    # Control Zero-Shot -> Baterías (carril x=74.1)
    draw_orthogonal_arrow(
        ax,
        [(73.3, 26.5), (74.1, 26.5), (74.1, 39.5), (77.2, 39.5)],
        color=BORDER_GRAY,
        lw=1.4,
    )
    # Rama B -> Baterías (carril x=75.2 sin cruzar A ni Control)
    draw_orthogonal_arrow(
        ax,
        [(72.1, 15.0), (75.2, 15.0), (75.2, 37.5), (77.2, 37.5)],
        color=GREEN,
        lw=1.5,
    )
    # Rama B (Plataforma Web desplegada) -> Validación con Usuarios SUS
    draw_arrow(ax, (72.1, 10.5), (77.2, 10.5), color=GREEN, lw=1.5)

    # Nota inferior discreta de borde
    ax.text(
        50.0,
        1.4,
        "Flujo gobernado por ciclo de calidad CRISP-ML(Q) / CRISP-ML(QS) y control operativo Kanban (WIP = 2)",
        ha="center",
        va="center",
        fontsize=8.2,
        style="italic",
        color=TEXT_MUTED,
    )

    plt.tight_layout(pad=0.35)
    fig.savefig(output_path, dpi=300, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    print(f"[FIGURA 1] Generada a 300 DPI en: {output_path}")


if __name__ == "__main__":
    build_diagram(OUTPUT_PATH)
