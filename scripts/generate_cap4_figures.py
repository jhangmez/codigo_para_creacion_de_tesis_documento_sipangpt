"""
Genera y prepara las 10 figuras del Capítulo 4 (Figura 2 a Figura 11) en resolución de 300 DPI:
- Figura 2 y Figura 3: Curvas de pérdida (entropía cruzada / evaluación), norma L2 del gradiente y tasa de
  aprendizaje trazadas desde `trainer_state.json` real de Unsloth.
- Figura 4: Diagrama arquitectónico oficial de 4 capas de la plataforma web SipánGPT (anonimizado).
- Figura 5 a Figura 7: Capturas de pantalla operativas anonimizadas mediante Pillow (sin PII, URLs privadas ni marcas).
- Figura 8 a Figura 11: Copia directa de los 4 gráficos oficiales a 300 DPI de la Cuarta Tanda y TypeSafe AI Jev.
"""

from __future__ import annotations

import json
import shutil
import sys
from pathlib import Path

import matplotlib.pyplot as plt
import numpy as np
import openpyxl
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch
from matplotlib.ticker import FixedFormatter, FixedLocator, ScalarFormatter
from PIL import Image

BASE_DIR = Path(__file__).resolve().parent.parent
FIG_DIR = BASE_DIR / "figures"

TRAINER_STATE_PATH = Path(r"c:\Users\jhan\Downloads\trainer_state.json")
BENCHMARK_DATA_DIR = Path(
    r"F:\TRABAJOS\TESIS\V2\codigo_para_evaluar_sipangpt_benchmark\data\results"
)
UI_UPLOAD_DIR = Path(
    r"C:\Users\jhan\.gemini\antigravity\brain\0ee1d9a9-746a-402e-9b9d-a954f4051543\.user_uploaded"
)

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
PURPLE = "#5B3A8C"
PURPLE_BG = "#F6F2FC"
PURPLE_BORDER = "#8B6BB7"
BORDER_GRAY = "#5C6F84"
TEXT_DARK = "#16202A"
TEXT_MUTED = "#384654"


def format_es(value: float, decimals: int = 4) -> str:
    """Formatea un número flotante con coma decimal española."""
    return f"{value:.{decimals}f}".replace(".", ",")


def load_trainer_telemetry(path: Path) -> dict[str, list[float]]:
    """Extrae las series reales paso a paso desde `trainer_state.json`."""
    data = json.loads(path.read_text(encoding="utf-8"))
    lh = data["log_history"]
    train_entries = [x for x in lh if "loss" in x]
    eval_entries = [x for x in lh if "eval_loss" in x]

    return {
        "steps": [x["step"] for x in train_entries],
        "loss": [x["loss"] for x in train_entries],
        "grad_norm": [x["grad_norm"] for x in train_entries],
        "lr": [x["learning_rate"] for x in train_entries],
        "eval_steps": [x["step"] for x in eval_entries],
        "eval_loss": [x["eval_loss"] for x in eval_entries],
        "eval_ppl": [x["eval_perplexity"] for x in eval_entries],
    }


def ema_series(values: list[float], alpha: float = 0.22) -> list[float]:
    """Calcula media móvil exponencial causal para suavizado visual de la pérdida."""
    out: list[float] = []
    prev = values[0]
    for v in values:
        prev = alpha * v + (1.0 - alpha) * prev
        out.append(prev)
    return out


def generate_fig2_loss_curves(tel: dict[str, list[float]], out_path: Path) -> None:
    """Genera Figura 2: Curvas de pérdida de entrenamiento y evaluación (132 pasos)."""
    plt.rcParams["font.sans-serif"] = ["DejaVu Sans", "Arial", "Helvetica"]
    fig, ax = plt.subplots(figsize=(10.2, 4.7), dpi=300)
    fig.patch.set_facecolor("#FFFFFF")
    ax.set_facecolor("#FFFFFF")

    steps = tel["steps"]
    losses = tel["loss"]
    smooth = ema_series(losses, alpha=0.22)
    eval_steps = tel["eval_steps"]
    eval_losses = tel["eval_loss"]

    for ep_step, ep_lbl in [(44, "Fin Época 1"), (88, "Fin Época 2")]:
        ax.axvline(ep_step, color="#B0BEC5", linestyle="--", linewidth=1.0, zorder=1)
        ax.text(ep_step + 1.2, 3.82, ep_lbl, color="#546E7A", fontsize=8.3, style="italic")

    ax.plot(
        steps,
        losses,
        color="#90CAF9",
        linewidth=1.15,
        alpha=0.85,
        label="Pérdida por paso (train loss)",
        zorder=2,
    )
    ax.plot(
        steps,
        smooth,
        color=NAVY,
        linewidth=2.1,
        label="Tendencia suavizada (EMA)",
        zorder=3,
    )
    ax.plot(
        eval_steps,
        eval_losses,
        color="#B71C1C",
        marker="o",
        markersize=5.2,
        linewidth=2.0,
        label="Pérdida de validación (eval loss)",
        zorder=4,
    )

    ax.annotate(
        f"Inicio: {format_es(losses[0], 4)}",
        xy=(1, losses[0]),
        xytext=(10, 3.45),
        fontsize=8.6,
        fontweight="bold",
        color=NAVY,
        arrowprops={"arrowstyle": "->", "color": STEEL, "lw": 1.0},
    )
    ax.annotate(
        f"Train final (paso 132): {format_es(losses[-1], 4)}",
        xy=(132, losses[-1]),
        xytext=(91, 2.22),
        fontsize=8.6,
        fontweight="bold",
        color=NAVY,
        bbox={"boxstyle": "round,pad=0.25", "facecolor": BLUE_BOX, "edgecolor": STEEL, "lw": 0.8},
        arrowprops={"arrowstyle": "->", "color": NAVY, "lw": 1.0},
    )
    ax.annotate(
        f"Eval final: {format_es(eval_losses[-1], 4)}\n(Perplejidad: {format_es(tel['eval_ppl'][-1], 4)})",
        xy=(132, eval_losses[-1]),
        xytext=(84, 1.56),
        fontsize=8.6,
        fontweight="bold",
        color="#8E0000",
        bbox={"boxstyle": "round,pad=0.25", "facecolor": "#FDECEA", "edgecolor": "#C62828", "lw": 0.8},
        arrowprops={"arrowstyle": "->", "color": "#B71C1C", "lw": 1.0},
    )

    ax.set_title(
        "Convergencia de Pérdida de Entropía Cruzada: Gemma-4-E2B-it LoRA (132 pasos / 3 épocas)",
        fontsize=11.0,
        fontweight="bold",
        color=TEXT_DARK,
        pad=10,
    )
    ax.set_xlabel("Paso global de optimización (Global Step)", fontsize=9.5, fontweight="bold", color=TEXT_DARK)
    ax.set_ylabel("Pérdida de Entropía Cruzada", fontsize=9.5, fontweight="bold", color=TEXT_DARK)
    ax.set_xlim(0, 136)
    ax.set_ylim(0.95, 4.10)
    ax.set_xticks([1, 22, 44, 66, 88, 110, 132])
    ax.grid(True, linestyle=":", alpha=0.55, color="#CFD8DC")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="upper right", frameon=True, facecolor="#FFFFFF", edgecolor="#CFD8DC", fontsize=8.5)

    plt.tight_layout()
    fig.savefig(out_path, dpi=300, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    print(f"[FIGURA 2] Generada a 300 DPI en: {out_path}")


def generate_fig3_grad_and_lr(tel: dict[str, list[float]], out_path: Path) -> None:
    """Genera Figura 3: Evolución de la norma del gradiente L2 y tasa de aprendizaje."""
    plt.rcParams["font.sans-serif"] = ["DejaVu Sans", "Arial", "Helvetica"]
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.4, 4.4), dpi=300)
    fig.patch.set_facecolor("#FFFFFF")

    steps = tel["steps"]
    gnorms = tel["grad_norm"]
    lrs = [v * 1e4 for v in tel["lr"]]

    # Panel A: Grad Norm
    ax1.set_facecolor("#FFFFFF")
    ax1.plot(steps, gnorms, color="#C86D14", linewidth=1.7, label="Norma del gradiente (L2)", zorder=3)
    ax1.axhline(1.0, color=GREEN, linestyle="--", linewidth=1.15, label="Referencia de estabilidad (1,0)", zorder=2)

    peak_idx = int(np.argmax(gnorms))
    peak_step = steps[peak_idx]
    peak_val = gnorms[peak_idx]
    ax1.annotate(
        f"Pico inicial: {format_es(peak_val, 2)}\n(paso {peak_step})",
        xy=(peak_step, peak_val),
        xytext=(22, 17.8),
        fontsize=8.3,
        fontweight="bold",
        color=AMBER,
        arrowprops={"arrowstyle": "->", "color": AMBER, "lw": 1.0},
    )
    ax1.annotate(
        f"Cierre (paso 132): {format_es(gnorms[-1], 4)}",
        xy=(132, gnorms[-1]),
        xytext=(70, 6.8),
        fontsize=8.3,
        fontweight="bold",
        color=GREEN,
        bbox={"boxstyle": "round,pad=0.25", "facecolor": GREEN_BG, "edgecolor": GREEN_BORDER, "lw": 0.8},
        arrowprops={"arrowstyle": "->", "color": GREEN, "lw": 1.0},
    )
    ax1.set_title("(a) Estabilidad de la Norma del Gradiente", fontsize=10.2, fontweight="bold", color=TEXT_DARK, pad=8)
    ax1.set_xlabel("Paso global de optimización", fontsize=9.0, fontweight="bold", color=TEXT_DARK)
    ax1.set_ylabel("Norma euclidiana L2 del gradiente", fontsize=9.0, fontweight="bold", color=TEXT_DARK)
    ax1.set_xlim(0, 136)
    ax1.set_ylim(-0.4, 22.0)
    ax1.set_xticks([1, 28, 55, 82, 109, 132])
    ax1.grid(True, linestyle=":", alpha=0.55, color="#CFD8DC")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.legend(loc="upper right", frameon=True, facecolor="#FFFFFF", edgecolor="#CFD8DC", fontsize=8.0)

    # Panel B: Learning Rate
    ax2.set_facecolor("#FFFFFF")
    ax2.plot(steps, lrs, color=PURPLE, linewidth=2.0, label="Tasa de aprendizaje (× 10⁻⁴)", zorder=3)
    ax2.axvspan(1, 6, color="#EDE7F6", alpha=0.75, label="Warmup lineal (5 pasos)", zorder=1)
    ax2.annotate(
        "Máximo: 2,00 × 10⁻⁴\n(paso 6)",
        xy=(6, lrs[5]),
        xytext=(24, 1.85),
        fontsize=8.3,
        fontweight="bold",
        color=PURPLE,
        arrowprops={"arrowstyle": "->", "color": PURPLE, "lw": 1.0},
    )
    ax2.annotate(
        f"Decaimiento final:\n{format_es(tel['lr'][-1] * 1e6, 2)} × 10⁻⁶",
        xy=(132, lrs[-1]),
        xytext=(84, 0.55),
        fontsize=8.3,
        fontweight="bold",
        color=NAVY,
        bbox={"boxstyle": "round,pad=0.25", "facecolor": BLUE_BOX, "edgecolor": STEEL, "lw": 0.8},
        arrowprops={"arrowstyle": "->", "color": NAVY, "lw": 1.0},
    )
    ax2.set_title("(b) Programación de la Tasa de Aprendizaje", fontsize=10.2, fontweight="bold", color=TEXT_DARK, pad=8)
    ax2.set_xlabel("Paso global de optimización", fontsize=9.0, fontweight="bold", color=TEXT_DARK)
    ax2.set_ylabel("Tasa de aprendizaje (× 10⁻⁴)", fontsize=9.0, fontweight="bold", color=TEXT_DARK)
    ax2.set_xlim(0, 136)
    ax2.set_ylim(-0.08, 2.22)
    ax2.set_xticks([1, 28, 55, 82, 109, 132])
    ax2.yaxis.set_major_formatter(ScalarFormatter())
    ax2.grid(True, linestyle=":", alpha=0.55, color="#CFD8DC")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.legend(loc="upper right", frameon=True, facecolor="#FFFFFF", edgecolor="#CFD8DC", fontsize=8.0)

    plt.tight_layout(w_pad=2.4)
    fig.savefig(out_path, dpi=300, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    print(f"[FIGURA 3] Generada a 300 DPI en: {out_path}")


def _draw_box(
    ax,
    x: float,
    y: float,
    w: float,
    h: float,
    title: str,
    subtitle: str,
    facecolor: str,
    edgecolor: str,
    title_color: str,
    title_size: float = 8.9,
    sub_size: float = 7.7,
    title_y_ratio: float = 0.72,
    sub_y_ratio: float = 0.34,
) -> None:
    box = FancyBboxPatch(
        (x, y),
        w,
        h,
        boxstyle="round,pad=0.35,rounding_size=0.8",
        facecolor=facecolor,
        edgecolor=edgecolor,
        linewidth=1.35,
        zorder=3,
    )
    ax.add_patch(box)
    cx = x + w / 2.0
    ax.text(cx, y + h * title_y_ratio, title, ha="center", va="center", fontsize=title_size, fontweight="bold", color=title_color, zorder=4)
    ax.text(cx, y + h * sub_y_ratio, subtitle, ha="center", va="center", fontsize=sub_size, color=TEXT_DARK, linespacing=1.28, zorder=4)


def _draw_arrow(ax, start: tuple[float, float], end: tuple[float, float], color: str, lw: float = 1.45, bidirectional: bool = False) -> None:
    style = "<|-|>,head_length=5.2,head_width=3.0" if bidirectional else "-|>,head_length=5.2,head_width=3.0"
    arr = FancyArrowPatch(
        start,
        end,
        arrowstyle=style,
        color=color,
        linewidth=lw,
        shrinkA=0,
        shrinkB=0,
        zorder=5,
    )
    ax.add_patch(arr)


def _draw_orthogonal_tunnel(ax, pts: list[tuple[float, float]], color: str, lw: float = 1.45) -> None:
    """Dibuja una ruta ortogonal bidireccional que esquiva cajas interiores."""
    xs = [p[0] for p in pts]
    ys = [p[1] for p in pts]
    ax.plot(xs, ys, color=color, linewidth=lw, solid_capstyle="round", solid_joinstyle="round", zorder=5)
    _draw_arrow(ax, pts[1], pts[0], color=color, lw=lw)
    _draw_arrow(ax, pts[-2], pts[-1], color=color, lw=lw)


def generate_fig4_arch_4_layers(out_path: Path) -> None:
    """Genera Figura 4: Diagrama oficial de 4 capas de la plataforma SipánGPT (anonimizado)."""
    plt.rcParams["font.sans-serif"] = ["DejaVu Sans", "Arial", "Helvetica"]
    fig, ax = plt.subplots(figsize=(13.6, 8.2), dpi=300)
    fig.patch.set_facecolor("#FFFFFF")
    ax.set_facecolor("#FFFFFF")
    ax.set_xlim(0, 102)
    ax.set_ylim(0, 64)
    ax.axis("off")

    def layer_band(y: float, h: float, label: str, bg: str, border: str, tag_color: str) -> None:
        band = FancyBboxPatch(
            (2.0, y),
            94.5,
            h,
            boxstyle="round,pad=0.25,rounding_size=0.9",
            facecolor=bg,
            edgecolor=border,
            linewidth=1.25,
            zorder=1,
        )
        ax.add_patch(band)
        pill = FancyBboxPatch(
            (3.2, y + h - 3.0),
            35.5,
            2.3,
            boxstyle="round,pad=0.15,rounding_size=0.5",
            facecolor=tag_color,
            edgecolor=tag_color,
            linewidth=0.8,
            zorder=3,
        )
        ax.add_patch(pill)
        ax.text(20.95, y + h - 1.85, label, ha="center", va="center", fontsize=8.3, fontweight="bold", color="#FFFFFF", zorder=4)

    # CAPA 1: Cloudflare Edge (y = 51.2..62.4)
    layer_band(51.2, 11.2, "CAPA 1 · Borde y Seguridad Perimetral", "#EEF4FA", STEEL, NAVY)
    _draw_box(
        ax, 4.5, 52.4, 26.5, 6.2,
        "Usuarios Institucionales",
        "Estudiantes, docentes y personal admin.\nNavegador web vía HTTPS (sipangpt.com)",
        "#FFFFFF", STEEL, NAVY, title_size=8.6, sub_size=7.4, title_y_ratio=0.69, sub_y_ratio=0.31,
    )
    _draw_arrow(ax, (31.5, 55.5), (36.5, 55.5), NAVY, bidirectional=True)
    _draw_box(
        ax, 37.0, 52.4, 57.0, 6.2,
        "Cloudflare Edge Network (DNS + Reverse Proxy + SSL/TLS)",
        "Resolución autoritativa | Cifrado SSL/TLS Full Strict | Terminación TLS en el borde\nMitigación DDoS y enrutamiento seguro hacia el servidor de aplicación y túnel privado",
        "#FFFFFF", STEEL, STEEL, title_size=8.7, sub_size=7.4, title_y_ratio=0.69, sub_y_ratio=0.31,
    )

    # CAPA 2: VPS OVHcloud Docker (y = 31.8..48.2)
    layer_band(31.8, 16.4, "CAPA 2 · Producción Contenerizada (VPS OVHcloud)", "#F0F8F4", GREEN_BORDER, GREEN)
    ax.text(67.2, 46.3, "Ubuntu 22.04 LTS · 2 vCores · 4 GB RAM · 40 GB SSD · Backups automatizados", ha="center", va="center", fontsize=7.6, style="italic", color=GREEN, zorder=4)

    _draw_box(
        ax, 4.5, 33.2, 42.5, 10.6,
        "Contenedor Web: app (Docker / node:22-alpine)",
        "Next.js 16.3.1 (output: standalone) + React 19 + Vercel AI SDK v7\nAPI REST /api/chat (SSE) | Motor Sipán-STAIR (ToC + Float32Array KNN + BM25 + RRF)\nControl RBAC (NextAuth v5 + proxy.ts) | Usuario no privilegiado nextjs (UID 1001)",
        "#FFFFFF", GREEN_BORDER, GREEN, title_size=8.7, sub_size=7.05, title_y_ratio=0.78, sub_y_ratio=0.36,
    )
    _draw_arrow(ax, (47.5, 38.5), (53.5, 38.5), GREEN, bidirectional=True)
    ax.text(50.5, 40.5, "Red interna\nDocker", ha="center", va="center", fontsize=6.9, color=GREEN, fontweight="bold", zorder=5)

    _draw_box(
        ax, 54.0, 33.2, 40.0, 10.6,
        "Contenedor Base de Datos: db-prod",
        "PostgreSQL 16 + Extensión pgvector (CREATE EXTENSION vector)\nTablas Prisma 7.9.1: Document (tocTree JSONB), DocumentChunk,\nConversation, Message, MessageCitation, TokenUsageLog y UserUsage",
        "#FFFFFF", GREEN_BORDER, GREEN, title_size=8.7, sub_size=7.35, title_y_ratio=0.78, sub_y_ratio=0.36,
    )

    # Flechas entre capas (sin cruzar dentro de ningún bloque)
    _draw_arrow(ax, (25.75, 51.0), (25.75, 48.5), NAVY, bidirectional=True)
    _draw_arrow(ax, (25.75, 31.6), (25.75, 29.0), STEEL, bidirectional=True)

    # Túnel cifrado Zero Trust por el carril exterior derecho (x=99.0) sin cruzar Capa 2
    _draw_orthogonal_tunnel(
        ax,
        [(94.5, 55.5), (99.0, 55.5), (99.0, 21.4), (94.5, 21.4)],
        color=AMBER,
        lw=1.55,
    )
    ax.text(
        99.0,
        38.5,
        "Túnel Zero Trust\n(Cloudflare Tunnel)",
        ha="center",
        va="center",
        rotation=90,
        fontsize=7.3,
        color=AMBER,
        fontweight="bold",
        bbox={"boxstyle": "round,pad=0.22", "facecolor": "#FFFFFF", "edgecolor": AMBER_BORDER, "lw": 0.8},
        zorder=6,
    )

    # CAPA 3: Inferencia Híbrida (y = 16.6..28.8)
    layer_band(16.6, 12.2, "CAPA 3 · Inferencia Híbrida (Nube + Borde)", "#FDF8F0", AMBER_BORDER, AMBER)
    _draw_box(
        ax, 4.5, 17.8, 42.5, 7.2,
        "Rama B (Nube): Google Gemini API",
        "Generación RAG: gemini-4-hydrogen (thinking: low) y gemini-3.1-flash-lite\nEmbeddings densos: gemini-embedding-2 | Ingesta OCR: Files API + PDF",
        "#FFFFFF", STEEL, NAVY, title_size=8.6, sub_size=7.15, title_y_ratio=0.72, sub_y_ratio=0.32,
    )
    _draw_box(
        ax, 54.0, 17.8, 40.0, 7.2,
        "Rama A (Borde / Edge): Mac Mini M4 + Ollama",
        "Hardware: Apple M4 (10 núcleos, 16 GB RAM unificada, aceleración Metal)\nModelo GGUF Q4_K_M (~3,41 GB) | Exposición: ai-desa.sipangpt.com",
        "#FFF8ED", AMBER, AMBER, title_size=8.6, sub_size=7.35, title_y_ratio=0.72, sub_y_ratio=0.32,
    )

    # CAPA 4: CI/CD + Desarrollo (y = 1.8..13.8)
    layer_band(1.8, 12.0, "CAPA 4 · CI/CD y Entorno de Desarrollo", "#F6F2FC", PURPLE_BORDER, PURPLE)
    _draw_box(
        ax, 4.5, 3.0, 60.5, 7.0,
        "Pipeline Automatizado: GitHub Actions y GitHub Container Registry (GHCR)",
        "Disparador en ramas main / feature/V2 y etiquetas v*.*.* → Compilación Dockerfile multietapa\nPublicación en ghcr.io → Despliegue SSH en VPS (compose pull/up, pg_isready, pgvector y prisma db push)",
        "#FFFFFF", PURPLE_BORDER, PURPLE, title_size=8.6, sub_size=7.3, title_y_ratio=0.72, sub_y_ratio=0.32,
    )
    _draw_box(
        ax, 67.5, 3.0, 26.5, 7.0,
        "Desarrollo Aislado: Neon DB",
        "PostgreSQL Serverless aislado\npara pruebas, esquemas Prisma\ny validación pre-producción",
        "#FFFFFF", PURPLE_BORDER, PURPLE, title_size=8.6, sub_size=7.3, title_y_ratio=0.72, sub_y_ratio=0.32,
    )

    # Flecha CI/CD -> Capa 2 pasando por el pasillo central x=50.5 (libre de texto en Capa 3)
    _draw_arrow(ax, (50.5, 14.0), (50.5, 31.6), PURPLE, bidirectional=False)
    ax.text(
        52.0,
        15.1,
        "Despliegue SSH continuo",
        ha="left",
        va="center",
        fontsize=7.1,
        color=PURPLE,
        fontweight="bold",
        zorder=5,
    )

    plt.tight_layout(pad=0.3)
    fig.savefig(out_path, dpi=300, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    print(f"[FIGURA 4] Generada a 300 DPI en: {out_path}")


def export_clean_screenshot(src_path: Path, out_path: Path) -> None:
    """Exporta una captura limpia a formato PNG sin alterar sus píxeles ni dimensiones."""
    assert src_path.exists(), f"Falta captura limpia de UI: {src_path}"
    im = Image.open(src_path).convert("RGB")
    im.save(out_path, format="PNG", dpi=(300, 300))
    print(f"[SCREENSHOT LIMPIO] {out_path.name} ({im.size[0]}x{im.size[1]} @ 300 DPI)")


def export_ui_screenshots() -> None:
    """Exporta las Figuras 5, 6 y 7 desde las capturas anonimizadas de origen."""
    ui_mapping = [
        ("media_1795321440868_23d826a5.jpg", "figura_5_ui_chat_citas.png"),
        ("media_1795321137995_f836388d.jpg", "figura_6_ui_admin_ingesta.png"),
        ("media_1795321044204_e303cdf0.jpg", "figura_7_ui_politicas_rag.png"),
    ]
    for src_name, out_name in ui_mapping:
        export_clean_screenshot(UI_UPLOAD_DIR / src_name, FIG_DIR / out_name)


def _plot_horizontal_comparison(
    mods_order: list[str],
    ft_vals: list[float],
    rag_vals: list[float],
    decimals: int,
    suffix: str,
    title: str,
    xlabel: str,
    xlim: tuple[float, float],
    out_name: str,
    xtick_locs: list[float] | None = None,
    xtick_labels: list[str] | None = None,
) -> None:
    """Renderiza un gráfico de barras horizontales comparativo a 300 DPI con coma decimal."""
    fig, ax = plt.subplots(figsize=(10, 6), dpi=300)
    y_pos = np.arange(len(mods_order))[::-1]
    bar_h = 0.36

    bars_ft = ax.barh(
        y_pos + bar_h / 2,
        ft_vals,
        height=bar_h,
        color="#D9534F",
        label="Gemma-4 Fine-Tuned",
        edgecolor="white",
        linewidth=0.6,
        zorder=3,
    )
    bars_rag = ax.barh(
        y_pos - bar_h / 2,
        rag_vals,
        height=bar_h,
        color="#0275D8",
        label="Sipán-STAIR (RAG)",
        edgecolor="white",
        linewidth=0.6,
        zorder=3,
    )

    x_span = xlim[1] - xlim[0]
    offset = x_span * 0.012
    for bars, vals in ((bars_ft, ft_vals), (bars_rag, rag_vals)):
        for bar, val in zip(bars, vals):
            lbl = f"{val:.{decimals}f}".replace(".", ",") + suffix
            ax.text(
                bar.get_width() + offset,
                bar.get_y() + bar.get_height() / 2,
                lbl,
                va="center",
                ha="left",
                fontsize=9.5,
                fontweight="bold",
                color=TEXT_DARK,
                zorder=4,
            )

    ax.set_yticks(y_pos)
    ax.set_yticklabels(mods_order, fontsize=10, color=TEXT_DARK)
    ax.set_ylabel("Módulo Evaluado", fontsize=11, fontweight="bold", color=TEXT_DARK)
    ax.set_xlabel(xlabel, fontsize=11, fontweight="bold", color=TEXT_DARK)
    ax.set_xlim(*xlim)
    if xtick_locs is not None:
        ax.xaxis.set_major_locator(FixedLocator(xtick_locs))
    if xtick_labels is not None:
        ax.xaxis.set_major_formatter(FixedFormatter(xtick_labels))
    ax.tick_params(axis="x", labelsize=9.5, colors=TEXT_DARK)

    ax.grid(axis="x", linestyle="--", alpha=0.45, color="#BDBDBD", zorder=0)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#888888")
    ax.spines["bottom"].set_color("#888888")

    ax.legend(
        loc="lower center",
        bbox_to_anchor=(0.5, 1.01),
        ncol=2,
        frameon=True,
        edgecolor="#CCCCCC",
        facecolor="white",
        fontsize=9.5,
    )
    ax.set_title(title, fontsize=12.5, fontweight="bold", color=TEXT_DARK, pad=34)

    fig.tight_layout()
    out_path = FIG_DIR / out_name
    fig.savefig(out_path, dpi=300, bbox_inches="tight", pad_inches=0.2)
    plt.close(fig)
    print(f"[FIGURA 300 DPI] {out_name}")


def generate_tanda4_and_jev_charts() -> None:
    """Regenera a 300 DPI las Figuras 8 a 11 desde resultados JSON/Excel con coma decimal."""
    tanda4_dir = BENCHMARK_DATA_DIR / "tanda_4"
    tanda1_dir = BENCHMARK_DATA_DIR / "tanda_1"
    xlsx_path = tanda4_dir / "banco_pruebas_50.xlsx"
    judge_path = tanda4_dir / "judge_evaluations_cache.json"
    ft_run_path = tanda4_dir / "run_gemma4_finetuned.json"
    rag_run_path = tanda4_dir / "run_sipan_stair_rag.json"
    jev_path = tanda1_dir / "jev_evaluations_cache.json"
    for p in (xlsx_path, judge_path, ft_run_path, rag_run_path, jev_path):
        assert p.exists(), f"Falta archivo fuente benchmark: {p}"

    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    ws = wb.active
    cases = [(int(r[0]), str(r[1])) for r in ws.iter_rows(min_row=2, values_only=True) if r[0] is not None]
    wb.close()

    with open(judge_path, encoding="utf-8") as fh:
        judge_cache = json.load(fh)
    with open(ft_run_path, encoding="utf-8") as fh:
        ft_run = json.load(fh)
    with open(rag_run_path, encoding="utf-8") as fh:
        rag_run = json.load(fh)
    with open(jev_path, encoding="utf-8") as fh:
        jev_cache = json.load(fh)

    pts_map = {"C": 1.0, "P": 0.5, "I": 0.0}
    mods_order = [
        "Matrícula y Registros",
        "Campus Virtual y Aprendizaje",
        "Pagos y Cobranzas",
        "Biblioteca Virtual",
        "Normativa y Trámites",
    ]

    t4_acc_ft, t4_acc_rag = [], []
    t4_lat_ft, t4_lat_rag = [], []
    jev_acc_ft, jev_acc_rag = [], []
    jev_qual_ft, jev_qual_rag = [], []

    for mod in mods_order:
        ids = [cid for cid, m in cases if m == mod]
        n = len(ids)
        t4_acc_ft.append(round(100.0 * sum(pts_map[judge_cache[f"case_{cid}_ft"]["veredicto"]] for cid in ids) / n, 2))
        t4_acc_rag.append(round(100.0 * sum(pts_map[judge_cache[f"case_{cid}_rag"]["veredicto"]] for cid in ids) / n, 2))
        t4_lat_ft.append(round(sum(ft_run[cid - 1]["tiempo_total_ms"] / 1000.0 for cid in ids) / n, 2))
        t4_lat_rag.append(round(sum(rag_run[cid - 1]["tiempo_total_ms"] / 1000.0 for cid in ids) / n, 2))
        jev_acc_ft.append(round(100.0 * sum(pts_map[jev_cache[f"case_{cid}_ft"]["veredicto_choice"]] for cid in ids) / n, 2))
        jev_acc_rag.append(round(100.0 * sum(pts_map[jev_cache[f"case_{cid}_rag"]["veredicto_choice"]] for cid in ids) / n, 2))
        jev_qual_ft.append(round(sum(jev_cache[f"case_{cid}_ft"]["calidad_score"] for cid in ids) / n, 2))
        jev_qual_rag.append(round(sum(jev_cache[f"case_{cid}_rag"]["calidad_score"] for cid in ids) / n, 2))

    _plot_horizontal_comparison(
        mods_order=mods_order,
        ft_vals=t4_acc_ft,
        rag_vals=t4_acc_rag,
        decimals=2,
        suffix="%",
        title="Exactitud Fáctica Comparada por Módulo Académico (50 Preguntas)",
        xlabel="Exactitud (%)",
        xlim=(0.0, 115.0),
        out_name="figura_8_exactitud_comparada_t4.png",
        xtick_locs=[0, 20, 40, 60, 80, 100],
    )
    _plot_horizontal_comparison(
        mods_order=mods_order,
        ft_vals=t4_lat_ft,
        rag_vals=t4_lat_rag,
        decimals=2,
        suffix=" s",
        title="Latencia Media de Inferencia por Módulo Académico (Segundos)",
        xlabel="Tiempo de Respuesta Promedio (Segundos)",
        xlim=(0.0, 60.0),
        out_name="figura_9_latencia_boxplots_t4.png",
        xtick_locs=[0, 10, 20, 30, 40, 50, 60],
    )
    _plot_horizontal_comparison(
        mods_order=mods_order,
        ft_vals=jev_acc_ft,
        rag_vals=jev_acc_rag,
        decimals=2,
        suffix="%",
        title="Exactitud Calibrada por Módulo Académico (TypeSafe AI Jev System One)",
        xlabel="Exactitud Calibrada (%)",
        xlim=(0.0, 105.0),
        out_name="figura_10_jev_exactitud.png",
        xtick_locs=[0, 20, 40, 60, 80, 100],
    )
    _plot_horizontal_comparison(
        mods_order=mods_order,
        ft_vals=jev_qual_ft,
        rag_vals=jev_qual_rag,
        decimals=2,
        suffix="",
        title="Calidad Técnica Media por Módulo Académico (Escala 0 a 3 - Jev)",
        xlabel="Calidad Técnica Media (Puntos de 0,0 a 3,0)",
        xlim=(0.0, 3.12),
        out_name="figura_11_jev_calidad_tecnica.png",
        xtick_locs=[0.0, 0.5, 1.0, 1.5, 2.0, 2.5, 3.0],
        xtick_labels=["0,0", "0,5", "1,0", "1,5", "2,0", "2,5", "3,0"],
    )


def prepare_tanda10_figures() -> None:
    """Prepara las Figuras 8, 9 y 10 de tanda_10 a 300 DPI con coma decimal española."""
    t10_fig_dir = BENCHMARK_DATA_DIR.parent / "figures" / "tanda_10"
    if not t10_fig_dir.exists():
        t10_fig_dir = Path(
            r"F:\TRABAJOS\TESIS\V2\codigo_para_evaluar_sipangpt_benchmark\reports\figures\tanda_10"
        )
    src8 = t10_fig_dir / "curva_exactitud_comparada.png"
    src9 = t10_fig_dir / "latencia_boxplots.png"
    assert src8.exists(), f"Falta Figura 8 fuente: {src8}"
    assert src9.exists(), f"Falta Figura 9 fuente: {src9}"

    dst8 = FIG_DIR / "figura_8_exactitud_comparada_t10.png"
    dst9 = FIG_DIR / "figura_9_latencia_boxplots_t10.png"
    shutil.copyfile(src8, dst8)
    shutil.copyfile(src9, dst9)
    print(f"[FIGURA 8] Copiada a 300 DPI en: {dst8}")
    print(f"[FIGURA 9] Copiada a 300 DPI en: {dst9}")

    # Figura 10: Evolución Tanda 5 -> Tanda 10 bajo juez ciego gpt-6.2-astra
    plt.rcParams["font.sans-serif"] = ["DejaVu Sans", "Arial", "Helvetica"]
    fig, ax = plt.subplots(figsize=(10.4, 5.2), dpi=300)
    fig.patch.set_facecolor("#FFFFFF")
    ax.set_facecolor("#FFFFFF")

    labels = [
        "Tanda 5\nBaseline\ngemini-4-hydrogen",
        "Tanda 6\nMultiturno +\ntopK = 8",
        "Tanda 7\nKNN RAM + BM25\n+ RRF + vecinos",
        "Tanda 8\nOCR visual +\nanti-recitación",
        "Tanda 9\nFiltro resol. +\ndiversidad",
        "Tanda 10\nAnti-contam. +\nauditoría OCR",
    ]
    rag_vals = [38.00, 45.00, 57.00, 67.00, 72.00, 77.00]
    xs = np.arange(len(labels))

    bars = ax.bar(
        xs,
        rag_vals,
        width=0.52,
        color="#0275D8",
        edgecolor="white",
        linewidth=0.8,
        label="Sipán-STAIR (RAG) — Juez gpt-6.2-astra",
        zorder=2,
    )
    ax.plot(
        xs,
        rag_vals,
        color=NAVY,
        marker="o",
        markersize=5.5,
        linewidth=1.8,
        zorder=4,
    )
    for x, val in zip(xs, rag_vals):
        ax.text(
            x,
            val + 2.4,
            f"{val:.2f}%".replace(".", ","),
            ha="center",
            va="bottom",
            fontsize=9.3,
            fontweight="bold",
            color=NAVY,
            zorder=5,
        )

    ax.axhline(
        2.00,
        color="#D9534F",
        linestyle="--",
        linewidth=1.7,
        label="Gemma-4 Fine-Tuned (línea base constante: 2,00%)",
        zorder=3,
    )
    ax.text(
        len(labels) - 0.18,
        4.2,
        "2,00%",
        ha="right",
        va="bottom",
        fontsize=8.6,
        fontweight="bold",
        color="#B52B27",
        bbox={"boxstyle": "round,pad=0.18", "facecolor": "#FFFFFF", "edgecolor": "#D9534F", "lw": 0.7},
        zorder=5,
    )

    ax.set_xlim(-0.55, len(labels) - 0.10)
    ax.set_xticks(xs)
    ax.set_xticklabels(labels, fontsize=8.4, color=TEXT_DARK)
    ax.set_ylabel("Exactitud Fáctica Global (%)", fontsize=10.2, fontweight="bold", color=TEXT_DARK)
    ax.set_ylim(0, 95)
    ax.set_yticks([0, 20, 40, 60, 80])
    ax.yaxis.set_major_formatter(FixedFormatter(["0%", "20%", "40%", "60%", "80%"]))
    ax.tick_params(axis="y", labelsize=9.2, colors=TEXT_DARK)
    ax.grid(axis="y", linestyle="--", alpha=0.45, color="#BDBDBD", zorder=0)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color("#888888")
    ax.spines["bottom"].set_color("#888888")

    ax.legend(
        loc="lower center",
        bbox_to_anchor=(0.5, 1.01),
        ncol=2,
        frameon=True,
        edgecolor="#CCCCCC",
        facecolor="white",
        fontsize=9.0,
    )
    ax.set_title(
        "Evolución Incremental de Exactitud Fáctica bajo Juez Ciego gpt-6.2-astra (Tandas 5 a 10)",
        fontsize=11.6,
        fontweight="bold",
        color=TEXT_DARK,
        pad=34,
    )

    fig.tight_layout()
    out10 = FIG_DIR / "figura_10_evolucion_tandas_5_10.png"
    fig.savefig(out10, dpi=300, bbox_inches="tight", pad_inches=0.2, facecolor="#FFFFFF")
    plt.close(fig)
    print(f"[FIGURA 10] Generada a 300 DPI en: {out10}")


def main() -> None:
    """Ejecuta la generación y preparación integral de las Figuras 2 a 10."""
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    if "--only-tanda10" in sys.argv[1:]:
        generate_fig4_arch_4_layers(FIG_DIR / "figura_4_arquitectura_4_capas.png")
        prepare_tanda10_figures()
        return
    if "--only-benchmark" in sys.argv[1:]:
        generate_tanda4_and_jev_charts()
        return
    if "--only-ui" in sys.argv[1:]:
        export_ui_screenshots()
        return
    assert TRAINER_STATE_PATH.exists(), f"No existe trainer_state.json: {TRAINER_STATE_PATH}"

    tel = load_trainer_telemetry(TRAINER_STATE_PATH)
    generate_fig2_loss_curves(tel, FIG_DIR / "figura_2_curvas_perdida_lora.png")
    generate_fig3_grad_and_lr(tel, FIG_DIR / "figura_3_gradiente_y_lr_lora.png")
    generate_fig4_arch_4_layers(FIG_DIR / "figura_4_arquitectura_4_capas.png")

    export_ui_screenshots()
    prepare_tanda10_figures()


if __name__ == "__main__":
    main()
