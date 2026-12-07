"""
Escáner agnóstico de carpetas de evidencia científica (`evidencia.json`).
Versión parametrizada sin rutas de usuario fijas.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path


def scan_evidence_outputs(outputs_dir: Path) -> dict:
    """Escanea subdirectorios en `outputs_dir` buscando `evidencia.json` y resume hallazgos."""
    if not outputs_dir.exists():
        raise FileNotFoundError(f"No existe el directorio de salidas: {outputs_dir}")

    folders = sorted([p for p in outputs_dir.iterdir() if p.is_dir()], key=lambda p: p.name)
    results = []

    for folder in folders:
        ev_path = folder / "evidencia.json"
        num_conservadas = 0
        approved_info: list[str] = []
        question = ""
        seccion = ""

        if ev_path.exists():
            try:
                data = json.loads(ev_path.read_text(encoding="utf-8"))
                question = data.get("tema_investigacion", "") or data.get("pregunta_investigacion", "")
                seccion = data.get("seccion_tesis", "")
                conservadas = data.get("evidencias_conservadas", [])
                num_conservadas = len(conservadas)
                for art in conservadas:
                    cita = art.get("cita_narrativa", "") or art.get("autor_ano", "") or art.get("titulo", "")
                    approved_info.append(cita)
            except Exception as e:
                approved_info.append(f"Error: {e}")

        results.append(
            {
                "folder": folder.name,
                "seccion": seccion,
                "question": question,
                "num": num_conservadas,
                "approved": approved_info,
            }
        )

    return {
        "total": len(results),
        "approved_folders": sum(1 for r in results if r["num"] > 0),
        "empty_folders": sum(1 for r in results if r["num"] == 0),
        "results": results,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Escanea carpetas de outputs con archivos evidencia.json.")
    parser.add_argument("--outputs-dir", required=True, help="Ruta al directorio de outputs de búsqueda de papers.")
    args = parser.parse_args(argv)

    summary = scan_evidence_outputs(Path(args.outputs_dir).expanduser().resolve())
    print(f"Total folders: {summary['total']}\n")
    for r in summary["results"]:
        if r["num"] > 0:
            print(f"[OK] [{r['seccion']}] ({r['num']} papers) | {r['folder']}")
            for a in r["approved"]:
                print(f"     -> {a}")
        else:
            print(f"[VACIO] [{r['seccion']}] (0 papers) | {r['folder']}")

    print(
        f"\nSummary: {summary['approved_folders']} folders WITH approved papers, "
        f"{summary['empty_folders']} folders EMPTY (below threshold)."
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
