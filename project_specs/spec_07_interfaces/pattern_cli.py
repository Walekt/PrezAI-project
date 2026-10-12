# -*- coding: utf-8 -*-
"""CLI for reverse-engineering human-made presentations.

Examples:
  python pattern_cli.py analyze --pptx deck1.pptx deck2.pptx --out-dir reports
  python pattern_cli.py compare --docx "Джон Локк.docx" --pptx "джон локк (2).pptx" --out-dir reports
"""

from __future__ import annotations

import argparse
from pathlib import Path
import sys

def _require_prezai_pattern_api():
    from project_specs.spec_01_orchestration import prezAI as prez_module
    required = [
        "analyze_pptx_patterns",
        "synthesize_multi_deck_patterns",
        "save_report_json",
        "render_deck_report_markdown",
        "render_multi_report_markdown",
        "compare_docx_to_pptx",
        "save_alignment_json",
        "render_alignment_markdown",
    ]
    missing = [name for name in required if not hasattr(prez_module, name)]
    if missing:
        raise RuntimeError(
            "Pattern CLI requires missing PrezAI API functions: " + ", ".join(missing)
        )
    return prez_module


def _write_text(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding="utf-8")


def cmd_analyze(args) -> int:
    prez_module = _require_prezai_pattern_api()
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    reports = []
    for p in args.pptx:
        rep = prez_module.analyze_pptx_patterns(p)
        reports.append(rep)
        stem = Path(p).stem
        prez_module.save_report_json(rep, str(out_dir / f"{stem}.patterns.json"))
        _write_text(out_dir / f"{stem}.patterns.md", prez_module.render_deck_report_markdown(rep))
        print(f"✅ analyzed: {p}")

    if len(reports) >= 2:
        synth = prez_module.synthesize_multi_deck_patterns(reports)
        prez_module.save_report_json(synth, str(out_dir / "_synthesis.patterns.json"))
        _write_text(out_dir / "_synthesis.patterns.md", prez_module.render_multi_report_markdown(synth))
        print("✅ synthesis written")
    return 0


def cmd_compare(args) -> int:
    prez_module = _require_prezai_pattern_api()
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    rep = prez_module.compare_docx_to_pptx(args.docx, args.pptx)
    stem = f"{Path(args.docx).stem}__vs__{Path(args.pptx).stem}"
    prez_module.save_alignment_json(rep, str(out_dir / f"{stem}.alignment.json"))
    _write_text(out_dir / f"{stem}.alignment.md", prez_module.render_alignment_markdown(rep))
    print(f"✅ compare done: {args.docx} vs {args.pptx}")
    return 0


def build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(description="PrezAI Pattern Mining — анализ паттернов слайдов")
    sp = ap.add_subparsers(dest="cmd", required=True)

    ap_an = sp.add_parser("analyze", help="Проанализировать 1+ PPTX и извлечь паттерны")
    ap_an.add_argument("--pptx", nargs="+", required=True, help="Список PPTX")
    ap_an.add_argument("--out-dir", default="pattern_reports", help="Папка для отчётов")
    ap_an.set_defaults(func=cmd_analyze)

    ap_cmp = sp.add_parser("compare", help="Сравнить DOCX и PPTX (сжатие/сценарий/соответствие)")
    ap_cmp.add_argument("--docx", required=True)
    ap_cmp.add_argument("--pptx", required=True)
    ap_cmp.add_argument("--out-dir", default="pattern_reports")
    ap_cmp.set_defaults(func=cmd_compare)

    return ap


def main() -> int:
    ap = build_parser()
    args = ap.parse_args()
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
