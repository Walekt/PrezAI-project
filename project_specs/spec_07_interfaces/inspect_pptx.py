# -*- coding: utf-8 -*-
"""Диагностика PPTX (Блок A + H).

Примеры:
  python inspect_pptx.py --pptx out.pptx --dump
  python inspect_pptx.py --pptx out.pptx --scan

Флаги:
  --dump  печатает shapes по каждому слайду
  --scan  ищет «чужие домены» (Qt/Парето/T1/сек и т.п.)
"""

import argparse
from pptx import Presentation

from project_specs.spec_01_orchestration.prezAI import debug_dump_slide, scan_pptx_for_forbidden_terms


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--dump", action="store_true")
    ap.add_argument("--scan", action="store_true")
    args = ap.parse_args()

    prs = Presentation(args.pptx)

    if args.dump:
        for i, s in enumerate(prs.slides, start=1):
            debug_dump_slide(s, i)

    if args.scan:
        hits = scan_pptx_for_forbidden_terms(args.pptx)
        if not hits:
            print("✅ Ничего подозрительного не найдено")
        else:
            print("🚨 Найдены подозрительные фрагменты:")
            for h in hits:
                print(f"- slide {h['slide']} ({h['where']}): …{h['fragment']}…")

    if not args.dump and not args.scan:
        print(f"Slides: {len(prs.slides)}")
        print("Подсказка: добавьте --dump или --scan")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
