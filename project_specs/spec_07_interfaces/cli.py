# -*- coding: utf-8 -*-
"""Упрощённый CLI для PrezAI.

Новые пользовательские режимы:
- virtuoso: приоритет типовым слайдам ГБС, но с проверкой подходящих слайдов шаблона
- basic_minimum: приоритет слайдам шаблона, затем fallback в ГБС
"""

import argparse
import os
import tempfile
import time

from project_specs.spec_01_orchestration.prezAI import create_presentation_from_docx, create_presentations_dual, cleanup_temp_images


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--docx", required=True, help="Путь к DOCX")
    ap.add_argument("--out", required=True, help="Путь для PPTX")
    ap.add_argument("--template", default="", help="PPTX шаблон (опц.)")
    ap.add_argument("--templates-dir", default="templates", help="Папка с предустановленными шаблонами")

    ap.add_argument("--extract-images", action="store_true", default=True, help="Извлекать изображения из DOCX")
    ap.add_argument("--no-extract-images", action="store_false", dest="extract_images")
    ap.add_argument("--use-markers", action="store_true", default=True, help="Использовать маркеры [IMG_#]")
    ap.add_argument("--no-markers", action="store_false", dest="use_markers")
    ap.add_argument("--by-sections", action="store_true", help="Экономия токенов: генерировать по разделам")
    ap.add_argument("--section", default="", help="Фильтр по заголовку раздела")
    ap.add_argument(
        "--font-family",
        default=os.getenv("PREZAI_FONT_FAMILY", "auto"),
        help="Шрифт презентации: auto или конкретное имя шрифта",
    )
    ap.add_argument("--max-slides", type=int, default=12, help="Максимум слайдов")
    args = ap.parse_args()

    plan_file = os.path.join(tempfile.gettempdir(), f"temp_plan_{int(time.time())}.json")
    slides, imgs = create_presentation_from_docx(
        args.docx,
        plan_file,
        extract_images=args.extract_images,
        use_markers=args.use_markers,
        by_sections=args.by_sections,
        section_filter=args.section,
        max_total_slides=args.max_slides,
        template_path=args.template if args.template else None,
    )
    if not slides:
        print("❌ Не удалось создать план.")
        return 2

    os.environ["PREZAI_FONT_FAMILY"] = args.font_family

    result = create_presentations_dual(
        plan_file_path=plan_file,
        template_path=args.template if args.template else None,
        output_pptx_path=args.out,
        templates_dir=args.templates_dir,
        auto_pick_template=False,
        font_family=args.font_family,
    )
    ok = bool(result.get('ok'))

    try:
        if imgs:
            cleanup_temp_images(imgs)
    except Exception:
        pass
    try:
        os.remove(plan_file)
    except Exception:
        pass

    if ok:
        print("✅ Готово:")
        print(f"  БМ: {result.get('outputs',{}).get('basic_minimum','')}")
        print(f"  В : {result.get('outputs',{}).get('virtuoso','')}")
        return 0
    print("❌ Ошибка при создании PPTX (смотри логи выше)")
    return 3


if __name__ == "__main__":
    raise SystemExit(main())
