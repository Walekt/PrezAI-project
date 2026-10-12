import json
import tempfile
from pathlib import Path

from project_specs.spec_01_orchestration.prezAI import create_presentation


PLAN = {
    "slides": [
        {"title": "Демо", "slide_type": "title", "content": "Локальная проверка рендера"},
        {"title": "Идея", "slide_type": "regular", "content": "Это тестовая презентация для проверки совместимости python-pptx и разметки текста."},
        {"title": "Пункты", "slide_type": "bullet_list", "bullets": ["Пункт 1", "Пункт 2", "Пункт 3"]},
        {"title": "Спасибо за внимание", "slide_type": "thanks", "content": "Вопросы?"},
    ]
}


def main() -> int:
    tmp = Path(tempfile.gettempdir()) / 'prezai_smoke_plan.json'
    tmp.write_text(json.dumps(PLAN, ensure_ascii=False, indent=2), encoding='utf-8')
    ok = create_presentation(plan_file_path=str(tmp), output_pptx_path='smoke_test_output.pptx')
    print('OK' if ok else 'FAIL')
    return 0 if ok else 1


if __name__ == '__main__':
    raise SystemExit(main())
