from docx import Document
from docx.shared import Pt, RGBColor
from pathlib import Path
import os
import re
from typing import Iterable, Tuple


_NS = {
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'pic': 'http://schemas.openxmlformats.org/drawingml/2006/picture',
}


def _run_image_count(run) -> int:
    """Считает изображения внутри run.

    Берём a:blip как основной источник истины, потому что pic:pic встречается
    не во всех вариантах представления рисунков в DOCX.
    """
    try:
        blips = run.element.findall('.//a:blip', namespaces=_NS)
        if blips:
            return len(blips)
    except Exception:
        pass
    try:
        pics = run.element.findall('.//pic:pic', namespaces=_NS)
        if pics:
            return len(pics)
    except Exception:
        pass
    return 0


def _iter_all_paragraphs(doc: Document):
    for paragraph in doc.paragraphs:
        yield paragraph
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    yield paragraph


def _insert_marker_after_run(paragraph, run, marker_text: str, size_pt: int = 10):
    new_run = paragraph.add_run(marker_text)
    try:
        run._element.addnext(new_run._element)
    except Exception:
        # fallback: если addnext по какой-то причине не сработал, маркер хотя бы не потеряется
        pass
    try:
        new_run.font.color.rgb = RGBColor(255, 0, 0)
        new_run.font.bold = True
        new_run.font.size = Pt(size_pt)
    except Exception:
        pass
    return new_run



def mark_images_in_docx(input_docx, output_docx=None):
    """Добавляет маркеры [IMG_N] строго в позицию изображения.

    ВАЖНО:
    - маркер ставится сразу после run с картинкой, а не в конец абзаца;
    - сами изображения в marked-копии не удаляются, потому что файл нужен только
      как источник текста с метками для LLM;
    - порядок маркеров полностью совпадает с визуальным порядком картинок.
    """
    if output_docx is None:
        path = Path(input_docx)
        output_docx = str(path.parent / f"{path.stem}_marked{path.suffix}")

    doc = Document(input_docx)
    image_counter = 1

    for paragraph in _iter_all_paragraphs(doc):
        runs = list(paragraph.runs)
        if not runs:
            continue
        for run in runs:
            pic_count = _run_image_count(run)
            if pic_count <= 0:
                continue
            marker_runs = []
            for _ in range(pic_count):
                marker_text = f" [IMG_{image_counter}] "
                marker_runs.append(_insert_marker_after_run(paragraph, run, marker_text, size_pt=10))
                image_counter += 1
            # чтобы порядок нескольких маркеров после одного run сохранился корректно,
            # переносим каждый следующий сразу после предыдущего вставленного маркера.
            try:
                prev = run
                for mr in marker_runs:
                    prev._element.addnext(mr._element)
                    prev = mr
            except Exception:
                pass

    doc.save(output_docx)
    print(f"✅ Документ с метками сохранен: {output_docx}")
    return output_docx, image_counter - 1



def extract_images_from_marked_docx(marked_docx_path, original_docx_path):
    """Совместимость со старым пайплайном: извлекаем картинки из оригинального DOCX."""
    from project_specs.spec_03_source_ingest.image_utils import extract_images_from_docx

    image_paths = extract_images_from_docx(original_docx_path)
    image_infos = []
    for i, img_path in enumerate(image_paths, start=1):
        image_infos.append({
            'path': img_path,
            'img_num': i,
        })
    return image_infos



def process_docx_with_image_markers(docx_path):
    """Совместимая оболочка над mark_images_in_docx."""
    print(f"🔍 Обработка документа с маркерами изображений: {docx_path}")
    marked_docx_path, image_count = mark_images_in_docx(docx_path)

    if image_count == 0:
        print("   ℹ️ Изображения не найдены")
        return None, [], None

    print(f"   ✅ Найдено изображений: {image_count}")
    image_infos = extract_images_from_marked_docx(marked_docx_path, docx_path)
    marked_doc = Document(marked_docx_path)
    text_parts = []

    for paragraph in marked_doc.paragraphs:
        if paragraph.text.strip():
            text_parts.append(paragraph.text)

    marked_text = "\n".join(text_parts)
    try:
        os.remove(marked_docx_path)
    except Exception:
        pass

    return marked_text, image_infos, image_count
