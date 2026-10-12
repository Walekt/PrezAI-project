import os
import shutil
import tempfile
import zipfile
from pathlib import Path
from typing import List, Optional, Tuple

from PIL import Image


def _safe_image_ext(partname: str, content_type: str = "") -> str:
    ext = Path(str(partname or "")).suffix.lower().strip()
    if ext in {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".webp", ".emf", ".wmf"}:
        return ext
    content_type = (content_type or "").lower().strip()
    mapping = {
        "image/png": ".png",
        "image/jpeg": ".jpg",
        "image/jpg": ".jpg",
        "image/gif": ".gif",
        "image/bmp": ".bmp",
        "image/tiff": ".tif",
        "image/webp": ".webp",
        "image/x-emf": ".emf",
        "image/emf": ".emf",
        "image/x-wmf": ".wmf",
        "image/wmf": ".wmf",
    }
    return mapping.get(content_type, ".png")


def _verify_image(path: Path) -> bool:
    try:
        with Image.open(path) as img:
            img.verify()
        with Image.open(path) as img:
            img.load()
        return True
    except Exception:
        return False


def _iter_docx_image_occurrences(docx_path: str):
    """Yield images in visual document order, including duplicates if the same blob is reused."""
    from docx import Document
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table as DocxTable
    from docx.text.paragraph import Paragraph as DocxParagraph

    doc = Document(docx_path)
    ns = {
        'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
        'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    }

    def iter_block_items(parent):
        parent_elm = parent.element.body
        for child in parent_elm.iterchildren():
            if isinstance(child, CT_P):
                yield DocxParagraph(child, parent)
            elif isinstance(child, CT_Tbl):
                yield DocxTable(child, parent)

    def yield_run_images(run):
        try:
            blips = run.element.findall('.//a:blip', namespaces=ns)
        except Exception:
            blips = []
        for blip in blips:
            r_id = blip.get(f'{{{ns["r"]}}}embed') or blip.get(f'{{{ns["r"]}}}link')
            if not r_id:
                continue
            try:
                part = run.part.related_parts[r_id]
            except Exception:
                continue
            blob = getattr(part, 'blob', None)
            if not blob:
                continue
            partname = getattr(part, 'partname', '')
            ctype = getattr(part, 'content_type', '')
            yield blob, str(partname), str(ctype)

    for block in iter_block_items(doc):
        if isinstance(block, DocxParagraph):
            for run in block.runs:
                for item in yield_run_images(run):
                    yield item
        else:
            for row in block.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            for item in yield_run_images(run):
                                yield item


def extract_images_from_docx(docx_path, output_dir=None):
    """
    Извлекает изображения из DOCX в ПОРЯДКЕ появления в документе.
    Важно: если одна и та же картинка используется дважды, она будет сохранена дважды,
    чтобы число файлов точно совпадало с числом визуальных изображений в DOCX.
    """
    try:
        if output_dir is None:
            temp_dir = tempfile.mkdtemp(prefix='docx_images_')
        else:
            temp_dir = output_dir
            Path(temp_dir).mkdir(exist_ok=True)

        extracted_images: List[str] = []
        used_names = set()
        occurrence_idx = 0

        for blob, partname, content_type in _iter_docx_image_occurrences(docx_path):
            occurrence_idx += 1
            ext = _safe_image_ext(partname, content_type)
            base_name = f'IMG_{occurrence_idx}{ext}'
            save_path = Path(temp_dir) / base_name
            while save_path.name in used_names:
                save_path = Path(temp_dir) / f'IMG_{occurrence_idx}_{len(used_names)+1}{ext}'
            used_names.add(save_path.name)
            with open(save_path, 'wb') as f:
                f.write(blob)
            if _verify_image(save_path):
                extracted_images.append(str(save_path))
            else:
                try:
                    os.remove(save_path)
                except Exception:
                    pass

        if extracted_images:
            return extracted_images

        # fallback: старый способ через ZIP, если python-docx не дал результата
        with zipfile.ZipFile(docx_path, 'r') as docx_zip:
            image_files = [f for f in docx_zip.namelist() if f.startswith('word/media/')]
            for image_idx, image_file in enumerate(image_files, start=1):
                try:
                    image_data = docx_zip.read(image_file)
                    ext = Path(image_file).suffix or '.png'
                    save_path = Path(temp_dir) / f'IMG_{image_idx}{ext}'
                    with open(save_path, 'wb') as f:
                        f.write(image_data)
                    if _verify_image(save_path):
                        extracted_images.append(str(save_path))
                    else:
                        os.remove(save_path)
                except Exception:
                    pass
        return extracted_images
    except Exception:
        return []


def is_small_image(image_path, max_width=1000, max_height=1000):
    try:
        with Image.open(image_path) as img:
            width, height = img.size
    except Exception:
        width, height = 0, 0
    return width <= max_width and height <= max_height


def cleanup_temp_images(image_infos):
    for img_info in image_infos:
        try:
            img_path = img_info.get('path', '')
            if os.path.exists(img_path):
                os.remove(img_path)
        except Exception:
            pass
