# -*- coding: utf-8 -*-
"""
AI.py — работа с LLM через Hugging Face Router (OpenAI-compatible API)
Цели:
- ключ НЕ хранится в коде
- максимально устойчивый JSON (extract -> parse -> partial -> repair)
- нормализация структуры слайдов
"""

import json
import os
import re
import time
from typing import Any, Dict, List, Optional, Union

try:
    # openai>=1.x
    from openai import OpenAI
except Exception:  # pragma: no cover
    OpenAI = None  # type: ignore


# -------------------------------
# Конфиг (только через env/.env)
# -------------------------------

HF_API_URL = os.getenv("HF_API_URL", "https://router.huggingface.co/v1")
HF_MODEL = os.getenv("HF_MODEL", "deepseek-ai/DeepSeek-V3.2-Exp:novita")
HF_API_KEY = os.getenv("HF_API_KEY", "")

# опционально: .env
try:
    from dotenv import load_dotenv  # type: ignore
    load_dotenv()
    HF_API_KEY = os.getenv("HF_API_KEY", HF_API_KEY)
    HF_API_URL = os.getenv("HF_API_URL", HF_API_URL)
    HF_MODEL = os.getenv("HF_MODEL", HF_MODEL)
except Exception:
    pass


# -------------------------------
# Клиент (кэш)
# -------------------------------

_CLIENT: Optional["OpenAI"] = None


def initialize_openai_client() -> Optional["OpenAI"]:
    """Инициализирует OpenAI-клиент для HF Router. Возвращает None при ошибке."""
    global _CLIENT
    if _CLIENT is not None:
        return _CLIENT

    if OpenAI is None:
        print("❌ Библиотека 'openai' не найдена. Установите: pip install openai")
        return None

    if not HF_API_KEY:
        print("❌ Не найден HF_API_KEY. Задайте переменную окружения или файл .env")
        return None

    try:
        _CLIENT = OpenAI(base_url=HF_API_URL, api_key=HF_API_KEY)
        print("✅ Клиент Hugging Face API инициализирован")
        return _CLIENT
    except Exception as e:
        print(f"❌ Ошибка инициализации клиента Hugging Face: {e}")
        _CLIENT = None
        return None


# -------------------------------
# Запрос к модели (ретраи)
# -------------------------------

def query_huggingface_with_retry(
    prompt: str,
    max_retries: int = 3,
    temperature: float = 0.25,
    top_p: float = 0.9,
    max_tokens: int = 2200
) -> str:
    """Отправляет запрос к HF Router с ретраями. Возвращает текст ответа (может быть мусорным)."""
    client = initialize_openai_client()
    if not client:
        return "Ошибка инициализации клиента API"

    # Важно: не добавляем "Вопрос студента:" — это ухудшает форматирование JSON
    messages = [
        {"role": "user", "content": prompt}
    ]

    last_err: Optional[Exception] = None
    for attempt in range(max_retries):
        try:
            completion = client.chat.completions.create(
                model=HF_MODEL,
                messages=messages,
                temperature=temperature,
                top_p=top_p,
                max_tokens=max_tokens,
            )
            return completion.choices[0].message.content or ""
        except Exception as e:
            last_err = e
            wait_time = 2 ** attempt
            print(f"⚠️  Ошибка API: {e}. Повтор {attempt+1}/{max_retries} через {wait_time}с...")
            time.sleep(wait_time)

    return f"Ошибка соединения с моделью: {str(last_err)}"


def check_huggingface_connection() -> bool:
    """Проверяет подключение к HF Router."""
    client = initialize_openai_client()
    if not client:
        return False
    try:
        test = client.chat.completions.create(
            model=HF_MODEL,
            messages=[{"role": "user", "content": "Ответь строго одним словом: OK"}],
            max_tokens=5,
            temperature=0.0,
        )
        ok = (test.choices[0].message.content or "").strip().upper().startswith("OK")
        print("✅ Подключение к Hugging Face API установлено" if ok else "⚠️  API отвечает, но тест не прошёл")
        return True
    except Exception as e:
        print(f"❌ Ошибка подключения к Hugging Face API: {e}")
        return False


# -------------------------------
# Устойчивый JSON
# -------------------------------

_JSON_BLOCK_RE = re.compile(r"```(?:json)?\s*(\{.*?\})\s*```", re.S)


def _strip_code_fences(text: str) -> str:
    t = (text or "").strip()
    t = re.sub(r"^```(?:json)?\s*", "", t, flags=re.I).strip()
    t = re.sub(r"\s*```$", "", t).strip()
    return t


def extract_json_block(text: str) -> str:
    """Достаёт JSON-блок из ответа (между ```json ...``` или по первому '{' и последнему '}')."""
    t = (text or "").strip()

    m = _JSON_BLOCK_RE.search(t)
    if m:
        return m.group(1).strip()

    t = _strip_code_fences(t)

    start = t.find("{")
    end = t.rfind("}")
    if start == -1 or end == -1 or end <= start:
        raise ValueError("JSON block not found in model response")

    return t[start:end+1].strip()


def _best_json_candidate(text: str) -> str:
    """Берёт наиболее похожий на JSON кусок ответа, даже если он ещё битый."""
    t = _strip_code_fences(text)
    try:
        return extract_json_block(t)
    except Exception:
        start = t.find("{")
        if start != -1:
            return t[start:].strip()
        return t.strip()


def _lightweight_json_sanitize(candidate: str) -> str:
    """Лёгкая локальная починка перед парсингом без повторного похода в ИИ."""
    t = _best_json_candidate(candidate)
    t = t.replace("\ufeff", "")
    t = re.sub(r",\s*([}\]])", r"\1", t)
    open_curly = t.count("{")
    close_curly = t.count("}")
    if close_curly < open_curly:
        t += "}" * (open_curly - close_curly)
    open_square = t.count("[")
    close_square = t.count("]")
    if close_square < open_square:
        t += "]" * (open_square - close_square)
    return t.strip()


def build_json_normalization_prompt(draft_json_text: str) -> str:
    """Второй запрос: превратить черновик/битый JSON в строгий валидный JSON."""
    candidate = _best_json_candidate(draft_json_text)
    return (
        "Ты редактор JSON-планов презентации.\n"
        "Нужно вернуть СТРОГО валидный JSON-объект формата {\"slides\": [...]} без markdown и комментариев.\n"
        "Сохраняй смысл и максимум текста из черновика, но исправь ошибки JSON: неэкранированные кавычки внутри строк, пропущенные/лишние запятые, квадратные/фигурные скобки, code fences.\n"
        "Каждый слайд должен быть объектом. Разрешённые поля слайда: title, slide_type, content, bullets, structured_content, image_markers, table_markers, notes.\n"
        "Правила нормализации:\n"
        "1) root всегда объект с ключом slides.\n"
        "2) content, bullets, structured_content, image_markers, table_markers всегда массивы.\n"
        "3) если текста мало, не выдумывай новые факты; просто исправь структуру.\n"
        "4) если внутри текста нужны кавычки, экранируй их по JSON-правилам.\n"
        "5) Верни ТОЛЬКО итоговый JSON.\n\n"
        "Черновик JSON:\n"
        f"{candidate}"
    )


def generate_normalized_json_two_stage(
    prompt: str,
    stage1_max_tokens: int = 5000,
    stage2_max_tokens: int = 5000,
) -> Dict[str, str]:
    """
    Два запроса к ИИ:
    1) аналитический ответ в JSON-черновике
    2) нормализация и ремонт JSON
    Возвращает словарь с raw и normalized текстами.
    """
    stage1_raw = query_huggingface_with_retry(
        prompt,
        temperature=0.2,
        top_p=0.9,
        max_tokens=stage1_max_tokens,
    )
    stage2_prompt = build_json_normalization_prompt(stage1_raw)
    stage2_raw = query_huggingface_with_retry(
        stage2_prompt,
        temperature=0.0,
        top_p=1.0,
        max_tokens=stage2_max_tokens,
    )
    return {
        "stage1_raw": stage1_raw or "",
        "stage2_raw": stage2_raw or "",
        "normalized_json": _lightweight_json_sanitize(stage2_raw or stage1_raw or ""),
    }


def _partial_parse_slides(json_text: str) -> Dict[str, Any]:
    """
    Если JSON оборван, пытаемся извлечь валидные объекты из массива slides.
    Это спасает ситуацию, когда первые N слайдов валидны, а дальше обрыв.
    """
    # Ищем "slides": [ ... ]
    m = re.search(r'"slides"\s*:\s*\[(.*)\]\s*}', json_text, re.S)
    if not m:
        raise ValueError("No slides array found for partial parse")

    arr = m.group(1).strip()
    # грубое разбиение по "},{"
    parts = re.split(r"\}\s*,\s*\{", arr)
    slides: List[Dict[str, Any]] = []
    for i, p in enumerate(parts):
        p = p.strip()
        if not p:
            continue
        if i == 0 and not p.startswith("{"):
            p = "{" + p
        if i > 0 and not p.startswith("{"):
            p = "{" + p
        if i < len(parts) - 1 and not p.endswith("}"):
            p = p + "}"
        if i == len(parts) - 1 and not p.endswith("}"):
            # последний может быть оборван — пропускаем
            continue
        try:
            slides.append(json.loads(p))
        except Exception:
            continue

    if not slides:
        raise ValueError("Partial parse yielded 0 valid slides")

    return {"slides": slides}


def repair_json_with_ai(broken_text: str) -> str:
    """Просим модель починить JSON. Возвращает текст ответа (ожидаем JSON)."""
    prompt = (
        "Исправь JSON ниже. Верни ТОЛЬКО валидный JSON без комментариев, без ```.\n\n"
        f"{broken_text}"
    )
    return query_huggingface_with_retry(prompt, temperature=0.0, max_tokens=1800)


def safe_json_load_slides(ai_text: str, allow_ai_repair: bool = True) -> Dict[str, Any]:
    """
    Возвращает dict с ключом 'slides' (минимум 1), используя:
    1) extract + json.loads
    2) partial parse
    3) repair через ИИ
    """
    raw = _best_json_candidate(ai_text)
    try:
        data = json.loads(raw)
    except json.JSONDecodeError:
        sanitized = _lightweight_json_sanitize(raw)
        try:
            data = json.loads(sanitized)
        except json.JSONDecodeError:
            # пробуем частично
            try:
                data = _partial_parse_slides(sanitized)
            except Exception:
                if not allow_ai_repair:
                    raise
                # ремонт через ИИ
                fixed = repair_json_with_ai(sanitized)
                fixed_raw = _lightweight_json_sanitize(fixed)
                data = json.loads(fixed_raw)

    # нормализуем root
    if isinstance(data, list):
        data = {"slides": data}
    if not isinstance(data, dict) or "slides" not in data:
        raise ValueError("Model returned JSON but not in expected format (no 'slides')")

    if not isinstance(data["slides"], list):
        raise ValueError("'slides' is not a list")

    return data


# -------------------------------
# Типы слайдов (эвристика)
# -------------------------------

_QUOTE_AUTHOR_RE = re.compile(r"(?:—|-)\s*[A-ZА-ЯЁ][\w\.\- ]{2,}$")
_TABLE_MARKER_RE = re.compile(r"\[TABLE(?:[\s_-]+)?(\d+)\]", re.I)


def determine_slide_type(slide_content: str, slide_title: str = "", has_image: bool = False) -> str:
    """Определение типа слайда. Важно: НЕ путать названия книг в кавычках с цитатами."""
    content = (slide_content or "").strip()
    title = (slide_title or "").strip()

    # title slide
    if not content and title and len(title) <= 80:
        return "title"

    # image slide
    if has_image or re.search(r"\[IMG(?:[\s_-]+)?\d+\]", content, re.I):
        return "text_image"

    # bullet list
    bullet_lines = re.findall(r"(?m)^\s*(?:[•\-*]|\d+[\.\)]|[а-яa-z][\.\)])\s+\S+", content, re.I)
    if len(bullet_lines) >= 3:
        return "bullet_list"

    # quote: коротко + кавычки + атрибуция автора
    has_quotes = ("«" in content and "»" in content) or ('"' in content)
    if has_quotes and len(content) <= 500:
        # если есть явная атрибуция, это quote
        if _QUOTE_AUTHOR_RE.search(content) or re.search(r"\(\s*[A-ZА-ЯЁ][^)]{1,40}\)", content):
            return "quote"
        # если это похоже на "название книги" — НЕ quote
        if re.search(r"^\s*[«\"]\s*[^»\"]{3,80}\s*[»\"]\s*$", content):
            return "regular"

    # 2/3/4 blocks (очень грубо — для будущего матчинг-алгоритма)
    if re.search(r"с\s+одной\s+стороны.*с\s+другой", content, re.I) or re.search(r"\bvs\b|против|сравнение|плюсы|минусы", title, re.I):
        return "two_texts"
    if re.search(r"во-первых.*во-вторых.*в-третьих", content, re.I):
        return "three_texts"
    if re.search(r"в-?четвертых|во-?четвертых", content, re.I) or re.search(r"\b4\b|четыр[её]х", title, re.I):
        return "four_texts"

    return "regular"




def _marker_nums_from_any(*parts: Any) -> List[int]:
    nums: List[int] = []
    seen = set()

    def _scan(val: Any) -> None:
        if isinstance(val, str):
            for m in re.finditer(r"\[IMG_(\d+)\]", val):
                n = int(m.group(1))
                if n not in seen:
                    seen.add(n)
                    nums.append(n)
        elif isinstance(val, list):
            for item in val:
                _scan(item)

    for part in parts:
        _scan(part)
    return nums

# -------------------------------
# Нормализация слайдов
# -------------------------------

def _as_text(x: Any) -> str:
    return (x if isinstance(x, str) else "")


def _normalize_requested_slide_type(slide_type: str, structured_count: int = 0) -> str:
    st = (slide_type or "").strip().lower()

    aliases = {
        "regular 1": "regular",
        "regular_1": "regular",
        "regular1": "regular",
        "regular 2": "two_texts",
        "regular_2": "two_texts",
        "regular2": "two_texts",
        "regular 3": "three_texts",
        "regular_3": "three_texts",
        "regular3": "three_texts",
        "regular 4": "four_texts",
        "regular_4": "four_texts",
        "regular4": "four_texts",
    }

    if st in aliases:
        return aliases[st]

    if st == "regular" and structured_count in (2, 3, 4):
        return {2: "two_texts", 3: "three_texts", 4: "four_texts"}[structured_count]

    allowed = {
        "title", "regular", "two_texts", "three_texts", "four_texts",
        "bullet_list", "quote", "text_image", "table"
    }
    return st if st in allowed else ""




def _extract_content_blocks(raw_content: Any) -> List[str]:
    if isinstance(raw_content, list):
        return [str(x).strip() for x in raw_content if str(x).strip()]
    txt = _as_text(raw_content).strip()
    return [txt] if txt else []


def _slide_type_from_block_count(block_count: int, fallback: str = "") -> str:
    if block_count <= 1:
        return fallback or "regular"
    return {2: "two_texts", 3: "three_texts", 4: "four_texts"}.get(min(4, max(2, block_count)), fallback or "regular")


def _table_marker_nums_from_any(*vals: Any) -> List[int]:
    nums: List[int] = []
    seen = set()

    def _push(raw: Any) -> None:
        try:
            n = int(str(raw).strip())
        except Exception:
            return
        if n not in seen:
            seen.add(n)
            nums.append(n)

    def _scan(val: Any) -> None:
        if isinstance(val, str):
            for m in _TABLE_MARKER_RE.finditer(val):
                _push(m.group(1))
        elif isinstance(val, list):
            for item in val:
                _scan(item)

    for val in vals:
        if isinstance(val, list):
            for x in val:
                if isinstance(x, str):
                    m = _TABLE_MARKER_RE.search(x)
                    if m:
                        _push(m.group(1))
                        continue
                    m2 = re.search(r"(\d+)", x)
                    if m2:
                        _push(m2.group(1))
                        continue
                _push(x)
        else:
            _scan(val)
    return nums


def normalize_slides(data: Dict[str, Any]) -> List[Dict[str, Any]]:
    slides_in = data.get("slides", [])
    normalized: List[Dict[str, Any]] = []

    for idx, s in enumerate(slides_in, start=1):
        if not isinstance(s, dict):
            continue

        title = _as_text(s.get("title", "")).strip()
        content_blocks = _extract_content_blocks(s.get("content", ""))
        content = content_blocks[0] if content_blocks else ""

        bullets = s.get("bullets")
        if isinstance(bullets, list):
            bullets = [str(b).strip() for b in bullets if str(b).strip()]
        else:
            bullets = []

        # если нет title — генерим из первых слов
        if not title:
            src = bullets[0] if bullets else content
            title = " ".join(src.split()[:6]).strip() or f"Слайд {idx}"

        image_markers = s.get("image_markers") if isinstance(s.get("image_markers"), list) else []
        image_markers = [int(x) for x in image_markers if str(x).strip().isdigit()]
        image_paths = s.get("image_paths") if isinstance(s.get("image_paths"), list) else []
        image_paths = [str(x).strip() for x in image_paths if str(x).strip()]
        table_markers = s.get("table_markers") if isinstance(s.get("table_markers"), list) else []
        table_markers = [int(x) for x in table_markers if str(x).strip().isdigit()]

        marker_nums = _marker_nums_from_any(content, bullets, s.get("structured_content"), image_markers)
        table_marker_nums = _table_marker_nums_from_any(content, bullets, s.get("structured_content"), table_markers)

        structured = s.get("structured_content")
        if isinstance(structured, list):
            structured = [str(x).strip() for x in structured if str(x).strip()]
        else:
            structured = []
        if not structured and len(content_blocks) >= 2:
            structured = content_blocks[:4]

        # slide_type
        has_image = bool(s.get("image_path")) or bool(image_paths) or bool(marker_nums)
        requested_slide_type = _normalize_requested_slide_type(_as_text(s.get("slide_type", "")).strip(), len(structured))
        slide_type = requested_slide_type or _slide_type_from_block_count(len(structured or content_blocks), '') or determine_slide_type(content, title, has_image)
        if table_marker_nums and slide_type not in {"title", "quote"}:
            slide_type = "table"

        # если content пуст, но есть bullets — соберём content
        if not content and bullets:
            content = "\n".join(f"• {b}" for b in bullets)

        notes = _as_text(s.get("notes", "")).strip()

        normalized.append({
            "title": title,
            "content": content,
            "content_blocks": content_blocks or ([content] if content else []),
            "bullets": bullets,
            "slide_type": slide_type,
            "image_path": s.get("image_path"),
            "image_paths": image_paths,
            "image_markers": image_markers or marker_nums,
            "gbs_image_required": bool(s.get("gbs_image_required")) or bool(marker_nums),
            "table_markers": table_markers or table_marker_nums,
            "table_data": s.get("table_data") if isinstance(s.get("table_data"), list) else [],
            "table_before_text": _as_text(s.get("table_before_text", "")).strip(),
            "table_after_text": _as_text(s.get("table_after_text", "")).strip(),
            "gbs_table_required": bool(s.get("gbs_table_required")) or bool(table_marker_nums),
            "structured_content": structured,
            "notes": notes,
        })

    if not normalized:
        raise ValueError("No slides after normalization")

    return normalized


def parse_ai_response_to_slides(ai_response_text: str, allow_ai_repair: bool = True) -> Optional[List[Dict[str, Any]]]:
    """Главная точка входа для prezAI.py. Возвращает список слайдов или None."""
    try:
        data = safe_json_load_slides(ai_response_text, allow_ai_repair=allow_ai_repair)
        return normalize_slides(data)
    except Exception as e:
        print(f"❌ КРИТИЧЕСКАЯ ОШИБКА: Не удалось получить структурированные данные от ИИ: {e}")
        preview = (ai_response_text or "")[:500]
        print("   Ответ ИИ (первые 500 символов):")
        print(f"   {preview!r}")
        return None
