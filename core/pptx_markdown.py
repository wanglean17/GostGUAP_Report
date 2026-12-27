"""Двусторонний Markdown-формат слайдов презентации ГУАП (без PySide6).

Формат дружелюбен к человеку и ИИ: слайды разделяются строкой ``---``.
Внутри каждого слайда поддерживаются:
- заголовок ``# Заголовок`` (или ``## Заголовок``);
- опциональные мета-строки (или HTML-комментарии ``<!-- layout: ... -->``):
  ``Макет:``, ``Подзаголовок:``, ``Цель:``, ``Задачи:``, ``Колонка 1:``,
  ``Колонка 2:``, ``Подпись:``, ``Файл:``, ``Контакты:``, ``Заметки:``;
- списки ``- ...`` / ``• ...`` / ``1. ...``;
- Markdown-таблицы ``| a | b |``;
- слоты изображений ``[ВСТАВИТЬ СКРИНШОТ: Подпись]`` (автосвязывание с assets).
"""

from __future__ import annotations

from pathlib import Path
import re
from typing import Iterable, Mapping

from core.models import TitleData
from core.pptx_builder import (
    PresentationConfig,
    PresentationSpec,
    SlideSpec,
    SLIDE_KINDS,
    resolve_institute_code,
)
from core.table_markdown import find_table_at_line

_IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}

_SEPARATOR_RE = re.compile(r"^\s*---+\s*$")
_HEADING_RE = re.compile(r"^\s{0,3}#{1,3}\s+(.+?)\s*#*\s*$")
_COMMENT_LAYOUT_RE = re.compile(r"<!--\s*layout\s*:\s*([a-zA-Z0-9_\-]+)\s*-->", re.IGNORECASE)
_META_RE = re.compile(r"^\s*([A-Za-zА-Яа-яЁё0-9 _-]+?)\s*:\s*(.*)$")
_BULLET_RE = re.compile(r"^\s*(?:[-–—•*]|\d+[.)])\s+(.+?)\s*$")
_SLOT_RE = re.compile(
    r"^\s*\[ВСТАВИТЬ\s+(?:СКРИНШОТ|РИСУНОК|ГРАФИК|СХЕМУ|ИЗОБРАЖЕНИЕ)(?:\s*[:–—-]\s*([^\]]*))?\]\s*$",
    re.IGNORECASE,
)

_DIAGRAM_HINTS = (
    "блок-схем", "алгоритм", "flowchart", "uml", "er-", "er ",
    "диаграмм", "схема", "архитектур", "sequence", "класс",
)

_LAYOUT_ALIASES: dict[str, str] = {
    "title": "title",
    "титул": "title",
    "титульный": "title",
    "титульный слайд": "title",
    "обложка": "title",
    "goal_tasks": "goal_tasks",
    "goal": "goal_tasks",
    "цель": "goal_tasks",
    "цель и задачи": "goal_tasks",
    "text_1col": "text_1col",
    "text": "text_1col",
    "1 колонка": "text_1col",
    "одна колонка": "text_1col",
    "текст": "text_1col",
    "text_2col": "text_2col",
    "2col": "text_2col",
    "2 колонки": "text_2col",
    "две колонки": "text_2col",
    "table": "table",
    "таблица": "table",
    "figure": "figure",
    "image": "figure",
    "рисунок": "figure",
    "график": "figure",
    "скриншот": "figure",
    "diagram": "diagram",
    "схема": "diagram",
    "диаграмма": "diagram",
    "section": "section",
    "раздел": "section",
    "разделитель": "section",
    "closing": "closing",
    "финал": "closing",
    "финальный": "closing",
    "контакты": "closing",
    "спасибо": "closing",
}


def _normalize_layout(raw: str) -> str:
    val = re.sub(r"\s+", " ", (raw or "").strip().lower().replace("ё", "е"))
    if val in SLIDE_KINDS:
        return val
    return _LAYOUT_ALIASES.get(val, "")


def is_presentation_markdown(md_text: str) -> bool:
    """Определить, является ли текст Markdown-слайдами (формат ``---`` + макеты/заметки), а не отчётом."""
    chunks = _split_slide_chunks(md_text)
    if len(chunks) < 2:
        return False
    if _COMMENT_LAYOUT_RE.search(md_text or ""):
        return True
    slide_meta_re = re.compile(
        r"^\s*(?:Макет|Layout|Слайд|Заметки|Заметки докладчика|Speaker\s+notes|Контакты|Contacts)\s*:",
        re.IGNORECASE | re.MULTILINE,
    )
    if slide_meta_re.search(md_text or ""):
        return True
    # Если 3+ блоков через '---' и каждый начинается с заголовка — это слайды
    if len(chunks) >= 3:
        headed = sum(1 for ch in chunks if _HEADING_RE.match(ch.splitlines()[0] if ch.splitlines() else ""))
        if headed >= 2:
            return True
    return False


def _split_slide_chunks(md_text: str) -> list[str]:
    """Разделить Markdown на блоки слайдов по строкам ``---`` вне fenced-кода."""
    text = (md_text or "").replace("\r\n", "\n").replace("\r", "\n")
    # Убираем возможную обёртку ответа ИИ в ```markdown ... ```
    stripped = text.strip()
    if stripped.startswith("```") and stripped.endswith("```"):
        lines_wrap = stripped.splitlines()
        if len(lines_wrap) >= 2 and lines_wrap[0].lstrip("`").strip().lower() in ("", "md", "markdown"):
            text = "\n".join(lines_wrap[1:-1])

    chunks: list[str] = []
    current: list[str] = []
    in_fence = False
    for line in text.splitlines():
        if line.lstrip().startswith("```"):
            in_fence = not in_fence
            current.append(line)
            continue
        if not in_fence and _SEPARATOR_RE.match(line):
            joined = "\n".join(current).strip()
            if joined:
                chunks.append(joined)
            current = []
        else:
            current.append(line)
    tail = "\n".join(current).strip()
    if tail:
        chunks.append(tail)
    return chunks


def _is_diagram_text(text: str) -> bool:
    low = (text or "").lower().replace("ё", "е")
    return any(h in low for h in _DIAGRAM_HINTS)


def _match_asset_image(
    hint: str,
    assets: Mapping[str, Iterable[str]] | None,
    base_dir: Path | None,
) -> str:
    """Найти путь к изображению из ``assets`` по ключу слота, имени файла или подстроке."""
    if not assets:
        return ""
    hint_clean = (hint or "").strip()
    hint_norm = re.sub(r"[^a-zа-яё0-9]+", " ", hint_clean.lower().replace("ё", "е")).strip()

    def _first_valid(paths: Iterable[str]) -> str:
        for raw in paths:
            raw_s = str(raw or "").strip()
            if not raw_s:
                continue
            p = Path(raw_s)
            candidates = [p]
            if not p.is_absolute() and base_dir is not None:
                candidates.append(base_dir / p)
            for cand in candidates:
                if cand.is_file() and cand.suffix.lower() in _IMAGE_EXTENSIONS:
                    return str(cand.resolve())
        return ""

    # 1. Точное совпадение ключа
    if hint_clean and hint_clean in assets:
        found = _first_valid(assets[hint_clean])
        if found:
            return found

    # 2. Нечёткое совпадение по номеру рисунка / ключу / имени файла
    if hint_norm:
        num_m = re.search(r"(?:рисунок|fig(?:ure)?)\s*(\d+)", hint_norm)
        for key, paths in assets.items():
            key_norm = re.sub(r"[^a-zа-яё0-9]+", " ", str(key).lower().replace("ё", "е")).strip()
            if key_norm and (key_norm in hint_norm or hint_norm in key_norm):
                found = _first_valid(paths)
                if found:
                    return found
            if num_m and key_norm in (f"figure {num_m.group(1)}", f"рисунок {num_m.group(1)}", f"fig {num_m.group(1)}"):
                found = _first_valid(paths)
                if found:
                    return found
            for raw in paths:
                stem_norm = re.sub(r"[^a-zа-яё0-9]+", " ", Path(str(raw)).stem.lower().replace("ё", "е")).strip()
                if stem_norm and (stem_norm in hint_norm or hint_norm in stem_norm):
                    found = _first_valid([raw])
                    if found:
                        return found
    return ""


def _parse_single_slide(
    chunk: str,
    *,
    index: int,
    total: int,
    assets: Mapping[str, Iterable[str]] | None,
    base_dir: Path | None,
) -> SlideSpec:
    layout = ""
    title = ""
    subtitle = ""
    goal_text = ""
    tasks: list[str] = []
    left_heading = ""
    right_heading = ""
    col1_bullets: list[str] = []
    col2_bullets: list[str] = []
    bullets: list[str] = []
    contacts: list[str] = []
    notes_lines: list[str] = []
    caption = ""
    image_path = ""
    table_lines: list[str] = []
    slot_hint = ""

    # Секция активного многострочного списка: "" | "tasks" | "col1" | "col2" | "contacts" | "notes"
    mode = ""
    has_col1 = False
    has_col2 = False

    lines = chunk.splitlines()
    for raw_line in lines:
        line = raw_line.strip()
        if not line:
            if mode == "notes":
                continue
            continue

        # HTML-комментарий <!-- layout: ... -->
        cm = _COMMENT_LAYOUT_RE.search(line)
        if cm:
            cand = _normalize_layout(cm.group(1))
            if cand:
                layout = cand
            continue

        # Строка таблицы Markdown
        if line.startswith("|") and line.count("|") >= 2:
            table_lines.append(raw_line)
            mode = ""
            continue

        # Заголовок слайда
        hm = _HEADING_RE.match(raw_line)
        if hm and not title:
            title = hm.group(1).strip()
            mode = ""
            continue

        # Слот изображения
        sm = _SLOT_RE.match(raw_line)
        if sm:
            slot_hint = (sm.group(1) or "").strip()
            if slot_hint and not caption:
                caption = slot_hint
            mode = ""
            continue

        # Подсказка к скриншоту (*Что должно быть на скриншоте:* ...)
        if line.lower().startswith("*что должно быть на скриншоте"):
            continue

        # Мета-строки (не путать с буллитами или URL https://)
        if not _BULLET_RE.match(raw_line):
            mm = _META_RE.match(raw_line)
            if mm and not line.lower().startswith(("http://", "https://")):
                k_raw = mm.group(1).strip().lower().replace("ё", "е")
                v = mm.group(2).strip()
                if k_raw in ("макет", "layout", "тип", "тип слайда"):
                    cand = _normalize_layout(v)
                    if cand:
                        layout = cand
                    mode = ""
                    continue
                if k_raw in ("подзаголовок", "subtitle"):
                    subtitle = v
                    mode = ""
                    continue
                if k_raw in ("цель", "цель работы", "goal"):
                    goal_text = v
                    mode = ""
                    continue
                if k_raw in ("задачи", "tasks", "objectives"):
                    mode = "tasks"
                    if v:
                        tasks.extend([x.strip() for x in re.split(r";\s*", v) if x.strip()])
                    continue
                if k_raw in ("колонка 1", "column 1", "левая колонка", "left"):
                    has_col1 = True
                    left_heading = v
                    mode = "col1"
                    continue
                if k_raw in ("колонка 2", "column 2", "правая колонка", "right"):
                    has_col2 = True
                    right_heading = v
                    mode = "col2"
                    continue
                if k_raw in ("контакты", "contacts"):
                    mode = "contacts"
                    if v:
                        contacts.append(v)
                    continue
                if k_raw in ("заметки", "заметки докладчика", "речь", "notes", "speaker notes"):
                    mode = "notes"
                    if v:
                        notes_lines.append(v)
                    continue
                if k_raw in ("подпись", "caption", "подпись рисунка", "подпись таблицы"):
                    caption = v
                    mode = ""
                    continue
                if k_raw in ("файл", "изображение", "картинка", "image", "file"):
                    image_path = v
                    mode = ""
                    continue

        # Элемент списка
        bm = _BULLET_RE.match(raw_line)
        if bm:
            item = bm.group(1).strip()
            if mode == "tasks":
                tasks.append(item)
            elif mode == "col1":
                col1_bullets.append(item)
            elif mode == "col2":
                col2_bullets.append(item)
            elif mode == "contacts":
                contacts.append(item)
            elif mode == "notes":
                notes_lines.append(item)
            else:
                bullets.append(item)
            continue

        # Обычная текстовая строка
        if mode == "notes":
            notes_lines.append(line)
        elif mode == "contacts":
            contacts.append(line)
        elif mode == "col1":
            col1_bullets.append(line)
        elif mode == "col2":
            col2_bullets.append(line)
        elif mode == "tasks":
            tasks.append(line)
        else:
            if not caption and re.match(r"^(?:рисунок|таблица|figure|table)\s+\d+", line, re.IGNORECASE):
                caption = line
            elif not subtitle and (layout == "title" or (index == 0 and not bullets)):
                subtitle = line
            else:
                bullets.append(line)

    # Парсим таблицу, если встретилась
    table_headers: list[str] = []
    table_rows: list[list[str]] = []
    if table_lines:
        tbl_model = find_table_at_line("\n".join(table_lines), 0)
        if tbl_model is not None:
            table_headers = list(tbl_model.headers)
            table_rows = [list(r) for r in tbl_model.rows]

    # Подбираем картинку из assets, если указан слот или относительный путь
    resolved_img = ""
    if image_path:
        p = Path(image_path)
        if p.is_file():
            resolved_img = str(p.resolve())
        elif base_dir is not None and (base_dir / p).is_file():
            resolved_img = str((base_dir / p).resolve())
        else:
            resolved_img = _match_asset_image(image_path, assets, base_dir) or image_path
    elif slot_hint or layout in ("figure", "diagram"):
        resolved_img = _match_asset_image(slot_hint or caption or title, assets, base_dir)

    # Автоопределение макета, если не задан явно
    if not layout:
        title_low = title.lower()
        if index == 0 and not table_rows and not bullets and not tasks and not slot_hint and not image_path:
            layout = "title"
        elif any(k in title_low for k in ("спасибо за внимание", "thank you for your attention")) or (
            contacts and index == total - 1
        ):
            layout = "closing"
        elif goal_text or tasks:
            layout = "goal_tasks"
        elif table_headers and table_rows:
            layout = "table"
        elif slot_hint or image_path:
            layout = "diagram" if _is_diagram_text(f"{title} {caption} {slot_hint}") else "figure"
        elif has_col1 and has_col2:
            layout = "text_2col"
        elif not bullets and not table_rows and subtitle and len(title) < 70 and index not in (0, total - 1):
            layout = "section"
        else:
            layout = "text_1col"

    # Собираем поля под выбранный тип слайда
    final_bullets = col1_bullets if layout == "text_2col" and col1_bullets else bullets
    final_right = col2_bullets if layout == "text_2col" else []
    if layout == "goal_tasks" and not tasks and bullets:
        tasks = list(bullets)
        final_bullets = []
    if layout == "closing" and not contacts and bullets:
        contacts = list(bullets)
        final_bullets = []

    spec = SlideSpec(
        kind=layout,
        title=title,
        subtitle=subtitle,
        bullets=final_bullets,
        right_bullets=final_right,
        left_heading=left_heading,
        right_heading=right_heading,
        goal_text=goal_text,
        tasks=tasks,
        table_headers=table_headers,
        table_rows=table_rows,
        table_caption=caption if layout == "table" else "",
        image_path=resolved_img,
        image_caption=caption if layout in ("figure", "diagram") else "",
        round_top_left=False if layout == "diagram" else None,
        contacts=contacts,
        speaker_notes="\n".join(notes_lines).strip(),
    )
    spec.validate()
    return spec


def parse_presentation_markdown(
    md_text: str,
    config: PresentationConfig | None = None,
    assets: Mapping[str, Iterable[str]] | None = None,
    *,
    base_dir: Path | str | None = None,
    title_data: TitleData | None = None,
) -> PresentationSpec:
    """Разобрать Markdown-описание слайдов (разделитель ``---``) в ``PresentationSpec``."""
    resolved_base = Path(base_dir).resolve() if base_dir is not None else None
    chunks = _split_slide_chunks(md_text)
    if not chunks:
        chunks = ["# Название презентации\nМакет: title"]

    slides = [
        _parse_single_slide(
            ch, index=i, total=len(chunks), assets=assets, base_dir=resolved_base
        )
        for i, ch in enumerate(chunks)
    ]

    if config is not None:
        cfg = PresentationConfig.from_dict(config.to_dict())
    else:
        td = title_data or TitleData()
        inst_code = resolve_institute_code(
            f"{getattr(td, 'institute', '')} {td.department or ''}"
        )
        author_parts = [x.strip() for x in (td.student_name, f"гр. {td.student_group}" if td.student_group else "") if x and x.strip()]
        sup_parts = [x.strip() for x in (td.teacher_position, td.teacher_name) if x and x.strip()]
        year = (td.year or "").strip()
        cfg = PresentationConfig(
            title=(td.work_title or "").strip(),
            subtitle=(td.course_name or "").strip(),
            author=", ".join(author_parts),
            supervisor=f"Руководитель: {' '.join(sup_parts)}" if sup_parts else "",
            date_text=f"Санкт-Петербург, {year}" if year else "Санкт-Петербург",
            institute_code=inst_code,
            title_theme="white",
        )

    # Синхронизируем заголовок/подзаголовок конфига с первым title-слайдом, если не заполнены
    if slides and slides[0].kind == "title":
        if not cfg.title.strip() and slides[0].title.strip():
            cfg.title = slides[0].title.strip()
        if not cfg.subtitle.strip() and slides[0].subtitle.strip():
            cfg.subtitle = slides[0].subtitle.strip()
    elif not cfg.title.strip() and slides and slides[0].title.strip():
        cfg.title = slides[0].title.strip()

    spec = PresentationSpec(config=cfg, slides=slides)
    spec.validate()
    return spec


def presentation_spec_to_markdown(spec: PresentationSpec) -> str:
    """Сериализовать ``PresentationSpec`` в чистый Markdown-формат слайдов с разделителем ``---``."""
    blocks: list[str] = []
    for slide in spec.slides:
        lines: list[str] = []
        heading = slide.title.strip() or ("Заголовок слайда" if slide.kind != "title" else (spec.config.title.strip() or "Название презентации"))
        lines.append(f"# {heading}")
        lines.append(f"Макет: {slide.kind}")

        if slide.subtitle.strip():
            lines.append(f"Подзаголовок: {slide.subtitle.strip()}")

        if slide.kind == "goal_tasks":
            if slide.goal_text.strip():
                lines.append(f"Цель: {slide.goal_text.strip()}")
            if slide.tasks:
                lines.append("Задачи:")
                for t in slide.tasks:
                    if t.strip():
                        lines.append(f"- {t.strip()}")
        elif slide.kind == "text_2col":
            if slide.left_heading.strip() or slide.bullets:
                lines.append(f"Колонка 1: {slide.left_heading.strip()}")
                for b in slide.bullets:
                    if b.strip():
                        lines.append(f"- {b.strip()}")
            if slide.right_heading.strip() or slide.right_bullets:
                lines.append(f"Колонка 2: {slide.right_heading.strip()}")
                for b in slide.right_bullets:
                    if b.strip():
                        lines.append(f"- {b.strip()}")
        elif slide.kind == "table":
            if slide.table_caption.strip():
                lines.append(f"Подпись: {slide.table_caption.strip()}")
            if slide.table_headers:
                hdr = "| " + " | ".join(h.replace("\n", " ").strip() for h in slide.table_headers) + " |"
                sep = "|" + "|".join("---" for _ in slide.table_headers) + "|"
                lines.append(hdr)
                lines.append(sep)
                for row in slide.table_rows:
                    padded = list(row) + [""] * max(0, len(slide.table_headers) - len(row))
                    lines.append("| " + " | ".join(str(c).replace("\n", " ").strip() for c in padded[: len(slide.table_headers)]) + " |")
        elif slide.kind in ("figure", "diagram"):
            if slide.image_caption.strip():
                lines.append(f"Подпись: {slide.image_caption.strip()}")
            if slide.image_path.strip():
                lines.append(f"Файл: {slide.image_path.strip()}")
            else:
                slot_lbl = slide.image_caption.strip() or heading
                lines.append(f"[ВСТАВИТЬ СКРИНШОТ: {slot_lbl}]")
            for b in slide.bullets:
                if b.strip():
                    lines.append(f"- {b.strip()}")
        elif slide.kind == "closing":
            if slide.contacts:
                lines.append("Контакты:")
                for c in slide.contacts:
                    if c.strip():
                        lines.append(f"- {c.strip()}")
        else:
            for b in slide.bullets:
                if b.strip():
                    lines.append(f"- {b.strip()}")

        if slide.speaker_notes.strip():
            lines.append(f"Заметки: {slide.speaker_notes.strip()}")

        blocks.append("\n".join(lines))

    return "\n\n---\n\n".join(blocks) + "\n"
