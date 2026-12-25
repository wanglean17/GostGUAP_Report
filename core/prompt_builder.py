"""Генератор системного промта для ИИ (экспресс-режим и проектный / IDE-режим, без PySide6)."""

from __future__ import annotations

from dataclasses import dataclass

from core.doc_types import get_doc_type_spec


@dataclass
class PromptParams:
    work_type: str = "ЛАБОРАТОРНОЙ"  # ЛАБОРАТОРНОЙ | ПРАКТИЧЕСКОЙ (совместимость с v1.3)
    work_number: str = "1"
    topic: str = ""
    discipline: str = ""
    variant: str = ""
    requirements: str = ""  # требования методички / ТЗ
    include_references: bool = False
    include_diagrams: bool = False
    numbering_mode: str = "continuous"  # "continuous" | "by_lab" | "by_section"
    conclusion_title: str = "Выводы"  # "Выводы" | "ЗАКЛЮЧЕНИЕ"
    references_title: str = "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ"
    caption_dash: str = "–"
    # Новые опциональные поля Этапа 3 (v2.0.0)
    doc_type: str = "lab"
    prompt_mode: str = ""  # "" -> автоматически из DocTypeSpec ("express" | "project")
    project_submode: str = "chapter"  # "chapter" | "ide_agent"
    target_section: str = ""
    project_context: str = ""
    include_code_and_screenshots: bool = True
    coursework_kind: str = "work"  # "work" | "project"
    practice_kind: str = ""
    practice_type: str = ""


def _numbering_tokens(mode: str, n: str) -> tuple[str, str, str, str, str, str, str, str, str, str]:
    if mode == "by_section":
        return ("1.1", "1.2, 2.1 …", "S.K", "1.1", "1.2, 2.1 …", "S.K", "S.N", "Рисунки нумеруются по разделам (1.1, 1.2, 2.1 …).", "(S.N)", "(1.1)")
    if mode == "by_lab":
        return (f"{n}.1", f"{n}.2, {n}.3 …", f"{n}.K", f"{n}.1", f"{n}.2 …", f"{n}.K", "N", "Рисунки нумеруются сквозно (1, 2, 3 …).", "(X.Y)", f"({n}.1)")
    return ("1", "2, 3 …", "K", "1", "2 …", "K", "N", "Рисунки нумеруются сквозно (1, 2, 3 …).", "(N)", "(1)")


def _diagram_rule(dash: str) -> str:
    return (
        "Блок-схемы и диаграммы: НЕ генерируй растровые картинки и НЕ рисуй ASCII-псевдографику "
        "(`+---+`, `|...|`).\n"
        f"  • Схемы алгоритмов программ выдавай строго в кодовом блоке ```` ```gost-flow ```` "
        f"(ГОСТ 19.701-90) с подписью `Рисунок N {dash} Название` на следующей строке (в единой "
        "сквозной нумерации рисунков со скриншотами).\n"
        "    Команды `gost-flow`: `start: начало`, `end: конец`, `io: ...`, `proc: ...`, "
        "`call: ...`, `conn: A`, `// комментарий`, `if <усл> { ... } else { ... }`, "
        "`for i: 1 .. n { ... }`, `while <усл> [Цикл А] { ... }`, "
        "`do [Цикл А] { ... } while <усл>`, "
        "`switch <x> { case 1: { ... } default: { ... } }`.\n"
        "    Пример:\n"
        "    ```gost-flow\n"
        "    start: начало\n"
        "    io: Ввод n\n"
        "    if n > 0 {\n"
        "        call: res := calc(n)\n"
        "    } else {\n"
        "        proc: res := 0\n"
        "    }\n"
        "    io: Вывод res\n"
        "    end: конец\n"
        "    ```\n"
        f"    Рисунок N {dash} Схема алгоритма вычисления\n"
        "  • Для UML-диаграмм классов, ER-схем БД и архитектурных схем (где ГОСТ 19.701-90 "
        f"не применяется) используй блок ```` ```mermaid ```` и подпись `Рисунок N {dash} Название` под ним."
    )


def _cross_ref_rule() -> str:
    return (
        "Именованные кросс-ссылки (предпочтительно для длинных работ, чтобы нумерация не сбивалась): "
        "в конце заголовка, подписи таблицы/рисунка/листинга/приложения или после формулы можно добавить "
        "метку `{#id}` (латиница, цифры, `_`, `-`, например `Таблица – Сравнение {#tbl_cmp}` или "
        "`$$E = mc^2$$ {#eq_energy}`), а в тексте ссылаться через `[рис:id]`, `[табл:id]`, "
        "`[лист:id]`, `[форм:id]`, `[прил:id]`, `[разд:id]` — при сборке .docx подставятся точные номера."
    )


def _guap_brand_rule() -> str:
    return (
        "Брендбук ГУАП: не пиши тавтологию «Университет ГУАП» (аббревиатура уже содержит слово "
        "«университет») и не склоняй аббревиатуру («в ГУАПе», «ГУАПа») — используй неизменяемую форму "
        "«ГУАП» (например, «в ГУАП», «из ГУАП»)."
    )


def _display_refs_title(raw_refs_title: str) -> str:
    clean = (raw_refs_title or "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ").strip()
    if clean.upper() == "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ":
        return "Список использованных источников"
    return clean


def _build_express_lab_prompt(p: PromptParams) -> str:
    kind = "лабораторной" if p.work_type.upper().startswith("ЛАБ") else "практической"
    n = p.work_number or "1"
    dash = p.caption_dash if p.caption_dash in ("–", "—") else "–"
    refs_title = _display_refs_title(p.references_title)
    (tbl_1, tbl_next, tbl_k, lst_1, lst_next, lst_k, fig_1, fig_note, frm_fmt, frm_1) = _numbering_tokens(p.numbering_mode, n)
    concl_heading = "## ЗАКЛЮЧЕНИЕ" if p.conclusion_title == "ЗАКЛЮЧЕНИЕ" else "## Выводы"

    head = [f"Ты помогаешь студенту оформить отчёт по {kind} работе № {n}."]
    if p.discipline:
        head.append(f"Дисциплина: «{p.discipline}».")
    if p.topic:
        head.append(f"Тема работы: «{p.topic}».")
    if p.variant:
        head.append(f"Вариант: {p.variant}.")

    rules = [
        "Выдай ТОЛЬКО готовый текст отчёта в формате Markdown, без вступлений, "
        "комментариев и заключительных памяток. Без лишней воды, строго по делу.",
        "Разделы: `## N Название` (например `## 1 Цель работы`), подразделы: "
        "`### N.M Название` (например `### 1.1 Постановка задачи`), "
        "пункты 3-го уровня: `#### N.M.K Название` или `### N.M.K Название` "
        "(например `### 2.1.1 Описание алгоритма`). Заголовки без точки в конце.",
        f"Раздел `{concl_heading}` выводи без номера, в самом конце отчёта"
        + (f", затем `## {refs_title}` (нумерованный список)."
           if p.include_references else "."),
        "Списки: нумерованные `1.` / `2.` и маркированные `-`; вложенность — максимум 2 уровня, "
        "подпункты с отступом 4 пробела. Не используй жирный шрифт `**` и обратные кавычки "
        "для обычных слов.",
        f"Таблицы выдавай прямо в Markdown (`| a | b |` с разделителем `|---|---|`). "
        f"Над каждой таблицей одной строкой: `Таблица {tbl_1} {dash} Название` "
        f"(далее {tbl_next}). В тексте перед таблицей обязательно ссылайся на неё "
        f"(«в таблице {tbl_1} приведены …»). При необходимости сразу под таблицей указывай "
        f"`Источник: ...` или `Примечание {dash} Текст.`.",
        "Формулы пиши в LaTeX: инлайн `$...$`, выносные `$$...$$` с номером справа "
        f"в виде `{frm_fmt}`, например `$$ S = \\sum_{{i=1}}^{{n}} a_i \\qquad {frm_1} $$`. "
        "Простые выражения (`$O(n)$`, `$N \\le 800$`) тоже оформляй через `$...$`.",
        "Код оформляй блоками с указанием языка (```python ... ```). Над каждым блоком "
        f"одной строкой: `Листинг {lst_1} {dash} Название` (далее {lst_next}). "
        f"Перед листингом в тексте ссылайся на него («в листинге {lst_1} показан …»).",
        "Для каждого скриншота вставляй слот в таком виде (три строки подряд):\n"
        "```\n"
        f"[ВСТАВИТЬ СКРИНШОТ — Рисунок {fig_1}]\n"
        "*Что должно быть на скриншоте:* краткое пояснение, что именно показать\n"
        f"Рисунок {fig_1} {dash} Название рисунка\n"
        "```\n"
        "  (При необходимости перед подписью добавь "
        f"`Подрисуночный текст: 1 {dash} пояснение; 2 {dash} пояснение.`.)\n"
        f"  {fig_note} В тексте перед слотом обязательно "
        f"ссылайся на рисунок («на рисунке {fig_1} показано …»).",
        "Короткий код пиши прямо в Markdown (п. 7). Если ты работаешь с приложенным файлом "
        "исходного кода, можешь вставлять его целиком через `[ВСТАВИТЬ ТЕКСТ ФАЙЛА имя.расширение]` "
        "или конкретным фрагментом по номерам строк через `[ВСТАВИТЬ ТЕКСТ ФАЙЛА имя.расширение:15-64]` "
        "(поддерживаются также `:15-` от строки до конца и `:-40` с начала до строки) — с подписью "
        f"`Листинг {lst_1} {dash} Название` строкой выше. Для внешней таблицы используй "
        f"`[ВСТАВИТЬ ТАБЛИЦУ — описание]` с подписью `Таблица {tbl_1} {dash} Название` строкой выше.",
        "Не используй горизонтальные линии `---`, эмодзи и блок «Титульный лист».",
        _cross_ref_rule(),
        _guap_brand_rule(),
    ]
    if p.include_diagrams:
        rules.append(_diagram_rule(dash))
    out = ["\n".join(head), "", "ЖЁСТКИЕ ТРЕБОВАНИЯ К ФОРМАТУ ОТВЕТА:"]
    out += [f"{i}. {r}" for i, r in enumerate(rules, 1)]
    if p.requirements.strip():
        out += ["", "ТРЕБОВАНИЯ МЕТОДИЧКИ (выполни их все и отрази в отчёте):",
                p.requirements.strip()]
    out += ["", "Начинай ответ сразу с первого раздела (`## 1 ...`)."]
    return "\n".join(out)


def _build_express_academic_prompt(p: PromptParams) -> str:
    """Экспресс-промт для контрольных работ и рефератов (акцент на академический текст)."""
    spec = get_doc_type_spec(p.doc_type)
    dash = p.caption_dash if p.caption_dash in ("–", "—") else "–"
    refs_title = _display_refs_title(p.references_title)
    n = p.work_number or "1"
    (tbl_1, tbl_next, _tbl_k, lst_1, lst_next, lst_k, fig_1, fig_note, frm_fmt, frm_1) = _numbering_tokens(p.numbering_mode, n)

    if spec.id == "control_work":
        doc_label = f"контрольную работу № {n}" if p.work_number.strip() else "контрольную работу"
    else:
        doc_label = "академический реферат"

    head = [f"Ты помогаешь студенту ГУАП подготовить {doc_label} строго по ГОСТ 7.32-2017 и ГОСТ Р 7.0.100-2018."]
    if p.discipline:
        head.append(f"Дисциплина: «{p.discipline}».")
    if p.topic:
        head.append(f"Тема: «{p.topic}».")
    if p.variant:
        head.append(f"Вариант: {p.variant}.")

    rules = [
        "Выдай ТОЛЬКО готовый текст работы в формате Markdown, без вступительных реплик, "
        "комментариев и памяток. Пиши в строгом научном стиле от 3-го лица (без «я», «мы», разговорных оборотов).",
        "Обязательная структура: начните с `## ВВЕДЕНИЕ` (актуальность, цель, задачи), затем "
        "основные разделы `## 1 ...`, подразделы `### 1.1 ...`, пункты `#### 1.1.1 ...`, "
        "в конце — `## ЗАКЛЮЧЕНИЕ` (итоговые выводы по каждой задаче) и "
        f"`## {refs_title}` (нумерованный список по ГОСТ Р 7.0.100-2018, не менее {max(3, spec.min_references)} источников).",
        "Все источники из списка должны быть процитированы в тексте через квадратные скобки `[1]`, `[2]`, `[3]` "
        "в порядке первого упоминания.",
        "Списки: нумерованные `1.` / `2.` и маркированные `-`, не более 2 уровней вложенности. "
        "Не используй жирный шрифт `**` и обратные кавычки для обычных слов в абзацах.",
        f"Таблицы оформляй в Markdown с подписью строкой выше: `Таблица {tbl_1} {dash} Название` (далее {tbl_next}). "
        f"Перед таблицей ссылайся на неё («в таблице {tbl_1} приведены …»). При необходимости под таблицей добавляй "
        f"`Источник: ...` или `Примечание {dash} Текст.`.",
        "Формулы пиши в LaTeX: инлайн `$...$`, выносные `$$...$$` с номером справа "
        f"`{frm_fmt}`, например `$$ E = mc^2 \\qquad {frm_1} $$`.",
    ]
    if p.include_code_and_screenshots:
        rules.append(
            f"Листинги кода оформляй с указанием языка (```python ... ```) и подписью `Листинг {lst_1} {dash} Название` "
            f"(далее {lst_next}), либо срезом `[ВСТАВИТЬ ТЕКСТ ФАЙЛА имя.ext:15-64]` с подписью `Листинг {lst_1} {dash} Название`. "
            f"Скриншоты оформляй слотом `[ВСТАВИТЬ СКРИНШОТ — Рисунок {fig_1}]` + `*Что должно быть на скриншоте:* ...` "
            f"+ `Рисунок {fig_1} {dash} Название`. {fig_note}"
        )
    else:
        rules.append(
            "НЕ добавляй искусственные слоты скриншотов и листинги кода — сосредоточься на "
            "глубоком аналитическом, теоретическом и расчётном содержании."
        )
    if p.include_diagrams:
        rules.append(_diagram_rule(dash))
    rules.append(_cross_ref_rule())
    rules.append(_guap_brand_rule())
    rules.append("Не используй горизонтальные линии `---`, эмодзи и блок «Титульный лист».")

    out = ["\n".join(head), "", "ЖЁСТКИЕ ТРЕБОВАНИЯ К ФОРМАТУ ОТВЕТА:"]
    out += [f"{i}. {r}" for i, r in enumerate(rules, 1)]
    if p.requirements.strip():
        out += ["", "ЗАДАНИЕ / ТРЕБОВАНИЯ ПРЕПОДАВАТЕЛЯ:", p.requirements.strip()]
    out += ["", "Начинай ответ сразу с `## ВВЕДЕНИЕ`."]
    return "\n".join(out)


def _doc_role_phrase(p: PromptParams) -> str:
    spec = get_doc_type_spec(p.doc_type)
    if spec.id == "coursework":
        return "курсового проекта" if p.coursework_kind == "project" else "курсовой работы"
    if spec.id == "internship":
        pk = (p.practice_kind or "учебной").strip()
        pk_gen = pk[:-2] + "ой" if pk.lower().endswith("ая") else pk
        pt = (p.practice_type or "").strip()
        return f"отчёта по {pk_gen} ({pt}) практике" if pt else f"отчёта по {pk_gen} практике"
    if spec.id == "vkr_bachelor":
        return "выпускной квалификационной работы (бакалаврской работы)"
    if spec.id == "vkr_master":
        return "выпускной квалификационной работы (магистерской диссертации)"
    if spec.id == "vkr_spec_work":
        return "выпускной квалификационной работы специалиста (дипломной работы)"
    if spec.id == "vkr_spec_project":
        return "выпускной квалификационной работы специалиста (дипломного проекта)"
    return spec.name.lower()


def _clip_on_word_boundary(text: str, max_chars: int) -> str:
    """Обрезать фрагмент строго по границе слова с многоточием ``…``."""
    clean = " ".join(text.split())
    if len(clean) <= max_chars:
        return clean
    if max_chars <= 1:
        return "…"
    cut = clean[: max_chars - 1]
    if clean[max_chars - 1] != " ":
        ws_idx = cut.rfind(" ")
        if ws_idx > 0:
            cut = cut[:ws_idx]
    return f"{cut.rstrip(' ,;:-–—')}…"


def extract_report_context_for_abstract(markdown_text: str, *, max_snippet_chars: int = 700) -> str:
    """Извлечь компактный контекст из текущего Markdown отчёта для черновика ``РЕФЕРАТ``.

    Использует штатный парсер ``core.parser.parse_markdown`` (без дублирования разбора
    и без зависимости от ``PySide6``): возвращает перечень разделов, статистику блоков
    и фрагменты «Введения» / «Заключения».
    """
    from core.models import BlockType
    from core.parser import parse_markdown

    raw = (markdown_text or "").strip()
    if not raw:
        return ""

    doc = parse_markdown(raw).document
    headings: list[str] = []
    intro_parts: list[str] = []
    concl_parts: list[str] = []
    current_bucket: str | None = None

    n_tables = 0
    n_figs = 0
    n_listings = 0
    n_formulas = 0
    n_apps = 0

    for b in doc.blocks:
        bt = b.block_type
        txt = (b.text or "").strip()
        low_txt = txt.lower()
        if bt in (BlockType.SECTION, BlockType.SUBSECTION, BlockType.ITEM_HEADING):
            if txt:
                headings.append(txt)
            norm = low_txt.lstrip("0123456789. \t")
            if norm.startswith("введение"):
                current_bucket = "intro"
            elif norm.startswith(("заключение", "выводы")):
                current_bucket = "concl"
            else:
                current_bucket = None
        elif bt == BlockType.PAGE_BREAK_SECTION:
            kind = str(b.meta.get("kind") or "")
            if kind == "introduction":
                current_bucket = "intro"
                headings.append("ВВЕДЕНИЕ")
            elif kind == "conclusions":
                current_bucket = "concl"
                headings.append("ЗАКЛЮЧЕНИЕ")
            else:
                current_bucket = None
        elif bt == BlockType.APPENDIX:
            current_bucket = None
            n_apps += 1
            lbl = str(b.meta.get("appendix_label") or b.number or b.meta.get("raw_label") or "").strip()
            app_heading = f"ПРИЛОЖЕНИЕ {lbl}".strip()
            if txt:
                app_heading = f"{app_heading}: {txt}"
            headings.append(app_heading)
        elif bt == BlockType.PARAGRAPH and txt:
            if current_bucket == "intro" and len(" ".join(intro_parts)) < max_snippet_chars:
                intro_parts.append(txt)
            elif current_bucket == "concl" and len(" ".join(concl_parts)) < max_snippet_chars:
                concl_parts.append(txt)
        elif bt in (BlockType.TABLE, BlockType.EXTERNAL_TABLE):
            n_tables += 1
        elif bt in (BlockType.FIGURE, BlockType.DIAGRAM):
            n_figs += 1
        elif bt == BlockType.FIGURE_GROUP:
            n_figs += len(b.children) if getattr(b, "children", None) else 1
        elif bt in (BlockType.LISTING, BlockType.EXTERNAL_LISTING):
            n_listings += 1
        elif bt == BlockType.FORMULA_BLOCK:
            n_formulas += 1

    n_refs = len(doc.references)
    lines: list[str] = [
        f"Статистика текущего текста: {n_figs} рис., {n_tables} табл., "
        f"{n_listings} лист., {n_formulas} форм., {n_apps} прил., {n_refs} источников."
    ]
    if headings:
        lines.append("Структура разделов:")
        for h in headings[:24]:
            lines.append(f"- {h}")
        if len(headings) > 24:
            lines.append(f"- ... (ещё {len(headings) - 24} разделов)")
    if intro_parts:
        intro_clip = _clip_on_word_boundary(" ".join(intro_parts), max_snippet_chars)
        lines.append(f"Фрагмент «Введения»: {intro_clip}")
    if concl_parts:
        concl_clip = _clip_on_word_boundary(" ".join(concl_parts), max_snippet_chars)
        lines.append(f"Фрагмент «Заключения»: {concl_clip}")
    return "\n".join(lines)


def _build_project_chapter_prompt(p: PromptParams) -> str:
    """Проектный режим (для ИИ-чата): пораздельная генерация главы в синтаксисе v2.0.0."""
    spec = get_doc_type_spec(p.doc_type)
    dash = p.caption_dash if p.caption_dash in ("–", "—") else "–"
    refs_title = _display_refs_title(p.references_title)
    target = p.target_section.strip() or (
        spec.prompt_sections[0] if spec.prompt_sections else "Введение"
    )
    role_phrase = _doc_role_phrase(p)
    (tbl_1, _tbl_next, _tbl_k, lst_1, _lst_next, _lst_k, fig_1, fig_note, frm_fmt, _frm_1) = _numbering_tokens(p.numbering_mode, "1")

    head = [
        f"Ты помогаешь студенту ГУАП поэтапно написать пояснительную записку {role_phrase} "
        "строго по ГОСТ 7.32-2017 и в разметке GostGUAP Report v2.0.0.",
        f"ТЕКУЩИЙ ЦЕЛЕВОЙ РАЗДЕЛ (пиши ТОЛЬКО его): «{target}».",
    ]
    if p.discipline:
        head.append(f"Дисциплина: «{p.discipline}».")
    if p.topic:
        head.append(f"Тема: «{p.topic}».")

    rules = [
        "Выдай ТОЛЬКО готовый Markdown указанного раздела (без вступлений, вопросов и переписывания остальных глав).",
        "Иерархия заголовков строго без точек в конце: структурные элементы (`## РЕФЕРАТ`, `## ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ`, "
        f"`## ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ`, `## ВВЕДЕНИЕ`, `## ЗАКЛЮЧЕНИЕ`, `## {refs_title}`, "
        "`## ПРИЛОЖЕНИЕ А`), главы `## N Название`, подразделы `### N.M Название`, пункты `#### N.M.K Название`. "
        f"Для терминов и сокращений оформляй строки в формате `Термин {dash} определение` (по одной записи на строку).",
        "Научный стиль строго от 3-го лица, без `**` и обратных кавычек в обычном тексте, без `---` и эмодзи.",
        f"Таблицы: `Таблица {tbl_1} {dash} Название` над таблицей, ссылка в тексте до таблицы; под таблицей при "
        f"необходимости `Источник: ...` или `Примечание {dash} Текст.`.",
        f"Листинги: `Листинг {lst_1} {dash} Название` над блоком кода или срезом `[ВСТАВИТЬ ТЕКСТ ФАЙЛА путь:start-end]` "
        f"(формат `Листинг {lst_1} {dash} Название`).",
        f"Рисунки: слот `[ВСТАВИТЬ СКРИНШОТ — Рисунок {fig_1}]`, пояснение `*Что должно быть на скриншоте:* ...`, "
        f"при необходимости `Подрисуночный текст: 1 {dash} ...`, подпись `Рисунок {fig_1} {dash} Название`. {fig_note}",
        f"Формулы в LaTeX: инлайн `$...$`, выносные `$$...$$` с номером справа `{frm_fmt}`.",
        "Ссылки на источники оформляй в виде `[N]` по ГОСТ Р 7.0.100-2018. "
        "Для приложений используй `## ПРИЛОЖЕНИЕ А` и `*Заголовок приложения*` на следующей строке (с обязательной ссылкой в тексте).",
        _cross_ref_rule(),
        _guap_brand_rule(),
    ]
    if p.include_diagrams:
        rules.append(_diagram_rule(dash))

    if "реферат" in target.lower():
        rules.append(
            "ТРЕБОВАНИЯ К ЧЕРНОВИКУ «РЕФЕРАТ» (ГОСТ 7.32-2017): "
            "начни строго с `## РЕФЕРАТ`, на следующей строке вставь токен "
            "`[АВТОСТАТИСТИКА РЕФЕРАТА]` (он автоматически подставит актуальное число "
            "страниц Word { NUMPAGES }, рис., табл., прил. и источников при сборке), "
            "затем строку `КЛЮЧЕВЫЕ СЛОВА: ...` (5–15 терминов ВЕРХНИМ РЕГИСТРОМ через запятую), "
            "затем кратко (до 1 страницы): объект исследования, цель работы, методы, "
            "полученные результаты, область применения и практическую значимость."
        )

    out = ["\n".join(head)]
    if p.project_context.strip():
        out += ["", "КОНТЕКСТ ПРОЕКТА / ПЛАН / ЧТО УЖЕ НАПИСАНО:", p.project_context.strip()]
    out += ["", "ПРАВИЛА РАЗМЕТКИ GostGUAP Report v2.0.0:"]
    out += [f"{i}. {r}" for i, r in enumerate(rules, 1)]
    if p.requirements.strip():
        out += ["", "ТРЕБОВАНИЯ ЗАДАНИЯ / МЕТОДИЧКИ:", p.requirements.strip()]
    out += ["", f"Выдай сразу Markdown-текст раздела «{target}»."]
    return "\n".join(out)


def _build_project_ide_agent_prompt(p: PromptParams) -> str:
    """Промт для IDE-агента (Antigravity / Cursor / Claude Code) с доступом к репозиторию."""
    spec = get_doc_type_spec(p.doc_type)
    dash = p.caption_dash if p.caption_dash in ("–", "—") else "–"
    refs_title = _display_refs_title(p.references_title)
    role_phrase = _doc_role_phrase(p)
    target = p.target_section.strip()
    (tbl_1, _tbl_next, _tbl_k, lst_1, _lst_next, _lst_k, fig_1, fig_note, frm_fmt, _frm_1) = _numbering_tokens(p.numbering_mode, "1")

    head = [
        f"Ты работаешь как IDE-агент внутри репозитория проекта и готовишь пояснительную записку {role_phrase} "
        "ГУАП в разметке GostGUAP Report v2.0.0 (строго по ГОСТ 7.32-2017).",
    ]
    if p.discipline:
        head.append(f"Дисциплина: «{p.discipline}».")
    if p.topic:
        head.append(f"Тема: «{p.topic}».")
    if target:
        head.append(f"Целевой объём ответа: раздел «{target}» (либо полный черновик, если явно указано в задании).")
    else:
        head.append("Целевой объём ответа: полный структурированный черновик пояснительной записки (или по указанному разделу).")

    workflow = [
        "Изучи структуру репозитория (исходный код, тесты, README, файлы сборки CMake/pyproject/requirements, документацию).",
        "Выяви реальные модули, классы, алгоритмы, структуры данных, параметры запуска и результаты тестов — НЕ выдумывай несуществующие файлы, функции или метрики.",
        "Для демонстрации ключевых фрагментов кода используй точные срезы строк реальных файлов репозитория в формате "
        "`[ВСТАВИТЬ ТЕКСТ ФАЙЛА относительный/путь.py:start-end]` (например `:15-64`, `:15-`, `:-40`) — предварительно проверь реальные номера строк в файле!",
        "Сохрани готовый Markdown в отдельный файл (например `report_draft.md`) или выведи единым чистым Markdown-блоком без пояснительной воды.",
    ]

    syntax = [
        "Структурные элементы (каждый с новой страницы при сборке): `## РЕФЕРАТ` (второй строкой строго токен `[АВТОСТАТИСТИКА РЕФЕРАТА]` для автоматического подсчёта страниц Word `{ NUMPAGES }`, рис., табл., прил. и источников, затем `КЛЮЧЕВЫЕ СЛОВА: ...`), "
        "`## ТЕРМИНЫ И ОПРЕДЕЛЕНИЯ`, `## ПЕРЕЧЕНЬ СОКРАЩЕНИЙ И ОБОЗНАЧЕНИЙ` "
        f"(строки вида `Термин {dash} определение`), `## ВВЕДЕНИЕ`, `## ЗАКЛЮЧЕНИЕ`, "
        f"`## {refs_title}`, `## ПРИЛОЖЕНИЕ А` (далее `Б`, `В`… с заголовком `*Название приложения*` строкой ниже).",
        "Основная часть: `## 1 Название`, `### 1.1 Название`, `#### 1.1.1 Название` (без точек в конце).",
        f"Таблицы: `Таблица {tbl_1} {dash} Название` над таблицей, ссылка в тексте выше; при необходимости снизу "
        f"`Источник: ...` или `Примечание {dash} Текст.`.",
        f"Листинги: `Листинг {lst_1} {dash} Название` над кодовым блоком или над `[ВСТАВИТЬ ТЕКСТ ФАЙЛА путь:start-end]`, обязательная ссылка в тексте.",
        f"Рисунки: `[ВСТАВИТЬ СКРИНШОТ — Рисунок {fig_1}]`, `*Что должно быть на скриншоте:* ...`, "
        f"опционально `Подрисуночный текст: 1 {dash} ...`, `Рисунок {fig_1} {dash} Название`. {fig_note}",
        "Блок-схемы алгоритмов оформляй через ```` ```gost-flow ```` (ГОСТ 19.701-90), UML/ER/архитектуру — через ```` ```mermaid ````.",
        f"Формулы в LaTeX: инлайн `$...$`, блочные `$$...$$` с номером справа `{frm_fmt}`. Ссылки на литературу — `[N]` в порядке упоминания.",
        "Пиши строго в научном стиле от 3-го лица, без `**` и обратных кавычек для обычных слов, без `---` и эмодзи.",
        _cross_ref_rule(),
        _guap_brand_rule(),
    ]

    if spec.min_references > 0:
        syntax.append(
            f"Список использованных источников должен содержать не менее {spec.min_references} реальных источников по ГОСТ Р 7.0.100-2018."
        )
    if spec.is_vkr and spec.vkr_degree_level == "specialist":
        syntax.append(
            "Для ВКР специалиста дополнительно предусмотри раздел экономики и организации производства, "
            "а также раздел охраны труда и безопасности жизнедеятельности."
        )

    out = ["\n".join(head)]
    if p.project_context.strip():
        out += ["", "КОНТЕКСТ ПРОЕКТА И ПЛАН ОТ ПОЛЬЗОВАТЕЛЯ:", p.project_context.strip()]
    out += ["", "АЛГОРИТМ РАБОТЫ С РЕПОЗИТОРИЕМ:"]
    out += [f"{i}. {r}" for i, r in enumerate(workflow, 1)]
    out += ["", "СТРОГИЙ СИНТАКСИС GostGUAP Report v2.0.0:"]
    out += [f"{i}. {r}" for i, r in enumerate(syntax, 1)]
    if p.requirements.strip():
        out += ["", "ТРЕБОВАНИЯ ЗАДАНИЯ / МЕТОДИЧКИ:", p.requirements.strip()]
    out += ["", "Начни с анализа файлов репозитория, затем сформируй готовый Markdown строго в указанном формате."]
    return "\n".join(out)


def build_prompt(p: PromptParams) -> str:
    """Сформировать системный промт в нужном режиме (экспресс или проектный/IDE)."""
    spec = get_doc_type_spec(p.doc_type)
    eff_mode = (p.prompt_mode or spec.prompt_mode or "express").strip().lower()

    if eff_mode == "project":
        sub = (p.project_submode or "chapter").strip().lower()
        if sub == "ide_agent":
            return _build_project_ide_agent_prompt(p)
        return _build_project_chapter_prompt(p)

    if spec.id in ("control_work", "essay"):
        return _build_express_academic_prompt(p)

    return _build_express_lab_prompt(p)
