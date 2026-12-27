"""Генератор быстрого офлайн-HTML-превью (совместимого с Qt Rich Text / QTextBrowser).

Headless-модуль: строго без импортов PySide6 и без сети.
"""

from __future__ import annotations

import html
import re
from pathlib import Path
from typing import Any, Mapping
from urllib.parse import quote

from core.cross_refs import (
    PREFIX_TO_KIND,
    XREF_RE,
    block_anchor_kind,
    get_block_anchor_id,
)
from core.footnotes import assign_footnote_numbers, split_text_and_footnotes
from core.formula_omml import latex_to_unicode
from core.models import BlockType, DocBlock, ReportDocument, ReportOptions
from core.parser import (
    HyperlinkToken,
    InlineMathToken,
    InlineToken,
    TextToken,
    parse_markdown,
    tokenize_inline,
)

# Палитры превью (синхронизируются с активной темой dark/light).
PREVIEW_PALETTES: dict[str, dict[str, str]] = {
    "dark": {
        "page_bg": "#151921",
        "sheet_bg": "#1A1F28",
        "sheet_border": "#2C3444",
        "text": "#E8EDF5",
        "muted": "#9AA5B8",
        "heading": "#DCE8FF",
        "code_bg": "#101318",
        "code_border": "#333D50",
        "code_text": "#E2E8F0",
        "table_border": "#4A5873",
        "table_head_bg": "#212836",
        "link": "#5893FF",
        "xref_ok": "#77EBA9",
        "xref_bad_bg": "#4A1E26",
        "xref_bad_text": "#FCA7B4",
        "slot_empty_bg": "#2A2112",
        "slot_empty_border": "#A4761E",
        "slot_empty_text": "#FAD177",
        "slot_ok_bg": "#143524",
        "slot_ok_border": "#2A8554",
        "slot_ok_text": "#77EBA9",
        "note_bg": "#1C222D",
        "note_border": "#4B7EE8",
        "formula_bg": "#161B24",
        "hr": "#2C3444",
    },
    "light": {
        "page_bg": "#E9EDF5",
        "sheet_bg": "#FFFFFF",
        "sheet_border": "#C5CFDE",
        "text": "#111827",
        "muted": "#4B5563",
        "heading": "#0F172A",
        "code_bg": "#F8FAFC",
        "code_border": "#94A3B8",
        "code_text": "#1E293B",
        "table_border": "#334155",
        "table_head_bg": "#F1F5F9",
        "link": "#0563C1",
        "xref_ok": "#0F5132",
        "xref_bad_bg": "#FDECEC",
        "xref_bad_text": "#B91C1C",
        "slot_empty_bg": "#FFFBEB",
        "slot_empty_border": "#D97706",
        "slot_empty_text": "#92400E",
        "slot_ok_bg": "#ECFDF5",
        "slot_ok_border": "#059669",
        "slot_ok_text": "#065F46",
        "note_bg": "#F8FAFC",
        "note_border": "#2563EB",
        "formula_bg": "#F8FAFC",
        "hr": "#CBD5E1",
    },
}

_IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".webp"}


def get_preview_palette(theme: str = "dark") -> dict[str, str]:
    """Вернуть копию палитры HTML-превью для темы ``dark`` или ``light``."""
    key = "light" if (theme or "").strip().lower() == "light" else "dark"
    return dict(PREVIEW_PALETTES[key])


def _esc(text: str) -> str:
    return html.escape(text, quote=True)


def _file_url(path_str: str) -> str:
    p = Path(path_str)
    try:
        resolved = p.resolve()
        return resolved.as_uri()
    except (OSError, ValueError):
        return "file:///" + quote(str(p).replace("\\", "/"))


def _build_anchor_targets(doc: ReportDocument) -> dict[str, tuple[str, str]]:
    """Собрать карту ``anchor_id -> (kind, resolved_number_or_label)`` для превью."""
    targets: dict[str, tuple[str, str]] = {}
    formula_counter = 0
    for block in doc.blocks:
        if block.block_type == BlockType.FORMULA_BLOCK:
            formula_counter += 1
        anchor_id = get_block_anchor_id(block)
        if not anchor_id:
            continue
        kind = block_anchor_kind(block)
        if kind is None:
            continue
        if block.number:
            val = block.number
        elif block.block_type == BlockType.FORMULA_BLOCK:
            val = str(formula_counter)
        else:
            val = ""
        if val:
            targets[anchor_id] = (kind, val)
    return targets


def _render_xrefs_html(
    escaped_text: str,
    anchor_targets: Mapping[str, tuple[str, str]],
    palette: Mapping[str, str],
) -> str:
    """Подставить кросс-ссылки ``[тип:id]`` с подсветкой битых ссылок."""
    if "[" not in escaped_text or ":" not in escaped_text:
        return escaped_text

    def _repl(match: re.Match[str]) -> str:
        prefix = match.group("prefix").lower()
        anchor_id = match.group("id")
        expected = PREFIX_TO_KIND.get(prefix)
        target = anchor_targets.get(anchor_id)
        if expected is not None and target is not None and target[0] == expected and target[1]:
            return (
                f'<span style="color:{palette["xref_ok"]};font-weight:bold;">'
                f"{_esc(target[1])}</span>"
            )
        raw = match.group(0)
        return (
            f'<span style="background-color:{palette["xref_bad_bg"]};'
            f'color:{palette["xref_bad_text"]};font-weight:bold;">'
            f"{raw} ⚠</span>"
        )

    return XREF_RE.sub(_repl, escaped_text)


def _render_inlines_html(
    raw_or_tokens: str | list[InlineToken] | list[dict[str, Any]],
    anchor_targets: Mapping[str, tuple[str, str]],
    palette: Mapping[str, str],
    footnote_nums: Mapping[str, int] | None = None,
) -> str:
    if isinstance(raw_or_tokens, str):
        tokens = tokenize_inline(raw_or_tokens)
    else:
        tokens = []
        for item in raw_or_tokens:
            if isinstance(item, (TextToken, HyperlinkToken, InlineMathToken)):
                tokens.append(item)
            elif isinstance(item, dict):
                t = item.get("type")
                if t == "hyperlink":
                    tokens.append(HyperlinkToken(str(item.get("text", "")), str(item.get("url", ""))))
                elif t == "math":
                    tokens.append(InlineMathToken(str(item.get("latex", ""))))
                else:
                    tokens.append(
                        TextToken(
                            str(item.get("text", "")),
                            italic=bool(item.get("italic", False)),
                            code=bool(item.get("code", False)),
                        )
                    )

    parts: list[str] = []
    for tok in tokens:
        if isinstance(tok, TextToken):
            if footnote_nums and not tok.code and "[^" in tok.text:
                seg_parts: list[str] = []
                for seg_kind, seg_val in split_text_and_footnotes(tok.text):
                    if seg_kind == "footnote":
                        fnum = footnote_nums.get(seg_val)
                        if fnum is not None:
                            seg_parts.append(
                                f'<sup style="color:{palette["link"]};font-size:7.5pt;">{fnum}</sup>'
                            )
                        else:
                            seg_parts.append(_esc(f"[^{seg_val}]"))
                    else:
                        seg_parts.append(_render_xrefs_html(_esc(seg_val), anchor_targets, palette))
                esc = "".join(seg_parts)
            else:
                esc = _render_xrefs_html(_esc(tok.text), anchor_targets, palette)
            if tok.italic:
                esc = f"<i>{esc}</i>"
            parts.append(esc)
        elif isinstance(tok, HyperlinkToken):
            url = tok.url.strip()
            label = _esc(tok.text or url)
            if url.lower().startswith(("http://", "https://", "mailto:")):
                parts.append(
                    f'<a href="{_esc(url)}" style="color:{palette["link"]};'
                    f'text-decoration:underline;">{label}</a>'
                )
            else:
                parts.append(label)
        elif isinstance(tok, InlineMathToken):
            uni = _esc(latex_to_unicode(tok.latex))
            parts.append(f'<span style="font-family:\'Cambria Math\',\'Times New Roman\',serif;">{uni}</span>')
    return "".join(parts)


def _block_inlines_html(
    block: DocBlock,
    anchor_targets: Mapping[str, tuple[str, str]],
    palette: Mapping[str, str],
    footnote_nums: Mapping[str, int] | None = None,
) -> str:
    raw_inlines = block.meta.get("inlines") if isinstance(block.meta, dict) else None
    if isinstance(raw_inlines, list) and raw_inlines:
        return _render_inlines_html(raw_inlines, anchor_targets, palette, footnote_nums)
    return _render_inlines_html(block.text, anchor_targets, palette, footnote_nums)


def _bullet_glyph(bullet_style: str) -> str:
    if bullet_style == "en_dash":
        return "–"
    if bullet_style == "dot":
        return "•"
    return "-"


def _render_slot_card_html(
    *,
    kind_label: str,
    caption_line: str,
    hint: str,
    files: list[str],
    palette: Mapping[str, str],
    show_image_thumb: bool = False,
) -> str:
    existing = [f for f in files if f and Path(f).is_file()]
    if existing:
        names = ", ".join(_esc(Path(f).name) for f in existing)
        thumb_html = ""
        if show_image_thumb:
            for f in existing[:2]:
                if Path(f).suffix.lower() in _IMAGE_EXTS:
                    thumb_html += (
                        f'<div style="text-align:center;margin:6px 0;">'
                        f'<img src="{_file_url(f)}" width="320" />'
                        f"</div>"
                    )
        return (
            f'<table width="100%" cellspacing="0" cellpadding="6" '
            f'style="border:1px solid {palette["slot_ok_border"]};'
            f'background-color:{palette["slot_ok_bg"]};margin:6px 0;">'
            f'<tr><td style="color:{palette["slot_ok_text"]};font-size:9pt;">'
            f"<b>✓ {_esc(kind_label)}:</b> {names}"
            f"{thumb_html}"
            f"</td></tr></table>"
            f'<p align="center" style="margin:2px 0 8px 0;font-size:9.5pt;">'
            f"{_esc(caption_line)}</p>"
        )

    hint_html = (
        f'<br/><span style="color:{palette["muted"]};font-size:8.5pt;">{_esc(hint)}</span>'
        if hint
        else ""
    )
    return (
        f'<table width="100%" cellspacing="0" cellpadding="6" '
        f'style="border:1px solid {palette["slot_empty_border"]};'
        f'background-color:{palette["slot_empty_bg"]};margin:6px 0;">'
        f'<tr><td style="color:{palette["slot_empty_text"]};font-size:9pt;">'
        f"<b>[Пустой слот] {_esc(kind_label)}</b>{hint_html}"
        f"</td></tr></table>"
        f'<p align="center" style="margin:2px 0 8px 0;font-size:9.5pt;">'
        f"{_esc(caption_line)}</p>"
    )


def _render_table_html(
    block: DocBlock,
    anchor_targets: Mapping[str, tuple[str, str]],
    options: ReportOptions,
    palette: Mapping[str, str],
    footnote_nums: Mapping[str, int] | None = None,
) -> str:
    align = "right" if options.table_caption_align == "right" else "left"
    cap = f"Таблица {block.number}" if block.number else "Таблица"
    if block.caption:
        cap += f" – {block.caption}"
    parts = [
        f'<p align="{align}" style="margin:8px 0 3px 0;font-size:9.5pt;">'
        f"{_render_xrefs_html(_esc(cap), anchor_targets, palette)}</p>"
    ]
    rows = block.rows or []
    if rows:
        parts.append(
            f'<table width="100%" cellspacing="0" cellpadding="4" '
            f'style="border-collapse:collapse;border:1px solid {palette["table_border"]};margin-bottom:4px;">'
        )
        for r_idx, row in enumerate(rows):
            bg = f' style="background-color:{palette["table_head_bg"]};"' if r_idx == 0 else ""
            parts.append(f"<tr{bg}>")
            for cell in row:
                cell_html = _render_inlines_html(str(cell), anchor_targets, palette, footnote_nums)
                parts.append(
                    f'<td style="border:1px solid {palette["table_border"]};'
                    f'font-size:9pt;padding:3px 5px;">{cell_html}</td>'
                )
            parts.append("</tr>")
        parts.append("</table>")
    notes = block.meta.get("notes") if isinstance(block.meta, dict) else None
    if isinstance(notes, list):
        for note in notes:
            parts.append(
                f'<p style="margin:2px 0 6px 0;font-size:8.5pt;color:{palette["muted"]};">'
                f"{_render_inlines_html(str(note), anchor_targets, palette, footnote_nums)}</p>"
            )
    return "".join(parts)


def render_preview_html(
    markdown_text: str,
    *,
    options: ReportOptions | None = None,
    assets: Mapping[str, list[str]] | None = None,
    theme: str = "dark",
    work_num: str | int = "1",
    body_font_size: int | None = None,
) -> str:
    """Сформировать HTML-документ (совместимый с ``QTextBrowser``) из Markdown-текста."""
    opts = options or ReportOptions()
    asset_map = assets or {}
    palette = get_preview_palette(theme)
    font_pt = int(body_font_size or opts.body_font_size or 12)
    # В компактной боковой панели чуть уменьшаем визуальный кегль, сохраняя пропорцию 12 vs 14.
    preview_pt = 10 if font_pt <= 12 else 11

    if not (markdown_text or "").strip():
        return (
            f'<html><body style="background-color:{palette["page_bg"]};'
            f'color:{palette["muted"]};font-family:\'Times New Roman\',serif;'
            f'font-size:{preview_pt}pt;padding:18px;">'
            f'<p align="center" style="margin-top:40px;">'
            f"Начните вводить Markdown слева — здесь появится быстрое офлайн-превью."
            f"</p></body></html>"
        )

    parsed = parse_markdown(markdown_text, work_num=work_num)
    doc = parsed.document
    anchor_targets = _build_anchor_targets(doc)
    footnote_nums, ordered_footnotes = assign_footnote_numbers(doc)

    body_parts: list[str] = []
    formula_counter = 0

    for block in doc.blocks:
        bt = block.block_type

        if bt == BlockType.PAGE_BREAK_SECTION:
            title = block.text.strip().upper()
            body_parts.append(
                f'<hr style="border:0;border-top:1px dashed {palette["hr"]};margin:12px 0 8px 0;"/>'
                f'<p align="center" style="font-weight:bold;color:{palette["heading"]};'
                f'font-size:{preview_pt + 1}pt;margin:6px 0 8px 0;">{_esc(title)}</p>'
            )

        elif bt == BlockType.APPENDIX:
            lbl = f"ПРИЛОЖЕНИЕ {block.number}".strip() if block.number else "ПРИЛОЖЕНИЕ"
            body_parts.append(
                f'<hr style="border:0;border-top:1px dashed {palette["hr"]};margin:12px 0 8px 0;"/>'
                f'<p align="center" style="font-weight:bold;color:{palette["heading"]};'
                f'font-size:{preview_pt + 1}pt;margin:6px 0 2px 0;">{_esc(lbl)}</p>'
            )
            if block.text:
                body_parts.append(
                    f'<p align="center" style="font-weight:bold;color:{palette["heading"]};'
                    f'margin:0 0 8px 0;">{_esc(block.text)}</p>'
                )

        elif bt == BlockType.SECTION:
            prefix = f"{block.number}&nbsp;&nbsp;" if block.number else ""
            body_parts.append(
                f'<p style="font-weight:bold;color:{palette["heading"]};'
                f'font-size:{preview_pt + 1}pt;text-indent:24px;margin:12px 0 4px 0;">'
                f"{prefix}{_render_xrefs_html(_esc(block.text), anchor_targets, palette)}</p>"
            )

        elif bt == BlockType.SUBSECTION:
            prefix = f"{block.number}&nbsp;&nbsp;" if block.number else ""
            body_parts.append(
                f'<p style="font-weight:bold;color:{palette["heading"]};'
                f'text-indent:24px;margin:8px 0 4px 0;">'
                f"{prefix}{_render_xrefs_html(_esc(block.text), anchor_targets, palette)}</p>"
            )

        elif bt == BlockType.ITEM_HEADING:
            prefix = f"{block.number}&nbsp;&nbsp;" if block.number else ""
            body_parts.append(
                f'<p style="font-weight:bold;color:{palette["heading"]};'
                f'text-indent:24px;margin:6px 0 3px 0;">'
                f"{prefix}{_render_xrefs_html(_esc(block.text), anchor_targets, palette)}</p>"
            )

        elif bt == BlockType.PARAGRAPH:
            content = _block_inlines_html(block, anchor_targets, palette, footnote_nums)
            body_parts.append(
                f'<p align="justify" style="text-indent:24px;margin:2px 0 4px 0;'
                f'line-height:135%;">{content}</p>'
            )

        elif bt == BlockType.LIST_ITEM:
            indent = 24 if block.level <= 1 else 48
            if block.ordered:
                marker = f"{block.list_index})" if block.list_index else "1)"
            else:
                marker = _bullet_glyph(opts.bullet_style)
            content = _block_inlines_html(block, anchor_targets, palette, footnote_nums)
            body_parts.append(
                f'<p align="justify" style="margin:1px 0 2px {indent}px;line-height:130%;">'
                f"{_esc(marker)}&nbsp;&nbsp;{content}</p>"
            )

        elif bt == BlockType.NOTE:
            mode = block.meta.get("mode", "single") if isinstance(block.meta, dict) else "single"
            if mode == "group":
                items = block.meta.get("items", []) if isinstance(block.meta, dict) else []
                lines = [
                    f"<b>Примечания:</b>"
                ]
                for it in items:
                    if isinstance(it, dict):
                        idx = it.get("index", "")
                        inl = it.get("inlines") or it.get("text", "")
                        lines.append(f"{idx}. {_render_inlines_html(inl, anchor_targets, palette, footnote_nums)}")
                note_body = "<br/>".join(lines)
            else:
                note_body = f"Примечание – {_block_inlines_html(block, anchor_targets, palette, footnote_nums)}"
            body_parts.append(
                f'<table width="100%" cellspacing="0" cellpadding="5" '
                f'style="background-color:{palette["note_bg"]};'
                f'border-left:3px solid {palette["note_border"]};margin:4px 0;">'
                f'<tr><td style="font-size:{max(8, preview_pt - 1)}pt;">{note_body}</td></tr></table>'
            )

        elif bt == BlockType.TABLE:
            body_parts.append(_render_table_html(block, anchor_targets, opts, palette, footnote_nums))

        elif bt == BlockType.TERM_TABLE:
            rows = block.rows or []
            if rows:
                body_parts.append('<table width="100%" cellspacing="0" cellpadding="3" style="margin:4px 0;">')
                for row in rows:
                    left = _esc(str(row[0])) if len(row) > 0 else ""
                    right = _render_inlines_html(str(row[1]), anchor_targets, palette, footnote_nums) if len(row) > 1 else ""
                    body_parts.append(
                        f'<tr><td width="35%" valign="top"><b>{left}</b></td>'
                        f'<td valign="top">{right}</td></tr>'
                    )
                body_parts.append("</table>")

        elif bt == BlockType.LISTING:
            cap = f"Листинг {block.number}" if block.number else "Листинг"
            if block.caption:
                cap += f" – {block.caption}"
            code_esc = _esc(block.text.rstrip("\n")).replace("\n", "<br/>").replace("  ", "&nbsp;&nbsp;")
            body_parts.append(
                f'<p align="left" style="margin:8px 0 2px 0;font-size:9.5pt;">'
                f"{_render_xrefs_html(_esc(cap), anchor_targets, palette)}</p>"
                f'<table width="100%" cellspacing="0" cellpadding="6" '
                f'style="border:1px solid {palette["code_border"]};'
                f'background-color:{palette["code_bg"]};margin:0 0 6px 0;">'
                f'<tr><td style="font-family:\'Courier New\',monospace;font-size:8.5pt;'
                f'color:{palette["code_text"]};">{code_esc}</td></tr></table>'
            )

        elif bt == BlockType.FORMULA_BLOCK:
            formula_counter += 1
            num = block.number or str(formula_counter)
            uni = _esc(latex_to_unicode(block.text))
            body_parts.append(
                f'<table width="100%" cellspacing="0" cellpadding="6" '
                f'style="background-color:{palette["formula_bg"]};margin:6px 0;">'
                f'<tr>'
                f'<td width="90%" align="center" style="font-family:\'Cambria Math\',\'Times New Roman\',serif;'
                f'font-size:{preview_pt + 1}pt;">{uni}</td>'
                f'<td width="10%" align="right" style="color:{palette["muted"]};font-size:9pt;">({_esc(num)})</td>'
                f"</tr></table>"
            )

        elif bt == BlockType.FIGURE:
            cap = f"Рисунок {block.number}" if block.number else "Рисунок"
            if block.caption:
                cap += f" – {block.caption}"
            hint = str(block.meta.get("hint", "")) if isinstance(block.meta, dict) else ""
            files = list(asset_map.get(block.slot_id, []))
            body_parts.append(
                _render_slot_card_html(
                    kind_label="Рисунок / скриншот",
                    caption_line=cap,
                    hint=hint,
                    files=files,
                    palette=palette,
                    show_image_thumb=True,
                )
            )
            fig_note = block.meta.get("figure_note") if isinstance(block.meta, dict) else ""
            if fig_note:
                body_parts.append(
                    f'<p align="center" style="font-size:8.5pt;color:{palette["muted"]};margin:-4px 0 6px 0;">'
                    f"{_render_inlines_html(str(fig_note), anchor_targets, palette, footnote_nums)}</p>"
                )

        elif bt == BlockType.DIAGRAM:
            cap = f"Рисунок {block.number}" if block.number else "Рисунок"
            if block.caption:
                cap += f" – {block.caption}"
            engine = str(block.meta.get("engine", "diagram")) if isinstance(block.meta, dict) else "diagram"
            body_parts.append(
                f'<table width="100%" cellspacing="0" cellpadding="6" '
                f'style="border:1px solid {palette["note_border"]};'
                f'background-color:{palette["note_bg"]};margin:6px 0;">'
                f'<tr><td align="center" style="color:{palette["muted"]};font-size:9pt;">'
                f"<b>◈ Диаграмма ({_esc(engine)})</b><br/>"
                f'<span style="font-family:\'Courier New\',monospace;font-size:8pt;">'
                f"{_esc(block.text[:220])}{'...' if len(block.text) > 220 else ''}</span>"
                f"</td></tr></table>"
                f'<p align="center" style="margin:2px 0 8px 0;font-size:9.5pt;">{_esc(cap)}</p>'
            )

        elif bt == BlockType.EXTERNAL_LISTING:
            cap = f"Листинг {block.number}" if block.number else "Листинг"
            if block.caption:
                cap += f" – {block.caption}"
            files = list(asset_map.get(block.slot_id, []))
            body_parts.append(
                _render_slot_card_html(
                    kind_label="Внешний листинг кода",
                    caption_line=cap,
                    hint=f"Слот: {block.slot_id}",
                    files=files,
                    palette=palette,
                    show_image_thumb=False,
                )
            )

        elif bt == BlockType.EXTERNAL_TABLE:
            cap = f"Таблица {block.number}" if block.number else "Таблица"
            if block.caption:
                cap += f" – {block.caption}"
            files = list(asset_map.get(block.slot_id, []))
            body_parts.append(
                _render_slot_card_html(
                    kind_label="Внешняя таблица",
                    caption_line=cap,
                    hint=f"Слот: {block.slot_id}",
                    files=files,
                    palette=palette,
                    show_image_thumb=False,
                )
            )

    if ordered_footnotes:
        fn_items: list[str] = []
        for idx, fn in enumerate(ordered_footnotes, start=1):
            fn_html = _render_inlines_html(fn.text, anchor_targets, palette)
            fn_items.append(
                f'<p style="margin:2px 0;font-size:8.5pt;color:{palette["muted"]};">'
                f"<sup>{idx}</sup> {fn_html}</p>"
            )
        body_parts.append(
            f'<hr style="border:0;border-top:1px solid {palette["hr"]};margin:14px 0 6px 0;" width="35%" align="left"/>'
            + "".join(fn_items)
        )

    content_html = "\n".join(body_parts)
    return (
        f'<html><body style="background-color:{palette["page_bg"]};'
        f'color:{palette["text"]};font-family:\'Times New Roman\',serif;'
        f'font-size:{preview_pt}pt;margin:8px;">'
        f'<table width="100%" cellspacing="0" cellpadding="14" '
        f'style="background-color:{palette["sheet_bg"]};'
        f'border:1px solid {palette["sheet_border"]};">'
        f"<tr><td>{content_html}</td></tr></table>"
        f"</body></html>"
    )
