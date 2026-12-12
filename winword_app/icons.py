from PyQt6.QtCore import Qt, QByteArray, QRect
from PyQt6.QtGui import QIcon, QPixmap, QPainter, QColor, QFont, QPen
from PyQt6.QtSvg import QSvgRenderer

_SVGS: dict[str, str] = {
    "paste": '<rect x="5" y="4" width="10" height="13" rx="1.5" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M8 2h4v3H8z" fill="{c}"/><rect x="10" y="9" width="9" height="11" rx="1.2" fill="#FFFFFF" stroke="{c}" stroke-width="1.5"/>',
    "cut": '<circle cx="6.5" cy="17.5" r="2.5" fill="none" stroke="{c}" stroke-width="1.6"/><circle cx="17.5" cy="17.5" r="2.5" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M8.5 15.5L18 4M15.5 15.5L6 4" stroke="{c}" stroke-width="1.6" stroke-linecap="round"/>',
    "copy": '<rect x="8" y="7" width="11" height="13" rx="1.5" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M5 15V4.5A1.5 1.5 0 0 1 6.5 3H15" fill="none" stroke="{c}" stroke-width="1.6" stroke-linecap="round"/>',
    "painter": '<rect x="4" y="4" width="14" height="6" rx="1.5" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M18 7h2v5h-8v8" fill="none" stroke="{c}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>',
    "clear_format": '<path d="M5 6h14M12 6l-4 12M15 14l5 5M20 14l-5 5" stroke="{c}" stroke-width="1.6" stroke-linecap="round"/>',
    "bullets": '<circle cx="4.5" cy="6.5" r="1.4" fill="{c}"/><circle cx="4.5" cy="12" r="1.4" fill="{c}"/><circle cx="4.5" cy="17.5" r="1.4" fill="{c}"/><path d="M9 6.5h11M9 12h11M9 17.5h11" stroke="{c}" stroke-width="1.6" stroke-linecap="round"/>',
    "numbering": '<text x="3" y="8" font-size="6.5" font-family="sans-serif" font-weight="bold" fill="{c}">1</text><text x="3" y="14" font-size="6.5" font-family="sans-serif" font-weight="bold" fill="{c}">2</text><text x="3" y="20" font-size="6.5" font-family="sans-serif" font-weight="bold" fill="{c}">3</text><path d="M9 6.5h11M9 12h11M9 17.5h11" stroke="{c}" stroke-width="1.6" stroke-linecap="round"/>',
    "multilist": '<path d="M4 6h3M9 6h11M7 12h3M12 12h8M10 18h3M15 18h5" stroke="{c}" stroke-width="1.6" stroke-linecap="round"/>',
    "indent_dec": '<path d="M4 5h16M10 9.5h10M10 14.5h10M4 19h16M7 9.5L4 12l3 2.5" fill="none" stroke="{c}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>',
    "indent_inc": '<path d="M4 5h16M10 9.5h10M10 14.5h10M4 19h16M4 9.5L7 12l-3 2.5" fill="none" stroke="{c}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>',
    "pilcrow": '<path d="M10 4h7M12 4v16M15.5 4v16M10 4a4 4 0 0 0 0 8h2" fill="none" stroke="{c}" stroke-width="1.6" stroke-linecap="round"/>',
    "align_left": '<path d="M4 6h16M4 10h11M4 14h15M4 18h9" stroke="{c}" stroke-width="1.6" stroke-linecap="round"/>',
    "align_center": '<path d="M4 6h16M6.5 10h11M4.5 14h15M7.5 18h9" stroke="{c}" stroke-width="1.6" stroke-linecap="round"/>',
    "align_right": '<path d="M4 6h16M9 10h11M5 14h15M11 18h9" stroke="{c}" stroke-width="1.6" stroke-linecap="round"/>',
    "align_justify": '<path d="M4 6h16M4 10h16M4 14h16M4 18h16" stroke="{c}" stroke-width="1.6" stroke-linecap="round"/>',
    "line_spacing": '<path d="M10 6h10M10 12h10M10 18h10M5 6v12M3 8l2-2 2 2M3 16l2 2 2-2" fill="none" stroke="{c}" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round"/>',
    "shading": '<path d="M5 13l6-6 6 6-6 6-6-6z" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M4 20h16" stroke="#2B579A" stroke-width="2.2" stroke-linecap="round"/>',
    "borders": '<rect x="4" y="4" width="16" height="16" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M12 4v16M4 12h16" stroke="{c}" stroke-width="1.3" stroke-dasharray="2 2"/>',
    "find": '<circle cx="10.5" cy="10.5" r="6" fill="none" stroke="{c}" stroke-width="1.7"/><path d="M15 15l5 5" stroke="{c}" stroke-width="1.8" stroke-linecap="round"/>',
    "replace": '<path d="M4 7h11l-3-3M20 17H9l3 3" fill="none" stroke="{c}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>',
    "select": '<path d="M6 4l11 8-5 1.5L9.5 19z" fill="none" stroke="{c}" stroke-width="1.6" stroke-linejoin="round"/>',
    "cover_page": '<rect x="5" y="3" width="14" height="18" rx="1.5" fill="none" stroke="{c}" stroke-width="1.6"/><rect x="8" y="6" width="8" height="4" fill="{c}"/><path d="M8 13h8M8 16h5" stroke="{c}" stroke-width="1.4"/>',
    "blank_page": '<rect x="5" y="3" width="14" height="18" rx="1.5" fill="none" stroke="{c}" stroke-width="1.6"/>',
    "page_break": '<path d="M5 4h14v5H5zM5 15h14v5H5z" fill="none" stroke="{c}" stroke-width="1.5"/><path d="M3 12h18" stroke="#2B579A" stroke-width="1.6" stroke-dasharray="3 2"/>',
    "table": '<rect x="4" y="5" width="16" height="14" rx="1.2" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M4 9.5h16M4 14h16M9.5 5v14M14.5 5v14" stroke="{c}" stroke-width="1.3"/>',
    "picture": '<rect x="4" y="5" width="16" height="14" rx="1.5" fill="none" stroke="{c}" stroke-width="1.6"/><circle cx="9" cy="9.5" r="1.5" fill="{c}"/><path d="M5 17l4.5-4.5 3.5 3.5 2.5-2.5L19 17" fill="none" stroke="{c}" stroke-width="1.5" stroke-linejoin="round"/>',
    "shapes": '<circle cx="8.5" cy="9" r="4" fill="none" stroke="{c}" stroke-width="1.6"/><rect x="11" y="11" width="8" height="8" fill="#FFFFFF" stroke="{c}" stroke-width="1.6"/>',
    "smartart": '<rect x="3" y="5" width="7" height="4" rx="1" fill="none" stroke="{c}" stroke-width="1.5"/><rect x="14" y="5" width="7" height="4" rx="1" fill="none" stroke="{c}" stroke-width="1.5"/><rect x="8.5" y="15" width="7" height="4" rx="1" fill="none" stroke="{c}" stroke-width="1.5"/><path d="M10 7h4M12 9v6" stroke="{c}" stroke-width="1.4"/>',
    "chart": '<path d="M4 19h16M6 19v-7M11 19V7M16 19v-10" stroke="{c}" stroke-width="2.2" stroke-linecap="round"/>',
    "header": '<rect x="5" y="3" width="14" height="18" rx="1.5" fill="none" stroke="{c}" stroke-width="1.6"/><rect x="7" y="5.5" width="10" height="3" fill="#2B579A"/>',
    "footer": '<rect x="5" y="3" width="14" height="18" rx="1.5" fill="none" stroke="{c}" stroke-width="1.6"/><rect x="7" y="15.5" width="10" height="3" fill="#2B579A"/>',
    "page_num": '<rect x="5" y="3" width="14" height="18" rx="1.5" fill="none" stroke="{c}" stroke-width="1.6"/><text x="9.5" y="15" font-size="8" font-family="sans-serif" font-weight="bold" fill="{c}">#</text>',
    "callout": '<rect x="4" y="5" width="16" height="14" rx="1.5" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M7 9h10M7 12.5h7M7 16h9" stroke="{c}" stroke-width="1.4" stroke-linecap="round"/>',
    "link": '<path d="M10 14l4-4M8.5 11.5l-2 2a2.8 2.8 0 0 0 4 4l2-2M15.5 12.5l2-2a2.8 2.8 0 0 0-4-4l-2 2" fill="none" stroke="{c}" stroke-width="1.6" stroke-linecap="round"/>',
    "date": '<rect x="4" y="5" width="16" height="15" rx="1.5" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M4 9.5h16M8 3.5v3M16 3.5v3" stroke="{c}" stroke-width="1.6" stroke-linecap="round"/>',
    "equation": '<path d="M18 5H7l5 7-5 7h11" fill="none" stroke="{c}" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>',
    "symbol": '<path d="M6 18h4a5 5 0 1 1 4 0h4" fill="none" stroke="{c}" stroke-width="1.7" stroke-linecap="round"/>',
    "theme": '<rect x="4" y="4" width="16" height="16" rx="2" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M4 9h16M9 9v11" stroke="{c}" stroke-width="1.5"/>',
    "watermark": '<rect x="5" y="3" width="14" height="18" rx="1.5" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M8 15l8-6" stroke="#8A8886" stroke-width="2" stroke-linecap="round"/>',
    "page_color": '<path d="M12 4l6 7a6 6 0 1 1-12 0l6-7z" fill="none" stroke="{c}" stroke-width="1.6"/>',
    "page_border": '<rect x="4" y="4" width="16" height="16" fill="none" stroke="{c}" stroke-width="2.2"/><rect x="7" y="7" width="10" height="10" fill="none" stroke="{c}" stroke-width="1"/>',
    "margins": '<rect x="5" y="3" width="14" height="18" rx="1.2" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M8 3v18M16 3v18M5 6h14M5 18h14" stroke="#2B579A" stroke-width="1.1"/>',
    "orientation": '<rect x="4" y="6" width="16" height="12" rx="1.5" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M10 10l4 2-4 2z" fill="{c}"/>',
    "columns": '<rect x="4" y="4" width="16" height="16" rx="1.2" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M12 4v16M6.5 8h3M6.5 12h3M6.5 16h3M14.5 8h3M14.5 12h3M14.5 16h3" stroke="{c}" stroke-width="1.3"/>',
    "toc": '<path d="M5 6h9M17 6h2M5 10h9M17 10h2M5 14h9M17 14h2M5 18h9M17 18h2" stroke="{c}" stroke-width="1.6" stroke-linecap="round"/>',
    "footnote": '<rect x="5" y="3" width="14" height="18" rx="1.5" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M8 15h8M8 18h5" stroke="#2B579A" stroke-width="1.6"/>',
    "citation": '<path d="M6 8h4v5H6zM14 8h4v5h-4zM10 13l-2 4M18 13l-2 4" fill="none" stroke="{c}" stroke-width="1.6"/>',
    "envelope": '<rect x="3" y="6" width="18" height="12" rx="1.5" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M3 7l9 6 9-6" fill="none" stroke="{c}" stroke-width="1.6"/>',
    "spelling": '<path d="M6 14l3-8 3 8M7 12h4M14 16l2.5 2.5L21 13" fill="none" stroke="{c}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>',
    "thesaurus": '<rect x="5" y="3" width="14" height="18" rx="1.5" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M9 3v18M12 8h4M12 12h4" stroke="{c}" stroke-width="1.5"/>',
    "comment": '<path d="M4 5h16v11H9l-5 4z" fill="none" stroke="{c}" stroke-width="1.6" stroke-linejoin="round"/>',
    "track_changes": '<path d="M4 7h11M4 12h8M4 17h12M15 11l4-4 2 2-4 4-3 1z" fill="none" stroke="{c}" stroke-width="1.5" stroke-linecap="round"/>',
    "accept": '<path d="M5 12.5l4.5 4.5L19 7" fill="none" stroke="#107C10" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/>',
    "reject": '<path d="M6 6l12 12M18 6L6 18" stroke="#A4262C" stroke-width="2" stroke-linecap="round"/>',
    "draft": '<path d="M5 4h14v16H5z" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M8 8h8M8 11h8M8 14h5M8 17h4" stroke="{c}" stroke-width="1.4" stroke-linecap="round"/>',
    "document": '<path d="M6 3h8l4 4v14H6z" fill="none" stroke="{c}" stroke-width="1.6" stroke-linejoin="round"/><path d="M14 3v5h5M9 12h6M9 15h6M9 18h4" stroke="{c}" stroke-width="1.4" stroke-linecap="round" stroke-linejoin="round"/>',
    "focus": '<path d="M4 9V4h5M20 9V4h-5M4 15v5h5M20 15v5h-5" fill="none" stroke="{c}" stroke-width="1.7" stroke-linecap="round"/>',
    "dark_mode": '<path d="M15.5 4.5A8 8 0 1 0 19.5 16 6.5 6.5 0 0 1 15.5 4.5z" fill="none" stroke="{c}" stroke-width="1.6"/>',
    "one_page": '<rect x="6" y="3" width="12" height="18" rx="1.2" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M9 8h6M9 12h6" stroke="{c}" stroke-width="1.4"/>',
    "inspect": '<rect x="4" y="4" width="16" height="16" rx="2" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M8 9l3 3-3 3M13 15h4" fill="none" stroke="{c}" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round"/>',
    "lock": '<rect x="5" y="11" width="14" height="9" rx="1.5" fill="none" stroke="{c}" stroke-width="1.6"/><path d="M8 11V8a4 4 0 0 1 8 0v3" fill="none" stroke="{c}" stroke-width="1.6"/>',
    "save": '<path d="M5 4h11l3 3v13H5z" fill="none" stroke="{c}" stroke-width="1.6"/><rect x="8" y="4" width="6" height="4" fill="none" stroke="{c}" stroke-width="1.4"/><rect x="8" y="13" width="8" height="7" fill="none" stroke="{c}" stroke-width="1.4"/>',
    "undo": '<path d="M9 7L4 12l5 5M4 12h11a5 5 0 0 1 0 10h-2" fill="none" stroke="{c}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>',
    "redo": '<path d="M15 7l5 5-5 5M20 12H9a5 5 0 0 0 0 10h2" fill="none" stroke="{c}" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>',
    "print": '<path d="M7 8V4h10v4M6 15H4v-5h16v5h-2" fill="none" stroke="{c}" stroke-width="1.6"/><rect x="7" y="13" width="10" height="7" fill="none" stroke="{c}" stroke-width="1.6"/>',
    "launcher": '<path d="M4 4h14v14M18 18L9 9" fill="none" stroke="{c}" stroke-width="1.6" stroke-linecap="round"/>',
    "window_minimize": '<path d="M5 15h14" fill="none" stroke="{c}" stroke-width="1.6" stroke-linecap="square"/>',
    "window_maximize": '<rect x="5" y="5" width="14" height="14" fill="none" stroke="{c}" stroke-width="1.6"/>',
    "window_restore": '<path d="M8 5h11v12H8zM5 8v11h11" fill="none" stroke="{c}" stroke-width="1.6" stroke-linejoin="round"/>',
    "window_close": '<path d="M6 6l12 12M18 6L6 18" fill="none" stroke="{c}" stroke-width="1.6" stroke-linecap="square"/>',
    "blank_doc": '<path d="M6 3h8l4 4v14H6z" fill="#FFFFFF" stroke="#8A8886" stroke-width="1"/><path d="M14 3v5h5" fill="#2B579A" stroke="#2B579A" stroke-width="1"/><path d="M9 12h6M9 15h6M9 18h4" stroke="#8A8886" stroke-width="1.2"/>',
    "spec_doc": '<path d="M6 3h8l4 4v14H6z" fill="#FFFFFF" stroke="#8A8886" stroke-width="1"/><path d="M14 3v5h5" fill="#2B579A" stroke="#2B579A" stroke-width="1"/><rect x="9" y="10" width="7" height="3" rx=".5" fill="#D2E3FC"/><path d="M9 16h6M9 18h5" stroke="#8A8886" stroke-width="1.2"/>',
    "report_doc": '<path d="M6 3h8l4 4v14H6z" fill="#FFFFFF" stroke="#8A8886" stroke-width="1"/><path d="M14 3v5h5" fill="#2B579A" stroke="#2B579A" stroke-width="1"/><path d="M9 11h6M9 14h6M9 17h4" stroke="#8A8886" stroke-width="1.2"/><path d="M9 9h5" stroke="#C50F1F" stroke-width="1.4"/>',
    "resume_doc": '<path d="M6 3h8l4 4v14H6z" fill="#FFFFFF" stroke="#8A8886" stroke-width="1"/><path d="M14 3v5h5" fill="#2B579A" stroke="#2B579A" stroke-width="1"/><path d="M9 10v9M11 11h5M11 14h5M11 17h4" stroke="#8A8886" stroke-width="1.2"/><path d="M9 10h2" stroke="#2B579A" stroke-width="1.5"/>',
    "notes_doc": '<path d="M6 3h8l4 4v14H6z" fill="#FFFFFF" stroke="#8A8886" stroke-width="1"/><path d="M14 3v5h5" fill="#2B579A" stroke="#2B579A" stroke-width="1"/><path d="M9 11h6M9 14h6M9 17h6" stroke="#8A8886" stroke-width="1.2"/><circle cx="8" cy="11" r=".7" fill="#C50F1F"/>',
    "folder": '<path d="M3 7a1.5 1.5 0 0 1 1.5-1.5H9l2 2H19.5A1.5 1.5 0 0 1 21 9v8.5a1.5 1.5 0 0 1-1.5 1.5h-15A1.5 1.5 0 0 1 3 17.5z" fill="#FFCA6A" stroke="#C77B00" stroke-width="1.4"/><path d="M3 10h18" stroke="#E8A317" stroke-width="1.2"/>',
    "read_mode": '<path d="M3 6c3-1 6-1 9 1 3-2 6-2 9-1v12c-3-1-6-1-9 1-3-2-6-2-9-1z" fill="#FFFFFF" stroke="{c}" stroke-width="1.5"/><path d="M12 7v12" stroke="{c}" stroke-width="1.5"/><path d="M5 9c2-.5 4-.3 5.5.5M14 9.5c1.5-.8 3.5-1 5.5-.5" stroke="#8AB4F8" stroke-width="1.1"/>',
    "print_layout": '<rect x="5" y="3" width="14" height="18" rx="1.2" fill="#FFFFFF" stroke="{c}" stroke-width="1.6"/><path d="M8 7h8M8 11h8M8 15h5" stroke="{c}" stroke-width="1.4" stroke-linecap="round"/><path d="M8 18h8" stroke="#C50F1F" stroke-width="1.1"/>',
    "web_layout": '<circle cx="12" cy="12" r="8" fill="#EAF3E2" stroke="{c}" stroke-width="1.5"/><ellipse cx="12" cy="12" rx="3.5" ry="8" fill="none" stroke="{c}" stroke-width="1.3"/><path d="M4 12h16" stroke="#107C41" stroke-width="1.3"/>',
}

_TYPO_GLYPHS = {
    "bold": ("B", True, False, False, None),
    "italic": ("I", False, True, False, None),
    "underline": ("U", False, False, True, None),
    "strikethrough": ("ab", False, False, False, "strike"),
    "subscript": ("x₂", False, False, False, None),
    "superscript": ("x²", False, False, False, None),
    "grow_font": ("A▲", True, False, False, None),
    "shrink_font": ("A▼", False, False, False, None),
    "change_case": ("Aa", False, False, False, None),
    "fontcolor": ("A", True, False, False, "#C50F1F"),
    "highlight": ("ab", False, False, False, "#FFF100"),
}


def fluent_icon(name: str, color: str = "#2B579A", size: int = 20) -> QIcon:
    if name in _TYPO_GLYPHS:
        glyph, is_b, is_i, is_u, bar_col = _TYPO_GLYPHS[name]
        pm = QPixmap(size, size)
        pm.fill(Qt.GlobalColor.transparent)
        p = QPainter(pm)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        family = "Georgia" if name in {"bold", "italic", "underline"} else "Segoe UI"
        f = QFont(family, max(8, int(size * 0.62)))
        f.setBold(is_b)
        f.setItalic(is_i)
        f.setUnderline(is_u)
        p.setFont(f)
        p.setPen(QColor(color))
        text_rect = QRect(0, 0, size, size - (4 if bar_col and bar_col != "strike" else 0))
        p.drawText(text_rect, Qt.AlignmentFlag.AlignCenter, glyph)
        if bar_col == "strike":
            p.setPen(QPen(QColor(color), 1.4))
            p.drawLine(2, size // 2, size - 2, size // 2)
        elif bar_col:
            p.fillRect(2, size - 4, size - 4, 3, QColor(bar_col))
        p.end()
        return QIcon(pm)

    body = _SVGS.get(name, _SVGS["print_layout"]).format(c=color)
    svg = f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" width="{size}" height="{size}">{body}</svg>'
    renderer = QSvgRenderer(QByteArray(svg.encode("utf-8")))
    pm = QPixmap(size, size)
    pm.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pm)
    renderer.render(painter)
    painter.end()
    return QIcon(pm)
