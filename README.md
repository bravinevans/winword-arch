# WinWord Desktop (`winword-desktop`)

Native PyQt6 Microsoft Word desktop suite packaged for Arch Linux (`PKGBUILD` / `pacman`), engineered by **@bravinevans**.

## Architecture

```mermaid
graph TD
    Entry["/usr/bin/winword -> winword.py"] --> Chrome["winword_app/chrome.py<br/>Frameless #2B579A TitleBar, Search Pill & Mini Toolbar"]
    Entry --> Widgets["winword_app/widgets.py<br/>RibbonGroups, Draggable Rulers & Dynamic Buttons"]
    Entry --> Canvas["winword_app/canvas_fx.py<br/>Paper Drop Shadows, Gridlines & Header/Footer Mode"]
    Entry --> Backstage["winword_app/backstage.py<br/>Metadata, Document Inspector, Snapshots & Multi-Format I/O"]
    Entry --> Home["winword_app/home_tools.py<br/>Clipboard History, Font/Paragraph Dialogs & Regex Find/Replace"]
    Entry --> InsertLayout["winword_app/insert_layout.py<br/>Equation Editor, Chart Builder, Page Setup & Watermarks"]
    Entry --> RefMail["winword_app/references_mailings.py<br/>APA/MLA/Chicago/IEEE Citations & Mail Merge Engine"]
    Entry --> RevDev["winword_app/review_view_dev.py<br/>Navigation Pane, Margin Comments, TTS & Python DOM Macro IDE"]
```

## Subsystems

- **Unified Office Chrome (`chrome.py`)**: Frameless `#2B579A` window header with AutoSave toggle, Quick Access Toolbar, centered command/document search (`Alt+Q`), window controls, and floating selection mini-toolbar.
- **Interactive Rulers & Canvas (`widgets.py`, `canvas_fx.py`)**: Synchronized horizontal and vertical rulers with draggable First-Line, Hanging/Left, and Right polygon indent markers, paper drop shadows, corner margin crop marks, and contextual Header/Footer editing mode.
- **9 Ribbon Tabs + Contextual Table Tools**: `Home`, `Insert`, `Design`, `Layout`, `References`, `Mailings`, `Review`, `View`, `Developer`, and dynamic `Table Tools`.
- **Document & Automation Engines**: Multi-format I/O (`.docx`, `.html`, `.txt`, `.md`, `.pdf`), CSV/JSON/SQLite Mail Merge, citation & bibliography manager, and an embedded Python DOM Macro IDE.

## Build & Install on Arch Linux

```bash
makepkg -sf
sudo pacman -U --noconfirm winword-desktop-2.0.0-1-any.pkg.tar.zst
winword --sample
```
