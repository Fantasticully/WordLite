# WordLite — Web-Based Word Viewer & Editor

A lightweight, 100% client-side web application for viewing, editing, commenting on, and exporting **Microsoft Word (`.docx`)** documents directly in the browser with pure **HTML, CSS, and JavaScript**.

Designed to work seamlessly across **desktop PCs, laptops, tablets, and smartphones**—either via the modular project files (`index.html`), the hosted GitHub Pages app, or the single-file portable `WordLite-standalone.html`. All document parsing and exporting happens locally in your browser with zero server uploads.

**Live App (GitHub Pages):** <https://fantasticully.github.io/WordLite/>  
**Standalone Single File:** [WordLite-standalone.html](WordLite-standalone.html) ([direct link](https://fantasticully.github.io/WordLite/WordLite-standalone.html))

[![Deploy WordLite to GitHub Pages](https://github.com/Fantasticully/WordLite/actions/workflows/deploy-pages.yml/badge.svg)](https://github.com/Fantasticully/WordLite/actions/workflows/deploy-pages.yml)

---

## Key Features

- **Microsoft Word-Style Tabbed Ribbon**
  - **Home:** Undo/Redo, Heading/Quote block styles, Font Family (including `Calibri`, `Arial`, `Arial Narrow`, `Times New Roman`, `Georgia`, `Cambria`, `Tahoma`, etc.), exact Font Size (`7pt–48pt`), Bold/Italic/Underline/Strikethrough, **Superscript (`X²`) & Subscript (`X₂`)**, Text & Highlight Colors, Clear Formatting, Alignment, Bulleted & Numbered Lists, Indent/Outdent, and quick Comment.
  - **Import & Insert:** Open Word files, **Insert from File** (merge content and comments from another document directly at the cursor), Page Break, Horizontal Line, configurable Tables (`2×2` up to `5×3`), Pictures, Hyperlinks, rich **Header** & **Footer** (with embedded logos), dynamic **Page #** field, and Date.
  - **Layout (Matching Microsoft Word):**
    - **Margins:** Normal (`1"`), Narrow (`0.5"`), Moderate (`1"` / `0.75"`), Wide (`1"` / `2"`), and **Custom Margins** (Top, Bottom, Left, Right, Header & Footer edge distance in `cm` or `in`, auto-populated from imported `.docx` files)
    - **Orientation:** Portrait & Landscape
    - **Page Size:** Letter, A4, Legal, Executive, A5, B5 (plus exact custom page-size round-tripping)
    - **Columns:** 1, 2, or 3 columns
    - **Paragraph & Line Spacing:** Line spacing (`1.0`, `1.15`, `1.5`, `2.0`) and spacing Before/After (`0–18pt`)
  - **Review:** Add anchored or general comments, toggle the comments pane, filter (`All` / `Open` / `Resolved`), reply in threads, view live word/character count, and export `.docx`.
  - **Contextual Table Tools & Picture Format Tabs (Word-style):**
    - **Table Tools** (appears automatically when tapping a table): Insert/Delete Rows & Columns, Merge Right / Split Cell, Vertical Alignment (`Top` / `Middle` / `Bottom`), Cell Shading, Border Presets (`All Borders`, `Thick Outer Box`, `Outside Only`, `No Borders`), Row Height, and Delete Table.
    - **Picture Format** (appears automatically when tapping an image): Width Presets (`25%` / `50%` / `75%` / `100%`), exact Width (`px`), Reset Size, Alignment (`Left` / `Center` / `Right`), Border & Rounded toggles, Replace Picture, and Delete Picture.
- **Multi-Format Document Import & Export**
  - **Supported Imports:** `.docx`, `.doc` (HTML & legacy binary compatibility mode), `.dox`, `.rtf`, `.odt`, `.html`, `.htm`, and `.txt` — via file picker or drag-and-drop.
  - **Supported Exports:** Standards-compliant **Word Document (`.docx`)**, legacy **Word 97–2003 (`.doc`)**, standalone **Web Page (`.html`)**, and **Print / Save as PDF** with dynamic `@page` size and margin syncing.
- **Anchored Comments & Collaboration Review**
  - Select any text to attach an anchored comment via the ribbon, floating selection toolbar, or `Ctrl/Cmd+Alt+M`.
  - Bidirectional highlight sync between document anchors and comment cards, threaded replies, resolve/reopen status, and native `word/comments.xml` round-tripping in `.docx`.
- **Responsive UI, Dark Mode & Local Autosave**
  - Adapts automatically to desktop, tablet, and mobile viewports (collapsible mobile drawer for comments, scrollable ribbon, zoom controls `60%–150%`, light/dark UI theme, and automatic browser `localStorage` autosave).

---

## Repository Structure

```text
.
├── .github/
│   └── workflows/
│       ├── ci.yml                # PR & branch syntax and local asset validation
│       └── deploy-pages.yml      # Build, validate & deploy to GitHub Pages
├── css/
│   └── styles.css                # Responsive desktop, tablet, mobile, dark mode & print styles
├── js/
│   ├── docx-parser.js            # Client-side parser for .docx, .doc, .rtf, .odt, .html & .txt
│   ├── docx-exporter.js          # Strict OOXML .docx, .doc & .html document exporter
│   ├── comments.js               # Anchored comments, replies, filters & sidebar drawer manager
│   └── editor.js                 # Main ribbon controller, layout engine, shortcuts & autosave
├── index.html                    # Modular web app entry point
├── WordLite-standalone.html      # All-in-one single HTML file (HTML + CSS + all JS bundled inline)
├── .nojekyll                     # Disables Jekyll processing on GitHub Pages
├── .gitignore                    # Git ignore rules
├── LICENSE                       # GNU General Public License v3.0 (GPL-3.0)
└── README.md                     # Documentation
```

---

## How to Run (PC, Mobile & GitHub Pages)

No build tools, Node.js, or backend server are required.

### 1. Clone and Run on PC (Windows / macOS / Linux)

```bash
git clone https://github.com/Fantasticully/WordLite.git
cd WordLite
```

- Double-click **`index.html`** (or **`WordLite-standalone.html`**) to open directly in Chrome, Edge, Safari, or Firefox, or serve locally:

```bash
python3 -m http.server 8080
```

Then visit `http://localhost:8080`.

### 2. Run on Mobile Devices (iPhone / iPad / Android) or Standalone

- **Option A (GitHub Pages — Recommended for instant access):**
  1. Open <https://fantasticully.github.io/WordLite/> on any desktop, tablet, or phone (and optionally use *Add to Home Screen*).
- **Option B (Portable Single File — No Clone Needed):**
  1. Download **[WordLite-standalone.html](WordLite-standalone.html)** (click the file on GitHub and choose **Download raw file**, or save it from <https://fantasticully.github.io/WordLite/WordLite-standalone.html>).
  2. Open `WordLite-standalone.html` directly in any browser on PC or mobile.
  > **Note:** Opening and exporting ZIP-based formats (`.docx` / `.odt`) loads [JSZip](https://stuk.github.io/jszip/) from jsDelivr CDN, so an internet connection is required for those formats; editing, `.doc`, `.rtf`, `.html`, `.txt`, and Print/PDF work fully offline.

---

## Run with GitHub Actions (Build & Deploy)

This repository includes two GitHub Actions workflows under `.github/workflows/`:

### 1. Enable GitHub Pages (one-time)

1. Open **Settings → Pages** (Build and deployment).
2. Under **Source**, choose **GitHub Actions**.

### 2. Deploy or Trigger Manually

1. Push commits to `main` to deploy automatically, **or** open the **Actions** tab → **Deploy WordLite to GitHub Pages** → **Run workflow**.
2. Once finished, the site is published at <https://fantasticully.github.io/WordLite/>.

### Workflow Overview

| Workflow | Trigger | What It Does |
| --- | --- | --- |
| `deploy-pages.yml` | `push` to `main`, `workflow_dispatch` | Runs `node --check` on `js/*.js`, stages `index.html`, `WordLite-standalone.html`, `.nojekyll`, `css/`, and `js/` into `_site/`, and deploys via `actions/deploy-pages@v4` |
| `ci.yml` | `pull_request` to `main`, `push` to other branches | Runs `node --check` on `js/*.js`, verifies every local `href`/`src` asset referenced by `index.html` exists, and confirms `WordLite-standalone.html` is present and non-empty |

---

## Microsoft Word OOXML Compatibility

Exported `.docx` files follow strict OOXML (`WordprocessingML`) element ordering so they open cleanly in Microsoft Word (Windows, macOS, and Web) without layout distortion:

- Exact `<w:sectPr>` page size, orientation, margins, columns, and `word/header1.xml` / `word/footer1.xml`
- Fixed-grid tables (`<w:tblGrid>` + `<w:tcW>`) scaled to printable content width so columns do not collapse or distort
- Aspect-ratio-locked images clamped to printable width in EMUs
- Real Word page breaks (`<w:br w:type="page"/>`), `word/numbering.xml` list definitions, and native `word/comments.xml`
- Modern Word compatibility settings (`word/settings.xml`, `compatibilityMode=15`)

---

## License

Copyright (C) 2026 Fantasticully.

This project's source code is licensed under the **GNU General Public License v3.0 (GPL-3.0)** — see the [LICENSE](LICENSE) file for details. Client-side `.docx` / `.odt` ZIP archive handling uses [JSZip](https://stuk.github.io/jszip/) via jsDelivr CDN under its respective open-source license.
