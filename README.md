# WordLite — Web-Based Word Viewer & Editor

**Live App (GitHub Pages):** https://fantasticully.github.io/WordLite/  
**Standalone Single-File Version:** [WordLite-standalone.html](WordLite-standalone.html) (or [open directly](https://fantasticully.github.io/WordLite/WordLite-standalone.html))

A responsive, client-side Microsoft Word document viewer and editor built with pure **HTML, CSS, and JavaScript**. Designed to work seamlessly across **PC, tablet, and mobile** devices and export standards-compliant `.docx` files that open cleanly in Microsoft Word without distortion.

All parsing and exporting happens **100% locally in your browser** — no documents are uploaded to any server.

## Word-Style Ribbon Tabs

- **Home:** Undo/Redo, Heading/Quote styles, Font Family, exact Font Size (`9pt–48pt`), Bold/Italic/Underline/Strikethrough, Text & Highlight Colors, Clear Formatting, Alignment, Bulleted & Numbered Lists, Indent/Outdent, and quick Comment.
- **Import & Insert:**
  - **Open Word File** (`.docx`, `.doc`, `.dox`, `.rtf`, `.odt`, `.html`, `.txt`)
  - **Insert from File** (merge content & comments from another document directly at the cursor)
  - **Page Break** & **Horizontal Line**
  - **Tables** (`2×2` up to `5×3`), **Pictures**, **Hyperlinks**, **Header**, **Footer**, and **Date**
- **Layout (same as Microsoft Word):**
  - **Margins:** Normal (1"), Narrow (0.5"), Moderate (1" / 0.75"), Wide (1" / 2")
  - **Orientation:** Portrait & Landscape
  - **Page Size:** Letter, A4, Legal, Executive
  - **Columns:** 1, 2, or 3 columns
  - **Paragraph & Line Spacing:** Line spacing (`1.0`, `1.15`, `1.5`, `2.0`) and spacing Before/After (`0–18pt`)
- **Review:** Add anchored or general comments, toggle the comments pane, reply/resolve/filter comments, view word count, and export `.docx`.

## Microsoft Word Compatibility

Exported `.docx` files follow strict OOXML (`WordprocessingML`) schema ordering and include:
- Exact `<w:sectPr>` page size, orientation, margins, columns, and `word/header1.xml` / `word/footer1.xml`
- Fixed-grid tables (`<w:tblGrid>` + `<w:tcW>`) scaled to printable content width so columns do not collapse or distort
- Aspect-ratio-locked images clamped to printable width in EMUs
- Real Word page breaks (`<w:br w:type="page"/>`) and native `word/comments.xml`
- Modern Word compatibility settings (`word/settings.xml`, `compatibilityMode=15`)

## Run Locally

### Option 1: Standalone Single File (No Clone Needed)

Download **[WordLite-standalone.html](WordLite-standalone.html)** (click the file on GitHub and use **Download raw file**) and double-click it to open directly in any modern browser. All HTML, CSS, and JavaScript are bundled inside that single file.

> Note: Opening and exporting `.docx` / `.odt` files loads [JSZip](https://stuk.github.io/jszip/) from jsDelivr CDN, so an internet connection is needed for ZIP-based formats; editing, `.doc`, `.rtf`, `.html`, `.txt`, and Print/PDF work fully offline.

### Option 2: Full Repository

Open [index.html](index.html) directly in any modern browser, or serve the folder locally:

```bash
python3 -m http.server 8080
```

Then visit `http://localhost:8080`.

## Deploy to GitHub Pages

This repository includes GitHub Actions workflows in `.github/workflows/`:

- **`deploy-pages.yml`** — Validates JS syntax, packages the static site (`index.html`, `WordLite-standalone.html`, `css/`, `js/`, `.nojekyll`), and deploys automatically to [https://fantasticully.github.io/WordLite/](https://fantasticully.github.io/WordLite/) on every push to `main` (or via manual **Run workflow**).
- **`ci.yml`** — Runs syntax and local asset reference checks on pull requests and feature branches.

To enable GitHub Pages after pushing to GitHub:

1. Push the repository to GitHub (default branch `main`).
2. Go to **Settings → Pages** in your GitHub repository.
3. Under **Build and deployment → Source**, select **GitHub Actions**.
4. Push a commit to `main` or manually trigger **Deploy WordLite to GitHub Pages** from the **Actions** tab.

## Project Structure

```text
WordLite/
├── .github/
│   └── workflows/
│       ├── ci.yml
│       └── deploy-pages.yml
├── css/
│   └── styles.css
├── js/
│   ├── comments.js
│   ├── docx-exporter.js
│   ├── docx-parser.js
│   └── editor.js
├── .gitignore
├── .nojekyll
├── LICENSE
├── README.md
├── WordLite-standalone.html
└── index.html
```

## License

This project is licensed under the [GNU General Public License v3.0](LICENSE).
