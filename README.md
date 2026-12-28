# RadTemplate — Heading-Only Radiology Template Finder

Fast, lightweight GitHub Pages web app to search, filter, and open all **300 radiology `.docx` report templates** from [`medicoforever/Radiology-dictation-`](https://github.com/medicoforever/Radiology-dictation-) directly in Microsoft Word Online (or download in 1 click).

## Key Design Decisions

1. **Heading-Only Search (Zero Body Content Indexed)**
   - Report bodies, lines, prompts, and base64 blobs are **completely excluded** from the search index.
   - `data/standard-index.json` (15 KB) and `data/hash-index.json` (49 KB) contain only `id`, `name`, `altTitle`, `modality`, `group`, `isHash`, `file`, and `sizeBytes`.

2. **Meta-Level `#` Template Segregation**
   - **Standard (72 non-`#` templates)** — loaded by default for routine scan-centre reporting:
     - `CT`: 39 · `MRI`: 33
   - **`# Templates` (228 `#`-prefixed templates)** — segregated in `docs/hash/` and `data/hash-index.json`, and **lazy-loaded only when you switch to the `# Templates` tab**:
     - `CT`: 50 · `MRI`: 16 · `US`: 81 · `DX`: 35 · `NM`: 30 · `MG`: 9 · `PT`: 7

3. **Browser-Based MS Word Viewing**
   - All 300 templates are stored as standalone, URL-safe `.docx` files under `docs/standard/<modality>/` and `docs/hash/<modality>/`.
   - When hosted on GitHub Pages, selecting any template embeds it directly via **Microsoft Word Online Viewer** (`view.officeapps.live.com`), with a **Google Docs Viewer** fallback toggle, **Open in Word ↗**, and **Download `.docx`**.

4. **Built for Fast Scan-Centre Workflow**
   - Keyboard shortcuts: `/` search, `↑` / `↓` navigate, `Enter` open, `Esc` clear/close.
   - **Pin / Star** favorite templates and **Recently opened** list stored locally in browser `localStorage`.
   - **Light (Clinical Porcelain)** default and **Reading-Room Dark** theme toggle.

## Directory Structure

```text
.
├── .nojekyll
├── index.html
├── styles.css
├── app.js
├── data/
│   ├── meta.json
│   ├── standard-index.json   # 72 non-# templates (heading metadata only)
│   └── hash-index.json       # 228 # templates (heading metadata only, lazy-loaded)
└── docs/
    ├── standard/             # 72 non-# .docx files (ct, mri)
    └── hash/                 # 228 # .docx files (ct, mri, us, dx, mg, nm, pt)
```
