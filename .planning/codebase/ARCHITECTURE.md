# Architecture

**Analysis Date:** 2026-03-27

## Pattern Overview

**Overall:** Office Add‑in layered architecture with event‑driven interaction between the Word host and a local LLM service.

**Key Characteristics:**
- Presentation layer (`src/taskpane`) renders a simple UI that runs in the Word task pane.
- Command layer (`src/commands`) exposes ribbon actions via Office actions.
- Service layer handles communication with the external Ollama (LM Studio) API.
- Integration layer encapsulates the Office.js API and provides helpers for inserting content.

## Layers

**Presentation (UI):**
- Purpose: Collect user input, show status, trigger generation.
- Location: `G:/AI Works/OF-AI Addin for Office 2/AI_QLKT/src/taskpane`.
- Contains: `taskpane.html`, `taskpane.css`, `taskpane.js`.
- Depends on: Office.js (via CDN), Service layer.
- Used by: Command layer (via Office actions) and Word host.

**Command (Office actions):**
- Purpose: Register ribbon commands and orchestrate Word operations.
- Location: `G:/AI Works/OF-AI Addin for Office 2/AI_QLKT/src/commands`.
- Contains: `commands.js`, `commands.html`.
- Depends on: Office.js, Service layer.
- Used by: Word host ribbon.

**Service (API client):**
- Purpose: HTTP requests to Ollama local server.
- Encapsulated in `makeRequest` in `taskpane.js`.
- Configuration: `API_CONFIG` in `taskpane.js`.
- Depends on: `XMLHttpRequest` (IE11 compatible).
- Used by: Presentation layer.

**Integration (Office.js helpers):**
- Purpose: Word document manipulation via `Word.run`.
- Key functions: `insertGeneratedText`, `getDocumentStats` in `commands.js`; `generateContent` in `taskpane.js`.
- Depends on: Office.js, Service layer.
- Used by: Presentation and Command layers.

## Data Flow

```
User selects text → Word selection → UI triggers `generateContent` →
makeRequest POST /api/generate → Ollama returns JSON →
Word.run inserts paragraph into document
```

Status messages are displayed in the task pane via `showStatus`.

## Error Handling

- All Office.js calls wrapped in `try/catch`.
- `makeRequest` rejects with detailed messages for HTTP, JSON, network, and mixed‑content errors.
- UI displays errors in a styled status area.

## Cross‑Cutting Concerns

- **Logging:** Console output prefixed with emojis for quick debugging (ignored in production).
- **Internationalization:** Vietnamese UI strings; input stabilizer for IE11 Unicode composition.
- **Security:** Office.onReady ensures Office.js is loaded before any API usage.
- **Build:** Webpack bundles assets, copies icons, and transforms HTML.

## Build System

- Entry points defined in `webpack.config.js`.
- Production output in `dist/`.
- Dev server serves over HTTPS (self‑signed via `office-addin-dev-certs`).
- Assets (`assets/*`) copied to `dist/assets`.

---

*Architecture analysis: 2026-03-27*
