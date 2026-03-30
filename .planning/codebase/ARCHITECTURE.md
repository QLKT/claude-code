# Architecture

**Analysis Date:** 2026-03-30

## Pattern Overview

**Overall:** Monolithic Office Add‑in with layered architecture

**Key Characteristics:**
- Single‑page application running inside Office host
- Split into UI (taskpane) and Command (ribbon) layers
- Communication with local AI backend over HTTP
- Built with Webpack bundler, using Office.js SDK

## Layers

**UI Layer (`src/taskpane/`):**
- Purpose: Render the taskpane UI and gather user input
- Location: `G:/AI Works/OF-AI Addin for Office 2/AI_QLKT/src/taskpane/`
- Contains: `taskpane.html`, `taskpane.css`, `taskpane.js`
- Depends on: Office.js (`Office.onReady`), `API_CONFIG`, `makeRequest`
- Used by: Word host via `manifest.xml`

**Command Layer (`src/commands/`):**
- Purpose: Define Office Add‑in ribbon actions
- Location: `G:/AI Works/OF-AI Addin for Office 2/AI_QLKT/src/commands/`
- Contains: `commands.js`, `commands.html`
- Depends on: Office.js, Word.run context
- Used by: Office host, called from ribbon

**API Integration Layer:**
- Purpose: Abstract HTTP requests to the local Ollama/LM Studio server
- Location: Inside `taskpane.js` (`makeRequest` function)
- Handles: POST `/api/generate`, error handling, JSON parsing

**Build Layer:**
- Purpose: Bundle JavaScript and assets, serve dev server
- Location: `G:/AI Works/OF-AI Addin for Office 2/AI_QLKT/webpack.config.js`
- Tools: Webpack, Babel, HtmlWebpackPlugin, CopyWebpackPlugin
- Output: `dist/`

## Data Flow

1. User interacts with taskpane UI (clicks "Generate" or "Insert with API").
2. `generateContent` or `insertWithAPI` is invoked.
3. These functions collect input (selected text or textarea) and call `makeRequest` to POST to `http://localhost:11434/api/generate`.
4. The API responds with generated text; the code extracts the content.
5. `Word.run` is used to insert a paragraph into the document or perform other Word API actions.

## Key Abstractions

- `API_CONFIG` (object in `taskpane.js`) centralizes endpoint, model, and token limits.
- `makeRequest(method, url, data)` provides a promise‑based wrapper around `XMLHttpRequest` with detailed error reporting.
- `Office.onReady` is the bootstrap point for both UI and command layers.

## Entry Points

- `src/taskpane/taskpane.js` – UI initialization and event handling.
- `src/commands/commands.js` – Office command registration (`Office.actions.associate`).

## Error Handling

- Try/catch blocks around `Word.run` and network requests.
- Console error logging and UI status messages via `showStatus`.
- Detailed HTTP status and response parsing in `makeRequest`.

## Cross‑Cutting Concerns

- **Logging:** Console logs throughout for debugging.
- **Authentication:** None – local API uses no auth; secrets not stored.
- **Internationalization:** UI messages are in Vietnamese; code supports Unicode composition for IE11.

---

*Architecture analysis: 2026-03-30*