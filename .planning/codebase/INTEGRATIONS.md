# External Integrations

**Analysis Date:** 2026-03-30

## APIs & External Services

**Office.js API**
- **Description:** Provides JavaScript API to interact with Office documents.
- **Usage:** `Office.onReady`, `Word.run` (`src/taskpane/taskpane.js`, `src/commands/commands.js`).
- **Documentation:** Office.js API docs.

**Local LLM Service (Ollama / LM Studio)**
- **Endpoint:** `http://localhost:11434` (base URL) + `/api/generate` (`src/taskpane/taskpane.js`).
- **Proxy (dev server):** `/lm-studio` → `http://192.168.1.56:1234` (`AI_QLKT/webpack.config.js`).
- **Request:** POST JSON with `model`, `prompt`, `max_tokens`, `temperature`, `stream`.
- **Authentication:** None (local server).

## Data Storage

- **No external database or file storage used.** All state is kept in memory or in Word documents.

## Authentication & Identity

- **Microsoft 365 Account:** Sign in via `office-addin-dev-settings m365-account login` (`npm run signin`).
- **Office.js** automatically uses the signed‑in account to access Word.

## Monitoring & Observability

- **Logging:** Console logs in `src/taskpane/taskpane.js` for debugging.
- **Error Reporting:** Errors displayed in UI (`showStatus`) and logged to console.

## CI/CD & Deployment

- **Office Add‑in CLI:** `office-addin-debugging`, `office-addin-manifest`, `office-addin-lint` used for debugging, validation, linting.
- **Scripts:** See `AI_QLKT/package.json` scripts for build, dev server, signing, validation.

## Environment Configuration

- **Node/NPM** – standard.
- **HTTPS dev server:** `office-addin-dev-certs` generates self‑signed certs for `https://localhost:3000`.
- **Proxy configuration** set in `AI_QLKT/webpack.config.js` to forward `/lm-studio` requests.

## Webhooks & Callbacks

- **None.** The add‑in initiates outbound HTTP requests only.

## Additional Notes

- The add‑in is IE11‑compatible; UI uses vanilla JavaScript and CSS (`src/taskpane/taskpane.css`).
- No secret files present.

---

*Integration audit: 2026-03-30*