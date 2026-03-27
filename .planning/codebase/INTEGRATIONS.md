# External Integrations

**Analysis Date:** 2026-03-27

## Office.js API
- Provides the Office host environment (`Word`, `Office.runtime`).
- Entry points: `AI_QLKT/src/taskpane/taskpane.js`, `AI_QLKT/src/commands/commands.js`.
- Usage example: `Office.onReady((info) => { /* ... */ });`.

## Local Ollama LLM
- Endpoint: `http://localhost:11434` (configured in `AI_QLKT/src/taskpane/taskpane.js` as `API_CONFIG.baseUrl`).
- Primary API: `/api/generate` (used for text generation). The add‑in sends a JSON payload with `model`, `prompt`, `max_tokens`, `temperature`, and `stream: false`.
- Interaction: via `XMLHttpRequest` for IE11 compatibility.

## Office Add‑in Dev Tools
- **CLI** – `office-addin-cli` (see `AI_QLKT/package.json` scripts `start`, `stop`).
- **Debugging** – `office-addin-debugging` used to launch Word with the add‑in.
- **Signing** – `office-addin-dev-settings` handles Microsoft 365 account sign‑in (`npm run signin`/`signout`).
- **Manifest Validation** – `office-addin-manifest` validates `manifest.xml` (`npm run validate`).
- **Linting** – `office-addin-lint` checks for best‑practice violations (`npm run lint`).
- **Prettier** – `office-addin-prettier-config` formats code (`npm run prettier`).
- **Certificates** – `office-addin-dev-certs` generates HTTPS certs for `webpack-dev-server`.

## Development Server
- `webpack-dev-server` serves the add‑in over HTTPS (port 3000). Configuration in `AI_QLKT/webpack.config.js`.
- Proxy setup: requests to `/lm-studio` are forwarded to the local LLM at `http://192.168.1.56:1234`.

## Office Runtime
- Office runtime APIs (`Office.runtime`) are used for advanced Office interactions.

## No External Third‑Party Services
- The add‑in does not integrate with services such as Stripe, Supabase, or AWS.

---

*Integration audit: 2026-03-27*