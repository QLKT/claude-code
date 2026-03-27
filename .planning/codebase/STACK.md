# Technology Stack

**Analysis Date:** 2026-03-27

## Languages

**Primary:**
- JavaScript (ES6+) – All source files (`.js`) in `AI_QLKT/src` are written in JavaScript. The project relies on modern ES features such as `async/await` and arrow functions.

**Secondary:**
- None detected.

## Runtime

**Environment:**
- Node.js – Build and tooling run under Node (package‑lock indicates npm 10).
- Office host – Runtime APIs are provided by Office.js when the add‑in is loaded inside Word.

**Package Manager:**
- npm – The repository uses `package.json` and `package-lock.json` located at `AI_QLKT/package.json`.
- Lockfile present: `AI_QLKT/package-lock.json`.

## Frameworks

**Core:**
- Office.js – Provides Office API surface (`Office`, `Word`, `Office.runtime`).
- Webpack – Bundles the add‑in assets. Configuration resides in `AI_QLKT/webpack.config.js`.
- Babel – Transpiles ES6+ to ES5 for IE11 compatibility (`@babel/core`, `@babel/preset-env`).

**Testing:**
- Not configured; no test frameworks are present.

**Build/Dev:**
- `office-addin-cli` – Command line tool for managing Office add‑ins.
- `office-addin-debugging` – Starts/ stops the add‑in in the Office host.
- `office-addin-lint` – Lints the project using Office‑Add‑in best‑practice rules.
- `office-addin-prettier-config` – Prettier configuration for code formatting.
- `office-addin-dev-certs` – Generates self‑signed HTTPS certificates for `webpack-dev-server`.
- `office-addin-dev-settings` – CLI for Microsoft 365 account sign‑in.
- `office-addin-manifest` – Validates the `manifest.xml` file.

## Key Dependencies

**Critical:**
- `office-addin-cli` – Provides `npm run start`/`stop` commands.
- `office-addin-debugging` – Enables debugging sessions.
- `office-addin-lint` – Ensures code quality.
- `office-addin-prettier-config` – Formats code.
- `office-addin-dev-certs` – Supplies HTTPS certs.

**Infrastructure:**
- `office-addin-dev-settings` – Authenticates with Microsoft 365 for sideloading.
- `office-addin-manifest` – Validates the manifest.
- `office-addin-lint`/`office-addin-prettier-config` – Maintains code consistency.

## Configuration

**Environment:**
- Office add‑in uses `Office.onReady()` (see `AI_QLKT/src/taskpane/taskpane.js`).
- Development server runs over HTTPS using certificates from `office-addin-dev-certs` (configured in `AI_QLKT/webpack.config.js`).

**Build:**
- `AI_QLKT/webpack.config.js` specifies entry points (`taskpane`, `commands`) and outputs to `dist/`.
- `npm run build` creates production bundles; `npm run build:dev` for development mode.

## Platform Requirements

**Development:**
- Node.js 20+.
- Office 365 account for signing in via `office-addin-dev-settings`.
- Office host (Word) to run the add‑in.

**Production:**
- Word (desktop or online) to load the add‑in.
- Internet access to the deployed assets and the local Ollama server (http://localhost:11434).

---

*Stack analysis: 2026-03-27*