# Technology Stack

**Analysis Date:** 2026-03-30

## Languages

**Primary:**
- JavaScript (Node.js) – Used for build tooling, dev server, and Office add‑in logic (`src/taskpane/taskpane.js`, `src/commands/commands.js`)

**Secondary:**
- None (no TypeScript used)

## Runtime

**Environment:**
- Node.js (used by npm, webpack, Babel, and office‑addin‑cli)
  (package-lock.json indicates npm version 9.x; Node version not enforced but must be >=12)

**Office Runtime:**
- Office.js API (typed via `@types/office-js`) for interaction with Word documents (`src/taskpane/taskpane.js`)

## Package Manager

- **Manager:** npm
  - Lockfile present: `AI_QLKT/package-lock.json`
- **Scripts:**
  - `build` → `webpack --mode production` (`src/...`)
  - `build:dev` → `webpack --mode development`
  - `dev-server` → `webpack serve --mode development`
  - `lint` → `office-addin-lint check` (`AI_QLKT/.eslintrc.json`)
  - `lint:fix` → `office-addin-lint fix`
  - `prettier` → `office-addin-lint prettier`
  - `signin` / `signout` → `office-addin-dev-settings m365-account login/logout`
  - `start` → `office-addin-debugging start manifest.xml`
  - `stop` → `office-addin-debugging stop manifest.xml`
  - `validate` → `office-addin-manifest validate manifest.xml`
  - `watch` → `webpack --mode development --watch`

## Frameworks & Build Tools

**Core:**
- Webpack 5.x (`AI_QLKT/webpack.config.js`) – Bundles JS, HTML, assets, and sets up dev server over HTTPS.
- Babel (`AI_QLKT/babel.config.json`) – Transpiles ES6+ to browser-compatible code.

**Linting/Formatting:**
- Office‑Addin‑Lint (`@office-addin-lint`), ESLint with `office-addins` plugin (`AI_QLKT/.eslintrc.json`)
- Office‑Addin‑Prettier‑Config (`office-addin-prettier-config`)

**Office Add‑in CLI:**
- `office-addin-cli` – Commands for debugging, certs, and manifest validation (`AI_QLKT/package.json` dependencies).

## Key Dependencies

**Critical:**
- `office-js` `^0.1.0` – Provides Office.js API for Word, Excel, PowerPoint.
- `react` `^19.2.4` – Included but not actively used in current code.
- `@types/office-js` `^1.0.377` – Type definitions for Office.js.
- `webpack`, `webpack-cli`, `webpack-dev-server` – Build and dev server.
- `office-addin-dev-certs` – Generates HTTPS certs for dev server.

**Infrastructure:**
- `babel-loader`, `@babel/core`, `@babel/preset-env`, `@babel/plugin-proposal-class-properties`, `@babel/plugin-transform-runtime` – Babel toolchain.
- `html-webpack-plugin`, `copy-webpack-plugin` – Webpack plugins for HTML/asset handling.

## Configuration

**Environment:**
- Node environment: `npm` scripts; no explicit `.env` files.
- Office add‑in configuration via `AI_QLKT/package.json` and `AI_QLKT/webpack.config.js` (dev server proxy to LM Studio).

**Build:**
- `AI_QLKT/package.json` defines all scripts.
- `AI_QLKT/webpack.config.js` configures entry points (`taskpane`, `commands`) and dev server with HTTPS and proxy (`/lm-studio` → `http://192.168.1.56:1234`).
- `AI_QLKT/.eslintrc.json` enables Office‑Addins ESLint rules.

## Platform Requirements

**Development:**
- Node.js ≥12, npm 6+.
- Windows 10/11 (for this repository).
- Office 365 installation for debugging (Word, Excel, PowerPoint).

**Production:**
- Office Add‑in must be side‑loaded or published to Microsoft Store.
- Word online or desktop.
- HTTPS required for dev server; self‑signed certs handled by `office-addin-dev-certs`.

---

*Stack analysis: 2026-03-30*