# Coding Conventions

**Analysis Date:** 2026-03-27

## Naming Patterns

**Files:**
- CamelCase for filenames with hyphens for readability (e.g., `taskpane.js`, `commands.js`).

**Functions:**
- camelCase for function names (`generateContent`, `makeRequest`).

**Variables:**
- camelCase for local variables and constants (`API_CONFIG`, `textareaInput`).

**Types:**
- PascalCase for constructor functions or classes (none present in current codebase).

## Code Style

**Formatting:**
- Prettier via `office-addin-prettier-config` is used.
- Configuration file: `G:\AI Works\OF-AI Addin for Office 2\AI_QLKT\package.json` (prettier field).

**Linting:**
- ESLint with `office-addins` plugin (`G:\AI Works\OF-AI Addin for Office 2\AI_QLKT\.eslintrc.json`).
- Recommended rules enforce Office Add‑in best practices.

## Import Organization

- No ES module imports in current code; modules are plain script files.
- If imports are added, group them by:
  1. Node core modules
  2. External packages
  3. Local modules.

## Error Handling

- All Office.js calls are wrapped in `try/catch`.
- Errors are logged to the console and displayed in the UI via `showStatus`.

## Logging

- `console.log` and `console.error` are used for debugging.
- UI status messages are shown through `showStatus`.

## Comments

- Code comments explain complex logic and API interactions.
- No JSDoc/TSdoc used; comments are plain descriptive.

## Function Design

- Functions are small, single‑purpose (<= 30 lines).
- Parameters are typed with JSDoc-like comments if needed.
- Return values are simple data objects or primitives.

## Module Design

- Each source file exports or defines a single module.
- No barrel files; modules are referenced directly.

---

*Convention analysis: 2026-03-27*