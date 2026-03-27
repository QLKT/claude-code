# Codebase Concerns

**Analysis Date:** 2026-03-27

## Technical Debt

- **Redundant API logic** – Both `AI_QLKT/src/commands/commands.js` and `AI_QLKT/src/taskpane/taskpane.js` implement their own HTTP request functions (`XMLHttpRequest`). This duplication increases maintenance burden and risk of inconsistent behavior.
- **Hard‑coded configuration** – API base URL and model name are hard‑coded in both modules. Changing the endpoint requires editing multiple files.
- **Missing TypeScript** – The project is written in vanilla JavaScript without type checks, leading to runtime errors that are hard to catch early.
- **No unit or integration tests** – The repository lacks automated tests, making refactoring risky.
- **No linting configuration present** – No `.eslintrc` or `prettier` files are present in the repository, which may result in inconsistent formatting.

## Known Bugs

- **Mismatched API endpoints** – `commands.js` uses `http://127.0.0.1:1234/v1/completions` while `taskpane.js` calls `http://localhost:11434/api/generate`. This inconsistency can cause request failures.
- **Event completion timing** – In `commands.js`, `event.completed()` is called immediately after `Word.run`, potentially before the async request finishes.
- **Error handling in Word.run** – Exceptions thrown in `taskpane.js`’s `generateContent` are logged but the UI is not updated to reflect failure state.
- **XMLHttpRequest mixed‑content** – When the taskpane is served over HTTPS (Word online), the HTTP API calls trigger mixed‑content errors; the code handles this only by logging an error message.

## Security Concerns

- **No authentication for local API** – The Ollama endpoint is exposed over HTTP without authentication. While it is intended for local development, accidental exposure could allow external access.
- **Sensitive data in logs** – API responses are logged to the console. If the add‑in were deployed in a shared environment, logs could leak user prompts or generated text.
- **CORS and Mixed Content** – The hard‑coded HTTP endpoint can fail when accessed from HTTPS contexts, leading to potential security warnings or blocked requests.

## Performance Bottlenecks

- **Long request timeout** – `makeRequest` sets a 10‑minute timeout (`xhr.timeout = 600000`). This can cause the UI to appear frozen if the server is unresponsive.
- **Multiple `context.sync` calls** – `generateContent` performs a `context.sync()` after loading the selection and another after inserting the paragraph. While acceptable for small documents, this can degrade performance in large files.
- **Large console output** – Excessive `console.log` statements in `taskpane.js` may impact performance, especially in production builds.

## Fragile Areas

- **Hard dependencies on Office API versions** – The code assumes availability of `Office.onReady` and specific Word API methods. Upgrades to Office.js could break functionality if APIs change.
- **DOM element assumptions** – The script relies on specific element IDs (`sideload-msg`, `app-body`, etc.). Missing or renamed elements will break the UI.
- **Browser compatibility** – The code uses `XMLHttpRequest` for IE11 support, but this may not work in newer browsers that disable it or enforce stricter security.

## Future Refactoring Plans

1. **Create a dedicated API client module** (`AI_QLKT/src/api/client.js`) that centralizes request logic, supports fetch/axios, and handles configuration via environment variables.
2. **Replace hard‑coded URLs and model names** with configurable values loaded from a `.env` file (using `dotenv` or a custom loader). Ensure the values are exposed to the build via webpack DefinePlugin.
3. **Introduce TypeScript** across the project to catch type errors early and improve IDE support.
4. **Add automated tests** – Unit tests for the API client and integration tests for Office interactions using the `office-js` testing utilities.
5. **Remove console logging** in production builds or replace with a structured logger that respects a log level.
6. **Implement a retry strategy** for network failures and reduce the request timeout to a reasonable value (e.g., 30 s).
7. **Centralize error handling** to provide user‑friendly messages in the UI and avoid leaking stack traces.
8. **Set up linting and formatting** with ESLint and Prettier to enforce code style.

---

*Concern audit: 2026-03-27*