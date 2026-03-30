# Coding Conventions

**Analysis Date:** 2026-03-30

## Naming Patterns

**Files:**
- Use `camelCase` for file names (e.g., `taskpane.js`, `commands.js`).

**Functions:**
- `camelCase` is used throughout the source tree. For example, `insertGeneratedText`, `getDocumentStats`.

**Variables:**
- `camelCase` for local and exported variables (e.g., `officeApp`, `client`).

**Types / Interfaces:**
- `PascalCase` for TypeScript interfaces and type aliases (e.g., `GeneratePrompt`, `OllamaResponse`).

## Code Style

**Formatting:**
- The project uses the default `prettier` configuration (no custom `.prettierrc` is present). All files are formatted with 2‑space indentation and semicolons.

**Linting:**
- No ESLint configuration is present in the repository. Code quality is maintained through the `office-addin-lint` script which enforces Office Add‑in best practices.

## Import Organization

**Order:**
1. Built‑in Node modules.
2. Third‑party packages (e.g., `office-js`, `node-fetch`).
3. Local project modules (relative imports).

**Path Aliases:**
- No custom path aliases are configured. Imports use relative paths such as `../commands/commands`.

## Error Handling

**Pattern:**
- All Office API calls and fetch requests to Ollama are wrapped in `try/catch`. Errors are logged via `console.error` and displayed in the taskpane UI.

**Example:**
```javascript
try {
  const result = await fetch("http://localhost:11434/api/generate", {
    method: "POST",
    body: JSON.stringify(prompt),
  });
} catch (err) {
  console.error("Ollama request failed", err);
}
```

## Logging

**Framework:**
- Uses `console.error` and `console.log` for debugging. Errors are also surfaced to the taskpane UI via `Office.context.ui.displayDialogAsync`.

## Comments

**When to Comment:**
- Provide a comment for public API functions, complex logic, and interactions with external services.
- Avoid commenting obvious one‑line assignments.

**JSDoc/TSDoc:**
- No JSDoc comments are currently present in the codebase.

## Function Design

**Size:**
- Functions are kept concise (generally under 30 lines). Complex logic is broken into helper functions.

**Parameters:**
- Functions expose minimal required parameters, usually a single object for configuration.

**Return Values:**
- Functions return Promises for async operations. Successful responses contain the raw text from Ollama.

## Module Design

**Exports:**
- Each module exports a single object or function. For example, `commands.js` exports an object of command handlers.

**Barrel Files:**
- No barrel files are used; imports reference the specific module directly.

---

*Convention analysis: 2026-03-30*