# Codebase Structure

**Analysis Date:** 2026-03-30

## Directory Layout

```
G:/AI Works/OF-AI Addin for Office 2/AI_QLKT/
├── assets/          # Icon and image assets for the add‑in
├── dist/            # Production build output
├── node_modules/    # npm dependencies
├── src/
│   ├── commands/    # Office ribbon command handlers
│   │   ├── commands.js
│   │   └── commands.html
│   └── taskpane/    # Taskpane UI logic
│       ├── taskpane.css
│       ├── taskpane.html
│       └── taskpane.js
├── webpack.config.js
├── package.json
└── manifest.xml     # (not present in repo but required for sideload)
```

## Entry Points

- `src/taskpane/taskpane.js` – Initializes the taskpane UI and handles user interactions.
- `src/commands/commands.js` – Registers ribbon actions with `Office.actions.associate`.

## Key Files

- `webpack.config.js` – Build configuration for bundling, dev server, and asset copying.
- `src/taskpane/taskpane.js` – Core UI logic, API integration, and Word interaction.
- `src/commands/commands.js` – Ribbon command implementation and Office API usage.

## File Naming Conventions

- JavaScript files use camelCase (`generateContent`, `makeRequest`).
- CSS uses kebab‑case (`taskpane.css`).
- Directory names are lowercase (`commands`, `taskpane`).

## Where to Add New Code

**New Feature (e.g., a new ribbon command):**
- Add implementation to `src/commands/commands.js`.
- Add corresponding HTML to `src/commands/commands.html` if needed.
- Update `manifest.xml` to expose the command (manual step).

**New UI component (e.g., a settings panel):**
- Add files under `src/taskpane/` (e.g., `settings.js`, `settings.html`).
- Register event handlers in `taskpane.js` and update `webpack.config.js` entry points.

**Shared utilities:**
- Create a `src/utils/` folder and import from modules.

## Notes

- The add‑in relies on Office.js and the Office Add‑in CLI tooling (`office-addin-debugging`, `office-addin-manifest`).
- All development commands (`npm run dev-server`, `npm run start`) are defined in `package.json`.

---

*Structure analysis: 2026-03-30*