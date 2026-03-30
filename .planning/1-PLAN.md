# Phase 1 Plan

## Overview
Phase 1 establishes the development environment, implements the core `insertGeneratedText` command, and verifies the add‑in in Word/Excel.

## Tasks
1. **Sign‑in & dev‑server** – `npm run signin` and `npm run dev-server`.
2. **Implement command** – Add `insertGeneratedText` handler in `src/commands/commands.js` and register it in the manifest.
3. **UI integration** – Add a button in `src/taskpane/taskpane.html` that triggers the command.
4. **Error handling** – Wrap Office API calls and fetches in `try/catch` and log errors to the UI.
5. **Manual testing** – Open the add‑in in Word and Excel, insert generated text, and confirm UI updates.
6. **Commit** – Stage changes, commit with message "Add core command and UI integration".
7. **Push** – Push to remote and create a PR for review.

## Acceptance Criteria
- The add‑in loads in Word/Excel.
- The button triggers a fetch to `http://localhost:11434/api/generate` and inserts the response.
- Errors are displayed in the taskpane UI.
- All changes are committed and pushed.

## Notes
- Use `office-addin-debugging` for debugging.
- Ensure `Office.onReady` is called before any Office API usage.
- No tests are required for this phase.
