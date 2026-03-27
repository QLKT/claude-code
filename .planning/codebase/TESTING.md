# Testing Patterns

**Analysis Date:** 2026-03-27

## Test Framework

- No automated test configuration is present in the repository.
- Suggested framework: Jest with `ts-jest` for TypeScript support.
- Jest configuration file (if added): `G:\AI Works\OF-AI Addin for Office 2\AI_QLKT\jest.config.js`.

## Test File Organization

- Tests should live next to source files in `__tests__` folders or with `.test.js` suffix.
- Example: `G:\AI Works\OF-AI Addin for Office 2\AI_QLKT\src\taskpane\__tests__\taskpane.test.js`.

## Test Structure

**Suite Organization:**
```javascript
describe('generateContent', () => {
  test('inserts content into document', () => {
    // mock Office.context and dependencies
  });
});
```

**Setup:**
- Use `beforeEach` to reset mocks.
- Mock `Word.run` and `Office.onReady` to avoid real Office context.

**Assertion Pattern:**
- Verify that `makeRequest` is called with correct parameters.
- Assert that `showStatus` receives expected messages.

## Mocking

- Use Jest spies/mocks for `Office` APIs and `makeRequest`.
- For HTTP calls, mock `XMLHttpRequest` or replace `makeRequest` with a mock that returns a resolved promise.

## Fixtures and Factories

- No fixtures currently; tests should create minimal input objects.

## Coverage

- No coverage tools configured; consider adding `nyc` for coverage.
- Target: 80% line coverage for critical functions (`generateContent`, `makeRequest`).

## Test Types

- **Unit Tests:** Focus on pure functions like `makeRequest`.
- **Integration Tests:** Mock Office context to test `generateContent` flow.
- **End‑to‑End:** Not applicable currently.

---

*Testing analysis: 2026-03-27*