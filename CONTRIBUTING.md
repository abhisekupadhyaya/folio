# Contributing to Folio

A useful issue includes the file format, operating system, VS Code version, steps, expected outcome and actual outcome. Use a small synthetic file for reproductions. Keep personal and business data out of issues and pull requests.

## Project layout

- `src/extension.ts` owns VS Code custom documents, command registration, history, recovery, and webview permissions.
- `src/worker.ts` dispatches requests. `src/engine.ts` owns file sessions, sparse edits, range queries, and atomic saves.
- `src/csv.ts` indexes records by byte offset and streams saves. `src/xml.ts` handles OOXML packaging. Workbook, document, and slide adapters update specific parts.
- `web/` contains the local webview. It communicates with the worker through an allowlist in the extension host. File paths and filesystem access stay on the host.
- `templates/` holds starter files. Regenerate them optionally with `python3 scripts/templates.py` from the repository root in a virtual environment with openpyxl 3.1.5, python-docx 1.2.0, python-pptx 1.0.2 and lxml. Python is unnecessary for regular builds.

## Run checks

Use Node.js 24 or 26. Install from the lockfile with `npm ci`, then run `npm run check` and `npm test`. Format changed source files with the local Prettier package. Include a regression test for parser changes and verify a saved file in an independent reader.

For the browser test, install Chromium using `npx playwright install chromium` or set `CHROMIUM` to an existing executable. Run `npm run test:ui` after building. It exercises the production webview and worker through a test message bridge. Set `SCREENSHOTS=1` to refresh the README images.

On Linux, set `VSCODE_BIN` to the VS Code Electron executable and run `npm run test:desktop`. Set `HEADLESS=1` to use the headless display backend. Set `FOLIO_VSIX=folio.vsix` to test a built package. The test uses a disposable profile. It disables Electron sandboxing for that test process, so only run it with trusted local test inputs.

## Pull requests

Keep changes focused and include screenshots for visible behavior. Test light, dark, OLED, and narrow editor widths. For changes to CSV processing, include a benchmark with the row count, byte size, wall time and peak memory. Preserve file content outside the intended edit, surface unsupported cases early, and keep the webview offline.
