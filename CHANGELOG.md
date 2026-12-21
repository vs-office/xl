# Changelog

## 2026.1.1

- Added `Raw` toolbar button to open the CSV file in VS Code's text editor at the active row (`Shift`/`Alt+Click` opens side-by-side in a split).
- Added live per-tab CSV pills in the status bar (`Sep`, `Hdr`/`No Hdr`, `Raw`/`Fmt`, `#off`/`#row`/`#src`) with cached-buffer re-parse.
- Added `MD` toolbar button (`Copy as Markdown`) and `Copy as JSON` in the context menu (`GridCore.toJson`).
- Enhanced Go To / Name Box (`:123` / `123` row jump, `#header` column jump) and status bar coordinates (`Ln X, Col Y`).
- Performance: cached sort keys across ascending/descending flips, bounded `measureText` cache in CSV view, and replaced `JSON.stringify` view-state comparison with direct numeric checks.

## 2026.1.0

- Internal: the whole codebase (extension host, webview pages, tests) is strict TypeScript now, the webview is bundled by webpack as ES modules, repository reorganized (`src/common`, `src/csv`, `src/excel`, `src/webview`, `src/test`), CI hardening. No user-visible changes.
