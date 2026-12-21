# Changelog

## 2026.1.1

- Performance: shared `lineCache` between layout and renderer, cached `tableRows()`, store precompressed media at ZIP level `0` on `.docx` save, `O(1)` `numberPages()`, binary search (`O(log N)`) in `updatePage()`, cached find index, and `content-visibility: auto` on `.dx-sheet`.
- Added keyboard shortcuts: `Ctrl/Cmd+0`, `Ctrl/Cmd+=`/`+`, `Ctrl/Cmd+-` for zoom, `Home`/`End`/`PageUp`/`PageDown` in PDF, and `Home`/`End` in Word.
- Added **Copy as Markdown** button in Word viewer toolbar (`modelToMarkdown` for headings, inline formatting, safe links, nested lists, tables, page breaks, and footnotes).
- Tests: added `host-security.test.ts`, `markdown.test.ts`, and precompressed media save test in `docx.test.ts`.

## 2026.1.0

- Internal: the whole codebase (extension host, core readers/layout, webview pages, unit tests) is strict TypeScript now, ESLint is type-aware with `--max-warnings=0`, `fflate` is an npm dependency, repository reorganized (`src/common`, `src/webview/core`, `src/test`), CI/supply-chain hardening (`.node-version`, `.npmrc`, `.gitattributes`). No user-visible changes.
