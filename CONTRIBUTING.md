# Contributing

## Setup

Requires Node 22.18 or newer (see `engines` in `package.json`; `.node-version` pins the version used in CI) and npm. Everything else is a dev dependency of the project, nothing is installed globally.

```bash
npm ci --ignore-scripts
```

`.npmrc` disables dependency install scripts and refuses package versions younger than 7 days.

## Checks

```bash
npm run check       # fmt-check + lint + tsc + test + compile, the same as CI
npm run fmt         # format everything with Prettier
npx eslint . --fix  # apply autofixable lint rules
```

Individual steps: `npm run fmt-check`, `npm run lint`, `npm run tsc`, `npm test`, `npm run compile`.

## Build and run

```bash
npm run compile        # pdf.js assets + extension host (webpack) + webview bundles + styles
npm run watch          # rebuild on change
npm run vsce-package   # builds dxv.vsix
```

Press `F5` in VS Code to start an Extension Development Host.

## Types

TypeScript is strict. `any`, non-null assertions and `@ts-ignore` are lint errors, so external data (webview messages, settings, file contents) is typed `unknown` and narrowed at the boundary with type guards.

## Layout

- `src/extension.ts`, `src/common`, `src/editor.ts`, `src/view.ts`: extension host.
- `src/webview`: code that runs inside the webview pages (TypeScript, bundled by webpack; Node runs `src/webview/core/*.ts` directly in tests).
- `src/test`: unit tests (TypeScript, run directly by `node --test`, no build step).
- `test/e2e`: VS Code integration tests.
- `scripts`: build and verification helpers.
