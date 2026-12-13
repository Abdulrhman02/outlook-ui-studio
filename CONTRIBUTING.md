# Contributing to Outlook UI Studio

Contributions, bug reports, and UI selector fixes are very welcome!

Microsoft regularly rolls out DOM changes across `outlook.live.com`, `outlook.office.com`, `outlook.office365.com`, and `outlook.cloud.microsoft`. If a bar or banner stops hiding cleanly, opening an issue with the element's outer HTML (with any personal info removed) is the fastest way to get it fixed.

## Local Development

1. Clone the repository:
   ```bash
   git clone https://github.com/Abdulrhman02/outlook-ui-studio.git
   cd outlook-ui-studio
   ```
2. Load the repo root directly in Chrome / Edge / Brave / Arc via `chrome://extensions` → **Developer mode** → **Load unpacked**.
3. Run the zero-dependency test suite after making changes:
   ```bash
   npm test
   ```
4. Build a clean distribution zip:
   ```bash
   npm run package
   ```

## Guidelines

- **Purely visual**: Keep all changes strictly visual CSS / non-destructive `data-oui-*` DOM tagging. Never read email bodies, tokens, cookies, or intercept network traffic.
- **Resilient selectors**: Avoid relying on hashed Fluent UI / React classes (e.g., `.f1vx9l62`, `.css-1a2b3c`). Prefer `data-app-section`, ARIA roles/labels, and layout heuristics in `src/classifier.js`.
- **Add tests**: Include a regression test in `tests/verify.mjs` for any new region or layout fix.
