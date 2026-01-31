**Playwright Test Suite**

Project containing Playwright end-to-end tests for the transliteration feature.

**Requirements**
- **Node:** 18.x or newer (LTS recommended)
- **npm** or **pnpm/yarn** installed

**Quick Start**

1. Install dependencies

```bash
npm install
```

2. Install Playwright browsers

```bash
npx playwright install
```

3. Run the full test suite

```bash
npx playwright test
```

4. Run a single test file

```bash
npx playwright test tests/transliteration.spec.ts
```

5. Run tests headed or in debug mode

```bash
npx playwright test --headed
npx playwright test --debug
```

**Reports & Artifacts**
- After a run, an HTML report is available in `playwright-report/` (open `playwright-report/index.html`).
- To open the Playwright report from the CLI:

```bash
npx playwright show-report
```

**Project Layout**
- [playwright.config.ts](playwright.config.ts) — Playwright config
- [tests](tests) — test files (e.g., [tests/transliteration.spec.ts](tests/transliteration.spec.ts))
- `playwright-report/` — generated test reports

**Helper Scripts**
- There is a script to generate an Excel file in `tests/generate_excel.js` and `tests/generate_excel.ts`.
- To run the JavaScript version:

```bash
node tests/generate_excel.js
```

If you prefer to run the TypeScript version directly, use:

```bash
npx ts-node tests/generate_excel.ts
```

**CI / GitHub Actions (example)**
- Use a Node runner and run `npm ci`, `npx playwright install --with-deps`, then `npx playwright test`.

**Repository Link**
- Ensure your Git repository is publicly accessible. Add the repository URL to a file named `repo_link.txt` at the project root so graders can access it. Example contents of `repo_link.txt`:

```
https://github.com/<your-username>/<your-repo-name>
```

**Troubleshooting**
- If tests fail with missing browser errors, re-run `npx playwright install`.
- If TypeScript compilation errors appear, ensure the project TypeScript/ts-node versions are installed or run the JS files instead.

**Next steps**
- Replace the placeholder URL in `repo_link.txt` with the real public repository URL.
- If you want, I can add a GitHub Actions workflow file to run tests on push/pull-request.
