# Repository Guidelines

## Project Structure & Module Organization
This repository is currently empty. When code is added, document the top-level layout here. For example:
- `src/` for application code
- `tests/` for automated tests
- `assets/` for static files (images, data, etc.)

If a different structure is used, keep paths consistent and note any special-purpose directories.

## Build, Test, and Development Commands
No build or test tooling is defined yet. Add commands here once the project setup exists. Examples:
- `npm run build` — compile production assets
- `npm test` — run unit tests
- `make dev` — start a local development server

Keep commands concise and describe expected outputs or side effects.

## Coding Style & Naming Conventions
No style guide is present. When you add one, specify:
- Indentation (e.g., 2 spaces or tabs)
- Language-specific preferences (e.g., semicolons in JS, Black for Python)
- Naming patterns (e.g., `camelCase` for variables, `PascalCase` for types)

If you introduce formatting or linting tools, list them and how to run them.

## Testing Guidelines
No testing framework is configured. When tests are added, document:
- Frameworks (e.g., Jest, pytest, Go test)
- Test file naming (e.g., `*.spec.ts`, `test_*.py`)
- Coverage expectations (if any)

Include the exact command(s) to run tests locally.

## Commit & Pull Request Guidelines
There is no commit history yet. Once commits exist, summarize the convention, such as:
- `feat: add login flow`
- `fix: handle null config`
- `chore: update deps`

For PRs, include a brief description, link related issues, and add screenshots for UI changes.

## Configuration & Security Notes
If the project uses environment variables or secrets, document them in a `.env.example` file and never commit real credentials. Note any required local setup steps here.
