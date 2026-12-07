# Contributing to OpenThesis

Thanks for your interest! OpenThesis is an early-stage project aiming to be the universal document template engine.

## Ways to Contribute

### 🏫 Submit a Template
The most valuable contribution: **a real `.docx` template from your university or favorite journal.**

1. Put the `.docx` file in a new issue or PR
2. Tell us the institution name and document type (thesis / journal / official)
3. We'll add it to `examples/` and verify the parser handles it correctly

### 🐛 Report a Bug
Open an issue with:
- The `.docx` template that failed to parse (if applicable)
- The CLI command you ran
- The error output

### 💻 Code Contributions

```bash
git clone https://github.com/Gluxggg/OpenThesis.git
cd OpenThesis
pnpm install
pnpm check
```

**Project structure:**
- `packages/document-schema` — Type definitions (no deps)
- `packages/markdown-parser` — Markdown and front-matter import
- `packages/template-parser` — DOCX parsing logic
- `packages/docx-renderer` — DOCX generation
- `packages/equation-engine` — Equation rendering
- `packages/cli` — Command-line interface

**Before submitting a PR:**
- Run `pnpm check` and ensure the build and all tests pass
- Add tests for new functionality (if applicable)
- Follow the existing code style

### 📝 Improve Documentation
README, CLAUDE.md, inline comments — all improvements welcome.

## Development

```bash
pnpm install          # Install dependencies
pnpm build            # Build all packages
pnpm test             # Run the automated test suite
pnpm check            # Build, then run all tests (same gate as CI)
pnpm cli parse ...    # Test the parser
pnpm cli import ...   # Convert Markdown to structured JSON
pnpm cli build ...    # Test the renderer
pnpm cli init         # Create sample content
```

## License

By contributing, you agree that your contributions will be licensed under the MIT License.

## Releasing

Every package carries the same version. To release:

1. Bump `version` in every `packages/*/package.json` (and the root `package.json`) and merge that to `main`.
2. Push a tag named after it, e.g. `git tag v0.2.1 && git push origin v0.2.1`.
3. The `Publish` workflow checks that the tag matches every package, runs `pnpm check` and `pnpm smoke:pack`, then runs `scripts/publish.mjs`.

`scripts/publish.mjs` packs each package with `pnpm pack`, which rewrites the `workspace:*` ranges, publishes the tarballs with `npm publish` in dependency order, and skips any version already on npm. `node scripts/publish.mjs --dry-run` shows what would be published.

The workflow authenticates through npm trusted publishing (OIDC): each package's settings page on npmjs.com names `Gluxggg/OpenThesis` and `publish.yml` as its trusted publisher, so the repository stores no npm token. A package that has never been published has no settings page yet, so its first version is published from a maintainer's machine with `node scripts/publish.mjs`.
