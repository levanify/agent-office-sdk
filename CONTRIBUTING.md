# Contributing to Agent Office SDK

Start with the [local setup](README.md#run-the-app-locally). For a small fix, include a minimal reproduction in your pull request. For a new API, breaking change, migration or substantial feature, open an issue first so maintainers can discuss the contract and compatibility impact.

## Prepare a change

1. Fork this repository, clone your fork and branch from the latest `main`. Use a GitHub no-reply address if you want your email kept private.
2. Read [AGENTS.md](AGENTS.md) for package boundaries and [the expanded standard](docs/coverage/standard.md) for behavioral changes. Public package entry points live in `public.ts`.
3. Reproduce a bug before fixing it. Use a small synthetic fixture and test the observable result. Start test names with the relevant [capability](docs/capabilities.md) and include the registered marker for new cases.
4. Keep specification, failing test, implementation and evidence in separate commits. The evidence checker uses commit ancestry. Avoid rebasing a referenced commit without refreshing its evidence.
5. Open a pull request against `main`. Explain how to reproduce the problem, the change, the checks you ran, what you could not verify and how to roll back. Highlight user-visible changes in [the changelog](CHANGELOG.md).

## Verification

Use Bun 1.5.0 and the workspace versions in [package.json](package.json). Start with the affected package, then run the broader checks.

| Command | Scope |
| --- | --- |
| `bun run test packages/core` | Example focused suite. Substitute the affected package or test path. The script applies repository discovery and per-file isolation. |
| `bun run check:types` and `bun run check:lint` | Bun checks the three strict projects. Bun lint and the repository rules run alongside the original type-aware Oxlint suite. |
| `bun run check:format` and `bun run format` | Check or write changed JavaScript and TypeScript under packages, app, plugin and packaging. Full history is required. Untouched files at `76d30532` retain their original formatting and evidence hashes. |
| `bun --no-env-file --no-install packages/checks/factory/expanded.ts` | Validate coverage records and commit references. Requires full Git history. |
| `bun --bun run --filter @office/app build` then `bun --no-env-file --no-install packaging/packages.mjs` | Browser build and all twelve SDK archives |
| `bun run check` | What a pull request has to pass: the standard, rules, types, lint, formats, evidence, and every test file that takes at most five seconds, that [catalogue.json](catalogue.json) names or that your branch changes. |
| `bun run check:all` | The same with every test. GitHub does it each night. Set `OFFICE_CHECK_SERIAL=1` to run one stage and one test worker at a time. |

A run of every test needs the public Office files in `reference/`, which Git ignores. Without them, these six tests fail: `packages/checks/src/engines/pivot-values.test.ts`, `packages/checks/src/engines/public-workbooks.test.ts`, `packages/checks/src/decks/public-decks.test.ts`, `packages/checks/src/decks/old-powerpoint.test.ts`, `packages/checks/src/charts/office-chains.test.ts` and `packages/checks/src/charts/office-cache-undo.test.ts`. CI selects none of the six, so its run needs no such files.

[CI](.github/workflows/ci.yml) runs `bun run check` in parts side by side, builds the engine, the app and the packages, and asks a fresh server for its description. The job `check` passes only when all of them did. [Nightly](.github/workflows/nightly.yml) runs every test, long random runs with new seeds and both calculation engines in our container. The tests that only a Mac can run are in `packages/checks/factory/runtime/mac-only.ts`. Maintainers handle checks that require private inputs.

## Protect data

Use generated examples or fixtures you have permission to redistribute. Never commit customer documents, licensed models, `.env`, `.local/`, secrets, owner keys, session data or raw logs. Review `git diff --cached` before committing. Use [private reporting](SECURITY.md) for security issues.

Follow the [code of conduct](CODE_OF_CONDUCT.md). By contributing, you agree to license your contribution under the [Apache License 2.0](LICENSE). Identify third-party material and include its original notices.
