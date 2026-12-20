# Contributing to Agent Office SDK

Start with the [local setup](README.md#run-the-app-locally). For a small fix, include a minimal reproduction in your pull request. For a new API, breaking change, migration or substantial feature, open an issue first so maintainers can discuss the contract and compatibility impact.

## Prepare a change

1. Fork this repository, clone your fork and branch from the latest `main`. Use a GitHub no-reply address if you want your email kept private.
2. Read [AGENTS.md](AGENTS.md) for package boundaries and [the expanded standard](docs/coverage/standard.md) for behavioral changes. Public package entry points live in `public.ts`.
3. Reproduce a bug before fixing it. Use a small synthetic fixture and test the observable result. Start test names with the relevant [capability](docs/capabilities.md) and include the registered marker for new cases.
4. Keep specification, failing test, implementation and evidence in separate commits. The evidence checker uses commit ancestry. Avoid rebasing a referenced commit without refreshing its evidence.
5. Open a pull request against `main`. Explain how to reproduce the problem, the change, the checks you ran, what you could not verify and how to roll back. Highlight user-visible changes in [the changelog](CHANGELOG.md).

## Verification

Use the workspace versions in [package.json](package.json). Start with the affected package, then run the broader checks.

| Command | Scope |
| --- | --- |
| `pnpm exec vitest run packages/core` | Example focused suite. Substitute the affected package or test path. |
| `pnpm check:types` and `pnpm check:lint` | TypeScript, repository rules and Oxlint |
| `node packages/checks/factory/expanded.ts` | Validate coverage records and commit references. Requires full Git history. |
| `pnpm --filter @office/app build` then `node packaging/packages.mjs` | Browser build and all eight SDK archives |
| `pnpm check` | Full development checks, including browser and database integration |

[CI](.github/workflows/ci.yml) runs the portable checks, package and app tests, archive tests, a build and a local server smoke test on Linux. The full development suite uses macOS tools including sandbox-exec, Chrome, LibreOffice, Poppler and Docker. Run it on a compatible machine before merging product changes. Record any missing tools or failed cases explicitly. Maintainers handle checks that require private inputs.

### Public Office fixtures for the full suite

Seven integration tests need sample files from Apache POI and the Open XML SDK. From the root of a fresh clone, fetch the tested revisions into the ignored `reference/` directory. Keep these checkouts local. If you already have copies there, check their revisions before making any changes.

```sh
mkdir -p reference
git clone --filter=blob:none --no-checkout https://github.com/apache/poi.git reference/apache-poi
git -C reference/apache-poi sparse-checkout set test-data
git -C reference/apache-poi checkout --detach 3069f50e36db917fa2e92bdf0e3f00b2717c7be4
git clone --filter=blob:none --no-checkout https://github.com/dotnet/Open-XML-SDK.git reference/open-xml-sdk
git -C reference/open-xml-sdk sparse-checkout set test
git -C reference/open-xml-sdk checkout --detach 431ab05cf160248cc3885a4a766026d4f8243792
```

On macOS, run `cd -P .` in the repository before `pnpm check` if you reached it through a symbolic link. Otherwise TypeScript can treat one module as two distinct types. The separate `pnpm check:files` command needs licensed workbooks and is outside the public contributor workflow.

## Protect data

Use generated examples or fixtures you have permission to redistribute. Never commit customer documents, licensed models, `.env`, `.local/`, signing keys, session data or raw logs. Review `git diff --cached` before committing. Use [private reporting](SECURITY.md) for security issues.

Follow the [code of conduct](CODE_OF_CONDUCT.md). By contributing, you agree to license your contribution under the [MIT License](LICENSE). Identify third-party material and include its original notices.
