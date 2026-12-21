# Changelog

## Unreleased

### Added

- Expanded editing, inspection, SDK, HTTP and MCP coverage across the six workstreams. The [verification ledger](docs/coverage/verification.md) records which parts still need evidence.
- Regression checks for imported slide drawing IDs, test discovery, retained first failures and verification of prior specifications.

- Initial public source for the spreadsheet, slide deck and document editors, React workspace, server and agent integrations.
- Local setup and embedding guides, contributor workflow, issue forms and private security reporting.
- Automated checks for pull requests and dependency updates.

### Changed

- Development, CI, builds and runtime require Bun 1.5.0. Use `bun install --frozen-lockfile` and `bun run check` with full Git history. Use the [operator guide](docs/guide/run-it.md) for the new container and worker layout.
- The full check bounds compiler and test concurrency, checks changed source formatting, and preserves type-aware lint, original test identities and independent compiler comparisons.
- Database migration 044 records revocations in the active transaction. Back up the database and files together before changing versions.

- SDK archives include the MIT license alongside third-party notices. The offline bundle also carries the project license.

The project remains in developer preview. See the [release policy](RELEASING.md) and [known limitations](docs/status.md).
