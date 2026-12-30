# Release policy

**Current status: beta.** The latest beta is `0.1.0-beta.10` of 29 December 2026. There is no production-qualified release. Its packages, archives and images carry the version `0.1.9`, so that version in a locally generated archive does not show that it is the published one. Compare it with the published `SHA256SUMS`.

## Compatibility

Use [Semantic Versioning](https://semver.org/) for published SDK releases. During initial 0.x development, describe breaking changes and migration steps in the changelog. From 1.0 onward, breaking public API changes require a major version. Review the [HTTP and MCP contract](docs/contracts.md), TypeScript exports, persisted files and database upgrade path together.

## Maintainer checklist

1. Start from a clean, reviewed commit on `main`. Record the full SHA. Check [known limitations](docs/status.md), outstanding security reports and dependency alerts.
2. Run `bun run check` in the full environment. Verify the app and all ten packages from a clean installation. Check that the archives include the MIT license, third-party notices and only intended files.
3. Run `bun run ready customers --run --all` on the exact candidate. Read the [verification record](docs/coverage/verification.md) and the [expanded standard](docs/coverage/standard.md). Hold distribution for any failed or missing check, open capability, unresolved rights question or pending Office or owner decision. CI alone cannot qualify a customer release.
4. Verify clean installation, upgrade, backup and restore on disposable data. Test rollback using the [operator guide](docs/guide/run-it.md). Record supported platforms, tested versions, recovery steps and any migration that prevents downgrading.
5. Update the changelog and version metadata before final validation. If the commit changes, rerun the checks. A maintainer must approve publication explicitly.
6. Tag the validated commit as `vX.Y.Z` with a signed tag. Publish release notes, compatibility changes, known limitations, installation and rollback instructions, checksums and provenance for each distributed artifact. Never replace a published artifact in place.

If a release is defective, mark the affected versions and document mitigation. Withdraw the affected download where appropriate, preserve the audit trail and issue a new patch version. Handle sensitive details under the [security policy](SECURITY.md).

## Beta releases

A beta is for trials. It is a GitHub prerelease with a tag such as `v0.1.0-beta.1`. It may do without a signed tag, provenance, an image for amd64 and the strict `bun run ready customers --run --all`. It then has an annotated tag, and `SHA256SUMS` for its files. Its notes name what is missing.

The files of a beta carry the plain number: `0.1.0` for `v0.1.0-beta.1`, `0.1.1` for `v0.1.0-beta.2`, `0.1.2` for `v0.1.0-beta.3`, `0.1.3` for `v0.1.0-beta.4`, `0.1.4` for `v0.1.0-beta.5`, `0.1.5` for `v0.1.0-beta.6`, `0.1.6` for `v0.1.0-beta.7`, `0.1.7` for `v0.1.0-beta.8`, `0.1.8` for `v0.1.0-beta.9`, `0.1.9` for `v0.1.0-beta.10`, `0.1.10` for `v0.1.0-beta.11`. The beta uses this number up: the next release of any kind, another beta too, gets a higher one. So a file name never comes twice with other contents. The number is set in `packaging/image-tag.mjs`, and `card` in `packaging/packages.mjs` writes it into every package. The container files, `create-server.ts` and the guide repeat it, and tests compare the server and the guide with it. The `package.json` files in this repository are never published, so their `0.1.0` stays.

It may not do without these, all on the commit that is published: a look through the history for secrets, a clean installation of the libraries, `bun run check`, and `packaging/rehearse.mjs` with packaging, a fresh install, backup and restore, and an upgrade. Pushing the tag publishes: `.github/workflows/release.yml` rehearses the tagged commit on GitHub, compares the uploaded draft with `SHA256SUMS`, and only then makes it public. After publication, somebody downloads the files again and compares them with `SHA256SUMS`. The [release checklist](docs/release-checklist.md) has the commands. The owner still has to approve the publication. A beta is never called ready for production.
