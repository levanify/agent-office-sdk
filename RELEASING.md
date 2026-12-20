# Release policy

**Current status — developer preview.** There is no production-qualified release. The version in a locally generated archive identifies a build format and does not indicate that a version has shipped.

## Compatibility

Use [Semantic Versioning](https://semver.org/) for published SDK releases. During initial 0.x development, describe breaking changes and migration steps in the changelog. From 1.0 onward, breaking public API changes require a major version. Review the [HTTP and MCP contract](docs/contracts.md), TypeScript exports, persisted files and database upgrade path together.

## Maintainer checklist

1. Start from a clean, reviewed commit on `main`. Record the full SHA. Check [known limitations](docs/status.md), outstanding security reports and dependency alerts.
2. Run `bun run check` in the full environment. Verify the app and all twelve packages from a clean installation. Check that the archives include the MIT license, third-party notices and only intended files.
3. Run `bun run ready customers --run --all` on the exact candidate. Read the [verification record](docs/coverage/verification.md) and the [expanded standard](docs/coverage/standard.md). Hold distribution for any failed or missing check, open capability, unresolved rights question or pending Office or owner decision. CI alone cannot qualify a customer release.
4. Verify clean installation, upgrade, backup and restore on disposable data. Test rollback using the [operator guide](docs/guide/run-it.md). Record supported platforms, tested versions, recovery steps and any migration that prevents downgrading.
5. Update the changelog and version metadata before final validation. If the commit changes, rerun the checks. A maintainer must approve publication explicitly.
6. Tag the validated commit as `vX.Y.Z` with a signed tag. Publish release notes, compatibility changes, known limitations, installation and rollback instructions, checksums and provenance for each distributed artifact. Never replace a published artifact in place.

If a release is defective, mark the affected versions and document mitigation. Withdraw the affected download where appropriate, preserve the audit trail and issue a new patch version. Handle sensitive details under the [security policy](SECURITY.md).
