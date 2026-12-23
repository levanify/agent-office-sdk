# V02 · Hosting parity

The [original V02 acceptance](../capabilities.md) and [hosting plan](../hosting.md) require a second Postgres database, a different file store and a different sign-in. [WORK-H1](expanded-plan.md) supplies the storage contract. Run three configurations locally, one at a time, against separately migrated scratch databases on the assigned PostgreSQL service. All data, sign-ins, listeners and storage are disposable.

| Local comparison | Artifact bytes | Person sign-in | Service policy |
| --- | --- | --- | --- |
| Default | Existing folder | Built-in invitation and password | No trial |
| Customer configuration | Dedicated SQLite file | Loopback OpenID issuer | No trial |
| Hosted configuration exercise | A separate object service over loopback HTTP backed by its own SQLite file | Separate loopback OpenID issuer | Local trial limits |

Each installation must create a real spreadsheet through its authenticated HTTP client, calculate a formula, repeat an edit by change ID and undo a later edit. The same viewer agent must need an approved share, read the same numbers over MCP, and receive the same refusal for an attempted edit. Restart the application with a fresh connection to its store, sign in again, recover the same committed revision and values and verify a downloaded XLSX by reopening it. Check the backing store independently. Compare each installation to explicit expected observations and to the other two.

Embedded createServer accepts either a folder path or the existing public FileStore contract. Validate that a supplied store implements all six methods before starting any services. Every object operation remains scoped to the supplied organization. Confirm write, read, recovery at a known path, enumeration by age, single-object removal and organization cleanup on all stores. Folder-based startServer, archive, backup, restore and migration tools keep their existing folder interface.

These checks do not certify the planned hosting providers, an S3 implementation, other PostgreSQL installations, real identity providers, external trial enrollment, production backup or failover. Those comparisons remain open. Use no live accounts, network services outside loopback, customer records or production credentials.

## Development result

From `cc5b3404a7846948b1b493c416d4eb659806ccbc`, the [two cases](../../packages/checks/src/server/hosting-parity.test.ts) failed on `050a0f110027bce1fb18cbe20354d942cc5c74b3`. Passing a store into the embedded server caused an [HTTP 500 on workbook creation](evidence/v02-050a0f11-storage-red.json) because the disk adapter treated the object as a path. [Startup also accepted an incomplete store](evidence/v02-050a0f11-startup-red.json). The first trial check in development had asked the writer for administrator settings. The final fixture verifies the writer's refusal and uses the administrator to check the plan. Both failures were rerun with that fixture before the product change.

The implementation at `bd2b35ff9c5ba684c4ab193bdbe69fe9e87542d3` passed both tests and 116 assertions in 2.82 seconds on Bun 1.5.0 with one worker. The five settings shared by all three runs were a regular writer, a private workbook, an explicitly approved viewer, a formula and an undo. Each server accepted an edit and its identical retry once. Undo restored 7 and 21 in Sheet1 A1 and B1. After restart both the HTTP read and independently reopened XLSX returned those values, with the server at revision 3. The viewer's MCP fetch before approval and edit after approval were refused. The hosted configuration used a locally configured trial and a disposable HTTP listener, with no external service.

Strict server types, lint and formatting passed on the changed paths. These are functional tests. The elapsed time describes a focused run only. WORK-H1 remains partial. A real hosted comparison, an independent PostgreSQL installation and a customer-operated deployment remain open, along with release gates. The object service and SQLite adapters live entirely in the test suite.

## Independent database replay

At `0abfedf5648ca9114e1168ca84146593b26a7472` the two parity cases ran three times against separately initialized, disposable PostgreSQL 16 clusters on loopback. The three database system identifiers were different. Each cluster exercised all three configurations with a fresh database for each installation. Each run passed both cases and all 116 assertions. The nine installations left no scratch databases or test containers behind. The clusters used the same local container image. This separates the backing databases while leaving hosted providers, customer operations, remote identity and object storage, backups and failover unverified. Keep V02 open.
