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
