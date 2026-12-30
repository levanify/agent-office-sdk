# Beta release notes

## Agent Office SDK 0.1.0-beta.11

The archives and images use version `0.1.10`.

Agent Kit now receives versioned action metadata from Office. File references reopen by ID using the current user's access. An unresolved edit prompts the agent to check the file and history. Creation can be retried with the original change ID and identical input. Existing Office integrations can continue to use the original tool names.

This beta retains the existing limits on supported Office formats, previews, native compatibility and deployment. Back up your database and files before upgrading. This update adds no Office database migration. For deployment instructions see the [operator guide](https://github.com/levanify/agent-office-sdk/blob/v0.1.0-beta.11/docs/guide/run-it.md). [Earlier release notes](https://github.com/levanify/agent-office-sdk/releases) cover prior beta changes.

This trial ships an arm64 archive and package checksums. The annotated tag is unsigned. It has no amd64 archive, provenance attestation or full customer readiness certification. To roll back, stop the services and restore the previous release and its matching backup.
