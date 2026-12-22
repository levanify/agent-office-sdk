# V01 · optional artifact providers

WORK-H4 covers deployment of optional providers. The SDK already accepts `boardFrames` and `contactTables` in `startServer`. The application host, local app and example chat must accept the same independent choices before starting the server. A test deployment can use synthetic files and local credentials. Configuration must not require a call to a language model.

| Server setting | Provider | Value |
| --- | --- | --- |
| `OFFICE_BOARD_FRAMES` | Board frames | `true` or `false` |
| `OFFICE_CONTACT_TABLES` | Contact records | `true` or `false` |

Omit both settings to keep the shipped defaults. Explicit false must have the same effect as omission. True enables only its provider. Both true must register both in one process and in its file workers. Reject blank, padded, mixed-case, numeric and unknown modes before opening any files or starting services. Report the setting name without its contents. Continue to reject unknown names in the deployed host. Do not change existing worker isolation requirements.

Keep configuration per host. Evaluate it once at startup without state shared across hosts or requests. Changing it requires restarting the host. Existing data, file identities, memberships, history and retry semantics remain unchanged. Installing a provider never announces edits or grants permissions. Keep the server's existing announcement, signed-in user, tenant and editor checks. Refuse a startup that breaks an existing promise. A client must follow the server's actual discovery response. No raw upload, private metadata or credentials belong in a discovery response.

The settings tests compare resulting server options for absent, false, mixed and both-enabled modes and exercise malformed inputs. The [combined host comparison](contact-export.md) separately exercises both providers with explicit test announcements, cross-user upload access, restart and original download. This distinction keeps the operator settings independent of approval for advertised operations.

### Focused host evidence

At 89459176 the deployed host [refused both documented options](evidence/work-h4-89459176-providers.json). With 41c51a5d, the settings, worker isolation and provider suites passed 29 cases and 94 assertions. The strict server project and changed-file lint checks passed. This proves configuration behavior. It does not by itself qualify browser operations, native files, deployment or release.
