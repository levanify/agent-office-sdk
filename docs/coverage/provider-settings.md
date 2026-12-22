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

## PD-01 and WORK-H4 · PDF page hosts

Accept OFFICE_PDF_PAGES on the deployed host, local app and example chat. Only the exact value true installs the page provider. Omission and false keep the default. Reject every other value before reading files, without returning the value. Enabling this option alone must leave Board and contact providers absent. All three may coexist without granting access, allowing editor operations or altering the announcement list. A restart with a different policy must not retain another host's options. Validate this with the V01 settings boundary, independently of server and browser checks.

## PD-01 and WORK-K2 · PDF access from a workspace

Hosts explicitly choose PDF access with the pdfPages workspace property. The bundled app and chat opt in. Hosts that omit it keep their current behavior. Require the server to advertise a PDF provider before accepting PDF uploads. Recognize the final extension without regard to case, reject misleading suffixes, keep existing file types and avoid offering a blank PDF. Do not require mutation capabilities for a read-only document. Follow the existing file permission and tenant boundaries. Preserve the original upload and expose only authorized server-rendered pages to the editor. Never execute embedded actions or use a browser PDF plugin.

Open an agent's mixed two-page upload by file ID in the app and from the workspace. Show accessible page numbers and render the requested page at server dimensions. Stop at both ends, replace the image on navigation, and support reopening. A reader may navigate without creating an edit, undo record, retry effect or conflicting revision. No spreadsheet, editing, comment or unsupported conversion controls should be offered. Download the original bytes via the existing authenticated operation when permitted. Do not fabricate an original for a copy. Require a fresh page per selection and reuse existing workspace connections and lazy-loading. Test with the synthetic rotated vector and scan fixture, independent width and height checks, and a byte comparison. Check denied access and retry behavior with the companion server tests. No external model or Office installation is required for this comparison.

### PD-01 focused results

At 53b549e9, [PDF mode was rejected](evidence/work-h4-53b549e9-pdfhost.json) by the application settings. The four startup suites passed 30 cases with 119 assertions after 32b3029e. With the PDF server and reader installed, the [d472a9e9 browser comparison](evidence/work-k2-d472a9e9-import-red.json) found that the enabled workspace still omitted the PDF upload option.

At d1b3f76c the real app accepted the mixed-case PDF upload, navigated the two pages and downloaded the original byte for byte. The viewer opened a deep link to the scan, observed the correct page dimensions and vector pixels, navigated without a revision change and recovered from an unsupported page. Both browser cases passed with 25 assertions. Browser and server types and changed-file lint passed. The combined client and chat checks remain separate.
