# DO-65 · Password-protected Word files

The host supplies an established Office encryption provider and an
opaque key handle. The provider resolves the handle to a secret, opens
the encrypted file and encrypts a new one. The SDK never derives keys,
stores a password or passes the handle to an agent, a command, history
or a message.

Open a file with documents.openProtected. Refuse a file that is not in
the encrypted Office container before calling the provider. A rejected
credential, a failed provider or a result that is not an Office package
opens no session and changes nothing. Keep provider error text out of
refusals, because it can contain a secret or a path.

A session opened this way remembers its protection. Refuse its ordinary
Office export so that edited content does not leave unprotected by
accident. Use exportProtected to write the current revision. A session
that began unprotected can also be exported this way with a supplied
protection. Return bytes only after checking that they use the encrypted
container and that the same credential restores exactly what was
written. Report the revision that was captured, even when an edit
arrives while the provider works. Saved SDK snapshots are not encrypted
and stay the responsibility of the host.

This boundary has no built-in encryption provider. Choosing one adds a
dependency or a service and needs the owner's decision. Uploads and
downloads over HTTP, MCP and the app, and comparison with native Word,
also remain open. An agent cannot open a protected file by itself.

## Checked on 74e1f843dde46e45212bad16645f36b22bab04bb

Three Word cases failed on a missing entry before the implementation and
pass now. Types, lint, formatting, the consumer archive case and the
Word and drawing suites passed, except for the older case that finds no
editor control for the drawing command. The encryption provider in the
cases is synthetic. No real encrypted Word file was opened or written.

## One provider for the three Office files

Workbooks, documents and decks share one encryption provider and one
pair of methods, openProtected and exportProtected. A provider has
unlock and lock. Each gets the file and a request with the file name,
the opaque key and the purpose, open or save, and answers with bytes or
a refusal. The words of a refusal are the provider's own and reach the
caller. The text of an error that it throws never does.

passwordEncryption is the ready-made provider. The host supplies Web
Crypto and a function that turns a request into a password. It reads and
writes the real password format of Office for XLSX, DOCX, PPTX and their
macro and template forms, as SH-72 describes. It asks the host once for
each open and each save, also when the saved bytes are opened again for
the check.

A session opened with protection keeps the provider, name and key. Every
ordinary Office, text or other copy of it is refused, for workbooks too,
so that nothing leaves unprotected by accident. The separate workbook
methods importEncrypted and exportEncrypted are removed.

Uploads and downloads over HTTP, MCP and the app follow
[passwords on the server](server-passwords.md).
