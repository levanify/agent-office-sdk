# DO-64 · Document roles during review

A person controlling a workspace can grant and revoke document access using the existing share and approval workflow. An agent operates only with the calling account's current file role. The installed client, HTTP and MCP must agree before and after a membership change.

A viewer sees public document text. The viewer cannot retrieve private comment bodies, insert text, add a comment or create a draft. A commenter may read and post comments attached to a paragraph but cannot change the text or combine a comment and a text edit to bypass that restriction. A permitted editor can change content and prepare a private draft. An unrelated organization must not learn whether the file or draft exists.

Create a document, add a comment as a separate person, check its anchor and author, and move the paragraph by inserting text before it. The anchor must follow the original paragraph. Repeat the exact accepted request and verify one comment, then change the account's access. Recheck access when a prepared request arrives, including past requests retried after removal. Remove the draft author before merge. Refuse reads, new writes, undo and merge from revoked accounts without changing the saved revision or leaking any hidden body. Preserve the comment on the owner's reopened file and redact it in viewer downloads.

Use fresh synthetic tenants, approved human membership changes, real service storage and DOCX files. Changes to sharing cannot change document content. Apply the existing revision conflicts, draft visibility rules, action limits, audit requirements and native interoperability checks. Reading roles must not scan unrelated documents. Keep focused checks separate from release performance and native Word evidence.
