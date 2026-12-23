# DO-54 · Protected Word forms

A current organization member acting in person as the file owner can
choose existing Word dropdowns for a form. In form, use lockMode forms
with between one and one hundred fields. Give each field its paragraph
address and binding. Binding names start with an ASCII letter, contain
letters, digits and underscores and are at most 32 characters. Reuse a
binding for fields with identical option values and the same initial
selection. Their displayed labels may differ. Reject duplicate targets,
unsupported controls and invalid bindings before writing.

Lock fixed content and unbound controls. While protected, document
editors including authorized agents can use control with a selected
value on a bound paragraph. Update every matching binding together.
Refuse unlisted values, edits to labels or options, removing a control,
changes to fixed words and unrelated document edits. Apply the same
protection when accepting recorded changes and undo. Only the owner
acting in person can stop this protection with lockMode none. Refuse
management from agents, reviews, viewers or an unverified caller.

Use Word form protection and native tags on the selected fields.
Keep other controls intact. Leave foreign protection and unsupported
or password-bearing settings in place and block writes when enforced.
Display a protected form's fields and editable values in the editor.
Include current binding information in paragraph inspection for
editors. Preserve historical replies and private reader projections.

Check real DOCX markup and reopen, rollback and redo, conflicts,
typed SDK, HTTP and MCP, discovery, retries and protected editor
interactions. Track native Word and performance separately.

## Files returned from Word

Word does not link fields that share a binding, so a returned file can
hold different selections in them. Keep such a form open for responses
and for the owner. The next choice sets every matching field, and undo
restores each earlier selection. Different option values under one
binding remain unsupported.

An enforced setting whose edit value is none or absent restricts nothing
unless it also limits formatting. Leave it in the file and allow edits.
Refuse any recorded change that adds, changes or removes the protection
setting unless it comes from the owner acting in person, whatever edit
name it carries. State in the refusal whether the file is a form with
listed choices or carries protection that cannot be managed here.

## Editor

Insert, Protected form is available to an owner on an unprotected file,
and to every editor once a form is protected. Without a dropdown it says
to add one first. The owner
ticks the fields to open, names their bindings and can stop protection.
An editor sees one selector per binding with the displayed labels, and
no control that changes the form. Disable saving after another change.

## Checked on 79e4c22d6da900e793005595813c8458af5fe553

Types, lint and formatting passed for the engine, service and browser.
The focused run passed 295 tests in 13 files with 768 assertions. It
includes the form dialog with an owner and a second editor, and 54
matching installed client, HTTP and MCP comparisons. Six engine cases
failed before their implementation. The browser case also failed because
the menu item was missing, but its test needed a later menu correction,
so it has no first-failure receipt.

The document catalog is again below its unchanged limit of 40,000
characters. The deck catalog fails its own limit on this branch with
39,791 characters against 38,000.

Open: native Word. Word may let a reader change unbound dropdowns under
forms protection, because they carry no lock of their own. Comments,
renaming and copies are refused while a file is protected. A file with
protection that cannot be managed here cannot be edited or unlocked,
even by its owner. A form returned as an update of the original file
was not tested. Performance, central command registration, the editor
action map and combined regressions also remain open.

The form cases, the installed client, HTTP and MCP comparisons and the
browser case passed again on 7180f07e1695f7cb870dcaf531ab6bcc1197db49.
