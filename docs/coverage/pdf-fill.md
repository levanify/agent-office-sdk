# Fill an existing PDF form

PD-36 and CMD-PDF-FILL operate on named terminal fields of an unencrypted AcroForm. Read the fields through the file reader and pdf.fields, including stable fieldId, name, kind, current value, read-only status, available choices and page references with bounds for every visible widget. One field may own multiple widgets. A page may contain fields, links and other supported annotations together.

Use fill with fieldId and value at the inspected revision. Use single-line text for a text field, an exact option for a choice or radio field and a boolean for a checkbox. Respect read-only flags, required values, maximum length and the available widget space. Keep names and unrelated fields intact. Refuse a missing ID, an invalid type or value, an obsolete revision, unsupported appearance or a change by a viewer before saving. Reject conflicting widget ownership and invalid button states. Never execute embedded actions, scripts or formulas. Preserve the existing restriction on hidden job fields.

Write the value on the owning field. Regenerate a normal appearance for each text or choice widget, even on a different page. Keep source appearances still used by other fields intact. For buttons keep the supplied visual states, select the right one on each widget and update the parent value with the export name. Expose a single labeled control per field, preserve viewing access for readers and show the answer on every affected page. Keep supported values across other edits, retry, undo, redo, export, reopen, reload and service restart.

## Verification

Use a two-page fixture with two Customer widgets and a separate read-only field sharing the initial appearance. Compare the saved value, references, per-widget appearance text and visible text in an independent reader. Exercise a checkbox, radio group, choice list, malformed data, invalid values and read-only refusals. Compare the installed SDK, HTTP and MCP. Exercise a live editor and viewer, invalid and mixed edits, concurrent revisions, undo and redo and inspect the downloaded PDF. Keep external desktop qualification and release checks distinct.

## File boundaries

Use the existing classic PDF reader and supported unencrypted object model. Support direct and indirect AcroForm dictionaries, named terminal fields, merged field widgets and one level of repeated controls. Use generation-zero indirect field and widget references, single-line answers up to 200 characters, bounded normal appearances, standard single-select options and visible export names for radio and checkbox states. Refuse unsupported form trees, rich content, hidden answers, missing choices, conflicting page references, unrepresentable answer text and clipping. Respect existing restrictions on arranging or combining files containing interactive fields. A changed form is a saved edit. It does not redact historical data.
