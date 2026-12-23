# DO-51 · Refresh Word fields

An editor can inspect each supported or unsupported instruction in a body paragraph and its stored answer. Distinguish answers known to be stale from locked, unsupported, live layout, time-dependent and current results. Do not expose hidden instructions to readers without editing rights. Inspection changes nothing.

Use `updateWordFields` to refresh a body paragraph or the body, optionally limited to instruction names. Append a DATE to one paragraph using `insertDate` separately. Use the time supplied by the edit host and a bounded set of English date and clock pictures. A connected editor uses the workspace clock, as on the server. The direct SDK accepts a UTC timestamp or the host's workspace time. Resolve REF, NOTEREF and SEQ through the existing document counters. Compare literal text or decimal values in IF, including a nested reference operand. Use layout to resolve page fields, and regenerate standalone supported contents lists from their headings.

Keep unknown codes, unknown switches, locked fields and unsafe nesting intact with their stored results. Do not execute instructions or load external content. Require all selected fields to be supported and unlocked when `updatePolicy` is `requireAll`. Refuse the entire edit on failure. Preserve instructions, unchanged neighboring text and original results through Word export, reopening, undo and redo. Verify the editor, direct SDK, HTTP and MCP with roles, stale revisions, retry and refusals. Native Word and release qualification remain separate.

## Using Word fields

Select a body paragraph, then choose Insert and Word fields. The dialog lists each instruction with its stored answer and state. Pick a date format to append a date, refresh the selected paragraph, or refresh the body. The dialog disables both actions when somebody else has changed the document.

An editor can submit `{"edit":"updateWordFields","at":"paragraph 1","insertDate":"yyyy-MM-dd"}`. Use `{"edit":"updateWordFields","instructions":["DATE"],"updatePolicy":"requireAll"}` to refresh every date in the body or change nothing. Object reads expose `wordFields` with `code`, `cached` and `state` to editors and owners only.

## Evidence and limits

The engine cases at b0357737c, the editor case at 3a7037a73 and the client cases at a72a79bc2 failed before c68270a4b. The stale approval case at 28104bf6f failed before 738cc6715. Revision 4d09d8181 added the missing twenty-first client observation. It passed all six engine cases, the editor case and 63 matching observations, 21 on each client. The same revision matched the earlier 72 subject index and 66 publication observations.

The nested condition comparison covers text and decimal literals and one REF operand. PAGE, NUMPAGES and SECTIONPAGES need a session with fonts. Dates use the listed English pictures. Header, footer and footnote fields, calculated instructions other than the existing table formulas, field locale switches and every other Word instruction keep their stored answers. Native Word replay, combined inventory counts, performance and the release gates remain open.
