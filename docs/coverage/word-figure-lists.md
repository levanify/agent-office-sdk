# DO-47 · Word figure and table lists

Use addCaption beside a picture or table. The existing sequence numbers
belong to their label. Allow insertContents to take a caption label.
Without that field use the original heading list. With a label collect
only captions of that sequence, in document order, with their number,
text, hyperlink and page field. Keep separate figure and table lists
in the same file. Reject empty or invalid labels and attempts to change
heading levels on a caption list.

Move a picture and its caption ahead of another picture. Follow the
updated links to both captions and check the independent table list.
Exercise explicit updateContents, undo, redo, automatic changes and
DOCX reopen with real Word list, sequence, hyperlink and page fields.
Use the document editor, installed client, HTTP and MCP. Check named
discovery, retries, conflict refusal, read and write permissions and
isolation. Preserve unrelated Word sections, heading lists and private
content. Native trials and measured performance remain separate.

## Focused evidence

At 08becb43e82f8b39f0e4cdeccde4873dba97285f, inserting the first
caption list failed. The command accepted heading levels only. Both
discovery paths also excluded Word caption fields. The two unchanged
cases now check distinct Figure and Table sequences, page links to the
right captions before and after reorder, explicit refresh, undo, redo,
reopen, and rejection of invalid labels or heading-only switches.

At 857ce2c577ca988e313e709150b628f1fb981b2a the document editor had
no list selector. It now offers headings, figures, tables and another
caption label. On d3ef8e4e1 the subsequent browser assertion looked for
a literal backslash and t. Commit ea017f02f changed only the matcher to
use a tab, preserving the original absence assertion and its deadline.

On ea017f02f493eb9485b92d301adf145dceb89a51, all 222 focused tests
passed in 13 files with 618 assertions. The document catalog test passed
separately with 2,368 assertions. All 36 installed client, HTTP and MCP
observations matched. Imported caption lists with additional unsupported
switches remain outside automatic refresh. Native trials, measured
performance, review of the browser test amendment, shared source
bindings and combined checks remain open.
