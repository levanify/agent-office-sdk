# Document surfaces audit

This audit covers the 22 Documents features whose claims were partial at `ad7b0a40f`. It was made by reading the source, the linked cases and the neighbouring cases that carry no marker. "Works" means the code path exists and a neighbouring case or the product source shows it. Nothing here counts as proof. Proof is the case that a claim links to.

## What every one of them lacks

- The installed client, HTTP and MCP, except for DO-01 (reads only), DO-25 and DO-64.
- The native Word comparison and the speed trial. Both are outside this stream, so no feature here can move beyond partial.
- An answer that lets an agent check its own work. An inspected paragraph returns its fonts, highlight and line number rule. It does not return alignment, indents, spacing, tab stops, frame lines or page rules. A section returns its paper and the number of columns in words. It does not return margins, column widths, where it starts, how its pages are numbered or which running heads it has. An agent can write these settings and cannot read them back without downloading the file.

## Feature by feature

| ID | Already works, although no case says so | Really missing |
| --- | --- | --- |
| DO-01 Font attributes | Font, size, bold, italic and colour in the toolbar, writing over every door | Nothing in the product |
| DO-02 Text decorations | Strike, raised, lowered and highlight in the toolbar, writing over every door | Nothing in the product |
| DO-03 Paragraph positioning | Alignment, indent, first line in the Paragraph panel | Reading them back as an agent |
| DO-04 Line spacing | Before, after and line height in the Paragraph panel | Reading them back as an agent |
| DO-05 Paragraph frames | Edges, divider and background in the Paragraph panel | Reading them back as an agent |
| DO-06 Text replacement | Replace and Replace all in the Find panel, writing over every door | Nothing in the product |
| DO-07 Selection counts | Counts for a selection and the document in the status line and the local SDK | Counts over the installed client, HTTP and MCP |
| DO-08 Spelling and grammar | A local SDK read that takes the caller's own checker | Any proofing in the editor, over HTTP or MCP. Decks have all three |
| DO-09 Tab leaders | Writing stops over every door | A control in the editor, and reading them back as an agent |
| DO-11 Heading styles | Changing a style everywhere in the Styles panel, writing over every door | Nothing in the product |
| DO-15 Linked contents | Adding and refreshing in the editor, writing over every door | Nothing in the product |
| DO-17 Paper geometry | Size and direction in the Page panel | Nothing in the product. The outline names the paper size |
| DO-18 Section margins | Margins and mirroring in the Page panel | Reading them back as an agent |
| DO-19 Forced breaks | Page, column and section breaks in the Insert menu | Reading back how a section starts |
| DO-20 Column flow | A number of equal columns, the space and the rule in the Page panel | Setting unequal widths anywhere. They can only arrive in a Word file. Reading widths back |
| DO-21 Repeated stories | First, even and usual pages in the Header panel | Linking a section to the one before again. Reading which stories a section has |
| DO-22 Keep and widow rules | Four switches in the Paragraph panel | Reading them back as an agent |
| DO-23 Continuous mode | The switch in the status line and `setFlowMode` | A browser case. It is a private view of one editor, so no server action carries it |
| DO-24 Page counters | Look, first number and "Page 1 of 9" in the Header panel | Reading the rule back as an agent |
| DO-25 Line counters | Everything except simultaneous edits is proven | Nothing in the product |
| DO-60 Track changes | Suggesting and deciding in the editor, and over HTTP and MCP in `tracked-authoring.test.ts` | Nothing in the product |
| DO-64 Roles | Everything except an editor case is proven | Nothing in the product |

## Order of work

1. Return paragraph format, section settings and counts on an object read. This unblocks thirteen features.
2. Offer proofing for documents in the editor and over every door, with the word rules that Decks already use.
3. Accept unequal column widths, and offer them and tab stops in the editor.
4. Prove each group over the installed client, HTTP, MCP and the editor, with roles, retry, simultaneous edits, redo and refusals.
