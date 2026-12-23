# W02 and DO-16 · Native duplicate heading navigation

Extend the [duplicate heading acceptance case](outline-verification.md) with a local Word trial. Use the public document SDK to create two Sales headings at level 1. Under each put a Profit heading at level 3, skipping level 2. Use distinct ordinary paragraphs North and South immediately after the children to distinguish the two sections without changing their titles. Move the first section to the end by its stable paragraph IDs, including its body. Check order, parent IDs and object resolution by each heading ID. Export a synthetic DOCX with no external links.

Use a private Word save, close it and reopen it independently. Use Word's native heading navigation, rather than text matching or selecting a known offset. Capture the target paragraph, character position, heading text, outline level and following marker. Verify that the two Profit destinations differ and are reached under the correct Sales parent. Agreement of visible titles alone cannot pass. Verify Word's actual paragraph levels when deriving the nearest shallower heading. If heading navigation fails, report the hierarchy and save checks separately.

Reimport the Word-saved bytes with the public SDK, resolve all four duplicate targets and compare the positions, hierarchy and markers with Word. Compare positions within the saved content because the import can regenerate IDs. Retain only synthetic observations and digests. No native document or personal metadata belongs in the repository. Keep local Office automation separate from the routine offline suite and record what that suite can reproduce. Owner, service integration, performance and release decisions remain separate.

## Word 16.118 for Mac at 9fc14ae7

The [public SDK fixture](../../packages/checks/src/documents/word-headings.ts) exported the moved sections. The input contained no external relationships or VBA. Word opened the synthetic file from the local file picker and saved a private DOCX copy. After closing and reopening that copy, I selected each entry in the Document Map, read the active Heading style on the ribbon and extended the selection by paragraph to include the distinguishing body text.

| Map row | Heading style | Text selected from the destination | Paragraph | Start | Parent paragraph |
| --- | --- | --- | --- | --- | --- |
| 1 | Heading 1 | Sales / Profit / South | 1 | 0 | None |
| 2 | Heading 3 | Profit / South | 2 | 6 | 1 |
| 3 | Heading 1 | Sales / Profit / North | 4 | 19 | None |
| 4 | Heading 3 | Profit / North | 5 | 25 | 4 |

Collapsing the first Sales left Sales, Sales, Profit in the map. Expanding it and collapsing the second left Sales, Profit, Sales. Both groups expanded back to the original four entries. The six paragraphs shown by Word were Sales, Profit, South, Sales, Profit, North. Each selection occurred once on that page. Paragraphs and zero-based starts were derived from those selections with one separator per paragraph, independently of the SDK. No Word cursor offset API was used.

After closing the trial document, I passed the unchanged Word save to `reopenedHeadings`. The public SDK returned four distinct paragraph IDs. The [24 comparisons](evidence/native/do-16-9fc14ae7-cases.json) matched in order for title, level, parent paragraph (zero for none), start, paragraph number and immediately following text. The [native receipt](evidence/native/do-16-9fc14ae7.json) covers this single local Word version and fixture.

The [offline case](../../packages/checks/src/documents/word-headings.test.ts) checks the move and SDK export and import against the same destinations. It does not launch Word. This verification of existing behavior needed no product change. Changing the export, import or navigation behavior requires a new native trial.
