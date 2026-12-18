import { defineType } from '@office/core'
import { addComment, citeSource, deleteComment, editComment, putMarginBack, removeSource, replyToComment, resolveComment } from '@office/draw'
import { deleteBlocks } from './edits/blocks/delete-blocks.ts'
import { insertBlocks } from './edits/blocks/insert-blocks.ts'
import { moveBlocks } from './edits/blocks/move-blocks.ts'
import { setList } from './edits/blocks/set-list.ts'
import { rename } from './edits/document/rename.ts'
import { addCaption } from './edits/fields/add-caption.ts'
import { addReference } from './edits/fields/add-reference.ts'
import { insertContents } from './edits/fields/insert-contents.ts'
import { updateContents } from './edits/fields/update-contents.ts'
import { linkTo } from './edits/links/link-to.ts'
import { removeLink } from './edits/links/remove-link.ts'
import { updateLinks } from './edits/links/update-links.ts'
import { addFootnote } from './edits/notes/add-footnote.ts'
import { setFootnote } from './edits/notes/set-footnote.ts'
import { addPicture } from './edits/pictures/add-picture.ts'
import { cropPicture } from './edits/pictures/crop-picture.ts'
import { replacePicture } from './edits/pictures/replace-picture.ts'
import { reviewChanges } from './edits/review/review-changes.ts'
import { insertBreak } from './edits/sections/insert-break.ts'
import { setHeaderFooter } from './edits/sections/set-header-footer.ts'
import { setPageNumbers } from './edits/sections/set-page-numbers.ts'
import { setSection } from './edits/sections/set-section.ts'
import { setNamedStyle } from './edits/styles/set-named-style.ts'
import { addTable } from './edits/tables/add-table.ts'
import { deleteTableColumns } from './edits/tables/delete-table-columns.ts'
import { deleteTableRows } from './edits/tables/delete-table-rows.ts'
import { insertTableColumns } from './edits/tables/insert-table-columns.ts'
import { insertTableRows } from './edits/tables/insert-table-rows.ts'
import { mergeTableCells } from './edits/tables/merge-table-cells.ts'
import { setTableCells } from './edits/tables/set-table-cells.ts'
import { setTableLayout } from './edits/tables/set-table-layout.ts'
import { joinParagraphs } from './edits/text/join-paragraphs.ts'
import { replaceText } from './edits/text/replace-text.ts'
import { setHyperlink } from './edits/text/set-hyperlink.ts'
import { setParagraphStyle } from './edits/text/set-paragraph-style.ts'
import { setTextStyle } from './edits/text/set-text-style.ts'
import { setText } from './edits/text/set-text.ts'
import { splitParagraph } from './edits/text/split-paragraph.ts'
import { putBack } from './edits/undo/put-back.ts'
import { emptyDocument } from './file/empty-document.ts'
import { openSnapshot, saveSnapshot } from './file/snapshot.ts'
import { overlapping } from './model/places.ts'
import type { Doc, DocReader } from './model/doc.ts'
import { SettledBlocks } from './model/reference-numbers.ts'

export const doc = defineType<DocReader, Doc>()({
  name: 'document', inverses: [putBack, putMarginBack],
  edits: [
    rename, setText, setTextStyle, setParagraphStyle, replaceText, setHyperlink, splitParagraph, joinParagraphs,
    insertBlocks, deleteBlocks, moveBlocks, setList, setNamedStyle,
    addTable, setTableCells, insertTableRows, deleteTableRows, insertTableColumns, deleteTableColumns, mergeTableCells, setTableLayout,
    addPicture, replacePicture, cropPicture, insertBreak, setSection, setHeaderFooter, setPageNumbers,
    addFootnote, setFootnote, addCaption, addReference, insertContents, updateContents, reviewChanges,
    linkTo, updateLinks, removeLink, addComment, replyToComment, editComment, resolveComment, deleteComment, citeSource, removeSource,
  ],
  empty: (title) => saveSnapshot(emptyDocument(title)), open: openSnapshot, save: saveSnapshot, overlaps: overlapping,
  settle: (state) => state.settle(), putResults: (state, results) => { const settled = SettledBlocks.safeParse(results); if (settled.success) state.putSettled(settled.data) },
})
export { readDocument, type ReadDocument } from './file/read-document.ts'
export { writeDocument, type WriteChoice, type WrittenDocument } from './file/write-document.ts'
export { emptyDocument, openSnapshot, saveSnapshot }
export { endings, readOffice, writeOffice, type Arrived, type Left, type NotCurrent } from './file/office-file.ts'
export { documentPages, type DocumentPages } from './layout/document-pages.ts'
export type { BlockCaret, BlockPlace, PageFrame } from './layout/text-places.ts'
export { changed, type ChangedPlace } from './read/changed-places.ts'
export { differences, type Difference } from './read/differences.ts'
export { changeFor, copy, guarded, signedBy, snapshotFor, type CopyOf, type Guarded } from './read/for-role.ts'
export { links, type LinkIn } from './read/links-in.ts'
export { markOf } from './read/marks.ts'
export type { OutlineEntry, PageNumbers } from './read/outline.ts'
export { placeOf, shownAt } from './read/places.ts'
export { read, type DocumentPart, type ReadAsk, type ReadComment } from './read/read-part.ts'
export { searchEntries, type Entry } from './read/search-entries.ts'
export { pages } from './read/shown-pages.ts'
export type { TraceStep } from './read/trace.ts'
export { valueAt, type ValueAt } from './read/values-at.ts'
export { wordChanges, type WordChange } from './read/word-changes.ts'
export const common = ['setText', 'replaceText', 'insertBlocks', 'deleteBlocks', 'setParagraphStyle', 'setTextStyle', 'setTableCells', 'insertTableRows', 'linkTo'] as const
export { Doc, type DocReader } from './model/doc.ts'
export type { Block, Section } from './model/flow.ts'
export { BlockId } from './model/ids.ts'
