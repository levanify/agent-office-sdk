import { Result } from 'effect'
import { authorizeForms, formRestrictions } from './model/word-forms.ts'
import { form } from './edits/fields/form.ts'
import { control } from './edits/fields/control.ts'
import { equation } from './edits/text/equation.ts'
import { diagram } from './edits/pictures/diagram.ts'
import { convertDocument, type Converted, type ConvertedFormat } from './file/convert-document.ts'
import { readOffice, writeOffice, type Left } from './file/office-file.ts'
import { differences, type Difference } from './read/differences.ts'
import { pages } from './read/shown-pages.ts'
import { read, type DocumentPart } from './read/read-part.ts'
import { documentSelections } from './read/document-selections.ts'
import { documentPages } from './layout/document-pages.ts'
import { copiesForRecipients, mergeProblem, type Recipient, type RecipientCopy } from './sdk/recipient-copies.ts'
import {
  readAs,
  type Context,
  type EditCommand,
  type Refusal,
  type SessionHost,
  defineType,
  editThrough,
} from '@office/core'
import { OfficeFactory, deleteComment, editComment, putMarginBack, replyToComment, resolveComment } from '@office/draw'
import type { FileProtection, FontBook } from '@office/draw'
export { passwordEncryption, type FileProtection, type OfficeEncryption, type ProtectionRequest } from '@office/draw'
import { chartEdits, chartInverses, inCharts } from './changing/chart-edits.ts'
import { addChart } from './edits/charts/add-chart.ts'
import { copyChart } from './edits/charts/copy-chart.ts'
import { addComment } from './edits/margin/add-comment.ts'
import { citeSource } from './edits/margin/cite-source.ts'
import { removeSource } from './edits/margin/remove-source.ts'
import { deleteBlocks } from './edits/blocks/delete-blocks.ts'
import { buildingBlock } from './edits/blocks/building-block.ts'
import { insertBlocks } from './edits/blocks/insert-blocks.ts'
import { moveBlocks } from './edits/blocks/move-blocks.ts'
import { setList } from './edits/blocks/set-list.ts'
import { rename } from './edits/document/rename.ts'
import { populate } from './edits/fields/populate.ts'
import { updateWordFields } from './edits/fields/update-word-fields.ts'
import { setSubjectIndex } from './edits/fields/set-subject-index.ts'
import { setBibliographySource } from './edits/fields/set-bibliography-source.ts'
import { addCaption } from './edits/fields/add-caption.ts'
import { addReference } from './edits/fields/add-reference.ts'
import { insertContents } from './edits/fields/insert-contents.ts'
import { updateContents } from './edits/fields/update-contents.ts'
import { linkTo } from './edits/links/link-to.ts'
import { removeLink } from './edits/links/remove-link.ts'
import { updateLinks } from './edits/links/update-links.ts'
import { bookmark } from './edits/fields/bookmark.ts'
import { endnote } from './edits/notes/endnote.ts'
import { addFootnote } from './edits/notes/add-footnote.ts'
import { setFootnote } from './edits/notes/set-footnote.ts'
import { drawing } from './edits/pictures/drawing.ts'
import { addPicture } from './edits/pictures/add-picture.ts'
import { cropPicture } from './edits/pictures/crop-picture.ts'
import { replacePicture } from './edits/pictures/replace-picture.ts'
import { setPosition } from './edits/pictures/set-position.ts'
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

const newCharts = () =>
  [
    editThrough(addChart, inCharts, {
      where: 'end',
      kind: 'column',
      title: 'Revenue grew every year',
      data: { labels: ['2024', '2025'], series: [{ name: 'Revenue', values: [112, 131] }] },
    }),
    editThrough(copyChart, inCharts, { chart: 'chart 1', where: 'end' }),
  ] as const
const registered = () => [
  rename,
  setText,
  setTextStyle,
  setParagraphStyle,
  replaceText,
  setHyperlink,
  splitParagraph,
  joinParagraphs,
  insertBlocks,
  deleteBlocks,
  moveBlocks,
  setList,
  setNamedStyle,
  addTable,
  setTableCells,
  insertTableRows,
  deleteTableRows,
  insertTableColumns,
  deleteTableColumns,
  mergeTableCells,
  setTableLayout,
  addPicture,
  drawing,
  diagram,
  equation,
  replacePicture,
  cropPicture,
  setPosition,
  insertBreak,
  setSection,
  setHeaderFooter,
  setPageNumbers,
  addFootnote,
  endnote,
  bookmark,
  control,
  form,
  setFootnote,
  addCaption,
  addReference,
  insertContents,
  updateContents,
  reviewChanges,
  linkTo,
  updateLinks,
  removeLink,
  addComment,
  replyToComment,
  editComment,
  resolveComment,
  deleteComment,
  citeSource,
  setBibliographySource,
  setSubjectIndex,
  updateWordFields,
  buildingBlock,
  populate,
  removeSource,
  ...newCharts(),
  ...chartEdits(),
]
export type DocumentEdit = EditCommand<ReturnType<typeof registered>[number]>
export const doc = defineType<DocReader, Doc>()({
  name: 'document',
  inverses: [putBack, putMarginBack, ...chartInverses()],
  edits: registered(),
  authorize: authorizeForms,
  restrictions: formRestrictions,
  empty: (title) => saveSnapshot(emptyDocument(title)),
  open: openSnapshot,
  save: saveSnapshot,
  selections: documentSelections,
  overlaps: overlapping,
  settle: (state) => state.settle(),
  putResults: (state, results) => {
    const settled = readAs(SettledBlocks, results)
    if (Result.isSuccess(settled)) state.putSettled(settled.success)
  },
})
export { documentFrom, readDocument, type ReadDocument } from './file/read-document.ts'
export { writeDocument, type WriteChoice, type WrittenDocument } from './file/write-document.ts'
export { emptyDocument, openSnapshot, saveSnapshot }
export { convertDocument, type Converted, type ConvertedFormat }
export { endings, readOffice, writeOffice, type Arrived, type Left, type NotCurrent } from './file/office-file.ts'
export {
  documentPages,
  layOutInSteps,
  type DocumentPages,
  type PagesInSteps,
  type PageSize,
} from './layout/document-pages.ts'
export type {
  BlockCaret,
  BlockPlace,
  PageFrame,
  PageLine,
  PagePart,
  PageRange,
  UpChoice,
} from './layout/text-places.ts'
export type { PageCell, PageDrawn } from './layout/things-on-page.ts'
export type { Typing } from './layout/typing.ts'
export { countsPages } from './read/content.ts'
export { changed } from './read/changed-places.ts'
export { differences, type Difference } from './read/differences.ts'
export { changeFor, copy, guarded, signedBy, snapshotFor, type CopyOf, type Guarded } from './read/for-role.ts'
export { fitsNoMore, type TooBig } from './read/fits-no-more.ts'
export { links, linksShown, type LinkIn } from './read/links-in.ts'
export { withoutNumbers } from './model/lost-numbers.ts'
export { leftUnmarked, unmarkedNotes } from './model/unmarked-changes.ts'
export { markOf } from './read/marks.ts'
export type { OutlineEntry, PageNumbers } from './read/outline.ts'
export { placeOf, shownAt } from './read/places.ts'
export { read, type DocumentPart, type ReadAsk, type ReadComment } from './read/read-part.ts'
export type { Proof, ProofreadAsk } from './read/proofread.ts'
export type { Statistics, StatisticsAsk, StatisticsScope } from './read/statistics.ts'
export { searchEntries, type Entry } from './read/search-entries.ts'
export { pages } from './read/shown-pages.ts'
export { seenPage } from './read/seen-page.ts'
export { valueAt, type ValueAt } from './read/values-at.ts'
export { wordChanges, type WordChange } from './read/word-changes.ts'
export const common = [
  'setText',
  'replaceText',
  'insertBlocks',
  'deleteBlocks',
  'setParagraphStyle',
  'setTextStyle',
  'setTableCells',
  'insertTableRows',
  'linkTo',
] as const
export { chartsRead, chartsWritten } from './model/charts.ts'
export { Doc, type DocReader } from './model/doc.ts'
export { halvesOf, overWhatIsThere } from './returned/parts-of-edits.ts'
export { cameBack } from './returned/came-back.ts'
import { compareDocuments, type ComparedCategory } from './returned/compare-documents.ts'
import { trackComparison } from './returned/track-comparison.ts'
export { compareDocuments, trackComparison }
export type { TrackedComparison } from './returned/track-comparison.ts'
export type { ComparedCategory, DocumentComparison, DocumentDifference } from './returned/compare-documents.ts'
export type { Block, Section } from './model/flow.ts'
export { BlockId } from './model/ids.ts'

const factory = () =>
  new OfficeFactory<DocReader, Doc, DocumentEdit, DocumentPart, Difference, Left, ConvertedFormat, Converted>({
    engine: doc,
    readOffice,
    writeOffice,
    convert: convertDocument,
    read,
    differences,
    pages: (reader, place, fonts) => pages(reader, place, documentPages(reader, fonts)),
  })

export const documents = {
  compare: (left: Uint8Array, right: Uint8Array, categories?: readonly ComparedCategory[]) =>
    compareDocuments(openSnapshot(left), openSnapshot(right), categories),
  trackComparison: (left: Uint8Array, right: Uint8Array, host: SessionHost) =>
    trackComparison(openSnapshot(left), openSnapshot(right), host.context()),
  create: (title: string, host: SessionHost) => factory().create(title, host),
  open: (snapshot: Uint8Array, host: SessionHost) => factory().open(snapshot, host),
  importOffice: (bytes: Uint8Array, name: string, host: SessionHost) => factory().importOffice(bytes, name, host),
  openProtected: (bytes: Uint8Array, host: SessionHost, protection: FileProtection) =>
    factory().openProtected(bytes, host, protection),
} as const
export { mergeProblem, type Recipient, type RecipientCopy }
export function recipientCopies(
  template: Uint8Array,
  recipients: readonly Recipient[],
  context: Pick<Context, 'ids'>,
  fonts?: FontBook,
): readonly RecipientCopy[] | Refusal {
  if (fonts === undefined) return copiesForRecipients(template, recipients, context)
  return copiesForRecipients(template, recipients, context, (file) => {
    const all = documentPages(file, fonts)
    return {
      pageOf: (block) => all.numberOf(block),
      countersAt: (block) => all.countersAt(block),
      pageCount: () => all.count,
    }
  })
}
