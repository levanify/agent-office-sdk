import { setModelView } from './edits/shapes/set-model-view.ts'
import { setMedia } from './edits/pictures/set-media.ts'
import { setObject } from './edits/pictures/set-object.ts'
import { setBuilds } from './edits/slides/set-builds.ts'
import { setNavigation } from './edits/shapes/set-navigation.ts'
import { addMekko } from './edits/shapes/add-mekko.ts'
import { readOffice, writeOffice, type Left } from './file/office-file.ts'
import { differences, type Difference } from './read/differences.ts'
import { pages } from './read/shown-pages.ts'
import { read, type DeckPart } from './read/read-deck.ts'
import { type EditCommand, type SessionHost, defineType } from '@office/core'
import {
  OfficeFactory,
  addChart,
  addSeries,
  copyChart,
  deleteComment,
  editComment,
  moveSeries,
  putChartBack,
  putMarginBack,
  removeSeries,
  replyToComment,
  resolveComment,
  restoreChart,
  setAxis,
  setChartData,
  setChartStyle,
  setChartText,
  setFinanceParts,
  setSeries,
  type FileProtection,
} from '@office/draw'
export {
  passwordEncryption,
  type FileProtection,
  type OfficeEncryption,
  type ProtectionRequest,
  type UsagePolicy,
  type UsageRights,
  type UsageRightsProvider,
} from '@office/draw'
import { addComment } from './edits/margin/add-comment.ts'
import { citeSource } from './edits/margin/cite-source.ts'
import { removeSource } from './edits/margin/remove-source.ts'
import { rename } from './edits/deck/rename.ts'
import { linkTo } from './edits/links/link-to.ts'
import { removeLink } from './edits/links/remove-link.ts'
import { updateLinks } from './edits/links/update-links.ts'
import { addPicture } from './edits/pictures/add-picture.ts'
import { cropPicture } from './edits/pictures/crop-picture.ts'
import { replacePicture } from './edits/pictures/replace-picture.ts'
import { setShapePath } from './edits/shapes/set-shape-path.ts'
import { setDiagram } from './edits/shapes/set-diagram.ts'
import { addInk } from './edits/shapes/add-ink.ts'
import { addShape } from './edits/shapes/add-shape.ts'
import { arrangeShapes } from './edits/shapes/arrange-shapes.ts'
import { copyFormat } from './edits/shapes/copy-format.ts'
import { copyShapes } from './edits/shapes/copy-shapes.ts'
import { deleteShapes } from './edits/shapes/delete-shapes.ts'
import { groupShapes } from './edits/shapes/group-shapes.ts'
import { setPosition } from './edits/shapes/set-position.ts'
import { setShapeStyle } from './edits/shapes/set-shape-style.ts'
import { addSlide } from './edits/slides/add-slide.ts'
import { deleteSlides } from './edits/slides/delete-slides.ts'
import { duplicateSlide } from './edits/slides/duplicate-slide.ts'
import { moveSlides } from './edits/slides/move-slides.ts'
import { setBackground } from './edits/slides/set-background.ts'
import { setFooter } from './edits/slides/set-footer.ts'
import { setPrintMaster } from './edits/slides/set-print-master.ts'
import { setNotes } from './edits/slides/set-notes.ts'
import { setShow } from './edits/slides/set-show.ts'
import { setSlide } from './edits/slides/set-slide.ts'
import { setSlideNumbers } from './edits/slides/set-slide-numbers.ts'
import { setSection } from './edits/slides/set-section.ts'
import { setDesignLayout } from './edits/slides/set-design-layout.ts'
import { setTheme } from './edits/slides/set-theme.ts'
import { setSlideSize } from './edits/slides/set-slide-size.ts'
import { addTable } from './edits/tables/add-table.ts'
import { deleteTableColumns } from './edits/tables/delete-table-columns.ts'
import { deleteTableRows } from './edits/tables/delete-table-rows.ts'
import { insertTableColumns } from './edits/tables/insert-table-columns.ts'
import { insertTableRows } from './edits/tables/insert-table-rows.ts'
import { mergeTableCells } from './edits/tables/merge-table-cells.ts'
import { setTableCells } from './edits/tables/set-table-cells.ts'
import { setTableLayout } from './edits/tables/set-table-layout.ts'
import { replaceText } from './edits/text/replace-text.ts'
import { setHyperlink } from './edits/text/set-hyperlink.ts'
import { applyProofing } from './edits/text/apply-proofing.ts'
import { moveParagraphs } from './edits/text/move-paragraphs.ts'
import { setParagraphStyle } from './edits/text/set-paragraph-style.ts'
import { setTextStyle } from './edits/text/set-text-style.ts'
import { setText } from './edits/text/set-text.ts'
import { putBack } from './edits/undo/put-back.ts'
import { emptyDeck } from './file/empty-deck.ts'
import { openSnapshot, saveSnapshot } from './file/snapshot.ts'
import { overlaps } from './model/address.ts'
import { slideSelections } from './read/slide-selections.ts'
import type { Deck, DeckReader } from './model/deck.ts'

const registered = [
  rename,
  addPicture,
  setMedia,
  setObject,
  cropPicture,
  replacePicture,
  addShape,
  setDiagram,
  setModelView,
  setShapePath,
  addInk,
  addMekko,
  arrangeShapes,
  copyShapes,
  copyFormat,
  deleteShapes,
  groupShapes,
  setPosition,
  setShapeStyle,
  addSlide,
  deleteSlides,
  duplicateSlide,
  moveSlides,
  setBackground,
  setFooter,
  setNotes,
  setPrintMaster,
  setShow,
  setSlide,
  setSlideSize,
  setTheme,
  setSlideNumbers,
  setSection,
  setDesignLayout,
  addTable,
  deleteTableColumns,
  deleteTableRows,
  insertTableColumns,
  insertTableRows,
  mergeTableCells,
  setTableCells,
  setTableLayout,
  replaceText,
  setBuilds,
  setNavigation,
  setHyperlink,
  setParagraphStyle,
  moveParagraphs,
  applyProofing,
  setTextStyle,
  setText,
  addChart,
  setChartData,
  addSeries,
  removeSeries,
  moveSeries,
  setSeries,
  setAxis,
  setFinanceParts,
  setChartText,
  setChartStyle,
  copyChart,
  linkTo,
  updateLinks,
  removeLink,
  addComment,
  replyToComment,
  editComment,
  resolveComment,
  deleteComment,
  citeSource,
  removeSource,
] as const
export type DeckEdit = EditCommand<(typeof registered)[number]>
export const deck = defineType<DeckReader, Deck>()({
  name: 'deck',
  inverses: [putBack, putChartBack, restoreChart, putMarginBack],
  edits: registered,
  empty: (title) => saveSnapshot(emptyDeck(title)),
  open: openSnapshot,
  save: saveSnapshot,
  selections: slideSelections,
  overlaps,
  settle: () => undefined,
  putResults: () => undefined,
})
export { deckFrom, readDeck, type OpenedDeck } from './file/read-deck.ts'
export { writeDeck, type WriteChoice } from './file/write-deck.ts'
export { emptyDeck, openSnapshot, saveSnapshot }
export { moviePlan, type MoviePart, type MoviePlan } from './model/movie-plan.ts'
export { Deck, type DeckReader } from './model/deck.ts'
export type { SlideEntry, Section } from './model/slides.ts'
export { SlideId, ShapeId, TableColumnId, TableRowId } from './model/ids.ts'
export { timelineOf } from './model/timeline.ts'
export { shapesOn, shapeOn, type ShapeKind, type ShapeView } from './model/shapes.ts'
export { findPlace, placeAt, type Found } from './model/address.ts'
export { layoutsOf, type LayoutChoice } from './model/inherit.ts'
export { notesOf } from './model/notes.ts'
export { endings } from './model/deck-forms.ts'
export { readOffice, writeOffice, type Arrived, type Left } from './file/office-file.ts'
export { deckPages } from './layout/pages.ts'
export { textFits } from './layout/text-fits.ts'
export { changed } from './read/changed-places.ts'
export { fitsNoMore, type Misfit } from './read/fits-no-more.ts'
export { differences, type Difference } from './read/differences.ts'
export { changeFor, copy, guarded, signedBy, snapshotFor, type CopyOf, type Guarded } from './read/for-role.ts'
export { leftAsItWas } from './read/left-as-it-was.ts'
export { links, linksShown, type LinkIn } from './read/links-in.ts'
export { withoutNumbers } from './model/lost-numbers.ts'
export { markOf } from './read/marks.ts'
export { placeOf, shownAt } from './read/places.ts'
export { read, type DeckPart, type ReadAsk } from './read/read-deck.ts'
export { searchEntries, type Entry } from './read/search-entries.ts'
export { pages } from './read/shown-pages.ts'
export { seenSlide } from './read/seen-slide.ts'
export { withoutSource, type Numbered } from './read/unsourced.ts'
export { valueAt, type ValueAt } from './read/values-at.ts'
export { cameBack } from './returned/came-back.ts'
export const common = ['setText', 'setTextStyle', 'addSlide', 'setPosition', 'addChart', 'linkTo'] as const

const factory = () =>
  new OfficeFactory<DeckReader, Deck, DeckEdit, DeckPart, Difference, Left>({
    engine: deck,
    readOffice,
    writeOffice,
    read,
    differences,
    pages,
  })

export const decks = {
  create: (title: string, host: SessionHost) => factory().create(title, host),
  open: (snapshot: Uint8Array, host: SessionHost) => factory().open(snapshot, host),
  importOffice: (bytes: Uint8Array, name: string, host: SessionHost) => factory().importOffice(bytes, name, host),
  openProtected: (bytes: Uint8Array, host: SessionHost, protection: FileProtection) =>
    factory().openProtected(bytes, host, protection),
} as const
