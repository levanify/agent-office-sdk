export { loadPdfium, type Pdfium } from './pdfium/engine.ts'
export { openPdf, openPdfSource, type PdfSource } from './read/open-pdf.ts'
export type { IndexedPdfReader, PdfReader } from './read/pdf-reader.ts'
import { pdfCopies, type PdfCopies } from './read/pdf-copies.ts'
export { pdfCopies, type PdfCopies } from './read/pdf-copies.ts'
export type { PageBoxes, RotatePages, MovePages, DeletePages, PageEntry } from './model/page-arrangement.ts'
export { pdfReplace, replacementAt } from './model/replacement.ts'
export type { PdfLink, SetPdfLink } from './model/link-regions.ts'
export { pdfSearch, searchAt, type SearchRequest } from './model/search-request.ts'
export type { InsertPage, PageState } from './model/page-insertion.ts'
export type { PdfEdit } from './file/navigation-batch.ts'
export type { ImageCrop, ImageOrder, InsertImage, SetImageBounds, PlacedImage } from './model/placed-image.ts'
export type { HistoryStep, PdfHistory, PdfChange } from './model/history.ts'
export type { ReplacePlan, ReplaceQuery } from './model/replacement.ts'
export type { EditText, ImportedRun } from './model/imported-run.ts'
export type { SetTextStyle } from './model/text-style.ts'
export type { TextBox, SetTextBounds, SetTextBox } from './model/text-box.ts'
export type { SetLinkTarget, PageLink } from './model/links.ts'
export type { Layer, SetLayer } from './model/layers.ts'
export type { Bates } from './model/bates.ts'
export type { Watermark } from './model/watermark.ts'
export type { PdfReview, ReplyAnnotation, ReviewAnnotation } from './model/annotation-review.ts'
export type { PdfDraft, PdfCommentDraft } from './file/pdf-draft.ts'
export type { ImageRotation, RotationState } from './model/image-turn.ts'
export type { SetBookmarks, Bookmark } from './model/outline.ts'
export type { PageFurniture } from './model/page-furniture.ts'
export type { Navigation, Viewport } from './layout/navigation.ts'
export { pdfRender, pdfPageAt, pdfThumbnail, type PageRequest, type Thumbnail } from './model/page-request.ts'
import { pdfOperations } from './file/operations.ts'
export const pdf = Object.freeze({
  ...pdfOperations,
  combine: (files: Parameters<PdfCopies['combine']>[0]) => pdfCopies().combine(files),
  split: (bytes: Uint8Array, partitions: readonly (readonly string[])[]) => pdfCopies().split(bytes, partitions),
})
export {
  pdfEngine,
  replyAnnotation,
  reviewAnnotation,
  ink,
  stamp,
  highlight,
  strike,
  removeAnnotation,
  underline,
  pdfCommands,
  setTextBox,
  setTextStyle,
  setTextBounds,
  editText,
  replaceText,
  pageBoxes,
  pageFurniture,
  watermark,
  formField,
  fill,
  bates,
  rotatePages,
  deletePages,
  editPageText,
  addPageText,
  replacePageText,
  addPagePicture,
  editPagePictures,
  movePages,
  restorePages,
  setPdfLink,
  insertPage,
  setBookmarks,
  setLinkTarget,
  setLayer,
  imageCrop,
  imageOrder,
  imageRotation,
  insertImage,
  setImageBounds,
} from './file/operations.ts'
export { pageManifest, type PdfDocument } from './model/pdf-document.ts'
export type { Rendition } from './layout/render-page.ts'
export type { Match, Search } from './read/search.ts'

export type { Highlight, LineMark, PdfMarkup } from './model/markup.ts'
export type { Ink, Stamp } from './model/page-drawing.ts'
export type { PdfAnnotation } from './model/drawing-geometry.ts'
