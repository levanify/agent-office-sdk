import type { ReplyAnnotation, ReviewAnnotation } from '../model/annotation-review.ts'
import type { Ink, Stamp } from '../model/page-drawing.ts'
import type { DesignField } from '../model/widget-design.ts'
import type { Fill } from '../model/form-field.ts'
import type { PdfLink, SetPdfLink } from '../model/link-regions.ts'
import type { InsertPage } from '../model/page-insertion.ts'
import type { Refusal } from '@office/core'
import type { PdfEdit } from './navigation-batch.ts'
import type { ImageCrop, ImageOrder, PlacedImage, InsertImage, SetImageBounds } from '../model/placed-image.ts'
import type { ImageRotation } from '../model/image-turn.ts'
import type { HistoryStep, PdfHistory } from '../model/history.ts'
import type { ReplacePlan, ReplaceQuery } from '../model/replacement.ts'
import type { ImportedRun, EditText } from '../model/imported-run.ts'
import type { TextBox, SetTextBounds, SetTextBox } from '../model/text-box.ts'
import type { SetTextStyle } from '../model/text-style.ts'
import type { Layer, SetLayer } from '../model/layers.ts'
import type { PageLink, SetLinkTarget } from '../model/links.ts'
import type { Bookmark, SetBookmarks } from '../model/outline.ts'
import type { Highlight, LineMark } from '../model/markup.ts'
import type { PageFurniture } from '../model/page-furniture.ts'
import type { PageBoxes, RotatePages, MovePages, DeletePages } from '../model/page-arrangement.ts'
import type { Watermark } from '../model/watermark.ts'
import type { Bates } from '../model/bates.ts'
export type PdfCommentDraft = Pick<PdfDraft, 'replyAnnotation' | 'save' | 'undo' | 'redo' | 'history' | 'historyStep'>
export interface PdfDraft {
  readonly formField: (input: DesignField) => number | Refusal
  readonly fill: (input: Fill) => number | Refusal
  readonly bates: (input: Bates) => number | Refusal
  readonly watermark: (input: Watermark) => number | Refusal
  readonly pageFurniture: (input: PageFurniture) => number | Refusal
  readonly pageBoxes: (input: PageBoxes) => number | Refusal
  readonly rotatePages: (input: RotatePages) => number | Refusal
  readonly movePages: (input: MovePages) => number | Refusal
  readonly deletePages: (input: DeletePages) => number | Refusal
  readonly replyAnnotation: (input: ReplyAnnotation) => number | Refusal
  readonly reviewAnnotation: (input: ReviewAnnotation) => number | Refusal
  readonly ink: (input: Ink) => number | Refusal
  readonly stamp: (input: Stamp) => number | Refusal
  readonly highlight: (input: Highlight) => number | Refusal
  readonly underline: (input: LineMark) => number | Refusal
  readonly strike: (input: LineMark) => number | Refusal
  readonly setPdfLink: (input: SetPdfLink) => number | Refusal
  readonly pdfLinks: () => readonly PdfLink[]
  readonly editAt: (revision: number, edits: readonly PdfEdit[]) => number | Refusal
  readonly insertPage: (request: InsertPage) => number | Refusal
  readonly images: () => readonly PlacedImage[]
  readonly imageCrop: (request: ImageCrop) => number | Refusal
  readonly imageOrder: (request: ImageOrder) => number | Refusal
  readonly imageRotation: (request: ImageRotation) => number | Refusal
  readonly insertImage: (request: InsertImage) => number | Refusal
  readonly setImageBounds: (request: SetImageBounds) => number | Refusal
  readonly history: () => PdfHistory
  readonly historyStep: (request: HistoryStep) => number | Refusal
  readonly previewReplace: (request: ReplaceQuery) => ReplacePlan | Refusal
  readonly replaceText: (request: ReplacePlan) => number | Refusal
  readonly editableText: () => readonly ImportedRun[]
  readonly editableTextLimited: boolean
  readonly editText: (request: EditText) => number | Refusal
  readonly textBoxes: () => readonly TextBox[]
  readonly setTextBounds: (request: SetTextBounds) => number | Refusal
  readonly setTextStyle: (request: SetTextStyle) => number | Refusal
  readonly setTextBox: (request: SetTextBox) => number | Refusal
  readonly layers: () => readonly Layer[]
  readonly setLayer: (request: SetLayer) => number | Refusal
  readonly setLinkTarget: (request: SetLinkTarget) => number | Refusal
  readonly links: () => readonly PageLink[]
  readonly setBookmarks: (request: SetBookmarks) => number | Refusal
  readonly bookmarks: () => readonly Bookmark[]
  readonly undo: () => number | Refusal
  readonly redo: () => number | Refusal
  readonly save: () => Uint8Array | Refusal
}
export interface Edition extends Omit<
  PdfDraft,
  | 'historyStep'
  | 'formField'
  | 'fill'
  | 'bates'
  | 'watermark'
  | 'pageFurniture'
  | 'pageBoxes'
  | 'rotatePages'
  | 'movePages'
  | 'deletePages'
> {
  readonly running?: boolean
  readonly advance: (value: number) => void
}
