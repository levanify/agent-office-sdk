import type { FormField } from '../model/form-field.ts'
import type { PageEntry } from '../model/page-arrangement.ts'
import type { PdfReview } from '../model/annotation-review.ts'
import type { PdfAnnotation } from '../model/drawing-geometry.ts'
import type { PdfMarkup } from '../model/markup.ts'
import type { PdfLink } from '../model/link-regions.ts'
import type { Context, Role, Refusal } from '@office/core'
import type { PlacedImage } from '../model/placed-image.ts'
import type { ReplacePlan, ReplaceQuery } from '../model/replacement.ts'
import type { ImportedRun } from '../model/imported-run.ts'
import type { TextBox } from '../model/text-box.ts'
import type { PageLink } from '../model/links.ts'
import type { Layer } from '../model/layers.ts'
import type { PdfDraft, PdfCommentDraft } from '../file/pdf-draft.ts'
import type { Bookmark } from '../model/outline.ts'
import type { Navigation, Viewport } from '../layout/navigation.ts'
import type { PageRequest, Thumbnail } from '../model/page-request.ts'
import type { Rendition } from '../layout/render-page.ts'
import type { Match, Search } from './search.ts'
import type { LetterRow } from '../model/letter-rows.ts'
export interface IndexedPdfReader extends PdfReader {
  readonly fields: () => readonly FormField[]
  readonly pageIndex: (include?: { readonly media: boolean }) => readonly PageEntry[] | Refusal
}
export interface PdfReader {
  readonly reviews: () => readonly PdfReview[]
  readonly comment: (role: Role, context: Context) => PdfCommentDraft | Refusal
  readonly annotations: () => readonly PdfAnnotation[]
  readonly markup: () => readonly PdfMarkup[]
  readonly editableText: () => readonly ImportedRun[] | Refusal
  readonly previewReplace: (query: ReplaceQuery) => ReplacePlan['hits'] | Refusal
  readonly images: () => readonly PlacedImage[]
  readonly textBoxes: () => readonly TextBox[]
  readonly layers: () => readonly Layer[]
  readonly links: () => readonly PageLink[]
  readonly pdfLinks: () => readonly PdfLink[]
  readonly namedDestinations: () => readonly { readonly name: string; readonly page: number }[]
  readonly bookmarks: () => readonly Bookmark[] | Refusal
  readonly edit: (role: Role, context: Context) => PdfDraft | Refusal
  readonly countsSpaces?: boolean
  readonly letters: (page: number) => readonly LetterRow[] | Refusal
  readonly search: (request: Search) => readonly Match[] | Refusal
  readonly count: number
  readonly render: (request: PageRequest) => Rendition | Refusal
  readonly thumbnail: (request: Thumbnail) => Rendition | Refusal
  readonly navigate: (request: Navigation) => Viewport | Refusal
}
