import { oneBy, Amount, lastingId, lastingText, record, refuse } from '@office/core'
import { Schema } from 'effect'

export const LineId = lastingId('PdfLine', 't_').check(Schema.makeFilter((id) => /^t_\d{1,6}x\d{1,6}$/.test(id)))
export type LineId = typeof LineId.Type
export const PictureId = lastingId('PdfPagePicture', 'g_').check(
  Schema.makeFilter((id) => /^g_\d{1,6}x\d{1,6}$/.test(id)),
)
export type PictureId = typeof PictureId.Type

export const Family = Schema.Literals(['Liberation Sans', 'Liberation Serif', 'Liberation Mono', 'Carlito', 'Caladea'])
export type Family = typeof Family.Type
export const Face = record({ family: Family, bold: Schema.Boolean, italic: Schema.Boolean })
export type Face = typeof Face.Type

const point = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-20000), Schema.isLessThanOrEqualTo(20000)).pipe(
  Schema.decodeTo(Amount),
)
const size = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(1000)).pipe(
  Schema.decodeTo(Amount),
)
const color = lastingText('PdfTextColor', 7, /^#[0-9A-F]{6}$/)
const reference = lastingText('PdfContentPage', 10, /^[1-9][0-9]{0,4} 0 R$/)
const words = lastingText('PdfPageText', 20000)
const matrix = Schema.Array(point).check(Schema.isBetweenLength(6, 6))
const part = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1)).pipe(
  Schema.decodeTo(Amount),
)
export const Crop = record({ left: part, top: part, right: part, bottom: part }).check(
  Schema.makeFilter(({ left, top, right, bottom }) => left < right && top < bottom),
)
export const PictureData = lastingText('PdfPictureData', 24_000_000, /^[A-Za-z0-9+/]+={0,2}$/)

const LineChange = record({
  kind: Schema.Literal('line'),
  page: reference,
  objects: Schema.Array(Amount).check(Schema.isMinLength(1), Schema.isMaxLength(5000)),
  before: words,
  after: Schema.NullOr(
    record({ text: words, face: Schema.NullOr(Face), size, color, move: record({ x: point, y: point }) }),
  ),
})
const Like = record({
  objects: Schema.Array(Amount).check(Schema.isMinLength(1), Schema.isMaxLength(5000)),
  move: record({ x: point, y: point }),
})
const NewText = record({
  kind: Schema.Literal('text'),
  page: reference,
  x: point,
  y: point,
  width: point,
  text: words,
  face: Schema.NullOr(Face),
  size,
  color,
  align: Schema.Literals(['left', 'center', 'right']),
  like: Schema.NullOr(Like),
  leading: Schema.NullOr(size),
  indent: point,
  unseen: Schema.Boolean,
})
const PictureChange = record({
  kind: Schema.Literal('picture'),
  page: reference,
  object: Amount,
  before: matrix,
  after: Schema.NullOr(
    record({
      matrix,
      crop: Schema.NullOr(Crop),
      order: Schema.NullOr(Schema.Literals(['front', 'back'])),
      data: Schema.NullOr(PictureData),
    }),
  ),
})
const NewPicture = record({ kind: Schema.Literal('newPicture'), page: reference, matrix, data: PictureData })
const ContentEdit = oneBy('kind', [LineChange, NewText, PictureChange, NewPicture])
export type LineChange = typeof LineChange.Type
export type NewText = typeof NewText.Type
export type PictureChange = typeof PictureChange.Type
export type NewPicture = typeof NewPicture.Type
export type ContentEdit = typeof ContentEdit.Type
export const ContentStep = record({
  edits: Schema.Array(ContentEdit).check(Schema.isMinLength(1), Schema.isMaxLength(5000)),
})
export type ContentStep = typeof ContentStep.Type

export interface Area {
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
}
export interface TextLine {
  readonly id: LineId
  readonly text: string
  readonly box: Area
  readonly font: string
  readonly size: number
  readonly color: string
  readonly bold: boolean
  readonly italic: boolean
  readonly angle: number
  readonly objects: readonly number[]
  readonly base: { readonly x: number; readonly y: number }
  readonly paragraph: LineId
}
export interface PagePicture {
  readonly id: PictureId
  readonly box: Area
  readonly angle: number
  readonly pixels: { readonly width: number; readonly height: number }
  readonly object: number
  readonly matrix: readonly number[]
}
export interface PageContent {
  readonly page: string
  readonly lines: readonly TextLine[]
  readonly pictures: readonly PagePicture[]
}

export function familyLike(font: string): Family {
  if (/calibri|carlito/i.test(font)) return 'Carlito'
  if (/cambria|caladea/i.test(font)) return 'Caladea'
  if (/mono|courier|consol|menlo|code/i.test(font)) return 'Liberation Mono'
  return /times|serif|roman|georgia|garamond|palatino|minion|book/i.test(font) && !/sans/i.test(font)
    ? 'Liberation Serif'
    : 'Liberation Sans'
}
export const changedContent = () => refuse('changed_since', 'The page content changed. Read the page again')
