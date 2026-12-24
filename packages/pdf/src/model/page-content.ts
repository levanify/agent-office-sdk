import { Amount, lastingId, lastingText, record, refuse } from '@office/core'
import { z } from 'zod'

export const LineId = lastingId('PdfLine', 't_').refine((id) => /^t_\d{1,6}x\d{1,6}$/.test(id))
export type LineId = z.infer<typeof LineId>
export const PictureId = lastingId('PdfPagePicture', 'g_').refine((id) => /^g_\d{1,6}x\d{1,6}$/.test(id))
export type PictureId = z.infer<typeof PictureId>

export const Family = z.enum(['Liberation Sans', 'Liberation Serif', 'Liberation Mono', 'Carlito', 'Caladea'])
export type Family = z.infer<typeof Family>
export const Face = record({ family: Family, bold: z.boolean(), italic: z.boolean() })
export type Face = z.infer<typeof Face>

const point = z.pipe(z.number().min(-20000).max(20000), Amount)
const size = z.pipe(z.number().min(1).max(1000), Amount)
const color = lastingText('PdfTextColor', 7, /^#[0-9A-F]{6}$/)
const reference = lastingText('PdfContentPage', 10, /^[1-9][0-9]{0,4} 0 R$/)
const words = lastingText('PdfPageText', 20000)
const matrix = z.array(point).length(6).readonly()
const part = z.pipe(z.number().min(0).max(1), Amount)
export const Crop = record({ left: part, top: part, right: part, bottom: part }).refine(
  ({ left, top, right, bottom }) => left < right && top < bottom,
)
export const PictureData = lastingText('PdfPictureData', 24_000_000, /^[A-Za-z0-9+/]+={0,2}$/)

const LineChange = record({
  kind: z.literal('line'),
  page: reference,
  objects: z.array(Amount).min(1).max(5000).readonly(),
  before: words,
  after: record({ text: words, face: Face.nullable(), size, color, move: record({ x: point, y: point }) }).nullable(),
})
const Like = record({ objects: z.array(Amount).min(1).max(5000).readonly(), move: record({ x: point, y: point }) })
const NewText = record({
  kind: z.literal('text'),
  page: reference,
  x: point,
  y: point,
  width: point,
  text: words,
  face: Face.nullable(),
  size,
  color,
  align: z.enum(['left', 'center', 'right']),
  like: Like.nullable(),
  leading: size.nullable(),
  indent: point,
  unseen: z.boolean(),
})
const PictureChange = record({
  kind: z.literal('picture'),
  page: reference,
  object: Amount,
  before: matrix,
  after: record({
    matrix,
    crop: Crop.nullable(),
    order: z.enum(['front', 'back']).nullable(),
    data: PictureData.nullable(),
  }).nullable(),
})
const NewPicture = record({ kind: z.literal('newPicture'), page: reference, matrix, data: PictureData })
const ContentEdit = z.discriminatedUnion('kind', [LineChange, NewText, PictureChange, NewPicture])
export type LineChange = z.infer<typeof LineChange>
export type NewText = z.infer<typeof NewText>
export type PictureChange = z.infer<typeof PictureChange>
export type NewPicture = z.infer<typeof NewPicture>
export type ContentEdit = z.infer<typeof ContentEdit>
export const ContentStep = record({ edits: z.array(ContentEdit).min(1).max(5000).readonly() })
export type ContentStep = z.infer<typeof ContentStep>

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
