import { turnedInto, taking, readAs, isRefusal, refuse, type Context, type Refusal } from '@office/core'
import { base64, cosine, sine, type Matrix } from '@office/draw'
import { Result, Schema } from 'effect'
import type { ArrangementState, arrangementReasons } from './page-arrangement.ts'
import {
  ContentStep,
  Family,
  LineId,
  PictureId,
  changedContent,
  familyLike,
  type PageContent,
  type PagePicture,
  type TextLine,
} from './page-content.ts'

import { alignOf, around, textOf } from './paragraphs.ts'

type Problem = Refusal<(typeof arrangementReasons)[number]>
type Draft = (typeof ContentStep.Encoded)['edits'][number]

const lineSpacing = 1.2
const revision = Schema.Natural
const page = Schema.Int.check(Schema.isGreaterThan(0))
const place = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-20000), Schema.isLessThanOrEqualTo(20000))
const length = Schema.Finite.check(Schema.isGreaterThan(0), Schema.isLessThanOrEqualTo(20000))
const color = turnedInto(Schema.String.check(Schema.isPattern(/^#[0-9a-fA-F]{6}$/)), (value) => value.toUpperCase())
const words = Schema.String.check(Schema.isMaxLength(20000))
const look = Object.freeze({
  font: Schema.optional(Family),
  size: Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(1), Schema.isLessThanOrEqualTo(1000))),
  color: Schema.optional(color),
  bold: Schema.optional(Schema.Boolean),
  italic: Schema.optional(Schema.Boolean),
})
const area = taking({ x: place, y: place, width: length, height: length })
const share = Schema.Finite.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1))
const crop = taking({ left: share, top: share, right: share, bottom: share })

export const EditPageText = taking({
  revision,
  page,
  lines: Schema.optional(
    Schema.Array(
      taking({
        id: LineId,
        text: Schema.optional(words),
        ...look,
        x: Schema.optional(place),
        y: Schema.optional(place),
      }),
    ).check(Schema.isMinLength(1), Schema.isMaxLength(1000)),
  ),
  paragraphs: Schema.optional(
    Schema.Array(
      taking({
        lines: Schema.Array(LineId).check(Schema.isMinLength(1), Schema.isMaxLength(1000)),
        text: Schema.optional(words),
        ...look,
        x: Schema.optional(place),
        y: Schema.optional(place),
        width: Schema.optional(length),
        align: Schema.optional(Schema.Literals(['left', 'center', 'right'])),
      }),
    ).check(Schema.isMinLength(1), Schema.isMaxLength(200)),
  ),
})
export type EditPageText = typeof EditPageText.Type
export const AddPageText = taking({
  revision,
  page,
  x: place,
  y: place,
  width: length,
  text: words.check(Schema.isMinLength(1)),
  ...look,
  align: Schema.optional(Schema.Literals(['left', 'center', 'right'])),
  invisible: Schema.optional(Schema.Literal(true)),
})
export type AddPageText = typeof AddPageText.Type
export const ReplacePageText = taking({
  revision,
  query: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(256)),
  replacement: words,
  caseSensitive: Schema.optional(Schema.Boolean),
  pages: Schema.optional(Schema.Array(page).check(Schema.isMinLength(1), Schema.isMaxLength(1000))),
})
export type ReplacePageText = typeof ReplacePageText.Type
export const AddPagePicture = taking({
  revision,
  page,
  box: area,
  asset: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(256)),
})
export type AddPagePicture = typeof AddPagePicture.Type
export const EditPagePictures = taking({
  revision,
  page,
  pictures: Schema.Array(
    taking({
      id: PictureId,
      remove: Schema.optional(Schema.Literal(true)),
      box: Schema.optional(area),
      angle: Schema.optional(Schema.Finite.check(Schema.isGreaterThanOrEqualTo(-360), Schema.isLessThanOrEqualTo(360))),
      crop: Schema.optional(crop),
      order: Schema.optional(Schema.Literals(['front', 'back'])),
      asset: Schema.optional(Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(256))),
    }),
  ).check(Schema.isMinLength(1), Schema.isMaxLength(128)),
})
export type EditPagePictures = typeof EditPagePictures.Type

export interface ContentState extends ArrangementState {
  readonly content?: {
    readonly read: (page: number) => PageContent | undefined
    readonly view: (page: number) => Matrix | undefined
  }
}
type Content = NonNullable<ContentState['content']>

export function contentOf(state: ContentState, at: number, context: Context): Content | Problem {
  if (state.content === undefined) {
    context.leaveToServer?.()
    return refuse('unsupported', 'This PDF keeps its text and pictures in another form')
  }
  return at === context.baseRevision ? state.content : refuse('changed_since', 'Use the revision of the PDF you read')
}

function lineEdit(id: string, line: TextLine, wanted: NonNullable<EditPageText['lines']>[number]): Draft {
  const { text = line.text, font, size = line.size, color: ink = line.color, bold, italic, x, y } = wanted
  const isNewFace =
    font !== undefined || (bold !== undefined && bold !== line.bold) || (italic !== undefined && italic !== line.italic)
  return {
    kind: 'line',
    page: id,
    objects: line.objects,
    before: line.text,
    after:
      text.trim() === ''
        ? null
        : {
            text: text.replaceAll(/\s+/gu, ' '),
            face: isNewFace
              ? { family: font ?? familyLike(line.font), bold: bold ?? line.bold, italic: italic ?? line.italic }
              : null,
            size,
            color: ink,
            move: { x: x === undefined ? 0 : x - line.box.x, y: y === undefined ? 0 : y - line.box.y },
          },
  }
}

type Block = NonNullable<EditPageText['paragraphs']>[number]

function blockEdits(id: string, lines: readonly TextLine[], wanted: Block): readonly Draft[] | Problem {
  const [first] = lines
  const last = lines.at(-1)
  if (first === undefined || last === undefined || lines.some(({ angle }) => angle !== 0))
    return refuse('unsupported', 'Rewrite turned text one line at a time')
  const box = around(lines.map((line) => line.box))
  const { text = textOf(lines), font, size = first.size, color: ink = first.color, bold, italic } = wanted
  const align = wanted.align ?? alignOf(lines) ?? 'left'
  const isNewFace =
    font !== undefined ||
    (bold !== undefined && bold !== first.bold) ||
    (italic !== undefined && italic !== first.italic)
  const spacing = lines.length > 1 ? (last.base.y - first.base.y) / (lines.length - 1) : first.size * lineSpacing
  const removals = lines.map((line) => lineEdit(id, line, { id: line.id, text: '' }))
  if (text.trim() === '') return removals
  const x = wanted.x ?? box.x
  return [
    {
      kind: 'text',
      page: id,
      x,
      y: wanted.y ?? box.y,
      width: (wanted.width ?? box.width) + size * 0.05,
      text: text.replaceAll(/[^\S\n]+/gu, ' ').trim(),
      face: isNewFace
        ? { family: font ?? familyLike(first.font), bold: bold ?? first.bold, italic: italic ?? first.italic }
        : null,
      size,
      color: ink,
      align,
      like: {
        objects: lines.flatMap(({ objects }) => objects),
        move: { x: x - box.x, y: (wanted.y ?? box.y) - box.y },
      },
      leading: Math.max(1, (spacing * size) / first.size),
      indent: align === 'left' && lines.length > 1 ? Math.max(0, first.box.x - box.x) : 0,
      unseen: false,
    },
    ...removals,
  ]
}

export function editedText(content: Content, { page: at, lines = [], paragraphs = [] }: EditPageText) {
  const read = content.read(at)
  if (read === undefined) return refuse('invalid', 'Choose a page in this PDF')
  if (lines.length + paragraphs.length === 0) return refuse('invalid', 'Name the lines or paragraphs to change')
  const known = new Map(read.lines.map((line) => [line.id, line]))
  const gone = () => refuse('deleted', 'That line is no longer on the page')
  const edits: Draft[] = []
  for (const wanted of paragraphs) {
    const rows = wanted.lines.flatMap((id) => known.get(id) ?? [])
    if (rows.length !== wanted.lines.length) return gone()
    const made = blockEdits(read.page, rows, wanted)
    if (isRefusal(made)) return made
    edits.push(...made)
  }
  for (const wanted of lines) {
    const line = known.get(wanted.id)
    if (line === undefined) return gone()
    edits.push(lineEdit(read.page, line, wanted))
  }
  return edits.length > 5000
    ? refuse('unsupported', 'Change fewer lines at a time')
    : Schema.decodeUnknownSync(ContentStep)({ edits })
}

export function addedText(content: Content, wanted: AddPageText): ContentStep | Problem {
  const read = content.read(wanted.page)
  if (read === undefined) return refuse('invalid', 'Choose a page in this PDF')
  if (wanted.text.trim() === '') return refuse('invalid', 'Write at least one letter')
  const { x, y, width, text, font = 'Liberation Sans', size = 12, color: ink = '#000000', align = 'left' } = wanted
  const face = { family: font, bold: wanted.bold ?? false, italic: wanted.italic ?? false }
  return Schema.decodeUnknownSync(ContentStep)({
    edits: [
      {
        kind: 'text',
        page: read.page,
        x,
        y,
        width,
        text,
        face,
        size,
        color: ink,
        align,
        like: null,
        leading: null,
        indent: 0,
        unseen: wanted.invisible === true,
      },
    ],
  })
}

export function replacedText(
  content: Content,
  { query, replacement, caseSensitive, pages }: ReplacePageText,
  count: number,
): ContentStep | Problem {
  const pattern = new RegExp(
    query.replaceAll(/[.*+?^${}()|[\]\\]/g, String.raw`\$&`).replaceAll(/\s+/gu, String.raw`\s+`),
    caseSensitive === true ? 'gu' : 'giu',
  )
  const edits: Draft[] = []
  for (const at of pages ?? Array.from({ length: count }, (_, i) => i + 1)) {
    const read = content.read(at)
    if (read === undefined) return refuse('invalid', 'Choose pages in this PDF')
    for (const line of read.lines) {
      const text = line.text.replaceAll(pattern, () => replacement)
      if (text !== line.text) edits.push(lineEdit(read.page, line, { id: line.id, text }))
    }
  }
  if (edits.length === 0) return refuse('invalid', 'No line of text contains these words')
  return edits.length > 5000
    ? refuse('unsupported', 'Replace on fewer pages at a time')
    : Schema.decodeUnknownSync(ContentStep)({ edits })
}

function unitTo({ x, y, width, height }: PagePicture['box'], angle: number, isMirrored: boolean): Matrix {
  const [cos, sin] = [cosine(angle), sine(angle)]
  const down = isMirrored ? height : -height
  const [middleX, middleY] = [x + width / 2, y + height / 2]
  const [a, b, c, d] = [width * cos, width * sin, -down * sin, down * cos]
  return [a, b, c, d, middleX - (a + c) / 2, middleY - (b + d) / 2]
}

function back([a, b, c, d, e, f]: Matrix, [p, q, r, s, t, u]: Matrix): Matrix {
  const size = p * s - q * r
  const [i, j, k, l] = [s / size, -q / size, -r / size, p / size]
  const [m, n] = [(r * u - s * t) / size, (q * t - p * u) / size]
  return [a * i + b * k, a * j + b * l, c * i + d * k, c * j + d * l, e * i + f * k + m, e * j + f * l + n]
}

function asset(context: Context, id: string): string | Problem {
  const bytes = context.upload(id)
  if (bytes === undefined) return refuse('deleted', 'That upload is unavailable')
  return bytes.length > 16 * 1024 * 1024 ? refuse('unsupported', 'Choose a picture of up to 16 MB') : base64(bytes)
}

export function addedPicture(content: Content, wanted: AddPagePicture, context: Context): ContentStep | Problem {
  const read = content.read(wanted.page)
  const view = content.view(wanted.page)
  if (read === undefined || view === undefined) return refuse('invalid', 'Choose a page in this PDF')
  const data = asset(context, wanted.asset)
  if (isRefusal(data)) return data
  const matrix = back(unitTo(wanted.box, 0, false), view)
  return Schema.decodeUnknownSync(ContentStep)({ edits: [{ kind: 'newPicture', page: read.page, matrix, data }] })
}

export function editedPictures(content: Content, wanted: EditPagePictures, context: Context): ContentStep | Problem {
  const read = content.read(wanted.page)
  const view = content.view(wanted.page)
  if (read === undefined || view === undefined) return refuse('invalid', 'Choose a page in this PDF')
  const known = new Map(read.pictures.map((picture) => [picture.id, picture]))
  const edits: Draft[] = []
  for (const { id, remove, box, angle, crop: cut, order = null, asset: source } of wanted.pictures) {
    const picture = known.get(id)
    if (picture === undefined) return refuse('deleted', 'That picture is no longer on the page')
    if (cut !== undefined && (cut.left >= cut.right || cut.top >= cut.bottom))
      return refuse('invalid', 'Keep a part of the picture')
    const data = source === undefined ? null : asset(context, source)
    if (data !== null && isRefusal(data)) return data
    const isPlaced = box !== undefined || angle !== undefined
    const [a = 1, b = 0, c = 0, d = 1, e = 0, f = 0] = picture.matrix
    const [p, q, r, s] = view
    const isMirrored = (a * d - b * c) * (p * s - q * r) > 0
    const [i, j, k, l, m, n] = isPlaced
      ? back(unitTo(box ?? picture.box, angle ?? picture.angle, isMirrored), view)
      : ([a, b, c, d, e, f] as const)
    const { left, top, right, bottom } = cut ?? { left: 0, top: 0, right: 1, bottom: 1 }
    const low = 1 - bottom
    const matrix = [
      i * (right - left),
      j * (right - left),
      k * (bottom - top),
      l * (bottom - top),
      m + i * left + k * low,
      n + j * left + l * low,
    ]
    edits.push({
      kind: 'picture',
      page: read.page,
      object: picture.object,
      before: picture.matrix,
      after: remove === true ? null : { matrix, crop: cut ?? null, order, data },
    })
  }
  const step = readAs(ContentStep, { edits })
  return Result.isSuccess(step) ? step.success : changedContent()
}
