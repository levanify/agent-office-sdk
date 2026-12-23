import {
  bytesOf,
  Cursor,
  kinds,
  narrowText,
  ofKind,
  recordsIn,
  wideText,
  type OldRecord,
  type Room,
} from './ppt-records.ts'
import { letterLook, paragraphLook, type OldLetterLook, type OldParagraphLook } from './ppt-styles.ts'

export type OldField = 'slidenum' | 'datetime1' | 'footer'
export interface OldRun {
  readonly text: string
  readonly look: OldLetterLook
  readonly link?: number | undefined
  readonly field?: OldField | undefined
}
export interface OldParagraph {
  readonly level: number
  readonly look: OldParagraphLook
  readonly runs: readonly OldRun[]
  readonly end: OldLetterLook
}
export interface OldText {
  readonly type: number
  readonly paragraphs: readonly OldParagraph[]
}
interface Stretch<T> {
  readonly to: number
  readonly look: T
}
const paragraphEnd = '\r'
const fieldKinds: ReadonlyMap<number, OldField> = new Map([
  [kinds.slideNumberField, 'slidenum'],
  [kinds.dateField, 'datetime1'],
  [kinds.genericDateField, 'datetime1'],
  [kinds.footerField, 'footer'],
])

export function textBlocks(records: readonly OldRecord[]): readonly (readonly OldRecord[])[] {
  const blocks: OldRecord[][] = []
  for (const record of records)
    if (record.type === kinds.textHeader) blocks.push([record])
    else blocks.at(-1)?.push(record)
  return blocks
}
interface Links {
  readonly from: number
  readonly to: number
  readonly link: number
}
const toAddress = 4,
  elsewhere: readonly number[] = [2, 3, 7],
  noAddress = -1
export function linkNumber(action: OldRecord | undefined): number | undefined {
  const atom = action === undefined ? undefined : ofKind(recordsIn(action), kinds.actionAtom)
  if (atom === undefined || atom.data.byteLength < 9) return undefined
  const does = atom.data.getUint8(8)
  return does === toAddress ? atom.data.getUint32(4, true) : elsewhere.includes(does) ? noAddress : undefined
}
function linksIn(block: readonly OldRecord[]): readonly Links[] {
  return block.flatMap((record, i) => {
    const range = block[i + 1],
      link = record.type === kinds.action && record.instance === 0 ? linkNumber(record) : undefined
    return link === undefined || range?.type !== kinds.textLink || range.data.byteLength < 8
      ? []
      : [{ from: range.data.getInt32(0, true), to: range.data.getInt32(4, true), link }]
  })
}
function stretches(record: OldRecord | undefined, length: number) {
  const paragraphs: (Stretch<OldParagraphLook> & { readonly level: number })[] = [],
    letters: Stretch<OldLetterLook>[] = []
  if (record === undefined) return { paragraphs, letters }
  const cursor = new Cursor(record.data)
  for (let to = 0; to <= length && cursor.left > 6;) {
    to += Math.max(1, cursor.long())
    const level = Math.min(4, cursor.short())
    paragraphs.push({ to, level, look: paragraphLook(cursor) })
  }
  for (let to = 0; to <= length && cursor.left > 4;) {
    to += Math.max(1, cursor.long())
    letters.push({ to, look: letterLook(cursor) })
  }
  return { paragraphs, letters }
}
const lettersInPiece = 100
export function piecesIn(text: string): number {
  let ends = 0
  for (let at = 0; at < text.length; at++) if (text[at] === paragraphEnd || text[at] === '\v') ends++
  return 1 + ends + Math.floor(text.length / lettersInPiece)
}
export function textOf(block: readonly OldRecord[], room: Room): OldText | undefined {
  const [header] = block,
    wide = ofKind(block, kinds.textWide),
    narrow = ofKind(block, kinds.textNarrow)
  if (header === undefined) return undefined
  const text = wide !== undefined ? wideText(wide.data) : narrow === undefined ? '' : narrowText(narrow.data),
    type = bytesOf(header)[0] ?? 4
  room.take(piecesIn(text))
  const { paragraphs, letters } = stretches(ofKind(block, kinds.textStyle), text.length),
    links = linksIn(block).toSorted((a, b) => a.from - b.from),
    fields = new Map(
      block.flatMap((r) => {
        const field = fieldKinds.get(r.type)
        return field === undefined || r.data.byteLength < 4 ? [] : [[r.data.getInt32(0, true), field] as const]
      }),
    )
  const cuts = new Set([...letters.map((l) => l.to), ...links.flatMap((l) => [l.from, l.to])])
  for (const at of fields.keys()) cuts.add(at).add(at + 1)
  room.take(cuts.size)
  const sorted = [...cuts].filter((at) => at > 0 && at < text.length).sort((a, b) => a - b),
    found: OldParagraph[] = []
  let from = 0,
    cut = 0,
    letter = 0,
    paragraph = 0,
    near = 0
  const lookAt = (at: number): OldLetterLook => {
    while (letter < letters.length - 1 && (letters[letter]?.to ?? 0) <= at) letter++
    return letters[letter]?.look ?? {}
  }
  const linkAt = (at: number): number | undefined => {
    while (near < links.length && (links[near]?.to ?? 0) <= at) near++
    const link = links[near]
    return link !== undefined && link.from <= at ? link.link : undefined
  }
  for (const line of text.split(paragraphEnd)) {
    const end = from + line.length,
      runs: OldRun[] = []
    while (paragraph < paragraphs.length - 1 && (paragraphs[paragraph]?.to ?? 0) <= from) paragraph++
    while (cut < sorted.length && (sorted[cut] ?? 0) <= from) cut++
    for (let at = from; at < end;) {
      const to = Math.min(end, sorted[cut] ?? end)
      runs.push({
        text: text.slice(at, to),
        look: lookAt(at),
        link: linkAt(at),
        field: fields.get(at),
      })
      at = to
      if (cut < sorted.length && (sorted[cut] ?? 0) <= at) cut++
    }
    const { level = 0, look = {} } = paragraphs[paragraph] ?? {}
    found.push({ level, look, runs, end: lookAt(end) })
    from = end + 1
  }
  return { type, paragraphs: found }
}
