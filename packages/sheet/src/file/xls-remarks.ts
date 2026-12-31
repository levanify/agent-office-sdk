import { Schema } from 'effect'
import { UserText } from '@office/core'
import { columnKey, rowKey } from '../model/ids.ts'
import { CellLink, Note } from '../model/sheet-parts.ts'
import type { Sheet } from '../model/workbook.ts'
import { areaOf } from './places.ts'
import { boxIn8 } from './xls-page.ts'
import { lettersIn, type Biff } from './xls-records.ts'
const readCellLink = Schema.decodeUnknownSync(CellLink),
  readNote = Schema.decodeUnknownSync(Note),
  readUserText = Schema.decodeUnknownSync(UserText)

const noteObject = 25,
  most = 65536,
  webAddress = 'e0c9ea79f9bace118c8200aa004ba90b',
  fileAddress = '0303000000000000c000000000000046'
const objects: ReadonlyMap<number, readonly [one: string, several: string]> = new Map([
  [5, ['chart', 'charts']],
  [8, ['picture', 'pictures']],
])
const other = ['drawing or button', 'drawings or buttons'] as const,
  silent: ReadonlySet<number> = new Set([0, noteObject])
interface Placed {
  readonly row: number
  readonly column: number
  readonly object: number
  readonly by: string
}
const idIn = (body: Biff, at: number): string =>
  Array.from({ length: 16 }, (_, i) =>
    body
      .byte(at + i)
      .toString(16)
      .padStart(2, '0'),
  ).join('')
const untilEnd = (text: string): string => text.split('\0')[0] ?? ''
export class LegacyRemarks {
  readonly #sheet: Sheet
  readonly #texts = new Map<number, string>()
  readonly #notes: Placed[] = []
  readonly #links: { readonly at: string; readonly link: ReturnType<typeof linkIn> }[] = []
  readonly #tips = new Map<string, string>()
  readonly omitted = new Map<readonly [one: string, several: string], number>()
  #object: number | undefined
  constructor(sheet: Sheet) {
    this.#sheet = sheet
  }
  take(type: number, body: Biff, chunks: readonly Biff[]): void {
    if (type === 0x5d) {
      const kind = body.word(4)
      this.#object = kind === noteObject ? body.word(6) : undefined
      if (silent.has(kind) || kind > 30) return
      const which = objects.get(kind) ?? other
      this.omitted.set(which, (this.omitted.get(which) ?? 0) + 1)
    } else if (type === 0x1b6) {
      if (this.#object !== undefined) this.#texts.set(this.#object, lettersIn(chunks.slice(1), body.word(10)))
      this.#object = undefined
    } else if (type === 0x1c) {
      const length = body.word(8),
        wide = body.bytes.length > 10 && (body.byte(10) & 1) !== 0
      if (this.#notes.length < most && 11 + length * (wide ? 2 : 1) <= body.bytes.length)
        this.#notes.push({
          row: body.word(0) + 1,
          column: body.word(2) + 1,
          object: body.word(6),
          by: body.text(11, length, wide),
        })
    } else if (type === 0x1b8) {
      if (this.#links.length < most) this.#links.push({ at: placeIn(body, 0), link: linkIn(body) })
    } else if (type === 0x800)
      this.#tips.set(placeIn(body, 2), untilEnd(body.text(10, Math.floor((body.bytes.length - 10) / 2), true)))
  }
  finish(): void {
    const sheet = this.#sheet,
      seen = new Set<string>()
    const notes = this.#notes.flatMap(({ row, column, object, by }) => {
      const text = (this.#texts.get(object) ?? '').replaceAll('\r\n', '\n').replaceAll('\r', '\n'),
        key = `${row}:${column}`
      if (text === '' || column > 256 || seen.has(key) || !text.isWellFormed() || !by.isWellFormed()) return []
      seen.add(key)
      return [readNote({ row: rowKey(row), column: columnKey(column), text, by })]
    })
    if (notes.length > 0) sheet.putPart('notes', notes)
    const links = this.#links.flatMap(({ at, link }) => {
      const tip = this.#tips.get(at)
      return link === undefined
        ? []
        : [
            readCellLink({
              ...link,
              ...(tip === undefined || tip === '' ? {} : { tip: readUserText(tip) }),
            }),
          ]
    })
    if (links.length > 0) sheet.putPart('links', links)
  }
}
const placeIn = (body: Biff, at: number): string =>
  [0, 2, 4, 6].map((i) => (at + i + 2 <= body.bytes.length ? body.word(at + i) : 0)).join(':')
function linkIn(body: Biff) {
  const box = boxIn8(body, 0),
    flags = body.long(28)
  let at = 32
  const long = (): number => {
      at += 4
      return body.long(at - 4)
    },
    letters = (count: number): string => {
      at += count * 2
      return untilEnd(body.text(at - count * 2, count, true))
    }
  if ((flags & 0x10) !== 0) letters(long())
  if ((flags & 0x80) !== 0) letters(long())
  let to: string | undefined
  if ((flags & 1) !== 0 && (flags & 0x100) !== 0) to = letters(long())
  else if ((flags & 1) !== 0) {
    const kind = idIn(body, at)
    at += 16
    if (kind === webAddress) {
      const size = long(),
        end = at + size
      to = letters(Math.floor(size / 2))
      at = end
    } else if (kind === fileAddress) {
      const up = body.word(at),
        size = body.long(at + 2)
      at += 6
      const short = untilEnd(body.text(at, size, false))
      at += size + 24
      const more = long()
      let long16: string | undefined
      if (more > 0) {
        const count = body.long(at)
        at += 6
        long16 = letters(Math.floor(count / 2))
      }
      to = '../'.repeat(up) + (long16 ?? short).replaceAll('\\', '/')
    } else return undefined
  }
  const place = (flags & 8) === 0 ? undefined : letters(long())
  if ((to === undefined || to === '') === (place === undefined || place === '') && (to === undefined || to === ''))
    return undefined
  const isInside = to === undefined || to === '',
    whole = isInside ? place : place === undefined || place === '' ? to : `${to}#${place}`
  if (whole?.isWellFormed() !== true || box.fromRow > box.toRow || box.fromColumn > box.toColumn) return undefined
  return { area: areaOf(box), to: whole, inside: isInside }
}
