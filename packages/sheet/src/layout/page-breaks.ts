import { Result, Schema } from 'effect'
import type { Box } from '../model/address.ts'
import type { Page } from '../model/sheet-parts.ts'
import type { Lines } from './lines.ts'

export interface Span {
  readonly from: number
  readonly to: number
}
export interface SheetPage {
  readonly rows: Span
  readonly columns: Span
}
export interface Repeated {
  readonly rows: Span | undefined
  readonly columns: Span | undefined
}
export class TooMuchToDraw extends Schema.TaggedError<TooMuchToDraw, { readonly brand: unique symbol }>()(
  'TooMuchToDraw',
  { message: Schema.String },
) {}
function tooMuch(message: string): never {
  return Result.getOrThrow(Result.fail(new TooMuchToDraw({ message })))
}
export interface Room {
  readonly width: number
  readonly height: number
}

const mostPages = 20_000,
  mostCells = 5_000_000,
  longOf = ({ from, to }: Span): number => to - from + 1
function split(
  lines: Lines,
  { from, to }: Span,
  room: number,
  breaks: ReadonlySet<number>,
  repeated: Span | undefined,
): readonly Span[] {
  const spans: Span[] = [],
    again = repeated === undefined ? 0 : lines.end(repeated.to) - lines.start(repeated.from)
  for (let start = from; start <= to;) {
    const least = room - (repeated !== undefined && start > repeated.to ? again : 0)
    let end = start,
      used = lines.size(start)
    while (end < to && !breaks.has(end + 1)) {
      const size = lines.size(end + 1)
      if (used + size > least + 0.01) break
      used += size
      end++
    }
    if (used > 0) spans.push({ from: start, to: end })
    start = end + 1
  }
  return spans
}
export function pagesFor(
  area: Box,
  page: Page,
  rows: Lines,
  columns: Lines,
  room: Room,
  scale: number,
  repeated: Repeated,
  breaks: { readonly rows: ReadonlySet<number>; readonly columns: ReadonlySet<number> },
): readonly SheetPage[] {
  const down = split(rows, { from: area.fromRow, to: area.toRow }, room.height / scale, breaks.rows, repeated.rows),
    across = split(
      columns,
      { from: area.fromColumn, to: area.toColumn },
      room.width / scale,
      breaks.columns,
      repeated.columns,
    )
  if (down.length * across.length > mostPages)
    tooMuch(`This would take ${down.length * across.length} pages. Choose a smaller range`)
  if (
    down.reduce((most, d) => Math.max(most, longOf(d)), 0) * across.reduce((most, a) => Math.max(most, longOf(a)), 0) >
    mostCells
  )
    tooMuch('There are too many cells on one page. Choose a smaller range')
  return page.overThenDown
    ? down.flatMap((d) => across.map((a) => ({ rows: d, columns: a })))
    : across.flatMap((a) => down.map((d) => ({ rows: d, columns: a })))
}
export function scaleThatFits(
  area: Box,
  page: Page,
  rows: Lines,
  columns: Lines,
  room: Room,
  repeated: Repeated,
): number {
  const none = new Set<number>()
  let low = 10,
    high = 100
  const fits = (percent: number): boolean => {
    const scale = percent / 100,
      wide = page.fitWide ?? 0,
      tall = page.fitTall ?? 0
    return (
      (wide === 0 ||
        split(columns, { from: area.fromColumn, to: area.toColumn }, room.width / scale, none, repeated.columns)
          .length <= wide) &&
      (tall === 0 ||
        split(rows, { from: area.fromRow, to: area.toRow }, room.height / scale, none, repeated.rows).length <= tall)
    )
  }
  if (fits(high)) return 1
  while (high - low > 1) {
    const middle = Math.floor((low + high) / 2)
    if (fits(middle)) low = middle
    else high = middle
  }
  return low / 100
}
