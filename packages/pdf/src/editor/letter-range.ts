import type { Area, Letters } from './page-reads.ts'

export interface LetterPlace {
  readonly row: number
  readonly letter: number
}
export interface LetterRange {
  readonly from: LetterPlace
  readonly to: LetterPlace
}
interface Point {
  readonly x: number
  readonly y: number
}
interface Part {
  readonly row: Letters
  readonly from: number
  readonly to: number
}
const longestMark = 256
const outside = (value: number, least: number, most: number): number => Math.max(least - value, value - most, 0)

export function placeAt(rows: readonly Letters[], { x, y }: Point): LetterPlace | undefined {
  let nearest: { readonly row: number; readonly away: number } | undefined
  for (const [index, row] of rows.entries()) {
    const down = outside(y, row.y, row.y + row.height)
    const across = outside(x, row.at.at(0) ?? 0, row.at.at(-1) ?? 0)
    const away = down * 4 + across
    if (nearest === undefined || away < nearest.away) nearest = { row: index, away }
  }
  const row = nearest === undefined ? undefined : rows[nearest.row]
  if (nearest === undefined || row === undefined) return undefined
  let letter = 0
  for (const [index, edge] of row.at.entries())
    if (Math.abs(edge - x) < Math.abs((row.at[letter] ?? 0) - x)) letter = index
  return { row: nearest.row, letter }
}

export function wordAt(rows: readonly Letters[], place: LetterPlace): LetterRange {
  const text = rows[place.row]?.text ?? ''
  const before = /[\p{L}\p{N}_'’-]*$/u.exec(text.slice(0, place.letter))?.[0].length ?? 0
  const after = /^[\p{L}\p{N}_'’-]*/u.exec(text.slice(place.letter))?.[0].length ?? 0
  return {
    from: { row: place.row, letter: place.letter - before },
    to: { row: place.row, letter: place.letter + Math.max(after, before === 0 ? 1 : 0) },
  }
}

export function rowAt(rows: readonly Letters[], { row }: LetterPlace): LetterRange {
  return { from: { row, letter: 0 }, to: { row, letter: rows[row]?.text.length ?? 0 } }
}

export const everything = (rows: readonly Letters[]): LetterRange => ({
  from: { row: 0, letter: 0 },
  to: { row: rows.length - 1, letter: rows.at(-1)?.text.length ?? 0 },
})

function partsOf(rows: readonly Letters[], { from, to }: LetterRange): readonly Part[] {
  const isForward = from.row < to.row || (from.row === to.row && from.letter <= to.letter)
  const [first, last] = isForward ? [from, to] : [to, from]
  return rows.slice(first.row, last.row + 1).flatMap((row, i) => {
    const start = i === 0 ? first.letter : 0
    const end = i === last.row - first.row ? last.letter : row.text.length
    return end > start ? [{ row, from: start, to: end }] : []
  })
}

export const textIn = (rows: readonly Letters[], range: LetterRange): string =>
  partsOf(rows, range)
    .map(({ row, from, to }) => row.text.slice(from, to))
    .join('\n')

export const boxesIn = (rows: readonly Letters[], range: LetterRange): readonly Area[] =>
  partsOf(rows, range).map(({ row, from, to }) => {
    const [left, right] = [row.at[from] ?? 0, row.at[to] ?? 0]
    return { x: Math.min(left, right), y: row.y, width: Math.abs(right - left), height: row.height }
  })

const counted = ({ countsSpaces }: Letters, text: string): number =>
  countsSpaces ? text.length : Array.from(text.replaceAll(/\s/gu, '')).length

export function runsIn(
  rows: readonly Letters[],
  range: LetterRange,
): readonly { readonly start: number; readonly count: number }[] {
  const parts = partsOf(rows, range)
  const [first, last] = [parts.at(0), parts.at(-1)]
  if (first === undefined || last === undefined) return []
  const start = first.row.start + counted(first.row, first.row.text.slice(0, first.from))
  const end = last.row.start + counted(last.row, last.row.text.slice(0, last.to))
  const runs = Math.ceil((end - start) / longestMark)
  return Array.from({ length: runs }, (_, i) => ({
    start: start + i * longestMark,
    count: Math.min(longestMark, end - start - i * longestMark),
  }))
}
