import type { Quad } from './glyph.ts'

export interface LetterRow {
  readonly text: string
  readonly start: number
  readonly y: number
  readonly height: number
  readonly at: readonly number[]
}
interface Spot {
  readonly left: number
  readonly right: number
  readonly top: number
  readonly bottom: number
}
interface Open {
  readonly text: string
  readonly start: number
  readonly top: number
  readonly bottom: number
  readonly at: readonly number[]
  readonly last: Spot
}

const farApart = 3
const round = (value: number): number => Math.round(value * 100) / 100

function spotOf(quad: Quad): Spot {
  const across = [quad[0], quad[2], quad[4], quad[6]]
  const down = [quad[1], quad[3], quad[5], quad[7]]
  return { left: Math.min(...across), right: Math.max(...across), top: Math.min(...down), bottom: Math.max(...down) }
}

function isBeside(last: Spot, next: Spot): boolean {
  const height = Math.max(last.bottom - last.top, next.bottom - next.top)
  const drop = Math.abs(last.top + last.bottom - next.top - next.bottom) / 2
  return drop < height / 2 && next.left - last.right < farApart * height && last.left - next.right < farApart * height
}

function closed({ text, start, top, bottom, at, last }: Open): LetterRow {
  const kept = text.trimEnd()
  const end = at[kept.length] ?? last.right
  return {
    text: kept,
    start,
    y: round(top),
    height: round(bottom - top),
    at: [...at.slice(0, kept.length), end].map(round),
  }
}

export function letterRows(text: string, quads: readonly (Quad | undefined)[]): readonly LetterRow[] {
  const rows: LetterRow[] = []
  let row: Open | undefined
  let seen = 0
  for (const [index, quad] of quads.entries()) {
    const letter = text.charAt(index)
    if (quad === undefined) {
      if (row !== undefined) row = { ...row, text: row.text + letter, at: [...row.at, row.last.right] }
      continue
    }
    const spot = spotOf(quad)
    if (row !== undefined && !isBeside(row.last, spot)) {
      rows.push(closed(row))
      row = undefined
    }
    row =
      row === undefined
        ? { text: letter, start: seen, top: spot.top, bottom: spot.bottom, at: [spot.left], last: spot }
        : {
            text: row.text + letter,
            start: row.start,
            top: Math.min(row.top, spot.top),
            bottom: Math.max(row.bottom, spot.bottom),
            at: [...row.at, spot.left],
            last: spot,
          }
    seen += 1
  }
  if (row !== undefined) rows.push(closed(row))
  return rows
}
