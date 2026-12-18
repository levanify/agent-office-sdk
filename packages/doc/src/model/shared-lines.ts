import { child, element, type Element } from '@office/ooxml'
import { cellWords, type CellInput, type CellLook } from './content-input.ts'
import { lineElement, type LineInput } from './style-input.ts'
import { inArea, mapCells, mapRows, type Area } from './table-changes.ts'
import { allSeats, type Seat } from './table-grid.ts'
import type { Theme } from './theme.ts'
import { drop, put, withProperties } from './tree.ts'

type AskedLines = NonNullable<CellLook['borders']>
const sides = ['top', 'bottom', 'left', 'right'] as const
type Side = (typeof sides)[number]
const facing = { top: 'bottom', bottom: 'top', left: 'right', right: 'left' } as const
const otherNames = { left: 'w:start', right: 'w:end' } as const

export function withLines(settings: Element, lines: AskedLines, theme: Theme): Element {
  let borders = child(settings, 'w:tcBorders') ?? element('w:tcBorders')
  for (const side of sides) { const line = lines[side]; if (line !== undefined) borders = put(side === 'left' || side === 'right' ? drop(borders, otherNames[side]) : borders, lineElement(`w:${side}`, line, theme)) }
  return put(settings, borders)
}
export const linesAsked = (area: Area, content: readonly (readonly CellInput[])[] | undefined, look: CellLook | undefined) => (seat: Seat): AskedLines | undefined => {
  if (!inArea(seat, area)) return undefined
  const input = seat.column < area.left || seat.merge === 'goes-on' ? undefined : content?.[seat.row - area.top]?.[seat.column - area.left], own = input === undefined ? undefined : cellWords(input).borders
  return own === undefined ? look?.borders : { ...own, ...look?.borders }
}
export function withSharedLines(table: Element, asked: (seat: Seat) => AskedLines | undefined, theme: Theme): Element {
  const rows = allSeats(table)
  if (!rows.some((row) => row.some((s) => asked(s) !== undefined))) return table
  const firsts: (readonly (Seat | undefined)[])[] = [], parts = new Map<Seat, readonly Seat[]>(), wanted = new Map<Element, AskedLines>()
  for (const row of rows) {
    const above = firsts.at(-1), line: (Seat | undefined)[] = []
    for (const s of row) {
      const first = (s.merge === 'goes-on' ? above?.[s.column] : undefined) ?? s
      parts.set(first, [...(parts.get(first) ?? []), s])
      for (let i = 0; i < s.wide; i++) line[s.column + i] = first
    }
    firsts.push(line)
  }
  const beside = (first: Seat, own: readonly Seat[], side: Side): readonly (Seat | undefined)[] => {
    if (side === 'left' || side === 'right') return own.map((p) => firsts[p.row]?.[side === 'left' ? p.column - 1 : p.column + p.wide])
    const row = firsts[side === 'top' ? first.row - 1 : first.row + own.length]
    return Array.from({ length: first.wide }, (_, i) => row?.[first.column + i])
  }
  const lineFor = (first: Seat, own: readonly Seat[], side: Side): LineInput | undefined => {
    const mine = asked(first)?.[side], there = beside(first, own, side).map((s) => (s === undefined ? undefined : asked(s)?.[facing[side]])), theirs = there.includes(undefined) ? undefined : there[0]
    return side === 'top' || side === 'left' ? theirs ?? mine : mine ?? theirs
  }
  for (const [first, own] of parts) for (const side of sides) {
    const line = lineFor(first, own, side)
    if (line !== undefined) for (const { cell } of own) wanted.set(cell, { ...wanted.get(cell), [side]: line })
  }
  return mapRows(table, (row) => [mapCells(row, (cell) => { const lines = wanted.get(cell); return [lines === undefined ? cell : withProperties(cell, 'w:tcPr', (p) => withLines(p, lines, theme))] })])
}
