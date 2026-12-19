import type { LineToMatch } from '@office/core'
import { withoutBound } from '../calculator/formula-tokens.ts'
import type { Cell } from '../model/cell.ts'
import type { SheetReader } from '../model/workbook.ts'

const mostWords = 200, reference = '§'
export function wordOf(cell: Cell): string | undefined {
  if (cell.spilledFrom !== undefined) return undefined
  if (cell.formula !== undefined) return `=${cell.formula.parts.map((p) => (typeof p === 'string' ? withoutBound(p, (_, name) => `${reference}!${name}`).replace(/\s+/g, '').toUpperCase() : reference)).join('')}`
  return cell.typed === null ? undefined : typeof cell.typed === 'object' ? `e${cell.typed.error}` : `${typeof cell.typed === 'number' ? 'n' : 't'}${String(cell.typed)}`
}
export interface FilledLine { readonly at: number; readonly words: ReadonlyMap<number, string> }
export function rowsOf(sheet: SheetReader): readonly FilledLine[] {
  const lines: FilledLine[] = []
  for (const [key, cells] of sheet.filledRows) {
    const at = sheet.rows.positionOf(key), words = new Map<number, string>()
    if (at === undefined) continue
    for (const [column, cell] of cells) { const word = wordOf(cell), c = word === undefined ? undefined : sheet.columns.positionOf(column); if (word !== undefined && c !== undefined) words.set(c, word) }
    if (words.size > 0) lines.push({ at, words })
  }
  return lines
}
const line = (words: readonly string[]): LineToMatch => ({ print: words.join('\u0001'), words })
export function rowLines(rows: readonly FilledLine[], columnSaid: (column: number) => number | undefined): readonly LineToMatch[] {
  const last = rows.reduce((most, r) => Math.max(most, r.at), 0), lines: LineToMatch[] = Array.from({ length: last }, () => line([]))
  for (const { at, words } of rows) lines[at - 1] = line([...words].sort(([a], [b]) => a - b).flatMap(([column, word]) => { const said = columnSaid(column); return said === undefined ? [] : [`${said} ${word}`] }))
  return lines
}
export function columnLines(rows: readonly FilledLine[]): readonly LineToMatch[] {
  const all: string[][] = []
  for (const { words } of [...rows].sort((a, b) => a.at - b.at)) for (const [column, word] of words) {
    while (all.length < column) all.push([])
    const here = all[column - 1]
    if (here !== undefined && here.length < mostWords) here.push(word)
  }
  return all.map(line)
}
export const hasConstant = (words: readonly string[]): boolean => words.some((w) => !/^(?:\d+ )?=/.test(w))
