import { Schema } from 'effect'
import { isRefusal, refuse, UserText, type Context, type Refusal } from '@office/core'
import { linkFrom, newLink, type Link } from '@office/draw'
import { loadFormula } from '../calculator/formula-text.ts'
import { Unreadable, type Token } from '../calculator/formula-tokens.ts'
import { tokensOf } from '../calculator/formula-tree.ts'
import { contains, crosses } from '../model/boxes.ts'
import { columnLetters, quotedSheet, readSpot, type Box } from '../model/address.ts'
import type { Cell, Formula, StoredFormula } from '../model/cell.ts'

import { areaName } from '../model/place.ts'
import type { OutsideBook, SheetReader, WorkbookReader } from '../model/workbook.ts'
import { spotsIn } from './edit-parts.ts'
import { blockOf, spotName, type Spot } from './writing.ts'

const tokensIn = (formula: Formula): readonly Token[] => {
  try {
    return tokensOf(formula)
  } catch (problem) {
    if (problem instanceof Unreadable) return []
    throw problem
  }
}
const usersOf = (book: WorkbookReader, number: string): ((formula: Formula, deep?: number) => boolean) => {
  const known = new Map<string, boolean>(),
    words = new Map<string, boolean>()
  const uses = (formula: Formula, deep = 0): boolean =>
    formula.parts.some((part) => {
      if (typeof part !== 'string') return false
      const seen = words.get(part)
      if (seen !== undefined) return seen
      const found =
        tokensIn({ ...formula, parts: [part] }).some(
          (t) =>
            (t.kind === 'spot' || t.kind === 'word') &&
            (t.sheet?.book === number ||
              (t.kind === 'word' && t.sheet === undefined && named(t.text.toLowerCase(), deep))),
        ) || part.includes(`[${number}]`)
      words.set(part, found)
      return found
    })
  const named = (name: string, deep: number): boolean => {
    const before = known.get(name)
    if (before !== undefined || deep > 12) return before ?? false
    known.set(name, false)
    const found = book.names.some((n) => n.name.toLowerCase() === name && uses(loadFormula(n.means), deep + 1))
    known.set(name, found)
    return found
  }
  return uses
}
export function outsideNamed(book: WorkbookReader, said: string): OutsideBook | Refusal<'invalid'> {
  const wanted = said.trim().toLowerCase(),
    found = book.outside.find(
      (o) => o.name.toLowerCase() === wanted || String(o.number) === wanted || `[${o.number}]` === wanted,
    )
  return (
    found ??
    refuse(
      'invalid',
      book.outside.length === 0
        ? 'This spreadsheet uses no other workbook'
        : `There is no other workbook called "${said}". It uses: ${book.outside.map((o) => (o.name === '' ? String(o.number) : o.name)).join(', ')}`,
    )
  )
}
export interface Reader extends Spot {
  readonly sheet: SheetReader
  readonly cell: Cell
  readonly formula: Formula
}
export function readersOf(book: WorkbookReader, outside: OutsideBook): readonly Reader[] {
  const uses = usersOf(book, String(outside.number)),
    found: Reader[] = []
  for (const sheet of book.sheets)
    for (const [row, line] of sheet.filledRows)
      for (const [column, cell] of line)
        if (cell.formula !== undefined && uses(cell.formula))
          found.push({ sheet, row, column, cell, formula: cell.formula })
  return found
}
export function cellsOfReader({ sheet, row, column, formula }: Reader): readonly Spot[] {
  const block = blockOf(sheet, { row, column })
  if (block !== undefined) return spotsIn(sheet, block.box)
  if (formula.kind !== 'dynamic' || formula.area === undefined) return [{ row, column }]
  const from = sheet.rows.positionOf(formula.area.fromRow) ?? 0,
    last = sheet.rows.positionOf(formula.area.toRow) ?? 0,
    spots: Spot[] = [{ row, column }]
  for (let at = from; at <= last; at++) {
    const key = sheet.rows.keyAt(at)
    if (key !== undefined)
      for (const [c, cell] of sheet.cellsIn(key) ?? [])
        if (cell.spilledFrom?.row === row && cell.spilledFrom.column === column) spots.push({ row: key, column: c })
  }
  return spots
}
function onlyCell(formula: Formula): string | undefined {
  const [first, ...rest] = tokensIn(formula).filter((t) => t.kind !== 'space'),
    [only, ...more] = first?.kind === 'mark' && first.text === '+' ? rest : [first, ...rest]
  return only?.kind !== 'spot' ||
    more.length > 0 ||
    only.sheet?.book === undefined ||
    only.sheet.last !== undefined ||
    !/^\$?[A-Za-z]{1,3}\$?\d+$/.test(only.text)
    ? undefined
    : `${quotedSheet(only.sheet.first)}!${only.text.replaceAll('$', '').toUpperCase()}`
}
interface Region {
  readonly sheet: string
  readonly box: Box
}
interface Redirect {
  readonly from: Region
  readonly to: Region
}
function region(text: string): Region | undefined {
  const source = readSpot(text)
  return source?.whole === 'cells' && source.sheet !== undefined && source.box !== undefined
    ? { sheet: source.sheet, box: source.box }
    : undefined
}
function redirected(address: string, redirects: readonly Redirect[]): string | undefined {
  if (redirects.length === 0) return address
  const cell = region(address)
  if (cell === undefined) return undefined
  const match = redirects.find(
    ({ from }) => from.sheet.toLowerCase() === cell.sheet.toLowerCase() && contains(from.box, cell.box),
  )
  if (match === undefined) return undefined
  const { from, to } = match
  return (
    quotedSheet(to.sheet) +
    '!' +
    columnLetters(to.box.fromColumn + cell.box.fromColumn - from.box.fromColumn) +
    String(to.box.fromRow + cell.box.fromRow - from.box.fromRow)
  )
}
export interface RangeMapping {
  readonly from: string
  readonly to: string
}
export const maximumMappings = 200
export function mappedRegions(rangeMap: readonly RangeMapping[]): readonly Redirect[] | Refusal<'invalid'> {
  const redirects: Redirect[] = []
  for (const mapping of rangeMap) {
    const from = region(mapping.from),
      to = region(mapping.to)
    if (
      from === undefined ||
      to === undefined ||
      from.box.toRow - from.box.fromRow !== to.box.toRow - to.box.fromRow ||
      from.box.toColumn - from.box.fromColumn !== to.box.toColumn - to.box.fromColumn
    )
      return refuse('invalid', 'Map two equal-sized rectangles including sheet names')
    if (redirects.some((r) => r.from.sheet.toLowerCase() === from.sheet.toLowerCase() && crosses(r.from.box, from.box)))
      return refuse('invalid', 'Source rectangles must not overlap')
    redirects.push({ from, to })
  }
  return redirects
}
export function linksInstead(
  context: Pick<Context, 'ids' | 'linked' | 'author'>,
  readers: readonly Reader[],
  artifact: string,
  oldIsFine: boolean,
  rangeMap: readonly RangeMapping[] = [],
): readonly Link[] | Refusal<'mixed' | 'missing_number' | 'unconfirmed' | 'invalid'> {
  const redirects = mappedRegions(rangeMap)
  if (isRefusal(redirects)) return redirects
  const links: Link[] = []
  for (const { sheet, row, column, formula } of readers) {
    const direct = onlyCell(formula)
    if (direct === undefined)
      return refuse(
        'mixed',
        `${spotName(sheet, { row, column })} calculates with the other workbook, and a link holds only a number. Put the number in a cell of its own, such as =[1]Model!C12, and let this formula use that cell. Or turn these formulas into values`,
      )
    const address = redirected(direct, redirects)
    if (address === undefined) return refuse('invalid', 'Include ' + direct + ' in the range map')
    const link = linkFrom(context, {
      id: newLink(context.ids),
      at: Schema.decodeUnknownSync(UserText)(
        areaName(sheet.id, { fromRow: row, toRow: row, fromColumn: column, toColumn: column }, 'cells'),
      ),
      artifact,
      address,
      oldIsFine,
    })
    if (isRefusal(link)) return link
    links.push(link)
  }
  return links
}
export function stillUsed(book: WorkbookReader, { number }: Pick<OutsideBook, 'number'>): boolean {
  const uses = usersOf(book, String(number)),
    stored = (f: StoredFormula | undefined): boolean => f !== undefined && uses(loadFormula(f)),
    mark = `[${number}]`
  return (
    book.names.some((n) => stored(n.means)) ||
    book.sheets.some(
      ({ parts, filledRows }) =>
        parts.formatRules.some((r) => r.formulas.some(stored) || r.stops.some((s) => stored(s.value))) ||
        parts.inputRules.some((r) => stored(r.first) || stored(r.second)) ||
        parts.tables.some((t) => t.columns.some((c) => stored(c.formula) || stored(c.totalFormula))) ||
        [...filledRows.values()].some((line) =>
          [...line.values()].some((c) => c.formula !== undefined && uses(c.formula)),
        ),
    ) ||
    book.keptPaths.some(
      (path) => path.startsWith('xl/charts/') && path.endsWith('.xml') && holdsText(book.keptPart(path), mark),
    )
  )
}
const holdsText = (bytes: Uint8Array | undefined, text: string): boolean => {
  const wanted = Array.from(text, (c) => c.charCodeAt(0)),
    [first] = wanted
  for (
    let at = bytes === undefined || first === undefined ? -1 : bytes.indexOf(first);
    bytes !== undefined && first !== undefined && at >= 0;
    at = bytes.indexOf(first, at + 1)
  )
    if (wanted.every((c, i) => bytes[at + i] === c)) return true
  return false
}
