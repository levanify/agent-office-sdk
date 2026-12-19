import { placeFrom, type CellReply } from '@office/core'
import { storeFormula } from '../calculator/formula-text.ts'
import { placeOfCell } from '../model/place.ts'
import { isHidden } from '../calculator/chart-cells.ts'
import type { CellStyle } from '../model/style.ts'
import { quotedSheet } from '../model/address.ts'
import { shownValue, type Cell } from '../model/cell.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { withoutNoise } from '../model/digits.ts'
import { cellReply, shownText } from './cell-reply.ts'
import { cellName, shownAt } from './places.ts'

export interface Difference { readonly category?: string; readonly detail?: string; readonly location?: string; readonly place: string; readonly before?: CellReply; readonly after?: CellReply; readonly textBefore?: string; readonly textAfter?: string }
const isEmpty = (cell: Cell | undefined): boolean => cell === undefined || cell.formula === undefined && cell.typed === null && cell.spilledFrom === undefined
function sameContent(a: Cell | undefined, b: Cell | undefined): boolean {
  if (a === b || isEmpty(a) && isEmpty(b)) return true
  if (a === undefined || b === undefined || isEmpty(a) !== isEmpty(b) || (a.formula === undefined) !== (b.formula === undefined)) return false
  const same = JSON.stringify(withoutNoise(shownValue(a))) === JSON.stringify(withoutNoise(shownValue(b))) && doubt(a) === doubt(b)
  return same && (a.formula === undefined || b.formula === undefined || a.formula === b.formula || storeFormula(a.formula).text === storeFormula(b.formula).text)
}
const doubt = (cell: Cell): string => (cell.result?.state === 'calculated' || cell.result?.state === 'saved' ? 'worked out' : cell.result?.state ?? 'typed')
const looks = ({ numberFormat, font, fill, borders, alignment, hidden, locked, quoted }: CellStyle): string => JSON.stringify([numberFormat, font, fill, borders, alignment, hidden, locked, quoted])
const styleChanges = (a: CellStyle, b: CellStyle): readonly string[] => {
  const parts = ['font', 'fill', 'borders', 'alignment', 'hidden', 'locked', 'quoted'] as const
  return parts.filter((name) => JSON.stringify(a[name]) !== JSON.stringify(b[name]))
}
function sources(before: WorkbookReader, after: WorkbookReader): readonly Difference[] {
  const notesOf = (book: WorkbookReader) => new Map([...book.margin.sources, ...book.margin.links].map((item) => [item.id, item]))
  const was = notesOf(before), now = notesOf(after), changes: Difference[] = []
  for (const id of new Set([...was.keys(), ...now.keys()])) {
    const a = was.get(id), b = now.get(id), at = b?.at ?? a?.at
    if (at === undefined || JSON.stringify(a) === JSON.stringify(b)) continue
    const place = shownAt(after, placeFrom(at)) ?? shownAt(before, placeFrom(at))
    if (place !== undefined) changes.push({ place, category: 'source', location: id, textBefore: a === undefined ? 'No source' : 'Previous source', textAfter: b === undefined ? 'Source removed' : a === undefined ? 'Source added' : 'Source changed' })
  }
  return changes
}
export function differencesOf(before: WorkbookReader, after: WorkbookReader): readonly Difference[] {
  const found: Difference[] = before.title === after.title ? [] : [{ place: 'the title', textBefore: before.title, textAfter: after.title }]
  for (const sheet of after.sheets) if (before.sheet(sheet.id) === undefined) found.push({ place: quotedSheet(sheet.name), textAfter: `A new sheet: ${sheet.name}` })
  for (const old of before.sheets) {
    const now = after.sheet(old.id)
    if (now === undefined) { found.push({ place: quotedSheet(old.name), textBefore: `The sheet ${old.name}` }); continue }
    if (now.name !== old.name) found.push({ place: quotedSheet(now.name), textBefore: old.name, textAfter: now.name })
    if (old.visibility !== now.visibility) found.push({ place: quotedSheet(now.name), category: 'visibility', textBefore: old.visibility, textAfter: now.visibility })
    const a = new Map(old.parts.drawings.map((d) => [d.id, d])), b = new Map(now.parts.drawings.map((d) => [d.id, d]))
    for (const id of new Set([...a.keys(), ...b.keys()])) {
      const was = a.get(id), is = b.get(id)
      if (JSON.stringify(was) === JSON.stringify(is)) continue
      const category = was?.chart !== is?.chart ? 'chart' : 'drawing'
      found.push({ place: `${quotedSheet(now.name)}!${is?.name ?? was?.name ?? id}`, category, location: id, textBefore: was?.name ?? 'Absent', textAfter: is === undefined ? 'Removed' : was === undefined ? is.name : category === 'chart' ? 'Chart changed' : 'Drawing changed' })
    }
    for (const one of inSheet(before, old, after, now)) found.push(one)
  }
  return [...found, ...sources(before, after)]
}
function inSheet(before: WorkbookReader, old: SheetReader, after: WorkbookReader, now: SheetReader): readonly Difference[] {
  const found: { readonly row: number; readonly column: number; readonly difference: Difference }[] = []
  const pairs = new Map<string, string | undefined>()
  const look = (row: Parameters<SheetReader['cell']>[0], column: Parameters<SheetReader['cell']>[1], a: Cell | undefined, b: Cell | undefined): void => {
    const same = sameContent(a, b), left = a?.style ?? 0, right = b?.style ?? 0, pair = `${left}/${right}`
    if (!pairs.has(pair)) {
      const first = before.style(left), second = after.style(right)
      pairs.set(pair, looks(first) === looks(second) ? undefined : first.numberFormat === second.numberFormat ? 'style' : 'format')
    }
    const style = pairs.get(pair), visibility = isHidden(old, row, column) !== isHidden(now, row, column), rich = a?.rich !== b?.rich && JSON.stringify(a?.rich) !== JSON.stringify(b?.rich)
    if (same && style === undefined && !visibility && !rich) return
    const r = now.rows.positionOf(row), c = now.columns.positionOf(column), oldRow = old.rows.positionOf(row), oldColumn = old.columns.positionOf(column), was = isEmpty(a) || oldRow === undefined || oldColumn === undefined ? undefined : cellReply(before, { sheet: old, row: oldRow, column: oldColumn }, a)
    const place = r !== undefined && c !== undefined ? cellName(now, r, c) : `${cellName(old, oldRow ?? 1, oldColumn ?? 1)} before`, is = isEmpty(b) || r === undefined || c === undefined ? undefined : cellReply(after, { sheet: now, row: r, column: c }, b)
    const category = !same ? a?.formula !== undefined || b?.formula !== undefined ? 'formula' : 'value' : visibility ? 'visibility' : style ?? 'style'
    const first = before.style(left), second = after.style(right)
    const detail = [visibility ? isHidden(now, row, column) ? 'Hidden' : 'Revealed' : '', rich ? 'Text formatting' : '', style === 'format' ? `${first.numberFormat} → ${second.numberFormat}` : '', ...(style === undefined ? [] : styleChanges(first, second))].filter(Boolean).join(', ')
    const display = (book: WorkbookReader, cell: Cell | undefined, reply: CellReply): CellReply => style === 'format' ? { ...reply, shown: shownText(book, cell) } : reply
    found.push({ row: r ?? oldRow ?? 0, column: c ?? oldColumn ?? 0, difference: { place, category, location: placeOfCell(now.id, row, column), ...(detail === '' ? {} : { detail }), ...(was === undefined ? {} : { before: display(before, a, was) }), ...(is === undefined ? {} : { after: display(after, b, is) }) } })
  }
  for (const [row, line] of old.filledRows) for (const [column, cell] of line) look(row, column, cell, now.cell(row, column))
  for (const [row, line] of now.filledRows) for (const [column, cell] of line) if (old.cell(row, column) === undefined) look(row, column, undefined, cell)
  return found.sort((a, b) => (a.row === b.row ? a.column - b.column : a.row - b.row)).map((f) => f.difference)
}
