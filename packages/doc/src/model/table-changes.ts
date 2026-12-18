import { isRefusal, refuse } from '@office/core'
import { child, element, elementsOf, withAttributes, withChildren, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { cellsOf, gridOf, paragraphsIn } from './flow.ts'
import type { BlockId } from './ids.ts'
import { found, type FoundBlock, type Invalid } from './targets.ts'
import { allSeats, columnCount, columnNumber, seatsOf, type Seat } from './table-grid.ts'
import { drop, idOf, points, put, setting, setOrDrop, twips, wholeOf, withId, withProperties } from './tree.ts'
import { bareParagraph, isEmptyParagraph } from './block-steps.ts'

export interface Area { readonly top: number; readonly bottom: number; readonly left: number; readonly right: number }
export function tableAt(doc: DocReader, address: string): FoundBlock | Invalid {
  const at = found(doc, address)
  if (isRefusal(at)) return at
  if (at.element.name === 'w:tbl') return at
  const table = doc.storyOf(at.id)?.pathTo(at.id).findLast((e) => e.name === 'w:tbl'), id = table === undefined ? undefined : idOf(table)
  return table === undefined || id === undefined ? refuse('invalid', `${address} is not a table`) : { id, element: table, spot: { block: id } }
}
export function areaNamed(table: Element, name: string): Area | Invalid {
  const rows = allSeats(table).length, columns = columnCount(table), said = /^\s*([A-Z]+)(\d+)(?:\s*:\s*([A-Z]+)(\d+))?\s*$/i.exec(name)
  if (name.trim().toLowerCase() === 'all') return { top: 0, bottom: rows - 1, left: 0, right: columns - 1 }
  if (said === null) return refuse('invalid', `"${name}" is not a cell. Say B2, A1:C3 or all`)
  const a = [Number(said[2]) - 1, columnNumber(said[1] ?? 'A')] as const, b = said[3] === undefined ? a : [Number(said[4]) - 1, columnNumber(said[3])] as const
  const area = { top: Math.min(a[0], b[0]), bottom: Math.max(a[0], b[0]), left: Math.min(a[1], b[1]), right: Math.max(a[1], b[1]) }
  return area.top < 0 || area.bottom >= rows || area.right >= columns ? refuse('invalid', `${name} is not in that table. It has ${rows} rows and ${columns} columns`) : area
}
export const inArea = (s: Seat, area: Area): boolean => s.row >= area.top && s.row <= area.bottom && s.column + s.wide > area.left && s.column <= area.right

const holders: ReadonlySet<string> = new Set(['w:sdt', 'w:sdtContent', 'w:customXml'])
function mapInner(parent: Element, name: string, change: (e: Element) => readonly Element[]): Element {
  const children = parent.children.flatMap((c): readonly (Element | string)[] => {
    if (typeof c === 'string') return [c]
    if (c.name === name) return change(c)
    if (!holders.has(c.name)) return [c]
    const next = mapInner(c, name, change)
    return next !== c && elementsOf(next).every((x) => !holders.has(x.name) && x.name !== name) ? [] : [next]
  })
  return children.length === parent.children.length && children.every((c, i) => c === parent.children[i]) ? parent : withChildren(parent, children)
}
export function mapRows(table: Element, change: (row: Element, at: number) => readonly Element[]): Element { let at = -1; return mapInner(table, 'w:tr', (row) => { at++; return change(row, at) }) }
export function mapCells(row: Element, change: (cell: Element, at: number) => readonly Element[]): Element { let at = -1; return mapInner(row, 'w:tc', (cell) => { at++; return change(cell, at) }) }

export const widthsOf = (table: Element): readonly number[] => { const grid = gridOf(table).map((g) => points(g, 'w:w') ?? 0); return Array.from({ length: columnCount(table) }, (_, i) => grid[i] ?? 0) }
const settings = (cell: Element, change: (e: Element) => Element): Element => withProperties(cell, 'w:tcPr', change)
export const withSpan = (cell: Element, wide: number): Element => settings(cell, (p) => setOrDrop(p, 'w:gridSpan', wide > 1 ? wide : null))
export const withMerge = (cell: Element, merge: Seat['merge']): Element => settings(cell, (p) => (merge === 'none' ? drop(p, 'w:vMerge') : put(p, merge === 'start' ? setting('w:vMerge', 'restart') : element('w:vMerge'))))

export function withWidths(table: Element, widths: readonly number[], next: () => BlockId): Element {
  const sum = widths.reduce((a, b) => a + b, 0), old = gridOf(table), known = sum > 0
  const grid = element('w:tblGrid', {}, widths.map((w, i) => { const was = old[i]; return was === undefined ? withId(element('w:gridCol', { 'w:w': twips(w) }), next()) : withAttributes(was, { 'w:w': known ? twips(w) : was.attributes['w:w'] }) }))
  const there = child(table, 'w:tblGrid'), gridded = there === undefined ? put(table, grid) : withChildren(table, table.children.map((c) => (c === there ? grid : c)))
  if (!known) return gridded
  const own = child(child(gridded, 'w:tblPr'), 'w:tblW'), sized = own?.attributes['w:type'] === 'dxa' ? withProperties(gridded, 'w:tblPr', (p) => put(p, element('w:tblW', { 'w:w': twips(sum), 'w:type': 'dxa' }))) : gridded
  return mapRows(sized, (row) => {
    const seats = seatsOf(row, 0)
    return [mapCells(row, (cell, at) => { const s = seats[at]; return s === undefined ? [cell] : [settings(cell, (p) => put(p, element('w:tcW', { 'w:w': twips(widths.slice(s.column, s.column + s.wide).reduce((a, b) => a + b, 0)), 'w:type': 'dxa' })))] })]
  })
}
export function emptyLike(cell: Element, next: () => BlockId): Element {
  const own = child(cell, 'w:tcPr'), first = [...paragraphsIn(elementsOf(cell))][0], kept = own === undefined ? undefined : drop(own, 'w:vMerge', 'w:gridSpan', 'w:hMerge', 'w:cellIns', 'w:cellDel', 'w:cellMerge', 'w:tcPrChange')
  return withId(element('w:tc', {}, [kept, bareParagraph(next(), first === undefined ? undefined : withMark(first))]), next())
}
function withMark(p: Element): Element {
  const look = child(elementsOf(p).find((c) => c.name === 'w:r'), 'w:rPr')
  return look === undefined ? p : withProperties(p, 'w:pPr', (s) => put(s, drop(look, 'w:rPrChange', 'w:ins', 'w:del')))
}
export function newRows(table: Element, before: number, count: number, next: () => BlockId): readonly Element[] {
  const rows = allSeats(table), like = rows[Math.max(0, before - 1)] ?? [], below = rows[before] ?? [], row = elementsLike(table, Math.max(0, before - 1))
  if (row === undefined) return []
  return Array.from({ length: count }, () => {
    const crossing = (s: Seat): boolean => below.some((b) => b.merge === 'goes-on' && b.column === s.column && b.wide === s.wide), own = child(row, 'w:trPr'), kept = own === undefined ? undefined : drop(own, 'w:tblHeader', 'w:ins', 'w:del', 'w:trPrChange')
    const cells = like.map((s) => { const bare = withSpan(emptyLike(s.cell, next), s.wide); return crossing(s) ? withMerge(bare, 'goes-on') : bare })
    return withId(element('w:tr', {}, [child(row, 'w:tblPrEx'), kept, ...cells]), next())
  })
}
const elementsLike = (table: Element, at: number): Element | undefined => { let found: Element | undefined; mapRows(table, (row, i) => { if (i === at) found = row; return [row] }); return found }
export const filledCell = (cell: Element): boolean => elementsOf(cell).some((c) => c.name !== 'w:tcPr' && !(c.name === 'w:p' && isEmptyParagraph(c)))
const contentOf = (cell: Element): readonly Element[] => elementsOf(cell).filter((c) => c.name !== 'w:tcPr')
export const withContent = (cell: Element, content: readonly Element[]): Element => withChildren(cell, [...elementsOf(cell).filter((c) => c.name === 'w:tcPr'), ...content])

export function withoutRows(table: Element, gone: ReadonlySet<number>): Element {
  const seats = allSeats(table), heirs = new Map<string, Element>()
  for (const [r, row] of seats.entries()) for (const s of row) {
    if (gone.has(r) || s.merge !== 'goes-on' || !gone.has(r - 1)) continue
    let up = r - 1
    const at = (n: number): Seat | undefined => seats[n]?.find((x) => x.column === s.column && x.wide === s.wide)
    while (up >= 0 && gone.has(up) && at(up)?.merge === 'goes-on') up--
    const start = at(up)
    if (start?.merge === 'start' && gone.has(up)) heirs.set(idOf(s.cell) ?? '', withMerge(withContent(s.cell, contentOf(start.cell)), 'start'))
  }
  const left = mapRows(table, (row, at) => (gone.has(at) ? [] : [mapCells(row, (cell) => [heirs.get(idOf(cell) ?? '') ?? cell])]))
  return withoutLoneMerges(left)
}
export function withoutLoneMerges(table: Element): Element {
  const seats = allSeats(table), lone = new Set(seats.flat().filter((s) => s.merge === 'start' && !(seats[s.row + 1] ?? []).some((b) => b.merge === 'goes-on' && b.column === s.column && b.wide === s.wide)).map((s) => s.cell))
  return lone.size === 0 ? table : mapRows(table, (row) => [mapCells(row, (cell) => [lone.has(cell) ? withMerge(cell, 'none') : cell])])
}
const gap = (row: Element, name: 'w:gridBefore' | 'w:gridAfter'): number => wholeOf(child(child(row, 'w:trPr'), name)?.attributes['w:val']) ?? 0
const withGap = (row: Element, name: 'w:gridBefore' | 'w:gridAfter', count: number): Element => withProperties(row, 'w:trPr', (p) => drop(setOrDrop(p, name, count > 0 ? count : null), name === 'w:gridBefore' ? 'w:wBefore' : 'w:wAfter'))
export function withColumns(table: Element, before: number, count: number, widths: readonly number[], next: () => BlockId): Element {
  const total = columnCount(table), grown = mapRows(table, (row, at) => {
    const seats = seatsOf(row, at), start = gap(row, 'w:gridBefore'), end = (seats.at(-1)?.column ?? -1) + (seats.at(-1)?.wide ?? 0)
    if (before < start || seats.length === 0) return [withGap(row, 'w:gridBefore', start + count)]
    if (before > end || (before === end && before < total)) return [withGap(row, 'w:gridAfter', gap(row, 'w:gridAfter') + count)]
    const crossed = seats.findIndex((s) => s.column < before && before < s.column + s.wide), left = seats.findLastIndex((s) => s.column + s.wide <= before), made = (like: Element): readonly Element[] => Array.from({ length: count }, () => emptyLike(like, next))
    return [mapCells(row, (cell, i) => {
      if (i === crossed) return [withSpan(cell, (seats[i]?.wide ?? 1) + count)]
      if (crossed >= 0) return [cell]
      return left < 0 && i === 0 ? [...made(cell), cell] : i === left ? [cell, ...made(cell)] : [cell]
    })]
  })
  const grid = gridOf(table), all = [...grid.slice(0, before), ...Array.from({ length: count }, () => withId(element('w:gridCol', { 'w:w': 0 }), next())), ...grid.slice(before)], there = child(grown, 'w:tblGrid')
  return withWidths(there === undefined ? grown : withChildren(grown, grown.children.map((c) => (c === there ? withChildren(there, all) : c))), widths, next)
}
export function withoutColumns(table: Element, gone: ReadonlySet<number>, next: () => BlockId): Element {
  const widths = widthsOf(table).filter((_, i) => !gone.has(i)), count = (from: number, wide: number): number => Array.from({ length: wide }, (_, i) => from + i).filter((c) => gone.has(c)).length
  const cut = mapRows(table, (row, at) => {
    const seats = seatsOf(row, at), start = gap(row, 'w:gridBefore'), after = gap(row, 'w:gridAfter'), end = (seats.at(-1)?.column ?? -1) + (seats.at(-1)?.wide ?? 0)
    let kept = mapCells(row, (cell, i) => { const s = seats[i], left = s === undefined ? 1 : s.wide - count(s.column, s.wide); return left === 0 ? [] : s !== undefined && left !== s.wide ? [withSpan(cell, left)] : [cell] })
    if (start > 0) kept = withGap(kept, 'w:gridBefore', start - count(0, start))
    if (after > 0) kept = withGap(kept, 'w:gridAfter', after - count(end, after))
    return cellsOf(kept).length === 0 ? [] : [kept]
  })
  const there = child(cut, 'w:tblGrid'), gridded = there === undefined ? cut : withChildren(cut, cut.children.map((c) => (c === there ? withChildren(there, gridOf(table).filter((_, i) => !gone.has(i))) : c)))
  return withoutLoneMerges(withWidths(gridded, widths, next))
}
export function mergedCells(table: Element, area: Area, next: () => BlockId): Element | Invalid {
  const seats = allSeats(table), inside = seats.flat().filter((s) => inArea(s, area)), wide = area.right - area.left + 1
  if (inside.length < 2) return refuse('invalid', 'Name more than one cell to merge')
  const cuts = inside.some((s) => s.column < area.left || s.column + s.wide - 1 > area.right) || inside.some((s) => s.row === area.top && s.merge === 'goes-on') || (seats[area.bottom + 1] ?? []).some((s) => inArea({ ...s, row: area.bottom }, area) && s.merge === 'goes-on')
  const whole = Array.from({ length: area.bottom - area.top + 1 }, (_, i) => inside.filter((s) => s.row === area.top + i).reduce((sum, s) => sum + s.wide, 0)).every((n) => n === wide)
  if (cuts || !whole) return refuse('invalid', 'Those cells are not a rectangle. A merged cell reaches over their edge')
  const [first] = inside, content = inside.filter((s) => s.merge !== 'goes-on' && filledCell(s.cell)).flatMap((s) => contentOf(s.cell))
  const ended = content.at(-1)?.name === 'w:tbl' ? [...content, bareParagraph(next())] : content, tall = area.bottom > area.top
  return mapRows(table, (row, at) => {
    if (at < area.top || at > area.bottom) return [row]
    const mine = seatsOf(row, at), lead = mine.findIndex((s) => inArea(s, area))
    return [mapCells(row, (cell, i) => {
      const s = mine[i]
      if (s === undefined || !inArea(s, area)) return [cell]
      if (i !== lead) return []
      if (s.cell === first?.cell) return [withMerge(withSpan(ended.length === 0 ? cell : withContent(cell, ended), wide), tall ? 'start' : 'none')]
      return [withMerge(withSpan(withContent(cell, [bareParagraph(next())]), wide), 'goes-on')]
    })]
  })
}
export function splitCells(table: Element, area: Area, next: () => BlockId): Element | Invalid {
  const seats = allSeats(table), starts = seats.flat().filter((s) => inArea(s, area) && (s.wide > 1 || s.merge !== 'none')), gone = new Set<Element>()
  if (starts.length === 0) return refuse('invalid', 'None of those cells is merged')
  for (const s of starts) {
    let top = s.row
    const at = (r: number): Seat | undefined => seats[r]?.find((x) => x.column === s.column && x.wide === s.wide)
    while (at(top)?.merge === 'goes-on' && top > 0) top--
    for (let r = top; r === top || at(r)?.merge === 'goes-on'; r++) { const cell = at(r)?.cell; if (cell !== undefined) gone.add(cell) }
  }
  const split = mapRows(table, (row, at) => { const mine = seatsOf(row, at); return [mapCells(row, (cell, i) => (gone.has(cell) ? [withMerge(withSpan(cell, 1), 'none'), ...Array.from({ length: (mine[i]?.wide ?? 1) - 1 }, () => emptyLike(cell, next))] : [cell]))] })
  return withWidths(split, widthsOf(table), next)
}
