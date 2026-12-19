import { child, elementsOf, type Element } from '@office/ooxml'
import type { DocReader } from './doc.ts'
import { noLayers, type Formatting } from './formatting.ts'
import type { BlockId } from './ids.ts'
import type { StyleLayers } from './style-sheet.ts'
import { allSeats, columnCount, isCovered, isHiddenRow } from './table-grid.ts'
import { TableParts } from './table-parts.ts'
import { rowsOf } from './flow.ts'
import { isOn, switchOf } from './tree.ts'

export interface Within { readonly layers: StyleLayers; readonly gone: boolean }
export const inTheText: Readonly<Within> = { layers: noLayers, gone: false }

export function withinCells(table: Element, formatting: Formatting, outer: Within): ReadonlyMap<Element, Within> {
  const rows = rowsOf(table), parts = new TableParts(table, { rows: rows.length, columns: columnCount(table) }, formatting)
  return new Map(allSeats(table).flatMap((seats, r) => { const row = rows[r], gone = outer.gone || row === undefined || isHiddenRow(row); return seats.map((seat) => [seat.cell, { layers: parts.inside(parts.over(seat)), gone: gone || isCovered(seat) }] as const) }))
}
export function withinOf(doc: DocReader, id: BlockId | undefined): Within {
  let within: Within = inTheText, cells: ReadonlyMap<Element, Within> = new Map()
  for (const e of id === undefined ? [] : doc.storyOf(id)?.pathTo(id) ?? []) {
    if (e.name === 'w:tbl') cells = withinCells(e, doc.formatting, within)
    within = cells.get(e) ?? within
  }
  return within
}

const edges: ReadonlySet<string> = new Set(['w:headerReference', 'w:footerReference'])
const pagesOf = (e: Element): string => e.attributes['w:type'] ?? 'default'
export function unusedEdges(sections: readonly Element[], evenPages: boolean): ReadonlySet<Element> {
  const now = new Map<string, Element>(), used = new Set<Element>(), all: Element[] = []
  for (const section of sections) {
    for (const e of elementsOf(section)) if (edges.has(e.name)) { now.set(`${e.name} ${pagesOf(e)}`, e); all.push(e) }
    for (const e of now.values()) if (pagesOf(e) === 'default' || (pagesOf(e) === 'first' ? switchOf(section, 'w:titlePg') === true : pagesOf(e) === 'even' && evenPages)) used.add(e)
  }
  return new Set(all.filter((e) => !used.has(e)))
}

export const noteMarks: ReadonlyMap<string, string> = new Map([['w:footnote', 'w:footnoteReference'], ['w:endnote', 'w:endnoteReference']])
const separators: ReadonlySet<string | undefined> = new Set(['separator', 'continuationSeparator', 'continuationNotice'])
export const isSeparator = (note: Element): boolean => separators.has(note.attributes['w:type'])
export const isUnseenMath = (e: Element): boolean => { const show = e.name === 'm:phant' ? child(child(e, 'm:phantPr'), 'm:show') : undefined; return show !== undefined && !isOn(show.attributes['m:val']) }
