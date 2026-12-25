import { mapElements, textOf, withAttributes, withChildren, type Element } from '@office/ooxml'
import { quotedSheet, readSpot, writeBox } from '../model/address.ts'
import { columnKey, mostColumns, mostRows, rowKey } from '../model/ids.ts'
import type { SheetReader, WorkbookReader } from '../model/workbook.ts'
import { areaOf, boxIn } from './places.ts'

const aName = /^(\[0\]!)?[\p{L}_\\][\p{L}\p{N}_.\\]*$/u
const cellLinks: ReadonlySet<string> = new Set([
  'linkedCell',
  'listFillRange',
  'fmlaLink',
  'fmlaRange',
  'fmlaTxbx',
  'fmlaGroup',
])
const linkElements: ReadonlySet<string> = new Set([
  'x:FmlaLink',
  'x:FmlaRange',
  'x:FmlaTxbx',
  'x:FmlaGroup',
  'x:FmlaPict',
])
export const followsCells = (text: string): boolean => {
  const said = text.trim().replace(/^=/, '')
  return said === '' || said.startsWith('EMBED(') || readSpot(said)?.whole === 'cells' || aName.test(said)
}
export function everyLinkFollows(e: Element): boolean {
  let follows = true
  mapElements(e, (x) => {
    if (linkElements.has(x.name) && !followsCells(textOf(x))) follows = false
    for (const [name, value] of Object.entries(x.attributes))
      if (cellLinks.has(name) && !followsCells(value)) follows = false
    return x
  })
  return follows
}

export class LinkedCells {
  readonly #now: WorkbookReader
  readonly #file: WorkbookReader
  constructor(now: WorkbookReader, file: WorkbookReader) {
    this.#now = now
    this.#file = file
  }
  link(text: string, own: SheetReader): string {
    const said = text.trim().replace(/^=/, ''),
      spot = aName.test(said) && readSpot(said) === undefined ? undefined : readSpot(said)
    if (spot?.box === undefined || spot.whole !== 'cells') return text
    const was = spot.sheet === undefined ? own : this.#file.sheetNamed(spot.sheet)
    if (was === undefined) return text
    const sheet = this.#now.sheet(was.id),
      box = sheet === undefined ? undefined : boxIn(sheet, areaOf(spot.box))
    if (sheet === undefined || box === undefined) return '#REF!'
    const place = writeBox(box).replaceAll(/([A-Z]+)(\d+)/g, '$$$1$$$2')
    return spot.sheet === undefined ? place : `${quotedSheet(sheet.name)}!${place}`
  }
  links(e: Element, own: SheetReader): Element {
    return mapElements(e, (x) => {
      if (linkElements.has(x.name)) return withChildren(x, [this.link(textOf(x), own)])
      const held = Object.entries(x.attributes).filter(([name]) => cellLinks.has(name))
      return held.length === 0
        ? x
        : withAttributes(x, Object.fromEntries(held.map(([name, value]) => [name, this.link(value, own)])))
    })
  }
}

export interface Corner {
  readonly row: number
  readonly column: number
}
const next = (at: number, most: number, positionOf: (n: number) => number | undefined): number | undefined => {
  for (let n = at + 1; n <= most; n++) {
    const position = positionOf(n)
    if (position !== undefined) return position - 1
  }
  return undefined
}
export const cornerNow = (sheet: SheetReader, { row, column }: Corner): Corner => ({
  row: next(row, mostRows, (n) => sheet.rows.positionOf(rowKey(n))) ?? row,
  column: next(column, mostColumns, (n) => sheet.columns.positionOf(columnKey(n))) ?? column,
})
export function cornersNow(
  sheet: SheetReader,
  from: Corner,
  to: Corner,
  { moves, sizes }: { readonly moves: boolean; readonly sizes: boolean },
): readonly [Corner, Corner] {
  if (!moves) return [from, to]
  const first = cornerNow(sheet, from),
    last = cornerNow(sheet, to)
  return [first, sizes ? last : { row: first.row + to.row - from.row, column: first.column + to.column - from.column }]
}
