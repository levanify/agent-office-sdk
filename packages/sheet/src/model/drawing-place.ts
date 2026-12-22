import { isHiddenObject } from '@office/draw'
import { everyElement, readXml } from '@office/ooxml'
import type { Drawing } from './sheet-parts.ts'
import { quotedSheet, readSpot } from './address.ts'
import type { SheetReader } from './workbook.ts'

export interface DrawingPlace {
  readonly sheet: SheetReader
  readonly drawing: Drawing
}
interface HasSheets {
  readonly sheets: readonly SheetReader[]
}
const isOf = (drawing: Drawing, name: string): boolean =>
  drawing.id === name || drawing.name.trim().toLowerCase() === name.trim().toLowerCase()
export const everyDrawing = ({ sheets }: HasSheets): readonly DrawingPlace[] =>
  sheets.flatMap((sheet) => sheet.parts.drawings.map((drawing) => ({ sheet, drawing })))
export const drawingWithId = (book: HasSheets, id: string): DrawingPlace | undefined =>
  everyDrawing(book).find(({ drawing }) => drawing.id === id)
export function drawingsCalled(book: HasSheets, address: string): readonly DrawingPlace[] {
  const all = everyDrawing(book),
    here = all.filter(({ drawing }) => isOf(drawing, address)),
    said = /^(?:'((?:[^']|'')+)'|([^'!]+))!(.+)$/s.exec(address)
  if (here.length > 0 || said === null) return here
  const on = (said[1] ?? said[2] ?? '').replaceAll("''", "'").toLowerCase()
  return all.filter(({ sheet, drawing }) => sheet.name.toLowerCase() === on && isOf(drawing, said[3] ?? ''))
}
export function addressOfDrawing(book: HasSheets, id: string): string | undefined {
  const found = drawingWithId(book, id)
  if (found === undefined) return undefined
  const { sheet, drawing } = found,
    { name } = drawing
  return `${quotedSheet(sheet.name)}!${name === '' || readSpot(name) !== undefined || sheet.parts.drawings.filter((d) => isOf(d, name)).length > 1 ? drawing.id : name}`
}

export const isHiddenDrawing = (d: Drawing): boolean =>
  d.kept !== undefined && [...everyElement(readXml(d.kept))].some(isHiddenObject)
