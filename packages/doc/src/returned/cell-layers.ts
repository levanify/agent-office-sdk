import { child, type Element } from '@office/ooxml'
import type { DocReader } from '../model/doc.ts'
import { noLayers } from '../model/formatting.ts'
import { layeredParagraph } from '../model/paragraph-format.ts'
import type { StyleLayers, TablePart } from '../model/style-sheet.ts'
import type { Seat } from '../model/table-grid.ts'
import { isOn, valueOf, wholeOf } from '../model/tree.ts'

export interface GridSize { readonly rows: number; readonly columns: number }
export function cellLayers(doc: DocReader, table: Element, { row, column, wide }: Seat, size: GridSize): StyleLayers {
  const settings = child(table, 'w:tblPr'), look = child(settings, 'w:tblLook'), bits = wholeOf(look?.attributes['w:val'], 16) ?? 0x4a0, layers = doc.formatting.sheet.table(valueOf(settings, 'w:tblStyle'))
  const on = (name: string, bit: number): boolean => { const own = look?.attributes[`w:${name}`]; return own === undefined ? (bits & bit) !== 0 : isOn(own) }
  const top = on('firstRow', 0x20) && row === 0, bottom = on('lastRow', 0x40) && row === size.rows - 1, left = on('firstColumn', 0x80) && column === 0, right = on('lastColumn', 0x100) && column + wide >= size.columns
  const band = (name: string): number => Math.max(1, layers.reduce((n, l) => wholeOf(valueOf(l.table, name)) ?? n, 1)), odd = (at: number, deep: number): boolean => Math.floor(at / deep) % 2 === 0
  const across = !on('noHBand', 0x200) && !top && !bottom && odd(row - (on('firstRow', 0x20) ? 1 : 0), band('w:tblStyleRowBandSize')), down = !on('noVBand', 0x400) && !left && !right && odd(column - (on('firstColumn', 0x80) ? 1 : 0), band('w:tblStyleColBandSize'))
  const covers: Readonly<Record<TablePart, boolean>> = {
    wholeTable: true, firstRow: top, lastRow: bottom, firstCol: left, lastCol: right, nwCell: top && left, neCell: top && right, swCell: bottom && left, seCell: bottom && right,
    band1Horz: across, band2Horz: !across && !on('noHBand', 0x200) && !top && !bottom, band1Vert: down, band2Vert: !down && !on('noVBand', 0x400) && !left && !right,
  }
  const these = layers.filter((l) => covers[l.part])
  return these.length === 0 ? noLayers : these.reduce<StyleLayers>((under, l) => ({ paragraph: layeredParagraph(under.paragraph, l.paragraph), run: { ...under.run, ...l.run } }), noLayers)
}
