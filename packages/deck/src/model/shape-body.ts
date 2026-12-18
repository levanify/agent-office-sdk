import { child, type Element } from '@office/ooxml'
import type { CellPlace } from './address.ts'
import { cellPlace } from './cells.ts'
import type { ShapeView } from './shapes.ts'
import { tableIn } from './table-ids.ts'
import { emptyBody } from './text-body.ts'

export function bodyIn(shape: ShapeView, cell: CellPlace | undefined): Element | undefined {
  if (cell !== undefined) { const table = tableIn(shape.shown), place = table === undefined ? undefined : cellPlace(table, cell); return place === undefined ? undefined : child(place.element, 'a:txBody') ?? emptyBody('a:txBody') }
  return shape.element.name === 'p:sp' ? child(shape.element, 'p:txBody') ?? emptyBody('p:txBody') : undefined
}
