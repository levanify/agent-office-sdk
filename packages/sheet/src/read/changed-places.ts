import type { CellReply, Place, Recorded } from '@office/core'
import { RecordedResults } from '../calculator/settle.ts'
import { shownValue } from '../model/cell.ts'
import { placeOfCell, readAreaName } from '../model/place.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { cellAt, cellReply } from './cell-reply.ts'
import { shownAt, spotIn } from './places.ts'

export interface ChangedPlace { readonly place: Place; readonly shownAt: string; readonly now?: CellReply; readonly text?: string; readonly error?: string }
const inFull = 300
export function changedPlaces(book: WorkbookReader, recorded: Recorded, first: ReadonlySet<string>): readonly ChangedPlace[] {
  const written = recorded.touched.flatMap((t) => ('writes' in t && t.what !== 'meaning' ? [t.writes] : [])), results = RecordedResults.safeParse(recorded.results)
  const moved = results.success ? results.data.sheets.flatMap(({ sheet, cells }) => cells.map(([row, column]) => placeOfCell(sheet, row, column))) : [], places = [...new Set([...written, ...moved])], found: ChangedPlace[] = []
  let full = 0
  for (const place of places) {
    const spot = readAreaName(place) === undefined ? undefined : spotIn(book, place), at = shownAt(book, place)
    if (at === undefined) continue
    if (spot === undefined || spot.box.fromRow !== spot.box.toRow || spot.box.fromColumn !== spot.box.toColumn) { found.push({ place, shownAt: at }); continue }
    const here = { sheet: spot.sheet, row: spot.box.fromRow, column: spot.box.fromColumn }, cell = cellAt(here), value = shownValue(cell), error = value !== null && typeof value === 'object' ? value.error : undefined
    if (error === undefined && !first.has(place) && ++full > inFull) found.push({ place, shownAt: at })
    else found.push({ place, shownAt: at, now: cellReply(book, here, cell), ...(error === undefined ? {} : { error }) })
  }
  return found
}
