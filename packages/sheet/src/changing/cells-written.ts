import { listOf, record, type Place, type StoredEdit } from '@office/core'
import { z } from 'zod'
import { SheetId } from '../model/ids.ts'
import { placeOfCell } from '../model/place.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { Pasted } from './paste.ts'
import { Writes } from './writes.ts'

const Written = z.looseObject({ sheet: SheetId, writes: Writes }), Placed = z.looseObject({ pasted: Pasted }), Replaced = z.looseObject({ sheets: listOf(record({ sheet: SheetId, writes: Writes })) })
const placesOf = ({ sheet, writes }: z.infer<typeof Written>): readonly Place[] => writes.map(({ row, column }) => placeOfCell(sheet, row, column))
export function cellsWritten(_book: WorkbookReader, { edit, recorded }: StoredEdit): readonly Place[] {
  switch (edit) {
    case 'setCells': case 'insertRows': case 'insertColumns': return placesOf(Written.parse(recorded))
    case 'fillCells': case 'copyCells': case 'setReferences': return placesOf(Placed.parse(recorded).pasted)
    case 'replaceText': return Replaced.parse(recorded).sheets.flatMap(placesOf)
    default: return []
  }
}
