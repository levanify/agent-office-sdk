import { giving, listOf, record, type Place, type StoredEdit, ownData } from '@office/core'
import { SheetId } from '../model/ids.ts'
import { placeOfCell } from '../model/place.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { Pasted } from './paste.ts'
import { Writes } from './writes.ts'

const Written = giving({ sheet: SheetId, writes: Writes }),
  Placed = giving({ pasted: Pasted }),
  Replaced = giving({ sheets: listOf(record({ sheet: SheetId, writes: Writes })) })
const readReplaced = ownData(Replaced)
const readPlaced = ownData(Placed)
const readWritten = ownData(Written)
const placesOf = ({ sheet, writes }: typeof Written.Type): readonly Place[] =>
  writes.map(({ row, column }) => placeOfCell(sheet, row, column))
export function cellsWritten(_book: WorkbookReader, { edit, recorded }: StoredEdit): readonly Place[] {
  switch (edit) {
    case 'setCells':
    case 'insertRows':
    case 'insertColumns':
      return placesOf(readWritten(recorded))
    case 'fillCells':
    case 'copyCells':
    case 'setReferences':
      return placesOf(readPlaced(recorded).pasted)
    case 'replaceText':
      return readReplaced(recorded).sheets.flatMap(placesOf)
    default:
      return []
  }
}
