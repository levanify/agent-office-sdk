import { taking, defineEdit, isRefusal, placeFrom, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { CellAddress } from '../../changing/inputs.ts'
import { locateCell } from '../../changing/where.ts'
import { Area } from '../../model/cell.ts'
import { SheetId } from '../../model/ids.ts'
import { boxIn } from '../../model/boxes.ts'
import { maximumWatches, sameWatch } from '../../model/watched.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'
export const setCellWatch = defineEdit<WorkbookReader, Workbook>()({
  name: 'setCellWatch',
  version: 1,
  role: 'editor',
  says: 'Add or remove a shared watch on one cell. Read watched cells in the workbook outline and inspect their current values with content or object.',
  input: taking({ cell: CellAddress, watched: Schema.Boolean }),
  stored: record({ sheet: SheetId, area: Area, watched: Schema.Boolean }),
  refuses: ['deleted', 'not_allowed', 'nothing_to_change', 'unsupported'],
  resolve: (book, { cell, watched }) => {
    const found = locateCell(book, cell)
    return isRefusal(found) ? found : { sheet: found.sheet.id, area: found.area, watched }
  },
  check: (book, { sheet: id, area, watched }) => {
    const sheet = book.sheet(id)
    if (sheet === undefined || boxIn(sheet, area) === undefined) return refuse('deleted', 'That cell has been removed')
    if (sheet.parts.protection !== null)
      return refuse('not_allowed', 'Unprotect this sheet before changing shared watches')
    const { watches = [], foreignWatches } = sheet.parts.view
    if (foreignWatches === true) return refuse('unsupported', 'This worksheet has native watch settings we cannot edit')
    if (watches.some((item) => sameWatch(item, area)) === watched)
      return refuse('nothing_to_change', watched ? 'This cell is already watched' : 'This cell is not being watched')
    if (watched && watches.filter((item) => boxIn(sheet, item) !== undefined).length >= maximumWatches)
      return refuse('unsupported', 'Keep at most 1,024 watches per worksheet')
    return undefined
  },
  touches: (_book, { sheet }) => [
    { writes: placeFrom(sheet + '/view'), what: 'format' },
    { uses: placeFrom(sheet), what: 'existence' },
  ],
  apply: (book, { sheet, area, watched }) =>
    undoable(book, (to) => {
      const target = to.sheet(sheet),
        { watches = [], ...view } = target.parts.view
      const next = watched ? [...watches, area] : watches.filter((item) => !sameWatch(item, area))
      to.part(sheet, 'view', next.length === 0 ? view : { ...view, watches: next })
    }),
  example: { cell: 'Revenue!B3', watched: true },
})
