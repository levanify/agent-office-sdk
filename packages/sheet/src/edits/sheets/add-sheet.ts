import { defineEdit, isRefusal, record, UserText } from '@office/core'
import { z } from 'zod'
import { As, SheetName } from '../../changing/inputs.ts'
import { words } from '../../changing/lasting.ts'
import { saysNo } from '../../changing/refusing.ts'
import { afterPosition, newSheetId, Position } from '../../changing/sheet-inputs.ts'
import { sheetReasons, whyNotName, whyStructure } from '../../changing/sheet-names.ts'
import { sheetComes } from '../../changing/sheet-spans.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfName } from '../../model/place.ts'
import { emptyParts } from '../../model/sheet-parts.ts'
import { Sheet, type WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const addSheet = defineEdit<WorkbookReader, Workbook>()({
  name: 'addSheet', version: 1, role: 'editor', says: 'Add an empty sheet',
  input: z.strictObject({ name: SheetName, position: Position, as: As.optional() }),
  stored: record({ id: SheetId, name: UserText, after: SheetId.nullable(), as: UserText.optional() }),
  refuses: sheetReasons,
  resolve: (book, { name, position, as }, { ids }) => { const after = afterPosition(book, position); return isRefusal(after) ? after : { id: newSheetId(ids), name: words(name), after, ...(as === undefined ? {} : { as: words(as) }) } },
  check: (book, { name }) => saysNo(whyStructure(book.structure, 'add') ?? whyNotName(book, name)),
  touches: (book, { name, after }) => [{ writes: placeOfName(name), what: 'content' }, ...sheetComes(book, after)],
  apply: (book, { id, name, after, as }) => undoable(book, (to) => { to.addSheet(new Sheet(id, name, emptyParts()), after); if (as !== undefined) book.name({ as, kind: 'sheet', sheet: id, id }) }),
  example: { name: 'Forecast', position: 2, as: 'forecast' },
})
