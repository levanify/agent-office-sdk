import { defineEdit, isRefusal, placeFrom, record, UserText } from '@office/core'
import { z } from 'zod'
import { copySheet as copyWhole } from '../../changing/copy-sheet.ts'
import { As, SheetName } from '../../changing/inputs.ts'
import { words } from '../../changing/lasting.ts'
import { seedFrom } from '../../changing/new-keys.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { whyNoCells, type WhyNot } from '../../changing/writing.ts'
import { afterPosition, newSheetId, Position, sheetSaid } from '../../changing/sheet-inputs.ts'
import { freeName, sheetReasons, whyNotName, whyStructure } from '../../changing/sheet-names.ts'
import { whyNotShift } from '../../changing/holds-positions.ts'
import { sheetComes } from '../../changing/sheet-spans.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfAllNotes, placeOfName } from '../../model/place.ts'
import type { SheetReader, WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const whyControls = (sheet: SheetReader): WhyNot<'unsupported'> | undefined =>
  sheet.parts.drawings.some((d) => d.kept?.includes('a14:compatExt') === true)
    ? {
        reason: 'unsupported',
        message: `${sheet.name} has buttons or other controls, and we cannot copy those. Copy this sheet in Excel`,
      }
    : undefined
export const copySheet = defineEdit<WorkbookReader, Workbook>()({
  name: 'copySheet',
  version: 1,
  role: 'editor',
  says: 'Copy a whole sheet. The links and the cited sources of its cells and charts come along. Comments stay with the old one',
  input: z.strictObject({
    sheet: SheetName,
    name: SheetName.optional(),
    position: Position.describe(
      'Where it stands among the sheets, from 1. Leave it out to put it right after the sheet it copies',
    ),
    as: As.optional(),
  }),
  stored: record({
    from: SheetId,
    id: SheetId,
    name: UserText,
    after: SheetId.nullable(),
    seed: UserText,
    as: UserText.optional(),
  }),
  refuses: sheetReasons,
  resolve: (book, { sheet, name, position, as }, { ids }) => {
    const from = sheetSaid(book, sheet),
      after = isRefusal(from) ? from : position === undefined ? from : afterPosition(book, position)
    if (isRefusal(from)) return from
    if (isRefusal(after)) return after
    return {
      from,
      id: newSheetId(ids),
      name: words(name ?? freeName(book, book.sheet(from)?.name ?? sheet)),
      after,
      seed: words(seedFrom(ids)),
      ...(as === undefined ? {} : { as: words(as) }),
    }
  },
  check: (book, { from, name }) => {
    const on = book.sheet(from)
    return on === undefined
      ? missing('That sheet')
      : saysNo(
          whyStructure(book.structure, 'copy') ??
            whyNoCells(book, on) ??
            whyControls(on) ??
            whyNotName(book, name) ??
            whyNotShift(book),
        )
  },
  touches: (book, { from, name, after }) => [
    { uses: placeFrom(from), what: 'content' },
    { uses: placeOfAllNotes(from), what: 'content' },
    { uses: placeOfAllNotes(from), what: 'format' },
    { uses: placeFrom(from), what: 'existence' },
    { writes: placeOfName(name), what: 'content' },
    ...sheetComes(book, after),
  ],
  apply: (book, { from, id, name, after, seed, as }) =>
    undoable(book, (to) => {
      copyWhole(to, from, id, name, after, seed)
      if (as !== undefined) book.name({ as, kind: 'sheet', sheet: id, id })
    }),
  example: { sheet: 'Revenue', name: 'Revenue copy' },
})
