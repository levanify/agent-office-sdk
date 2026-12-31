import { taking, Amount, defineEdit, isRefusal, placeFrom, record, ownData } from '@office/core'
import { Schema } from 'effect'
import { SheetName } from '../../changing/inputs.ts'
import { amount, without, words } from '../../changing/lasting.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { whyNoCells } from '../../changing/writing.ts'
import { sheetSaid } from '../../changing/sheet-inputs.ts'
import { lastSeen, whyStructure } from '../../changing/sheet-names.ts'
import { ColourInput, colourOf } from '../../changing/style-input.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { View } from '../../model/sheet-parts.ts'
import { Colour } from '../../model/style.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'
const readView = ownData(View)

export const setSheetView = defineEdit<WorkbookReader, Workbook>()({
  name: 'setSheetView',
  version: 1,
  role: 'editor',
  says: 'Change how a sheet is shown: frozen rows and columns, zoom, gridlines, the colour of its tab, or hide it',
  input: taking({
    sheet: SheetName,
    frozenRows: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(1_048_575)),
    ),
    frozenColumns: Schema.optional(
      Schema.Int.check(Schema.isGreaterThanOrEqualTo(0), Schema.isLessThanOrEqualTo(16_383)),
    ),
    zoom: Schema.optional(Schema.Int.check(Schema.isGreaterThanOrEqualTo(10), Schema.isLessThanOrEqualTo(400))),
    gridLines: Schema.optional(Schema.Boolean),
    headings: Schema.optional(Schema.Boolean),
    zeros: Schema.optional(Schema.Boolean),
    formulas: Schema.optional(Schema.Boolean).annotate({ description: 'Show formulas in place of results' }),
    fromRight: Schema.optional(Schema.Boolean),
    tabColour: Schema.optional(Schema.NullOr(ColourInput)),
    hidden: Schema.optional(Schema.Boolean),
  }),
  stored: record({
    sheet: SheetId,
    frozenRows: Schema.optional(Amount),
    frozenColumns: Schema.optional(Amount),
    gridLines: Schema.optional(Schema.Boolean),
    headings: Schema.optional(Schema.Boolean),
    zeros: Schema.optional(Schema.Boolean),
    formulas: Schema.optional(Schema.Boolean),
    zoom: Schema.optional(Amount),
    fromRight: Schema.optional(Schema.Boolean),
    noTabColour: Schema.optional(Schema.Literal(true)),
    tabColour: Schema.optional(Colour),
    hidden: Schema.optional(Schema.Boolean),
  }),
  refuses: ['deleted', 'not_allowed', 'last_sheet'],
  resolve: (book, { sheet, tabColour, hidden, frozenRows, frozenColumns, zoom, ...said }) => {
    const id = sheetSaid(book, sheet)
    if (isRefusal(id)) return id
    return {
      sheet: id,
      ...said,
      ...(frozenRows === undefined ? {} : { frozenRows: amount(frozenRows) }),
      ...(frozenColumns === undefined ? {} : { frozenColumns: amount(frozenColumns) }),
      ...(zoom === undefined ? {} : { zoom: amount(zoom) }),
      ...(tabColour === undefined
        ? {}
        : tabColour === null
          ? { noTabColour: true as const }
          : { tabColour: colourOf(tabColour) }),
      ...(hidden === undefined ? {} : { hidden }),
    }
  },
  check: (book, { sheet: id, hidden, ...view }) => {
    const sheet = book.sheet(id)
    return sheet === undefined
      ? missing('That sheet')
      : saysNo<'not_allowed' | 'last_sheet'>(
          (hidden === undefined ? undefined : whyStructure(book.structure, 'visibility')) ??
            (Object.keys(view).length > 0 ? whyNoCells(book, sheet) : undefined) ??
            (hidden === true && lastSeen(book, sheet)
              ? { reason: 'last_sheet', message: 'This is the last sheet that can be seen. Show another one first' }
              : undefined),
        )
  },
  touches: (_book, { sheet }) => [{ writes: placeFrom(`${sheet}/view`), what: 'format' }],
  apply: (book, { sheet: id, noTabColour, tabColour, hidden, ...view }) =>
    undoable(book, (to) => {
      const sheet = to.sheet(id),
        { tabColour: old, ...now } = sheet.parts.view,
        colour = noTabColour === true ? undefined : (tabColour ?? old)
      to.part(
        id,
        'view',
        readView({
          ...now,
          ...without(view),
          ...(colour === undefined ? {} : { tabColour: colour }),
        }),
      )
      if (hidden !== undefined && hidden !== (sheet.visibility !== 'visible'))
        to.rename(id, { name: words(sheet.name), visibility: hidden ? 'hidden' : 'visible' })
    }),
  example: { sheet: 'Revenue', frozenRows: 2, zoom: 90, tabColour: { theme: 'accent2' } },
})
