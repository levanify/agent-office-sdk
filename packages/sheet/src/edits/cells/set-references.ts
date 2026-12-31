import { taking, defineEdit, isRefusal, record } from '@office/core'
import { Schema } from 'effect'
import { storeFormula } from '../../calculator/formula-text.ts'
import { filledIn } from '../../changing/edit-parts.ts'
import { RangeAddress } from '../../changing/inputs.ts'
import { paste, Pasted } from '../../changing/paste.ts'
import { pasteCheck, pasteTouches } from '../../changing/pasting.ts'
import { locate } from '../../changing/where.ts'
import type { Write } from '../../changing/writes.ts'
import { pasteReasons } from '../../changing/writing.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

export const setReferences = defineEdit<WorkbookReader, Workbook>()({
  name: 'setReferences',
  version: 1,
  role: 'editor',
  says: 'Put or remove the $ signs in formulas, so that copies keep or shift what they use',
  input: taking({
    range: RangeAddress,
    fixed: Schema.Literals(['all', 'none', 'row', 'column']).annotate({
      description: 'all gives $A$1, row gives A$1, column gives $A1, and none gives A1',
    }),
  }),
  stored: record({ pasted: Pasted }),
  refuses: pasteReasons,
  resolve: (book, { range, fixed }) => {
    const found = locate(book, range)
    if (isRefusal(found)) return found
    const rows = fixed === 'all' || fixed === 'row',
      columns = fixed === 'all' || fixed === 'column',
      flags = { fromRow: rows, toRow: rows, fromColumn: columns, toColumn: columns },
      writes: Write[] = []
    for (const { row, column } of filledIn(found.sheet, found.box)) {
      const formula = found.sheet.cell(row, column)?.formula
      if (formula === undefined || formula.kind === 'data_table') continue
      writes.push({
        row,
        column,
        content: {
          formula: storeFormula({
            ...formula,
            parts: formula.parts.map((p) => (typeof p === 'string' ? p : { ...p, fixed: flags })),
          }),
        },
      })
    }
    return { pasted: { sheet: found.sheet.id, writes, linksStay: true } }
  },
  check: (book, { pasted }) => pasteCheck(book, pasted),
  touches: (book, { pasted }) => pasteTouches(book, pasted),
  apply: (book, { pasted }) =>
    undoable(book, (to) => {
      paste(to, pasted)
    }),
  example: { range: 'Revenue!D3:D7', fixed: 'all' },
})
