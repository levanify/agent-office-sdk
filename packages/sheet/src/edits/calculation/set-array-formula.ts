import { taking, defineEdit, isRefusal, placeFrom, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { loadFormula, storeFormula } from '../../calculator/formula-text.ts'
import { clearing } from '../../changing/clearing.ts'
import { hereOf, spotsIn } from '../../changing/edit-parts.ts'
import { putFormulaBlock } from '../../changing/formula-block.ts'
import { RangeAddress } from '../../changing/inputs.ts'
import { heldOn, whyTogether } from '../../changing/kept-apart.ts'
import { refusingFormulas } from '../../changing/new-formulas.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { same } from '../../changing/same.ts'
import { Touches } from '../../changing/touching.ts'
import { formulaFrom, locate } from '../../changing/where.ts'
import { blockOf, whyNotWrite, writeReasons } from '../../changing/writing.ts'
import { cellsIn, crosses } from '../../model/boxes.ts'
import { Area, StoredFormula } from '../../model/cell.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import type { WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const limit = 10_000
export const setArrayFormula = defineEdit<WorkbookReader, Workbook>()({
  name: 'setArrayFormula',
  version: 1,
  role: 'editor',
  says: 'Enter a fixed Excel array formula over an empty range or replace the entire existing array. To remove it clear the entire range with clearCells',
  input: taking({
    range: RangeAddress,
    formula: Schema.String.check(Schema.isStartingWith('='), Schema.isMinLength(2), Schema.isMaxLength(8192)),
    mayCover: Schema.optional(Schema.Boolean),
  }),
  stored: record({ sheet: SheetId, area: Area, formula: StoredFormula, mayCover: Schema.Boolean }),
  refuses: [...writeReasons, 'in_the_way', 'would_cover', 'invalid'],
  resolve: (book, { range, formula, mayCover = false }, { later }) => {
    const found = locate(book, range)
    if (isRefusal(found)) return found
    const { sheet, area, box, whole } = found
    if (whole !== 'cells' || cellsIn(box) > limit)
      return refuse('invalid', 'Choose a fixed rectangle of up to 10,000 cells')
    const read = formulaFrom(book, formula, { sheet: sheet.id, row: area.fromRow, column: area.fromColumn })
    if (isRefusal(read)) return read
    return (
      refusingFormulas(book, later)(read, sheet.id) ?? {
        sheet: sheet.id,
        area,
        formula: storeFormula({ ...read, kind: 'array' }),
        mayCover,
      }
    )
  },
  check: (book, { sheet, area, mayCover }) => {
    const here = hereOf(book, sheet, area)
    if (here === undefined) return missing('The fixed array range')
    if (cellsIn(here.box) > limit) return refuse('invalid', 'Choose at most 10,000 cells')
    const reason = whyNotWrite(book, sheet, spotsIn(here.sheet, here.box))
    if (reason !== undefined) return saysNo(reason)
    const held = heldOn(here.sheet)
    const apart = whyTogether(here.sheet, [{ kind: 'array', box: here.box }], held)
    if (apart !== undefined) return saysNo(apart)
    const existing = blockOf(here.sheet, { row: area.fromRow, column: area.fromColumn })
    if (existing?.kind === 'array' && same(existing.area, area)) return undefined
    if (
      held.some(
        (h) => (h.kind === 'spill' || h.kind === 'data_table' || h.kind === 'array') && crosses(h.box, here.box),
      )
    )
      return refuse('in_the_way', 'Clear the existing formula region first or replace the exact fixed array')
    return !mayCover && clearing(here).length > 0
      ? refuse('would_cover', 'Select empty cells or allow replacement with mayCover')
      : undefined
  },
  touches: (book, { sheet, area, formula }) => {
    const touches = new Touches(book),
      here = hereOf(book, sheet, area)
    if (here !== undefined) touches.boxes(here.sheet, [here.box], 'writes', 'content')
    touches.formulas(sheet, [loadFormula(formula)])
    return touches.done({ uses: placeFrom(sheet), what: 'existence' })
  },
  apply: (book, { sheet, area, formula }) =>
    undoable(book, (to) => {
      const here = hereOf(book, sheet, area)
      if (here === undefined) throw new Error('The checked array region disappeared')
      putFormulaBlock(to, here, loadFormula(formula))
    }),
  example: { range: 'Revenue!Q20:R21', formula: '={1,2;3,4}' },
})
