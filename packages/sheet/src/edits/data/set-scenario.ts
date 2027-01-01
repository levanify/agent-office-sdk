import { taking, defineEdit, isRefusal, placeFrom, record, refuse } from '@office/core'
import { Schema } from 'effect'
import { CellAddress } from '../../changing/inputs.ts'
import { amount, words } from '../../changing/lasting.ts'
import { putWrites } from '../../changing/put-writes.ts'
import { missing, saysNo } from '../../changing/refusing.ts'
import { same } from '../../changing/same.ts'
import { coming, Touches } from '../../changing/touching.ts'
import { locateCell, locateSheet } from '../../changing/where.ts'
import type { Write } from '../../changing/writes.ts'
import { whyNotWrite, whyProtected, writeReasons } from '../../changing/writing.ts'
import { SheetId } from '../../model/ids.ts'
import type { Workbook } from '../../model/open-workbook.ts'
import { placeOfCell, placeOfScenarios } from '../../model/place.ts'
import { Scenario } from '../../model/sheet-parts.ts'
import type { SheetReader, WorkbookReader } from '../../model/workbook.ts'
import { undoable } from '../undo/put-back.ts'

const named = (sheet: SheetReader, name: string) =>
  sheet.parts.scenarios?.find((item) => item.name.toLowerCase() === name.toLowerCase())
const writesOf = ({ inputs }: Scenario): readonly Write[] =>
  inputs.map(({ row, column, value }) => ({ row, column, content: value === null ? {} : { typed: value } }))

export const setScenario = defineEdit<WorkbookReader, Workbook>()({
  name: 'setScenario',
  version: 1,
  role: 'editor',
  says: 'Capture up to 32 typed input cells on one sheet as a named scenario. Compare saved and current inputs in the outline. Restore or remove a scenario by name',
  input: taking({
    sheet: Schema.String.check(Schema.isMinLength(1), Schema.isMaxLength(255)),
    name: Schema.Trim.check(Schema.isMinLength(1), Schema.isMaxLength(255)),
    action: Schema.Literals(['capture', 'restore', 'remove']),
    inputs: Schema.optional(Schema.Array(CellAddress).check(Schema.isMinLength(1), Schema.isMaxLength(32))),
  }),
  stored: record({ sheet: SheetId, action: Schema.Literals(['capture', 'restore', 'remove']), scenario: Scenario }),
  refuses: [...writeReasons, 'changed_since', 'invalid'],
  resolve: (book, { sheet: nameOfSheet, name, action, inputs }) => {
    const sheet = locateSheet(book, nameOfSheet)
    if (isRefusal(sheet)) return sheet
    if (sheet.parts.foreignScenarios === true)
      return refuse('unsupported', 'This sheet already has scenarios that must be preserved. Edit them in Excel')
    const existing = named(sheet, name)
    if (action !== 'capture') {
      if (inputs !== undefined) return refuse('invalid', 'Only supply input cells when capturing a scenario')
      return existing === undefined ? missing('The scenario') : { sheet: sheet.id, action, scenario: existing }
    }
    if (existing !== undefined) return refuse('invalid', 'Choose another name or remove the existing scenario first')
    if (inputs === undefined) return refuse('invalid', 'Choose at least one input cell')
    const values: Scenario['inputs'][number][] = []
    for (const at of inputs) {
      const located = locateCell(book, at)
      if (isRefusal(located)) return located
      const { fromRow: row, fromColumn: column } = located.area
      if (located.sheet.id !== sheet.id || values.some((cell) => cell.row === row && cell.column === column))
        return refuse('invalid', 'Choose distinct input cells on the named sheet')
      const value = sheet.cell(row, column)?.typed ?? null
      if (typeof value === 'object' && value !== null) return refuse('invalid', 'Choose inputs without errors')
      values.push({
        row,
        column,
        value: typeof value === 'string' ? words(value) : typeof value === 'number' ? amount(value) : value,
      })
    }
    return { sheet: sheet.id, action, scenario: { name: words(name), inputs: values } }
  },
  check: (book, { sheet: id, action, scenario }) => {
    const sheet = book.sheet(id)
    if (sheet === undefined) return missing('The scenario sheet')
    const current = named(sheet, scenario.name)
    if (action === 'capture' ? current !== undefined : !same(current, scenario))
      return refuse('changed_since', 'Read the changed scenario list before continuing')
    const closed = whyProtected(sheet, 'scenarios', 'changing scenarios')
    if (closed !== undefined) return saysNo(closed)
    if (action === 'remove') return undefined
    for (const { row, column, value } of scenario.inputs) {
      if (sheet.rows.positionOf(row) === undefined || sheet.columns.positionOf(column) === undefined)
        return missing('A scenario input')
      const cell = sheet.cell(row, column)
      if (cell?.formula !== undefined || cell?.spilledFrom !== undefined || cell?.rich !== undefined)
        return refuse(
          'invalid',
          'Choose plain input cells. A scenario cannot replace a formula, spill or formatted text',
        )
      if (action === 'capture' && (cell?.typed ?? null) !== value)
        return refuse('changed_since', 'Read the updated inputs before capturing the scenario')
    }
    return saysNo(whyNotWrite(book, id, writesOf(scenario), {}))
  },
  touches: (book, { sheet, action, scenario }) => {
    const touches = new Touches(book)
    if (action === 'restore') {
      touches.uses(placeOfScenarios(sheet), 'content')
      touches.contents(
        sheet,
        writesOf(scenario).map(({ row, column, content }) => coming(row, column, content)),
      )
    } else {
      touches.writes(placeOfScenarios(sheet), 'content')
      if (action === 'capture')
        for (const { row, column } of scenario.inputs) touches.uses(placeOfCell(sheet, row, column), 'content')
    }
    return touches.done({ uses: placeFrom(sheet), what: 'existence' })
  },
  apply: (book, { sheet, action, scenario }) =>
    undoable(book, (to) => {
      if (action === 'restore') return putWrites(to, sheet, writesOf(scenario))
      const before = to.sheet(sheet).parts.scenarios ?? []
      const next = action === 'capture' ? [...before, scenario] : before.filter((entry) => entry.name !== scenario.name)
      to.part(sheet, 'scenarios', next.length === 0 ? undefined : next)
    }),
  example: { sheet: 'Revenue', name: 'Original inputs', action: 'capture', inputs: ['Revenue!B8', 'Revenue!B3'] },
})
