import { Schema } from 'effect'
import { Amount } from '@office/core'
import { expect, it } from 'vitest'
import { saveSnapshot } from '../file/snapshot.ts'
import { shownValue } from '../model/cell.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { sheet } from '../public.ts'
import { calculatorOf } from './calculate.ts'
import { writtenWorkbook, type WrittenCell } from './written-workbook.ts'

const rows = 400
function model(): Uint8Array {
  const cells: Record<string, WrittenCell> = { A1: 1, D1: '=E1/2+1', E1: '=D1/2+1', F1: '=SEQUENCE(3)' }
  for (let row = 2; row <= rows; row++) {
    cells[`A${row}`] = `=SUM(B$2:B${row})/${row}+A${row - 1}/2`
    cells[`B${row}`] = `=C${rows + 2 - row}*2`
    cells[`C${row}`] = row
  }
  const calculation = {
    loops: true,
    loopCount: Schema.decodeUnknownSync(Amount)(100),
    loopChange: Schema.decodeUnknownSync(Amount)(1e-9),
  }
  return saveSnapshot(writtenWorkbook({ sheets: { S: cells }, calculation }))
}
const answers = (book: WorkbookReader) =>
  book.sheets.flatMap(({ filledRows }) =>
    [...filledRows].flatMap(([row, cells]) =>
      [...cells].map(([column, cell]) => [row, column, shownValue(cell), cell.result?.state]),
    ),
  )
const calculated = (book: WorkbookReader) =>
  calculatorOf(book)?.workings.cells.all.map(({ name, value, state, relies }) => [name, value, state, relies])
it('T14 opens a workbook in many short turns with the same answers as at once [cap:WORK-H1]', () => {
  const bytes = model(),
    atOnce = sheet.open(bytes)
  let turns = 0
  const steps = sheet.opening?.(bytes, () => true)
  for (;;) {
    const next = steps?.next()
    if (next === undefined) throw new Error('A workbook does not open in turns')
    if (next.done !== true) {
      turns++
      continue
    }
    expect(calculated(next.value)).toEqual(calculated(atOnce))
    expect(answers(next.value)).toEqual(answers(atOnce))
    expect([calculatorOf(next.value)?.unfinished, calculatorOf(atOnce)?.unfinished]).toEqual([false, false])
    break
  }
  expect(turns).toBeGreaterThan(40)
})
it('T14 does not count work that a turn cut off against the limit of a calculation [cap:WORK-H1]', () => {
  const steps = sheet.opening?.(model(), () => true)
  for (let next = steps?.next(); next !== undefined; next = steps?.next()) {
    if (next.done !== true) continue
    const calculator = calculatorOf(next.value)
    expect(calculator?.loops().length).toBe(2)
    expect(calculator?.workings.cells.all.every(({ state, calculates }) => !calculates || state === 'calculated')).toBe(
      true,
    )
    return
  }
})
