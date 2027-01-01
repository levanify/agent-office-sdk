import { Schema } from 'effect'
import { Amount } from '@office/core'
import { describe, expect, it } from 'vitest'
import { randomFrom } from '../changing/random-edits.ts'
import { openSnapshot, saveSnapshot } from '../file/snapshot.ts'
import type { WorkbookReader } from '../model/workbook.ts'
import { startCalculating } from './start-calculating.ts'
import { settleWorkbook } from './settle.ts'
import { WorkedWorkbook } from './worked-workbook.ts'
import type { WrittenBook, WrittenCell } from './written-workbook.ts'

const now = { now: '2026-12-19T10:30:00', fresh: 'no' } as const,
  length = 60
type Cells = Readonly<Record<string, WrittenCell>>
const down = (column: string, first: WrittenCell, next: (row: number) => string, rows = length): Cells =>
  Object.fromEntries(Array.from({ length: rows }, (_, i) => [`${column}${i + 1}`, i === 0 ? first : next(i + 1)]))
function opened(cells: Cells, more: Omit<WrittenBook, 'sheets'> = {}): WorkedWorkbook {
  const made = new WorkedWorkbook({ sheets: { S: cells }, ...more })
  made.settle()
  return made
}
function withOldAnswers(cells: Cells): WorkedWorkbook {
  const { book } = opened(cells),
    all = book.sheets.flatMap(({ id, filledRows }) =>
      [...filledRows].flatMap(([row, line]) => [...line].map(([column, cell]) => ({ id, row, column, cell }))),
    )
  for (const { id, row, column, cell } of all)
    if (cell.result !== undefined) book.putCell(id, row, column, { ...cell, result: { state: 'saved', value: 9 } })
  return new WorkedWorkbook(openSnapshot(saveSnapshot(book)))
}
const answers = (book: WorkbookReader): readonly string[] =>
  book.sheets.flatMap((sheet) =>
    [...sheet.filledRows].flatMap(([row, line]) =>
      [...line].flatMap(([column, cell]) =>
        cell.formula === undefined && cell.spilledFrom === undefined
          ? []
          : [`${sheet.name} ${row} ${column} ${JSON.stringify(cell.result)}`],
      ),
    ),
  )
function afresh(made: WorkedWorkbook): readonly string[] {
  const copy = openSnapshot(saveSnapshot(made.book))
  startCalculating(copy)
  copy.putCalculation(copy.calculation)
  settleWorkbook(copy, now)
  return answers(copy)
}

describe('working out only what an edit changes', () => {
  it('N02 leaves the cells behind a cell whose answer stays the same', () => {
    const made = opened({ A1: 5, C1: 100, ...down('B', '=MIN(A1,10)+C1', (r) => `=B${r - 1}+1`) })
    made.type({ A1: 6 })
    expect([made.calculator.worked, made.value('B60')]).toEqual([length, 165])
    made.type({ A1: 12 })
    made.type({ A1: 15 })
    expect([made.calculator.worked, made.value('B60')]).toEqual([1, 169])
  })
  it('N02 works out only the cells that show a changed part of a list', () => {
    const made = opened({ A1: 1, A2: 2, A3: 3, C1: '=A1:A3*2', E1: '=C1+1', E2: '=C2+1', E3: '=C3+1' })
    made.type({ A2: 7 })
    expect([made.calculator.worked, ...made.values('C1', 'C2', 'C3', 'E1', 'E2', 'E3')]).toEqual([
      4, 2, 14, 6, 3, 15, 7,
    ])
  })
  it('N02 follows a branch that is taken later and then changes', () => {
    const made = opened({
      A1: 0,
      A2: 5,
      B1: '=IF(A1=1,C40,-1)',
      ...down('C', '=A2', (r) => `=C${r - 1}+1`),
      D1: '=B1*2',
    })
    made.type({ A1: 1 })
    expect(made.values('B1', 'D1')).toEqual([44, 88])
    made.type({ A2: 6 })
    expect(made.values('B1', 'D1')).toEqual([45, 90])
    made.type({ A1: 0 })
    made.type({ A2: 7 })
    expect([made.calculator.worked, ...made.values('B1', 'D1')]).toEqual([length + 1, -1, -2])
  })
  it('N02 writes the new answers after opening without working out the lists that fit their place again', () => {
    const made = withOldAnswers({ A1: 1, A2: 2, C1: '=A1:A2*2', ...down('E', '=C2+1', (r) => `=E${r - 1}+1`) })
    made.settle()
    expect([made.calculator.worked, ...made.values('C1', 'C2', 'E1', 'E60')]).toEqual([0, 2, 4, 5, 64])
  })
  it('N02 also works out the sensitivity tables with the first answers after opening', () => {
    const made = withOldAnswers({
      A1: 1,
      A2: 2,
      C1: '=A1:A2*2',
      E2: 10,
      E3: 20,
      F1: '=A1*3',
      F2: { formula: '=TABLE(,A1)', kind: 'data_table', area: 'F2:F3' },
    })
    made.settle()
    expect(made.values('C1', 'C2', 'F1', 'F2', 'F3')).toEqual([2, 4, 3, 30, 60])
    expect(made.state('F3')).toEqual('calculated')
  })
  it('N02 goes round a circle again only when something feeding it moves', () => {
    const made = opened(
      { A1: 0.1, A2: 3, A3: 9, B1: '=100+B3', B2: '=B1*A1', B3: '=B2*0.5', D1: '=MAX(A2,A3)', E1: '=D1+B1*0' },
      {
        calculation: {
          loops: true,
          loopCount: Schema.decodeUnknownSync(Amount)(100),
          loopChange: Schema.decodeUnknownSync(Amount)(1e-9),
        },
      },
    )
    const before = made.values('B1', 'B2', 'B3')
    made.type({ A2: 4 })
    expect([made.calculator.worked, made.values('B1', 'B2', 'B3')]).toEqual([1, before])
    made.type({ A1: 0.2 })
    expect(Number(made.value('B1'))).toBeCloseTo(100 / 0.9, 6)
  })
  it('N02 finds a circle that a changed input closes', () => {
    const made = opened({ A1: 0, B1: '=IF(A1=1,B3,5)', B2: '=B1+1', B3: '=B2+1' })
    expect(made.calculator.loops()).toEqual([])
    made.type({ A1: 1 })
    expect(made.calculator.loops()).toHaveLength(3)
  })
  it.each(Array.from({ length: 6 }, (_, i) => i + 1))(
    'N02 N11 gives what a full calculation gives (%i of 6)',
    (seed) => {
      const random = randomFrom(seed * 7_919),
        columns = ['B', 'C', 'D', 'E'],
        any = (above: number): string => `${columns[random(columns.length)] ?? 'B'}${random(above) + 1}`
      const formula = (row: number): string => {
        const near = row === 1 ? 'A1' : any(row - 1)
        return (
          [
            `=${near}+A${random(9) + 1}`,
            `=MIN(${near},A${random(9) + 1})`,
            `=IF(A${random(9) + 1}>3,${near},${row === 1 ? 'A2' : any(row - 1)})`,
            `=ROUND(SUM(B1:C${Math.max(1, row - 1)})/50,0)+N(${near})*0`.replace('B1:C1', 'A1:A2'),
            `=IFERROR(INDEX(B1:E${Math.max(1, row - 1)},A${random(9) + 1}+1,1),0)`.replace('B1:E1', 'A1:A9'),
            `=SUMIFS(A1:A9,A1:A9,">"&${near})`,
          ][random(6)] ?? '=1'
        )
      }
      const cells: Record<string, WrittenCell> = Object.fromEntries(
        Array.from({ length: 9 }, (_, i) => [`A${i + 1}`, random(7)]),
      )
      for (let row = 1; row <= 40; row++) for (const column of columns) cells[`${column}${row}`] = formula(row)
      const made = opened({ ...cells, G1: '=SEQUENCE(A1+1)*A2', H1: '=SUM(G1:G9)' })
      for (let i = 0; i < 25; i++) {
        const place = `${columns[random(columns.length)] ?? 'B'}${random(40) + 1}`
        made.type(random(4) === 0 ? { [place]: formula(Number(place.slice(1))) } : { [`A${random(9) + 1}`]: random(7) })
        expect({ i, answers: answers(made.book) }).toEqual({ i, answers: afresh(made) })
      }
    },
  )
})
