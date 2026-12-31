import { Schema } from 'effect'
import { UserText, isRefusal } from '@office/core'
import { describe, expect, it } from 'vitest'
import { shownValue } from '../model/cell.ts'
import { storeFormula, readFormula } from './formula-text.ts'
import { Calculator } from './calculate.ts'
import { worked, WorkedWorkbook } from './worked-workbook.ts'
import type { WrittenCell } from './written-workbook.ts'

function randomFrom(seed: number): (most: number) => number {
  let n = seed
  return (most) => {
    n = (Math.imul(n, 1_103_515_245) + 12_345) >>> 0
    return Math.floor((n / 4_294_967_296) * most)
  }
}
function putName(made: WorkedWorkbook, name: string, means: string | undefined): void {
  const { book } = made,
    [first] = book.sheets,
    others = book.names.filter((n) => n.name !== name)
  if (first === undefined) throw new Error('A workbook has a sheet')
  const formula = means === undefined ? undefined : readFormula(means, { book, sheet: first })
  if (isRefusal(formula)) throw new Error(formula.message)
  book.putNames(
    formula === undefined
      ? others
      : [...others, { name: Schema.decodeUnknownSync(UserText)(name), means: storeFormula(formula), hidden: false }],
  )
}
function rename(made: WorkedWorkbook, at: number, name: string): void {
  made.book.sheets[at]?.rename(name)
  made.book.renamed()
}
const shown = (made: WorkedWorkbook): readonly string[] =>
  made.book.sheets.flatMap((sheet) =>
    [...sheet.filledRows].flatMap(([row, cells]) =>
      [...cells].map(([column, cell]) => `${sheet.id}/${row}/${column} ${JSON.stringify(shownValue(cell))}`),
    ),
  )

describe('names and sheets that change', () => {
  it('N02 works out only the cells that use a name when a name changes', () => {
    const made = worked(
      { A1: 2, A2: 3, B1: '=Rate*10', B2: '=A1+A2', B3: '=IFERROR(Later,"none")' },
      { names: { Rate: '=S!$A$1' } },
    )
    putName(made, 'Rate', 'S!$A$2')
    expect(made.settle()).toHaveLength(1)
    expect(made.values('B1', 'B2', 'B3')).toEqual([30, 5, 'none'])
    putName(made, 'Later', 'Rate*2')
    made.settle()
    expect(made.value('B3')).toBe(6)
    made.type({ A2: 4 })
    expect(made.values('B1', 'B3')).toEqual([40, 8])
  })
  it('N02 works out nothing when a name comes that no formula uses, and follows a name that is read from text', () => {
    const made = worked(
      {
        A1: 2,
        A2: 3,
        B1: '=Rate*10',
        B2: '=SUM(B1,A2)',
        B3: '=INDIRECT("Pick")+1',
        B4: '=SUM(C1#)',
        C1: '=A1:A2*Rate',
      },
      { names: { Rate: '=S!$A$1', Pick: '=S!$A$1' } },
    )
    putName(made, 'Unused', 'S!$A$2')
    expect(made.settle()).toHaveLength(0)
    expect(made.calculator.worked).toBeLessThan(3)
    putName(made, 'Pick', 'S!$A$2')
    expect(made.settle()).toHaveLength(1)
    expect(made.values('B1', 'B2', 'B3', 'B4')).toEqual([20, 23, 4, 10])
  })
  it('N02 follows names that build on each other many times over without following any of them twice', () => {
    const steps = Array.from({ length: 24 }, (_, i) => i + 1),
      names = {
        Step_0: '=S!$A$1',
        ...Object.fromEntries(steps.map((i) => [`Step_${i}`, `=(Step_${i - 1}+Step_${i - 1}+Step_${i - 1})/3`])),
      },
      started = performance.now(),
      made = worked({ A1: 2, B1: '=IF(A1>100,Step_24,Step_3)' }, { names })
    expect(made.value('B1')).toBe(2)
    made.type({ A1: 7 })
    expect(made.value('B1')).toBe(7)
    expect(performance.now() - started).toBeLessThan(5_000)
  })
  it('N02 gives the same as working out everything, through random changes of names, sheets and cells', () => {
    const names = ['One', 'Two', 'Three'],
      addresses = ['A1', 'A2', 'A3', 'B1', 'B2', 'B3', 'B4', 'B5', 'B6', 'C1', 'C2'],
      sheets = ['S', 'Costs', 'Old plan']
    for (let seed = 1; seed <= 60; seed++) {
      const random = randomFrom(seed * 7_919),
        one = (from: readonly string[]): string => from[random(from.length)] ?? 'A1'
      let other = 'Other'
      const content = (): WrittenCell =>
        random(3) === 0
          ? random(9)
          : one([
              `=IFERROR(${one(names)},-1)`,
              `=SUM(${one(names)})+A1`,
              `=IFERROR(INDIRECT("'${one(sheets)}'!A${random(3) + 1}"),"gone")`,
              `=IFERROR(INDIRECT("${one(names)}"),"no name")`,
              `=CELL("address",'${other}'!A${random(3) + 1})`,
              `=FORMULATEXT(B${random(6) + 1})`,
              `=IF(A1>4,${one(names)},A2)`,
              `='${other}'!A1*2`,
            ])
      const made = new WorkedWorkbook({
        sheets: {
          S: Object.fromEntries(addresses.map((at) => [at, at.startsWith('A') ? random(9) : content()])),
          Other: { A1: 5, A2: '=S!A1+1', A3: 7 },
        },
        names: { One: '=S!$A$1' },
      })
      made.settle()
      for (let edit = 0; edit < 25; edit++) {
        const kind = random(6)
        if (kind < 2) made.type({ [one(addresses)]: content() })
        else if (kind < 5)
          putName(
            made,
            one(names),
            random(4) === 0 ? undefined : one(['S!$A$1', 'S!$A$1:$A$3', `'${other}'!$A$2`, 'One+1', '4', 'S!$B$2']),
          )
        else {
          other = one(['Other', 'Costs', 'Old plan'])
          rename(made, 1, other)
        }
        made.settle()
        const now = shown(made)
        if (made.calculator.loops().length > 0) continue
        made.book.putCalculation(made.book.calculation)
        made.settle()
        expect({ seed, edit, kind, now }).toEqual({ seed, edit, kind, now: shown(made) })
        expect(new Calculator(made.book).differences()).toEqual([])
      }
    }
  }, 180_000)
})

it('N02 updates FORMULATEXT when a referenced sheet is renamed and the formula result does not change', () => {
  const made = new WorkedWorkbook({ sheets: { S: { A1: '=Other!A1*2', B1: '=FORMULATEXT(A1)' }, Other: { A1: 5 } } })
  made.settle()
  expect(made.values('A1', 'B1')).toEqual([10, '=Other!A1*2'])
  rename(made, 1, 'Old plan')
  made.settle()
  expect(made.values('A1', 'B1')).toEqual([10, "='Old plan'!A1*2"])
})
