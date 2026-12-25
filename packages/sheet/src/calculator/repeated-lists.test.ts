import { describe, expect, it } from 'vitest'
import { Patterns, mostCompiled } from './patterns.ts'
import { resultOfFormula, worked } from './worked-workbook.ts'
import type { WrittenCell } from './written-workbook.ts'

const long = 400
type Written = Readonly<Record<string, WrittenCell>>
const days = [0, 1, 2, 3, 4]
const ledger: Written = Object.fromEntries(
  Array.from({ length: long }, (_, at) => at + 1).flatMap((i): [string, WrittenCell][] => [
    [`A${i}`, i % 2 === 0 ? 'Sale' : 'Purchase'],
    [`C${i}`, i],
    [`D${i}`, 100 + (i % 5) + 0.25],
  ]),
)
const asked = (column: string, which: string): Written =>
  Object.fromEntries(days.map((day) => [`${column}${day + 1}`, formula(which, day)]))
const total = (which: string, day: number, amount = (i: number): number => i): number =>
  Array.from({ length: long }, (_, i) => i + 1)
    .filter((i) => (i % 2 === 0 ? 'Sale' : 'Purchase') === which && i % 5 === day)
    .reduce((sum, i) => sum + amount(i), 0)
const formula = (which: string, day: number): string =>
  `=SUMPRODUCT(C$1:C$${long}*(A$1:A$${long}="${which}")*(INT(D$1:D$${long})=${100 + day}))`

describe('whole lists that many formulas share', () => {
  it('N05 gives every formula its own answer where they share a step', () => {
    const book = worked({ ...ledger, ...asked('F', 'Sale'), ...asked('G', 'Purchase') })
    for (const day of days) {
      expect(book.value(`F${day + 1}`)).toBe(total('Sale', day))
      expect(book.value(`G${day + 1}`)).toBe(total('Purchase', day))
    }
  })
  it('N05 works a shared step out again after a cell of its list changes', () => {
    const book = worked({ ...ledger, ...asked('F', 'Sale') })
    book.type({ C10: 1_000 })
    expect(book.value('F1')).toBe(total('Sale', 0, (i) => (i === 10 ? 1_000 : i)))
    book.type({ A10: 'Purchase' })
    expect(book.value('F1')).toBe(total('Sale', 0) - 10)
    book.type({ D10: 101, A10: 'Sale' })
    expect(book.values('F1', 'F2')).toEqual([total('Sale', 0) - 10, total('Sale', 1) + 1_000])
  })
  it('N05 keeps text, truth, blanks and errors apart in a product of lists', () => {
    const cells: Written = { A1: 2, A2: '3', A3: true, B1: 5, B2: 5, B3: 5, B4: 5 }
    expect(resultOfFormula('SUMPRODUCT(A1:A4*B1:B4)', cells)).toBe(30)
    expect(resultOfFormula('SUMPRODUCT(--(A1:A4=B1:B4))', cells)).toBe(0)
    expect(resultOfFormula('SUMPRODUCT(--(A1:A4=2))', cells)).toBe(1)
    expect(resultOfFormula('SUMPRODUCT(A1:A4*B1:B4)', { ...cells, A2: 'three' })).toBe('#VALUE!')
    expect(resultOfFormula('SUMPRODUCT(A1:A4*1E+200*1E+200)', cells)).toBe('#NUM!')
  })
})
describe('IF over a list', () => {
  const cells = { A1: 1, A2: 0, A3: 'x', A4: 5, B1: 10, B2: 20, B3: 30, B4: 40 }
  const item = (inside: string, at: number): unknown => resultOfFormula(`INDEX(IFERROR(${inside},"e"),${at})`, cells)
  const items = (inside: string): readonly unknown[] => [1, 2, 3, 4].map((at) => item(inside, at))
  it('N05 chooses cell by cell and passes on a condition that cannot be read', () => {
    expect(items('IF((A1:A4),B1:B4,"no")')).toEqual([10, 'no', 'e', 40])
    expect(items('IF(B1:B4>15,B1:B4)')).toEqual([false, 20, 30, 40])
  })
  it('N05 has nothing past the end of a shorter list', () => {
    expect(items('IF(B1:B4>0,{1;2})')).toEqual([1, 2, 'e', 'e'])
  })
  it('N05 does not work out a side that no element asks for', () => {
    expect(resultOfFormula('SUMPRODUCT(IF(B1:B4>0,B1:B4,1/0))', cells)).toBe(100)
    expect(resultOfFormula('SUMPRODUCT(IF(B1:B4>0,1/0,B1:B4))', cells)).toBe('#DIV/0!')
  })
})
describe('formulas that are all different', () => {
  it('T06 lets go of the working form of a formula and makes it again when asked', () => {
    const patterns = new Patterns(),
      { desk } = worked({ A1: 2 }).calculator.workings
    let readAgain = 0
    const answer = (n: number): number => {
      const written = { parts: [`${n}+1`], kind: 'plain' as const, area: undefined },
        again = (): typeof written => {
          readAgain++
          return written
        }
      return Number(patterns.of(String(n), written, again, desk)?.run({ references: [], words: undefined }))
    }
    expect(answer(0)).toBe(1)
    readAgain = 0
    expect(answer(0)).toBe(1)
    expect(readAgain).toBe(0)
    for (let n = 1; n <= mostCompiled + 1; n++) answer(n)
    readAgain = 0
    expect(answer(0)).toBe(1)
    expect(readAgain).toBeGreaterThan(0)
  })
})
